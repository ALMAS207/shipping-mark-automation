import re
from collections import defaultdict
from io import BytesIO

import fitz
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter


SIZE_ORDER = {
    "XXS": 0, "XS": 1, "S": 2, "M": 3, "L": 4, "XL": 5,
    "XXL": 6, "2XL": 6, "3XL": 7, "4XL": 8, "5XL": 9, "6XL": 10,
    "7XL": 11, "8XL": 12,
}


def _clean(value):
    return re.sub(r"\s+", " ", str(value or "")).strip()


def _number(text):
    match = re.search(r"[-+]?\d+(?:\.\d+)?", str(text or "").replace(",", ""))
    return float(match.group()) if match else None


def _size_key(value):
    value = _clean(value).upper()
    return (SIZE_ORDER.get(value, 100), value)


def parse_pdf(pdf_bytes):
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    records, errors, seen = [], [], set()
    field_re = re.compile(
        r"^(STYLE|COLOU?R|SIZE|QTY|N\.?\s*W\.?|G\.?\s*W\.?)\s*:\s*(.*)$",
        re.IGNORECASE,
    )
    order_label_re = re.compile(
        r"^(?:ORDER(?:\s*/\s*PO)?(?:\s*(?:NO\.?|NUMBER))?|PO(?:\s*(?:NO\.?|NUMBER))?|PURCHASE\s+ORDER)\s*[:#-]\s*(.*)$",
        re.IGNORECASE,
    )
    for page_no, page in enumerate(doc, start=1):
        raw = page.get_text("text") or ""
        lines = [_clean(x) for x in raw.splitlines() if _clean(x)]
        if not lines:
            errors.append(f"Page {page_no}: কোনো readable text পাওয়া যায়নি")
            continue
        fields, current = {}, None
        explicit_order, style_line_index = "", None
        for line_index, line in enumerate(lines):
            order_match = order_label_re.match(line)
            if order_match and _clean(order_match.group(1)):
                explicit_order = _clean(order_match.group(1))
            if re.match(r"^STYLE\s*:", line, re.IGNORECASE):
                style_line_index = line_index
            m = field_re.match(line)
            if m:
                label = re.sub(r"[^A-Z]", "", m.group(1).upper())
                fields.setdefault(label, [])
                if _clean(m.group(2)):
                    fields[label].append(_clean(m.group(2)))
                current = label
            elif current:
                fields.setdefault(current, []).append(line)

        # Prefer a labelled Order/PO field. Otherwise use the page heading
        # immediately before STYLE, which is how the supplied Drawboard PDF is laid out.
        order_no = explicit_order
        if not order_no and style_line_index is not None and style_line_index > 0:
            order_no = lines[style_line_index - 1]
        style = next(iter(fields.get("STYLE", [])), "")
        colour = next(iter(fields.get("COLOR", fields.get("COLOUR", []))), "")
        size = next(iter(fields.get("SIZE", [])), "").upper()
        qty = _number(next(iter(fields.get("QTY", [])), ""))
        nw = _number(next(iter(fields.get("NW", [])), ""))
        gw = _number(next(iter(fields.get("GW", [])), ""))
        barcodes = re.findall(r"(?<!\d)(\d{18})(?!\d)", raw)
        if not order_no or not style or not colour or not size or qty is None or nw is None or gw is None or len(barcodes) != 1:
            errors.append(
                f"Page {page_no}: missing/ambiguous data "
                f"(Order/PO={bool(order_no)}, Style={bool(style)}, Colour={bool(colour)}, Size={bool(size)}, "
                f"Qty={qty is not None}, NW={nw is not None}, GW={gw is not None}, "
                f"18-digit barcode count={len(barcodes)})"
            )
            continue
        barcode = barcodes[0]
        if barcode in seen:
            errors.append(f"Page {page_no}: Duplicate barcode {barcode}")
            continue
        seen.add(barcode)
        records.append({
            "page": page_no, "order": order_no, "style": style, "colour": colour, "size": size,
            "qty": int(qty), "barcode": barcode, "last4": barcode[-4:],
            "nw": nw, "gw": gw,
        })
    doc.close()
    if errors:
        raise ValueError("PDF QC ব্যর্থ — কোনো তথ্য বাদ দিয়ে Excel তৈরি করা হয়নি:\n" + "\n".join(errors[:30]))
    if not records:
        raise ValueError("PDF থেকে কোনো valid carton record পাওয়া যায়নি।")

    return records


def parse_multiple_pdfs(pdf_files):
    """Parse a batch of PDFs and validate barcodes across the whole batch."""
    all_records, batch_errors, seen = [], [], {}
    for pdf_file in pdf_files:
        filename = getattr(pdf_file, "name", "uploaded.pdf")
        try:
            records = parse_pdf(pdf_file.getvalue())
        except Exception as exc:
            batch_errors.append(f"{filename}: {exc}")
            continue
        for item in records:
            barcode = item["barcode"]
            if barcode in seen:
                batch_errors.append(
                    f"{filename}: Duplicate barcode {barcode}; আগে পাওয়া গেছে {seen[barcode]}"
                )
                continue
            seen[barcode] = filename
            item["source_file"] = filename
            all_records.append(item)
    if batch_errors:
        raise ValueError(
            "Batch PDF QC ব্যর্থ — কোনো PDF-এর তথ্য বাদ দিয়ে Excel তৈরি করা হয়নি:\n"
            + "\n".join(batch_errors[:50])
        )
    if not all_records:
        raise ValueError("আপলোড করা PDF ফাইলগুলো থেকে কোনো valid carton record পাওয়া যায়নি।")
    return all_records


def build_workbook(records):
    wb = Workbook()
    summary = wb.active
    summary.title = "Summary (Style-Color-Size)"
    full = wb.create_sheet("All Barcodes (Full List)")
    summary_headers = [
        "SL", "ORDER/PO Number", "STYLE", "COLOR", "SIZE", "QTY (Per CTN)", "Total CTN",
        "Total QTY", "Barcode (Last 4 Digits)", "N.W (KG/CTN)",
        "G.W (KG/CTN)", "Total N.W (KG)", "Total G.W (KG)",
    ]
    full_headers = [
        "SL", "ORDER/PO Number", "STYLE", "COLOR", "SIZE", "QTY", "Full Barcode (18 Digits)",
        "Last 4 Digits", "N.W (KG)", "G.W (KG)",
    ]
    navy = "1F4E78"
    header_fill = PatternFill("solid", fgColor=navy)
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    thin_gray = Side(style="thin", color="BFBFBF")
    body_border = Border(left=thin_gray, right=thin_gray, top=thin_gray, bottom=thin_gray)
    alternate_fill = PatternFill("solid", fgColor="F2F2F2")
    white_fill = PatternFill("solid", fgColor="FFFFFF")
    for ws, headers in ((summary, summary_headers), (full, full_headers)):
        ws.append(headers)
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"
        ws.sheet_view.showGridLines = False
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = Border(bottom=Side(style="medium", color="FFFFFF"))
        ws.row_dimensions[1].height = 30

    order_sequence = {value: index for index, value in enumerate(dict.fromkeys(x["order"] for x in records))}
    ordered_records = sorted(
        records,
        key=lambda x: (order_sequence[x["order"]], x["style"].upper(), x["colour"].upper(), _size_key(x["size"]), x["barcode"]),
    )
    for sl, item in enumerate(ordered_records, start=1):
        full.append([
            sl, item["order"], item["style"], item["colour"], item["size"], item["qty"],
            item["barcode"], item["last4"], item["nw"], item["gw"],
        ])

    grouped = defaultdict(list)
    for item in records:
        grouped[(item["order"], item["style"], item["colour"], item["size"])].append(item)
    keys = sorted(grouped, key=lambda k: (order_sequence[k[0]], k[1].upper(), k[2].upper(), _size_key(k[3])))
    for sl, key in enumerate(keys, start=1):
        items = sorted(grouped[key], key=lambda x: x["barcode"])
        first = items[0]
        qty_values = {x["qty"] for x in items}
        nw_values = {x["nw"] for x in items}
        gw_values = {x["gw"] for x in items}
        qty_per_ctn = next(iter(qty_values)) if len(qty_values) == 1 else "VARIES"
        nw_per_ctn = next(iter(nw_values)) if len(nw_values) == 1 else "VARIES"
        gw_per_ctn = next(iter(gw_values)) if len(gw_values) == 1 else "VARIES"
        summary.append([
            sl, first["order"], first["style"], first["colour"], first["size"], qty_per_ctn,
            len(items), sum(x["qty"] for x in items),
            ", ".join(x["last4"] for x in items),
            nw_per_ctn, gw_per_ctn, sum(x["nw"] for x in items), sum(x["gw"] for x in items),
        ])

    total_row = summary.max_row + 1
    summary.cell(total_row, 3, "TOTAL")
    for col in (7, 8, 12, 13):
        letter = get_column_letter(col)
        summary.cell(total_row, col, f"=SUM({letter}2:{letter}{total_row - 1})")
    for cell in summary[total_row]:
        cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = body_border

    # A PDF containing multiple sizes for the same Order/Style/Colour is a mixed-carton PDF.
    # Keep its detailed size summary at the very end of the Summary sheet.
    mixed_groups = defaultdict(list)
    for item in records:
        source_file = item.get("source_file", "PDF")
        mixed_groups[(source_file, item["order"], item["style"], item["colour"])].append(item)
    mixed_rows = []
    for (source_file, order, style, colour), items in mixed_groups.items():
        sizes = sorted({item["size"] for item in items}, key=_size_key)
        if len(sizes) > 1:
            mixed_rows.append((
                source_file, order, style, colour, ", ".join(sizes),
                len(items), sum(item["qty"] for item in items),
            ))
    if mixed_rows:
        section_row = summary.max_row + 2
        summary.merge_cells(start_row=section_row, start_column=1, end_row=section_row, end_column=13)
        title_cell = summary.cell(section_row, 1, "MIXED CARTON SUMMARY — SAME PDF HAS MULTIPLE SIZES")
        title_cell.font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
        title_cell.fill = header_fill
        title_cell.alignment = Alignment(horizontal="center", vertical="center")
        summary.row_dimensions[section_row].height = 24
        mixed_headers = ["PDF FILE", "ORDER/PO", "STYLE", "COLOR", "MIXED SIZES", "TOTAL CARTON", "TOTAL QTY"]
        header_row = section_row + 1
        for col, value in enumerate(mixed_headers, start=1):
            cell = summary.cell(header_row, col, value)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = body_border
        for row_values in mixed_rows:
            summary.append(list(row_values))
            row_no = summary.max_row
            for cell in summary[row_no]:
                cell.font = Font(name="Calibri", size=11, color="000000")
                cell.fill = alternate_fill if row_no % 2 else white_fill
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                cell.border = body_border
            summary.row_dimensions[row_no].height = 22

    widths_summary = [6, 22, 12, 20, 8, 13, 11, 12, 55, 14, 14, 15, 15]
    widths_full = [6, 22, 12, 20, 8, 10, 24, 14, 12, 12]
    for ws, widths in ((summary, widths_summary), (full, widths_full)):
        for i, width in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(i)].width = width
        for row in ws.iter_rows(min_row=2):
            row_fill = alternate_fill if row[0].row % 2 == 1 else white_fill
            for cell in row:
                cell.font = Font(name="Calibri", size=11, color="000000")
                cell.fill = row_fill
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=(cell.column == 9 and ws == summary))
                cell.border = body_border
            ws.row_dimensions[row[0].row].height = 20
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.page_setup.orientation = "landscape"
        ws.sheet_view.zoomScale = 90

    for row in range(2, summary.max_row + 1):
        for col in (6, 7, 8, 10, 11, 12, 13):
            summary.cell(row, col).number_format = '#,##0.00;[Red]-#,##0.00'
        summary.cell(row, 6).number_format = '0'
        summary.cell(row, 7).number_format = '0'
        summary.cell(row, 8).number_format = '0'
    summary.auto_filter.ref = f"A1:M{summary.max_row - 1}"
    full_total_row = full.max_row + 1
    full.cell(full_total_row, 1, f"=COUNTA(G2:G{full_total_row - 1})")
    full.cell(full_total_row, 3, "TOTAL")
    for col in (6, 9, 10):
        letter = get_column_letter(col)
        full.cell(full_total_row, col, f"=SUM({letter}2:{letter}{full_total_row - 1})")
    for row in range(2, full_total_row):
        full.cell(row, 7).number_format = "@"
        full.cell(row, 8).number_format = "@"
    full.auto_filter.ref = f"A1:J{full_total_row - 1}"

    for ws, row_no in ((summary, total_row), (full, full_total_row)):
        ws.row_dimensions[row_no].height = 22
        for cell in ws[row_no]:
            cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = body_border
    return wb


def render_pdf_to_excel_module():
    st.markdown("## PDF to Excel Automation Pro")
    st.caption("MULTI-PDF MODE: একসাথে একাধিক PDF Upload করুন — প্রতিটি PDF-এর সব পৃষ্ঠা পড়া হবে এবং সব Order/PO, Style, Colour ও Size আলাদা রেখে একটি Excel তৈরি হবে।")
    pdf_files = st.file_uploader(
        "📄 একসাথে একাধিক Barcode / Carton PDF Upload করুন",
        type=["pdf"], accept_multiple_files=True, key="pdf_to_excel_source",
    )
    selected_count = len(pdf_files) if pdf_files else 0
    st.info(f"বর্তমানে নির্বাচিত PDF ফাইল: {selected_count}টি")
    if pdf_files:
        with st.expander("নির্বাচিত PDF ফাইলের তালিকা", expanded=False):
            for index, pdf_file in enumerate(pdf_files, start=1):
                st.write(f"{index}. {pdf_file.name} — {pdf_file.size:,} bytes")
    if st.button("🚀 সব PDF থেকে এক Excel তৈরি করুন", type="primary", use_container_width=True, key="run_pdf_to_excel"):
        if not pdf_files:
            st.error("প্রথমে এক বা একাধিক PDF Upload করুন।")
            return
        try:
            with st.spinner(f"{len(pdf_files)}টি PDF-এর প্রতিটি পৃষ্ঠা পড়া ও Barcode QC করা হচ্ছে..."):
                records = parse_multiple_pdfs(pdf_files)
                wb = build_workbook(records)
                output = BytesIO()
                wb.save(output)
                output.seek(0)
            order_count = len({x["order"] for x in records})
            st.success(
                f"Excel তৈরি হয়েছে: PDF ফাইল {len(pdf_files)}টি, "
                f"মোট PDF পৃষ্ঠা/Carton {len(records)}টি, Order/PO {order_count}টি, "
                f"Unique Barcode {len({x['barcode'] for x in records})}টি, "
                f"Style-Colour-Size Group {wb['Summary (Style-Color-Size)'].max_row - 2}টি।"
            )
            file_counts = defaultdict(int)
            for item in records:
                file_counts[item.get("source_file", "PDF")] += 1
            with st.expander("প্রতিটি PDF-এর Page/Carton হিসাব", expanded=False):
                for filename, count in file_counts.items():
                    st.write(f"• {filename}: {count}টি Page/Carton")
            st.download_button(
                "⬇️ Combined Excel Download",
                data=output.getvalue(),
                file_name="Combined_Barcode_Weight_Summary.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="download_pdf_to_excel",
            )
        except Exception as exc:
            st.error(f"Excel তৈরি বন্ধ রাখা হয়েছে: {exc}")
            st.warning("QC-তে কোনো পৃষ্ঠা বা Barcode বাদ পড়লে ভুল Excel Download দেওয়া হবে না।")
