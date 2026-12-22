import re
import zipfile
from io import BytesIO
from copy import copy
import fitz
import streamlit as st
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.cell.cell import MergedCell


def _n(v):
    return re.sub(r"[^A-Z0-9]", "", str(v or "").upper())


def _size(v):
    return re.sub(r"\.0+$", "", str(v or "").strip().upper())


def _last4(code):
    return str(code)[-4:]


def parse_barcode_pdf(upload):
    doc = fitz.open(stream=upload.getvalue(), filetype="pdf")
    records = []
    label_re = re.compile(r"^(STYLE|COLouR|COLOR|SIZE|QTY|N\.?\s*W\.?|G\.?\s*W\.?|MEAS)\s*:\s*(.*)$", re.I)
    for page_no, page in enumerate(doc, 1):
        lines = [re.sub(r"\s+", " ", x).strip() for x in page.get_text("text").splitlines() if x.strip()]
        if not lines:
            continue

        fields = {}
        current = None
        for line in lines:
            match = label_re.match(line)
            if match:
                label = re.sub(r"[^A-Z]", "", match.group(1).upper())
                value = match.group(2).strip()
                fields.setdefault(label, [])
                if value:
                    fields[label].append(value)
                current = label
            elif current:
                fields.setdefault(current, []).append(line)

        first = lines[0]
        order_match = re.match(r"([A-Z0-9-]+)", first, re.I)
        style_vals = fields.get("STYLE", [])
        colour_vals = fields.get("COLOR", fields.get("COLOUR", []))
        size_vals = fields.get("SIZE", [])
        qty_vals = fields.get("QTY", [])
        nw_vals = fields.get("NW", [])
        gw_vals = fields.get("GW", [])

        sizes = [_size(x) for x in size_vals if re.fullmatch(r"[A-Z0-9]+", x, re.I)]
        quantities = []
        for x in qty_vals:
            m = re.search(r"[\d,]+", x)
            if m:
                quantities.append(int(m.group(0).replace(",", "")))
        barcode_match = re.search(r"(?<!\d)(\d{12,18})(?!\d)", "\n".join(lines))

        def weight_value(values):
            for value in values:
                m = re.search(r"[-+]?\d+(?:\.\d+)?", value)
                if m:
                    return float(m.group(0))
            return None

        nw = weight_value(nw_vals)
        gw = weight_value(gw_vals)
        if not all([order_match, style_vals, colour_vals, sizes, quantities, barcode_match]) or nw is None or gw is None:
            continue
        qty = sum(quantities)
        records.append({
            "page": page_no, "order": order_match.group(1),
            "style": style_vals[0], "colour": colour_vals[0],
            "size": ", ".join(sizes), "sizes": sizes,
            "size_qty": dict(zip(sizes, quantities)),
            "qty": qty, "nw": nw, "gw": gw,
            "barcode": barcode_match.group(1),
        })
    doc.close()
    if not records:
        raise ValueError("PDF থেকে Style, Colour, Size, Qty, N.W., G.W. ও Barcode শনাক্ত করা যায়নি।")
    seen = set()
    for record in records:
        if record["barcode"] in seen:
            raise ValueError(f"PDF-এ Duplicate Barcode পাওয়া গেছে: {record['barcode']}")
        seen.add(record["barcode"])
    return records

def _header_map(ws, row, aliases):
    found = {}
    for col in range(1, ws.max_column + 1):
        key = _n(ws.cell(row, col).value)
        for name, values in aliases.items():
            if key in {_n(value) for value in values}:
                found[name] = col
    return found


def _find_header(ws, required):
    for row in range(1, min(ws.max_row, 40) + 1):
        found = _header_map(ws, row, required)
        if len(found) == len(required):
            return row, found
    raise ValueError(f"{ws.title}: প্রয়োজনীয় Header শনাক্ত করা যায়নি।")


def _copy_row_style(ws, source_row, target_row):
    for col in range(1, ws.max_column + 1):
        source, target = ws.cell(source_row, col), ws.cell(target_row, col)
        if isinstance(source, MergedCell) or isinstance(target, MergedCell):
            continue
        if source.has_style:
            target._style = copy(source._style)
    if source_row in ws.row_dimensions:
        ws.row_dimensions[target_row].height = ws.row_dimensions[source_row].height


def _set_merged_safe(ws, row, col, value):
    cell = ws.cell(row, col)
    if isinstance(cell, MergedCell):
        for merged in ws.merged_cells.ranges:
            if merged.min_row <= row <= merged.max_row and merged.min_col <= col <= merged.max_col:
                cell = ws.cell(merged.min_row, merged.min_col)
                break
    cell.value = value


def generate_barcode_scan_outputs(pdf_upload, packing_upload, scan_upload):
    records = parse_barcode_pdf(pdf_upload)
    groups = {}
    for item in records:
        key = (_n(item["style"]), _n(item["colour"]), item["size"])
        groups.setdefault(key, []).append(item)

    packing_wb = load_workbook(BytesIO(packing_upload.getvalue()))
    packing_ws = packing_wb.active
    header_row, columns = _find_header(packing_ws, {
        "style": ["Style No", "Style"], "colour": ["Color", "Colour"],
        "web": ["Web pack number"], "size": ["SIZE"],
        "nw": ["N.W", "Net Weight"], "gw": ["G.W", "Gross Weight"],
    })

    carton_header = _header_map(packing_ws, header_row, {"cartons": ["Total Carton", "Total Cartons", "Carton Count", "TTL CTN"]}).get("cartons")
    size_columns = {}
    for row in range(header_row, min(packing_ws.max_row, header_row + 4) + 1):
        for col in range(1, packing_ws.max_column + 1):
            value = _size(packing_ws.cell(row, col).value)
            if value in {"XXS", "XS", "S", "M", "L", "XL", "XXL", "2XL", "3XL", "4XL", "5XL", "6XL"}:
                size_columns[value] = col

    data_rows = []
    previous_style = previous_colour = ""
    for row in range(header_row + 1, packing_ws.max_row + 1):
        style = packing_ws.cell(row, columns["style"]).value or previous_style
        colour = packing_ws.cell(row, columns["colour"]).value or previous_colour
        if style:
            previous_style = style
        if colour:
            previous_colour = colour
        row_text = " ".join(str(packing_ws.cell(row, col).value or "") for col in range(1, min(packing_ws.max_column, 12) + 1)).upper()
        if "TOTAL" in row_text:
            continue
        row_sizes = [
            size for size, col in size_columns.items()
            if packing_ws.cell(row, col).value not in (None, 0, "", "=0")
        ]
        if style and colour and (packing_ws.cell(row, columns["web"]).value is not None or row_sizes):
            data_rows.append((row, _n(style), _n(colour), row_sizes))

    allowed_pairs = {(style, colour) for _, style, colour, _ in data_rows}
    records = [item for item in records if (_n(item["style"]), _n(item["colour"])) in allowed_pairs]
    if not records:
        raise ValueError("এই Packing List Format-এর সঙ্গে PDF-এর কোনো Style/Colour মেলেনি।")
    groups = {}
    for item in records:
        key = (_n(item["style"]), _n(item["colour"]), item["size"])
        groups.setdefault(key, []).append(item)

    matched = set()
    expected_by_size = {}
    for row, style, colour, row_sizes in data_rows:
        row_items = [
            item for item in records
            if _n(item["style"]) == style and _n(item["colour"]) == colour
            and set(item.get("sizes", [item["size"]])) == set(row_sizes)
        ]
        if not row_items:
            continue
        # A mixed-carton PDF page has several sizes but only one barcode:
        # write that barcode once into the matching mixed-carton row.
        barcode_text = ", ".join(_last4(item["barcode"]) for item in row_items)
        _set_merged_safe(packing_ws, row, columns["web"], barcode_text)
        _set_merged_safe(packing_ws, row, columns["nw"], row_items[0]["nw"])
        _set_merged_safe(packing_ws, row, columns["gw"], row_items[0]["gw"])
        for item in row_items:
            for size in set(item.get("sizes", [item["size"]])).intersection(row_sizes):
                matched.add((_n(item["style"]), _n(item["colour"]), size))
                raw_count = packing_ws.cell(row, carton_header).value if carton_header else None
                try:
                    expected_by_size[(_n(item["style"]), _n(item["colour"]), size)] = int(float(raw_count))
                except (TypeError, ValueError):
                    pass
    missing = [
        f"{key[0]} / {key[1]} / {key[2]}"
        for key in groups if not set(key[2].split(", ")).issubset(
            {s for r, st, co, sizes in data_rows if st == key[0] and co == key[1] for s in sizes}
        )
    ]
    if missing:
        raise ValueError("Packing List-এ PDF-এর Style/Colour/Size row পাওয়া যায়নি: " + "; ".join(missing))

    scan_wb = load_workbook(BytesIO(scan_upload.getvalue()))
    scan_ws = scan_wb.active
    aliases = {
        "order": ["Order"], "style": ["Style"], "colour": ["Color", "Colour"],
        "carton": ["Carton number", "Carton No"], "size": ["Size"],
        "barcode": ["NVE(carotn sticker barcode)", "NVE", "Barcode"],
        "qty": ["Qty Per Carton"],
    }
    # The supplied report has a two-row merged header (rows 3–4) and data starts at row 5.
    scan_header_row = 3
    scan_columns = {"order": 1, "style": 2, "colour": 3, "carton": 4, "of": 5, "size": 6, "barcode": 7, "qty": 8}
    try:
        found_row, found_columns = _find_header(scan_ws, aliases)
        if found_row != 3:
            scan_header_row, scan_columns = found_row, {**found_columns, "of": 5}
    except ValueError:
        pass
    total_ctn_col = _header_map(scan_ws, scan_header_row, {
        "of": ["OF", "Total CTN", "Total Carton", "Total Cartons", "Total Carton No"]
    }).get("of", scan_columns.get("of", 5))
    scan_columns["of"] = total_ctn_col

    data_start = scan_header_row + 1
    for merged in scan_ws.merged_cells.ranges:
        if merged.min_row <= scan_header_row <= merged.max_row:
            data_start = max(data_start, merged.max_row + 1)

    for row in range(data_start, scan_ws.max_row + 1):
        for col in range(1, scan_ws.max_column + 1):
            cell = scan_ws.cell(row, col)
            if not isinstance(cell, MergedCell):
                cell.value = None

    size_order = {"XXS": 0, "XS": 1, "S": 2, "M": 3, "L": 4, "XL": 5, "XXL": 6, "2XL": 6, "3XL": 7, "4XL": 8, "5XL": 9, "6XL": 10}
    # Refresh stale title fields in the supplied Scan Report template.
    pdf_orders = sorted({item["order"] for item in records})
    pdf_styles = sorted({item["style"] for item in records})
    for row in scan_ws.iter_rows():
        for cell in row:
            if isinstance(cell, MergedCell) or not isinstance(cell.value, str):
                continue
            if re.match(r"^\s*Order\s*:", cell.value, re.I):
                cell.value = "Order:-" + ", ".join(pdf_orders)
            elif re.match(r"^\s*Style\s*:", cell.value, re.I):
                cell.value = "Style:" + ", ".join(pdf_styles)

    # Number cartons separately within each size composition:
    # e.g. five S cartons => 01 OF 05 ... 05 OF 05;
    # a loose/single-size or mixed-size carton on its own => 01 OF 01.
    carton_groups = {}
    for item in records:
        size_signature = tuple(sorted(
            set(item.get("sizes", [item["size"]])),
            key=lambda s: (size_order.get(s, 99), s)
        ))
        key = (_n(item["order"]), _n(item["style"]), _n(item["colour"]), size_signature)
        carton_groups.setdefault(key, []).append(item)
    output_row = data_start
    for group_key in sorted(
        carton_groups,
        key=lambda key: (
            key[0], key[1], key[2],
            min((size_order.get(size, 99), size) for size in key[3]),
            tuple((size_order.get(size, 99), size) for size in key[3])
        )
    ):
        items = sorted(carton_groups[group_key], key=lambda x: x["page"])
        total = len(items)
        for index, item in enumerate(items, 1):
            if output_row > data_start:
                _copy_row_style(scan_ws, data_start, output_row)
            values = {
                "order": item.get("order", ""),
                "style": item["style"],
                "colour": item["colour"],
                "carton": f"{index:02d}",
                "of": f"OF {total:02d}",
                "size": ", ".join(item.get("sizes", [item["size"]])),
                "barcode": item["barcode"],
                "qty": item["qty"],
            }
            for key_name, value in values.items():
                if key_name in scan_columns and value is not None:
                    _set_merged_safe(scan_ws, output_row, scan_columns[key_name], value)
            output_row += 1

    # Explicit overall totals: one carton per PDF barcode record; PCS is the sum of PDF Qty.
    total_cartons = len(records)
    total_pcs = sum(int(item.get("qty", 0) or 0) for item in records)
    summary_row = output_row
    _copy_row_style(scan_ws, data_start, summary_row)
    _set_merged_safe(scan_ws, summary_row, 1, "TOTAL")
    _set_merged_safe(scan_ws, summary_row, scan_columns["carton"], total_cartons)
    _set_merged_safe(scan_ws, summary_row, scan_columns["barcode"], "TOTAL PCS")
    _set_merged_safe(scan_ws, summary_row, scan_columns["qty"], total_pcs)
    for col in range(1, scan_ws.max_column + 1):
        cell = scan_ws.cell(summary_row, col)
        if not isinstance(cell, MergedCell):
            cell.font = copy(cell.font)
            cell.font = Font(name=cell.font.name, size=cell.font.sz, bold=True,
                             italic=cell.font.italic, color=cell.font.color,
                             underline=cell.font.underline)

    # Keep only the required report rows (cartons plus one total row).
    # Remove unused template rows and their merged ranges so the output has no trailing blanks.
    if scan_ws.max_row > summary_row:
        for merged in list(scan_ws.merged_cells.ranges):
            if merged.max_row > summary_row:
                scan_ws.unmerge_cells(str(merged))
        scan_ws.delete_rows(summary_row + 1, scan_ws.max_row - summary_row)

    if "BARCODE QC" in packing_wb.sheetnames:
        del packing_wb["BARCODE QC"]
    qc = packing_wb.create_sheet("BARCODE QC")
    qc.append(["পরীক্ষার বিষয়", "অবস্থা", "বিস্তারিত"])
    qc.append(["PDF Barcode", "PASS", f"{len(records)}টি Barcode শনাক্ত হয়েছে"])
    qc.append(["Duplicate Barcode", "PASS", "কোনো Duplicate Barcode পাওয়া যায়নি"])
    qc.append(["Style", "PASS", records[0]["style"]])
    for (style, colour, size), items in sorted(groups.items(), key=lambda x: (x[0][0], x[0][1], size_order.get(x[0][2], 99), x[0][2])):
        actual = len(items)
        expected = expected_by_size.get((style, colour, size))
        status = "PASS" if expected is None or expected == actual else "REVIEW"
        detail = f"Style: {items[0]['style']}; Colour: {items[0]['colour']}; PDF Barcode: {actual}টি"
        if expected is not None:
            detail += f"; Packing List Carton: {expected}টি"
            if expected != actual:
                detail += "; সংখ্যা মেলেনি—PDF-এর সব Barcode রাখা হয়েছে, হাতে যাচাই করুন"
        qc.append([f"{items[0]['style']} / {items[0]['colour']} / {size}", status, detail])
    for cell in qc[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
    for col, width in {"A": 30, "B": 16, "C": 65}.items():
        qc.column_dimensions[col].width = width

    packing_output = BytesIO()
    packing_wb.save(packing_output)
    scan_output = BytesIO()
    scan_wb.save(scan_output)
    return packing_output.getvalue(), scan_output.getvalue(), records


def render_barcode_scan_module():
    st.markdown("### Barcode, Packing List ও Scan Report Automation")
    pdf = st.file_uploader("Barcode PDF Upload", type=["pdf"], key="barcode_pdf_upload")
    packing_files = st.file_uploader(
        "এক বা একাধিক Packing List Format / Workbook Upload করুন",
        type=["xlsx", "xlsm"], accept_multiple_files=True, key="barcode_pl_upload"
    )
    scan_files = st.file_uploader(
        "এক বা একাধিক Scan Report Format Excel Upload করুন",
        type=["xlsx", "xlsm"], accept_multiple_files=True, key="barcode_scan_upload"
    )
    st.caption("একটি PDF-এ একাধিক Style থাকলে সব Style আলাদা করে শনাক্ত হবে। একাধিক Packing List দিলে প্রতিটি ফাইলের Style/Colour অনুযায়ী PDF record filter করে সংশ্লিষ্ট Scan Report তৈরি হবে।")
    if st.button("Barcode দিয়ে Packing List ও Scan Report তৈরি করুন", type="primary", use_container_width=True, key="barcode_scan_generate"):
        if not pdf or not packing_files or not scan_files:
            st.error("PDF, অন্তত একটি Packing List Excel এবং অন্তত একটি Scan Report Excel দিন।")
        elif len(scan_files) not in (1, len(packing_files)):
            st.error("Scan Report Format-এর সংখ্যা ১টি অথবা Packing List Format-এর সংখ্যার সমান হতে হবে।")
        else:
            try:
                with st.spinner("সব Style ও Format মিলিয়ে ফাইল তৈরি হচ্ছে..."):
                    outputs = []
                    for index, packing in enumerate(packing_files):
                        scan = scan_files[0] if len(scan_files) == 1 else scan_files[index]
                        packing_bytes, scan_bytes, records = generate_barcode_scan_outputs(pdf, packing, scan)
                        stem = re.sub(r"[^A-Za-z0-9_-]+", "_", packing.name.rsplit(".", 1)[0]).strip("_") or f"Style_{index+1}"
                        outputs.append((f"{stem}_Packing_List.xlsx", packing_bytes))
                        outputs.append((f"{stem}_Scan_Report.xlsx", scan_bytes))
                    if len(outputs) == 2:
                        st.success("Packing List ও Scan Report তৈরি হয়েছে।")
                        col1, col2 = st.columns(2)
                        with col1:
                            st.download_button("Packing List Download", outputs[0][1], outputs[0][0], mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                        with col2:
                            st.download_button("Scan Report Download", outputs[1][1], outputs[1][0], mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                    else:
                        archive = BytesIO()
                        with zipfile.ZipFile(archive, "w", zipfile.ZIP_DEFLATED) as bundle:
                            for filename, payload in outputs:
                                bundle.writestr(filename, payload)
                        st.success(f"{len(packing_files)}টি Packing List Format-এর জন্য {len(outputs)}টি Excel ফাইল তৈরি হয়েছে।")
                        st.download_button("সব Packing List ও Scan Report ZIP Download", archive.getvalue(), "Packing_List_and_Scan_Reports.zip", mime="application/zip")
            except Exception as exc:
                st.error(f"তৈরি করা যায়নি: {exc}")
