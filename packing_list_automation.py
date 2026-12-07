import re
import os
import shutil
import subprocess
import tempfile
import zipfile
from io import BytesIO
from copy import copy
from pathlib import Path
from collections import defaultdict

import streamlit as st
import fitz
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.cell.cell import MergedCell
from openpyxl.utils.cell import range_boundaries


PORT_CODES = {"9251": "SYDNEY", "9324": "MELBOURNE", "9402": "BRISBANE", "9601": "PERTH"}
PORT_ALIASES = {
    "SYDNEY": ("SYDNEY",), "MELBOURNE": ("MELBOURNE",),
    "BRISBANE": ("BRISBANE",), "PERTH": ("PERTH",),
}


def _norm(value):
    return re.sub(r"[^A-Z0-9]", "", str(value or "").upper())


def _num(value):
    if value is None:
        return 0
    m = re.search(r"\d+(?:\.\d+)?", str(value).replace(",", ""))
    return int(float(m.group())) if m else 0


def _load_template_workbook(template_upload):
    """Load .xlsx/.xlsm directly; convert legacy binary .xls (including mislabeled .XLSX) via LibreOffice."""
    raw = template_upload.getvalue()
    if not raw:
        raise ValueError("Packing List Format ফাইলটি খালি।")

    if zipfile.is_zipfile(BytesIO(raw)):
        is_xlsm = str(getattr(template_upload, "name", "")).lower().endswith(".xlsm")
        try:
            return load_workbook(BytesIO(raw), keep_vba=is_xlsm), is_xlsm
        except Exception as exc:
            raise ValueError(f"Excel Format ফাইলটি খোলা যায়নি: {exc}") from exc

    # Legacy Excel .xls uses the OLE Compound File signature.
    if raw[:8] == bytes.fromhex("D0CF11E0A1B11AE1"):
        soffice = shutil.which("soffice") or shutil.which("libreoffice")
        if not soffice:
            raise ValueError(
                "এটি পুরোনো binary .xls ফাইল (নাম .XLSX হলেও)। "
                "Server-এ LibreOffice converter পাওয়া যাচ্ছে না; packages.txt-এ libreoffice-calc install নিশ্চিত করুন।"
            )
        with tempfile.TemporaryDirectory(prefix="packing_list_xls_") as temp_dir:
            source_path = os.path.join(temp_dir, "packing_list_source.xls")
            with open(source_path, "wb") as source_file:
                source_file.write(raw)
            profile = "file://" + os.path.join(temp_dir, "lo_profile")
            result = subprocess.run(
                [soffice, f"-env:UserInstallation={profile}", "--headless",
                 "--convert-to", "xlsx", "--outdir", temp_dir, source_path],
                capture_output=True, text=True, timeout=120
            )
            converted_path = os.path.join(temp_dir, "packing_list_source.xlsx")
            if result.returncode != 0 or not os.path.exists(converted_path):
                detail = (result.stderr or result.stdout or "Unknown conversion error").strip()
                raise ValueError(f".xls থেকে .xlsx Conversion হয়নি: {detail}")
            with open(converted_path, "rb") as converted_file:
                converted_bytes = converted_file.read()
        return load_workbook(BytesIO(converted_bytes)), False

    raise ValueError("Format ফাইলটি বৈধ .xls / .xlsx / .xlsm নয়। Excel-এ খুলে Save As করে আবার Upload করুন।")


def parse_order_pdf(upload):
    doc = fitz.open(stream=upload.getvalue(), filetype="pdf")
    text_all = "\n".join(page.get_text("text") for page in doc)
    doc.close()

    order_numbers = set(re.findall(r"ORDER NUMBER\s*:\s*(\d+)", text_all, re.I))
    departments = set(re.findall(r"(?<!MINOR )DEPARTMENT\s*:\s*(\d+)", text_all, re.I))
    if not order_numbers:
        raise ValueError("PDF থেকে ORDER NUMBER পাওয়া যায়নি।")
    if len(order_numbers) != 1:
        raise ValueError("একটি PDF-এ একাধিক Order Number পাওয়া গেছে; আলাদা PDF দিন।")
    if not departments:
        raise ValueError("PDF থেকে DEPARTMENT পাওয়া যায়নি।")

    starts = list(re.finditer(r"(?m)^\s*PACK:\s*(\d+)\b([^\n]*)", text_all))
    if not starts:
        raise ValueError("PDF-এ PACK / KEYCODE তথ্য পাওয়া যায়নি।")

    packs = []
    for i, match in enumerate(starts):
        segment = text_all[match.end():starts[i + 1].start() if i + 1 < len(starts) else len(text_all)]
        pack_no = int(match.group(1))
        header = match.group(2).strip()
        if "CONTINUED" in header.upper() and packs and packs[-1]["pack_no"] == pack_no:
            packs[-1]["raw"] += "\n" + segment
            continue
        packs.append({"pack_no": pack_no, "header": header, "raw": segment})

    records = []
    for pack in packs:
        block = pack["header"] + "\n" + pack["raw"]
        total_match = re.search(r"TOTAL\s*QTY\s*:\s*([\d,]+)", pack["header"], re.I)
        if not total_match:
            continue
        total_qty = _num(total_match.group(1))
        if total_qty == 0:
            continue
        key_match = re.search(r"KEYCODE:\s*(\d+)\s+([A-Z0-9]+)", block, re.I)
        colour_size = re.search(r"COLOUR:\s*(.*?)\s+SIZE:\s*([A-Z0-9]+)", block, re.I)
        outer = re.search(r"OUTER PACK:\s*(\d+)\s+UNITS", block, re.I)
        if not key_match or not colour_size:
            raise ValueError(f"Pack {pack['pack_no']}: KEYCODE / COLOUR / SIZE শনাক্ত করা যায়নি।")
        keycode, style = key_match.group(1), key_match.group(2).upper()
        colour, size = colour_size.group(1).strip(), colour_size.group(2).strip()
        unit_qty = _num(outer.group(1)) if outer else 0
        if unit_qty <= 0:
            raise ValueError(f"Pack {pack['pack_no']}: OUTER PACK UNITS পাওয়া যায়নি।")

        locations = defaultdict(int)
        for code, qty_text in re.findall(r"\b(\d{4})\s*:\s*([\d,]+)", block):
            qty = _num(qty_text)
            if qty:
                port = PORT_CODES.get(code)
                if not port:
                    raise ValueError(f"Pack {pack['pack_no']}: অজানা LOCN code {code}; Port mapping নিশ্চিত নয়।")
                locations[port] += qty
        if sum(locations.values()) != total_qty:
            raise ValueError(
                f"Pack {pack['pack_no']}: Order Qty {total_qty:,}, কিন্তু Port split {sum(locations.values()):,}। "
                "ভুল Packing List তৈরি না করে Generation বন্ধ করা হয়েছে।"
            )
        description_match = re.search(r"KEYCODE:\s*\d+\s+[A-Z0-9]+\s+(.*?)\s+FLAT PACK", block, re.I)
        records.append({
            "pack_no": pack["pack_no"], "keycode": keycode, "style": style,
            "colour": colour, "size": size, "unit_qty": unit_qty,
            "description": description_match.group(1).strip() if description_match else "",
            "total_qty": total_qty, "locations": dict(locations),
        })

    if not records:
        raise ValueError("PDF-এ শূন্যের বেশি Quantity-সহ কোনো Pack পাওয়া যায়নি।")
    styles = {r["style"] for r in records}
    if len(styles) != 1:
        raise ValueError("একটি Packing List Format-এ একটি Style থাকার কথা; PDF-এ একাধিক Style আছে।")
    order_total_match = re.search(r"TOTAL QUANTITY ORDERED\s*=\s*([\d,]+)", text_all, re.I)
    order_total = _num(order_total_match.group(1)) if order_total_match else sum(r["total_qty"] for r in records)
    parsed_total = sum(r["total_qty"] for r in records)
    if parsed_total != order_total:
        raise ValueError(f"PDF Order Total {order_total:,}, কিন্তু Pack Total {parsed_total:,}।")
    return {
        "order_no": next(iter(order_numbers)), "department": sorted(departments)[0],
        "style": next(iter(styles)), "description": records[0].get("description", ""),
        "records": records, "order_total": order_total,
    }


def _find_rule_columns(ws):
    unit_col = blister_col = carton_qty_col = None
    for col in range(1, ws.max_column + 1):
        h42, h43 = _norm(ws.cell(42, col).value), _norm(ws.cell(43, col).value)
        if "TTL" not in h42 and ("UNITQTY" in h42 or ("UNIT" in h42 and "QTY" in h43)):
            unit_col = col
        if "TTL" not in h42 and ("BLISTERQTY" in h42 or ("BLISTER" in h42 and "QTY" in h43)):
            blister_col = col
        if "QTYIN" in h42 and "CTN" in h43:
            carton_qty_col = col
    return unit_col, blister_col, carton_qty_col


def extract_carton_rules(wb):
    rules = {}
    for ws in wb.worksheets:
        unit_col, blister_col, _ = _find_rule_columns(ws)
        if not unit_col or not blister_col:
            continue
        for row in range(44, ws.max_row + 1):
            size = str(ws.cell(row, 10).value or "").strip().replace('"', "")
            unit = _num(ws.cell(row, unit_col).value)
            blister = _num(ws.cell(row, blister_col).value)
            if size and unit > 0 and blister > 0:
                key = (size.upper(), unit)
                rules[key] = max(rules.get(key, 0), blister)
    if not rules:
        raise ValueError("Packing List Format-এর Summary থেকে Size + Unit Qty অনুযায়ী 60/50/40 Carton Rule পাওয়া যায়নি।")
    return rules


def _copy_row_style(ws, source_row, target_row):
    for col in range(1, ws.max_column + 1):
        src, dst = ws.cell(source_row, col), ws.cell(target_row, col)
        if isinstance(src, MergedCell) or isinstance(dst, MergedCell):
            continue
        if src.has_style:
            dst._style = copy(src._style)
        if src.number_format:
            dst.number_format = src.number_format
        if src.alignment:
            dst.alignment = copy(src.alignment)
        if src.protection:
            dst.protection = copy(src.protection)
    if source_row in ws.row_dimensions:
        ws.row_dimensions[target_row].height = ws.row_dimensions[source_row].height


def _header_col(ws, token):
    matches = []
    for col in range(1, ws.max_column + 1):
        h42, h43 = _norm(ws.cell(42, col).value), _norm(ws.cell(43, col).value)
        if token == "TTLCTN" and h42 == "TTL" and h43 == "CTN":
            matches.append(col)
        elif token == "TTLQTY" and h42 == "TTL" and h43 == "QTY":
            matches.append(col)
        elif token not in ("TTLCTN", "TTLQTY") and token in (h42 + h43):
            matches.append(col)
    return matches[-1] if matches else None


def _build_carton_measure_lookup(wb):
    """Read carton measurement values already present in the user's own format."""
    exact = defaultdict(list)
    by_size_unit = defaultdict(list)
    for ws in wb.worksheets:
        unit_col, blister_col, _ = _find_rule_columns(ws)
        dim_col = _header_col(ws, "CORTONMAS")
        if not unit_col or not blister_col or not dim_col:
            continue
        previous_size = ""
        for row in range(44, ws.max_row + 1):
            if "TOTAL" in str(ws.cell(row, 1).value or "").upper():
                break
            raw_size = str(ws.cell(row, 10).value or "").strip().replace('"', "")
            if raw_size and raw_size != '"':
                previous_size = raw_size
            size = previous_size.upper()
            unit = _num(ws.cell(row, unit_col).value)
            blister = _num(ws.cell(row, blister_col).value)
            measurement = ws.cell(row, dim_col).value
            if size and unit > 0 and blister > 0 and isinstance(measurement, str):
                measurement = measurement.strip()
                if measurement and not measurement.startswith("="):
                    exact[(size, unit, blister)].append(measurement)
                    by_size_unit[(size, unit)].append(measurement)

    def majority(values):
        if not values:
            return None
        counts = defaultdict(int)
        for value in values:
            counts[value] += 1
        highest = max(counts.values())
        winners = [value for value, count in counts.items() if count == highest]
        return winners[0] if len(winners) == 1 else None

    exact_result = {key: majority(values) for key, values in exact.items()}
    size_result = {key: majority(values) for key, values in by_size_unit.items()}
    return exact_result, size_result


def _top_weight_columns(ws):
    gross_col = net_col = None
    for col in range(1, ws.max_column + 1):
        header = _norm(ws.cell(34, col).value)
        if "GROSSWT" in header:
            gross_col = col
        elif "NETWT" in header:
            net_col = col
    return gross_col, net_col

def _port_for_sheet(sheet_name):
    n = _norm(sheet_name)
    for port in PORT_ALIASES:
        if port in n:
            return port
    return None


def _carton_groups(records, port, rules):
    groups = []
    carton_no = 1
    for rec in records:
        qty = rec["locations"].get(port, 0)
        if qty <= 0:
            continue
        unit = rec["unit_qty"]
        rule = rules.get((rec["size"].upper(), unit))
        if not rule:
            raise ValueError(
                f"Style {rec['style']} / Size {rec['size']} / Unit Qty {unit}: "
                "আপনার দেওয়া Packing List Format-এ নির্ভরযোগ্য 60/50/40 rule পাওয়া যায়নি।"
            )
        full_carton_qty = rule * unit
        full_count, remainder = divmod(qty, full_carton_qty)
        if full_count:
            groups.append({
                **rec, "port": port, "carton_start": carton_no,
                "carton_end": carton_no + full_count - 1,
                "blister_qty": rule, "qty_per_carton": full_carton_qty,
                "carton_count": full_count,
            })
            carton_no += full_count
        if remainder:
            if remainder % unit:
                raise ValueError(
                    f"Pack {rec['pack_no']} / {port}: অবশিষ্ট {remainder} pcs, "
                    f"কিন্তু Unit Qty {unit} দিয়ে পূর্ণ Blister হয় না।"
                )
            loose_blisters = remainder // unit
            if loose_blisters <= 0 or loose_blisters > rule:
                raise ValueError(f"Pack {rec['pack_no']} / {port}: Loose Carton হিসাব Format Rule-এর সঙ্গে মেলেনি।")
            groups.append({
                **rec, "port": port, "carton_start": carton_no,
                "carton_end": carton_no, "blister_qty": loose_blisters,
                "qty_per_carton": remainder, "carton_count": 1,
            })
            carton_no += 1
    return groups


def _write_sheet(ws, port, order, groups, measurement_lookup):
    total_row = None
    for row in range(44, ws.max_row + 1):
        if "TOTAL" in str(ws.cell(row, 1).value or "").upper():
            total_row = row
            break
    if total_row is None:
        raise ValueError(f"{ws.title}: Summary-এর TOTAL row পাওয়া যায়নি।")

    data_start = 44
    needed = len(groups)
    available = total_row - data_start

    # Existing templates merge repeated Colour cells vertically. Unmerge only
    # the old sample data area so each newly generated row can carry its own data.
    body_merges = [
        str(rng) for rng in list(ws.merged_cells.ranges)
        if rng.min_row >= data_start and rng.max_row < total_row
    ]
    for merge_ref in body_merges:
        ws.unmerge_cells(merge_ref)

    extra = max(0, needed - available)
    shifted_merges = []
    if extra:
        # openpyxl does not automatically move merged ranges when rows are inserted.
        for rng in list(ws.merged_cells.ranges):
            if rng.min_row >= total_row:
                shifted_merges.append((
                    rng.min_col, rng.min_row + extra,
                    rng.max_col, rng.max_row + extra
                ))
                ws.unmerge_cells(str(rng))
        ws.insert_rows(total_row, extra)
        for min_col, min_row, max_col, max_row in shifted_merges:
            ws.merge_cells(start_row=min_row, start_column=min_col,
                           end_row=max_row, end_column=max_col)
        for r in range(total_row, total_row + extra):
            _copy_row_style(ws, data_start, r)
        total_row += extra

    for row in range(data_start, total_row):
        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row, col)
            if not isinstance(cell, MergedCell):
                cell.value = None

    unit_col, blister_col, carton_qty_col = _find_rule_columns(ws)
    if not unit_col or not blister_col or not carton_qty_col:
        raise ValueError(f"{ws.title}: Unit Qty / Blister Qty / Qty in CTN column শনাক্ত করা যায়নি।")

    # Resolve the actual field columns from the uploaded template headers.
    colour_col = _header_col(ws, "COLOUR")
    keycode_col = _header_col(ws, "KEYCODE")
    size_col = _header_col(ws, "SIZE")
    if not colour_col or not keycode_col or not size_col:
        raise ValueError(f"{ws.title}: Colour / Key Code / Size column Format header থেকে শনাক্ত করা যায়নি।")

    for i, group in enumerate(groups):
        row = data_start + i
        ws.cell(row, 1).value = group["carton_start"]
        ws.cell(row, 2).value = group["carton_end"]
        ws.cell(row, 3).value = group["pack_no"]
        ws.cell(row, colour_col).value = group["colour"]
        ws.cell(row, keycode_col).value = group["keycode"]
        ws.cell(row, size_col).value = group["size"]
        ws.cell(row, unit_col).value = group["unit_qty"]
        ws.cell(row, blister_col).value = group["blister_qty"]
        ws.cell(row, carton_qty_col).value = group["qty_per_carton"]

        ttl_ctn_col = _header_col(ws, "TTLCTN")
        ttl_qty_col = _header_col(ws, "TTLQTY")
        if ttl_ctn_col and ttl_ctn_col not in (unit_col, blister_col, carton_qty_col):
            ws.cell(row, ttl_ctn_col).value = group["carton_count"]
        if ttl_qty_col and ttl_qty_col not in (unit_col, blister_col, carton_qty_col):
            ws.cell(row, ttl_qty_col).value = group["qty_per_carton"] * group["carton_count"]

        ttl_blister_col = _header_col(ws, "TTLBLISTERQTY")
        if ttl_blister_col and ttl_blister_col not in (unit_col, blister_col, carton_qty_col, ttl_ctn_col, ttl_qty_col):
            ws.cell(row, ttl_blister_col).value = group["blister_qty"] * group["carton_count"]

        carton_measure_col = _header_col(ws, "CORTONMAS")
        if carton_measure_col:
            exact_map, size_map = measurement_lookup
            key = (group["size"].upper(), group["unit_qty"], group["blister_qty"])
            fallback_key = (group["size"].upper(), group["unit_qty"])
            measurement = exact_map.get(key) or size_map.get(fallback_key)
            ws.cell(row, carton_measure_col).value = measurement

    # Match the supplied format: merge Colour vertically only for consecutive
    # carton rows belonging to the same Colour + Key Code group. A new Key Code
    # starts a new Colour cell, even when the Colour text remains unchanged.
    row = data_start
    while row < data_start + needed:
        end_row = row
        colour = str(ws.cell(row, colour_col).value or "").strip()
        keycode = str(ws.cell(row, keycode_col).value or "").strip()
        while end_row + 1 < data_start + needed:
            next_colour = str(ws.cell(end_row + 1, colour_col).value or "").strip()
            next_keycode = str(ws.cell(end_row + 1, keycode_col).value or "").strip()
            if next_colour != colour or next_keycode != keycode:
                break
            end_row += 1
        if end_row > row and colour:
            ws.merge_cells(start_row=row, start_column=colour_col, end_row=end_row, end_column=colour_col)
            ws.cell(row, colour_col).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        row = end_row + 1

    port_qty = sum(g["qty_per_carton"] * g["carton_count"] for g in groups)
    carton_total = sum(g["carton_count"] for g in groups)
    ws["A37"] = order.get("description") or ws["A37"].value
    ws["A38"] = f"ORDER NO.{order['order_no']}"
    ws["A39"] = f"STYLE NO. {order['style']}"
    ws["A40"] = f"DEPT NO :{order['department']}"
    ws["G38"] = port_qty
    ws["I38"] = carton_total

    # Keep template gross/net weight formulas and update their total-row references.
    gross_col, net_col = _top_weight_columns(ws)
    total_ctn_col = _header_col(ws, "TTLCTN")
    if total_ctn_col:
        for weight_col in (gross_col, net_col):
            if not weight_col:
                continue
            old_formula = ws.cell(38, weight_col).value
            if isinstance(old_formula, str) and old_formula.startswith("="):
                multiplier = re.search(r"\*\s*([0-9]+(?:\.[0-9]+)?)", old_formula)
                if multiplier:
                    ws.cell(38, weight_col).value = f"=+{get_column_letter(total_ctn_col)}{total_row}*{multiplier.group(1)}"

    ws.cell(total_row, 1).value = "TOTAL="
    total_ctn_col = _header_col(ws, "TTLCTN")
    total_qty_col = _header_col(ws, "TTLQTY")
    if total_ctn_col:
        ws.cell(total_row, total_ctn_col).value = carton_total
    if total_qty_col and total_qty_col != total_ctn_col:
        ws.cell(total_row, total_qty_col).value = port_qty
    ttl_blister_col = _header_col(ws, "TTLBLISTERQTY")
    if ttl_blister_col:
        ws.cell(total_row, ttl_blister_col).value = sum(g["blister_qty"] * g["carton_count"] for g in groups)
    carton_measure_col = _header_col(ws, "CORTONMAS")
    if carton_measure_col:
        ws.cell(total_row, carton_measure_col).value = None

    if ws.print_area and extra:
        try:
            area_ref = str(ws.print_area).split("!")[-1].replace("$", "")
            min_col, min_row, max_col, max_row = range_boundaries(area_ref)
            ws.print_area = f"{get_column_letter(min_col)}{min_row}:{get_column_letter(max_col)}{max_row + extra}"
        except Exception:
            pass
    return port_qty, carton_total

def generate_packing_list(order_upload, template_upload):
    order = parse_order_pdf(order_upload)
    wb, output_is_xlsm = _load_template_workbook(template_upload)
    # Ask Excel/LibreOffice to recalculate preserved Gross/Net weight formulas on open.
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    rules = extract_carton_rules(wb)

    measurement_lookup = _build_carton_measure_lookup(wb)
    groups_by_port = {}
    # One continuous carton serial sequence across all four ports (never reset per port).
    next_carton_serial = 1
    for port in PORT_ALIASES:
        port_groups = _carton_groups(order["records"], port, rules)
        for group in port_groups:
            span = group["carton_end"] - group["carton_start"] + 1
            group["carton_start"] = next_carton_serial
            group["carton_end"] = next_carton_serial + span - 1
            next_carton_serial += span
        groups_by_port[port] = port_groups

    port_totals = {}
    for ws in wb.worksheets:
        port = _port_for_sheet(ws.title)
        if not port:
            continue
        port_totals[port] = _write_sheet(ws, port, order, groups_by_port.get(port, []), measurement_lookup)

    missing = sorted(set(PORT_ALIASES) - set(port_totals))
    if missing:
        raise ValueError("Format Excel-এ এই Port Sheet নেই: " + ", ".join(missing))

    generated_total = sum(qty for qty, _ in port_totals.values())
    if generated_total != order["order_total"]:
        raise ValueError(
            f"QC Failed: Order Total {order['order_total']:,}, Packing List Total {generated_total:,}।"
        )

    if "QC REPORT" in wb.sheetnames:
        del wb["QC REPORT"]
    qc = wb.create_sheet("QC REPORT")
    qc.append(["PACKING LIST AUTOMATION PRO - QC REPORT", ""])
    qc.append(["Order Number", order["order_no"]])
    qc.append(["Style Number", order["style"]])
    qc.append(["Department", order["department"]])
    qc.append(["Order Total Qty", order["order_total"]])
    qc.append(["Generated Total Qty", generated_total])
    qc.append(["Quantity Check", "PASS" if generated_total == order["order_total"] else "FAIL"])
    qc.append([])
    qc.append(["Port", "Order Qty", "Generated Qty", "Cartons", "QC"])
    for port in PORT_ALIASES:
        expected = sum(r["locations"].get(port, 0) for r in order["records"])
        actual, cartons = port_totals[port]
        qc.append([port, expected, actual, cartons, "PASS" if expected == actual else "FAIL"])
    qc.append([])
    qc.append(["Pack No.", "Keycode", "Colour", "Size", "Order Qty", "Port Split Qty"])
    for rec in order["records"]:
        qc.append([
            rec["pack_no"], rec["keycode"], rec["colour"], rec["size"],
            rec["total_qty"], sum(rec["locations"].values())
        ])
    for cell in qc[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="17365D")
    for cell in qc[9]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
    for cell in qc[15]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
    for col, width in {"A": 28, "B": 20, "C": 20, "D": 16, "E": 14, "F": 18}.items():
        qc.column_dimensions[col].width = width
    for row in qc.iter_rows():
        for cell in row:
            cell.alignment = Alignment(vertical="center", wrap_text=True)
    qc.freeze_panes = "A10"
    qc.sheet_view.showGridLines = False

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output.getvalue(), order, port_totals, sum(len(v) for v in groups_by_port.values()), output_is_xlsm


def render_packing_list_module():
    st.markdown('<div id="packing-list-automation" class="sm-section-title">📦 Packing List Automation Pro</div>', unsafe_allow_html=True)
    st.markdown(
        "Shipping Mark Automation Pro-এর ভেতরে আলাদা Packing List Module। "
        "এখানে Order Sheet PDF এবং Master Packing List Format (.xls / .xlsx / .xlsm) Upload করুন। "
        "Shipping Mark-এর আগের Generation Logic এই Module পরিবর্তন করবে না।"
    )
    left, right = st.columns(2, gap="large")
    with left:
        order_file = st.file_uploader(
            "📄 Order Sheet Upload (PDF)", type=["pdf"], key="pl_order_pdf",
            help="Kmart Order Sheet PDF Upload করুন।"
        )
    with right:
        template_file = st.file_uploader(
            "📊 Packing List Format Upload (Excel)", type=["xls", "xlsx", "xlsm"], key="pl_template_xlsx",
            help="পুরোনো .xls, আধুনিক .xlsx এবং Macro-enabled .xlsm—সবই Upload করতে পারবেন।"
        )
    st.caption("Carton Rule: Format-এর Size + Unit Qty অনুযায়ী 60/50/40 Blister-এর সর্বোচ্চ নিয়ম নেওয়া হবে। বাকি Quantity দিয়ে Loose Carton হিসাব হবে।")
    if st.button("🚀 Packing List তৈরি করুন", type="primary", use_container_width=True, key="generate_packing_list"):
        if not order_file or not template_file:
            st.error("Order Sheet PDF এবং Packing List Format—দুইটি ফাইলই Upload করুন।")
        else:
            try:
                with st.spinner("Order Pack, Port Split, Carton ও Loose Carton হিসাব করা হচ্ছে..."):
                    output, order, port_totals, row_count, output_is_xlsm = generate_packing_list(order_file, template_file)
                st.success(
                    f"সফল! Order {order['order_no']} | Style {order['style']} | "
                    f"মোট {order['order_total']:,} pcs | {row_count}টি Packing List Summary Row তৈরি হয়েছে।"
                )
                cols = st.columns(4)
                for col, (port, (qty, cartons)) in zip(cols, port_totals.items()):
                    col.metric(port, f"{qty:,} pcs", f"{cartons} cartons")
                st.download_button(
                    "⬇️ Packing List Excel Download",
                    data=output,
                    file_name=f"{order['order_no']}_{order['style']}_Packing_List.{'xlsm' if output_is_xlsm else 'xlsx'}",
                    mime="application/vnd.ms-excel.sheet.macroEnabled.12" if output_is_xlsm else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key="download_packing_list",
                )
                st.info("QC REPORT Sheet-এ Order Total, Port-wise Quantity এবং Carton Check দেখুন।")
            except Exception as exc:
                st.error(f"Packing List তৈরি হয়নি: {exc}")
                st.warning("Format-এ সংশ্লিষ্ট Size + Unit Qty-এর নির্ভরযোগ্য 60/50/40 rule না থাকলে Software অনুমান করে Carton তৈরি করবে না।")
