import re
import os
import shutil
import subprocess
import tempfile
import zipfile
import traceback
from io import BytesIO
from copy import copy
from pathlib import Path
from collections import defaultdict
from types import SimpleNamespace

import streamlit as st
import fitz
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.cell.cell import MergedCell
from openpyxl.utils.cell import range_boundaries
from openpyxl.formula.translate import Translator


# Destination LOCN codes from AU and NZ Order PDFs.
# Keep 9751 mapped to AUCKLAND so NZ/Auckland orders generate their own port sheet.
PORT_CODES = {
    "9251": "SYDNEY",
    "9324": "MELBOURNE",
    "9402": "BRISBANE",
    "9601": "PERTH",
    "9751": "AUCKLAND",
}


def _resolve_port_code(code):
    """Normalize LOCN code text before resolving the destination."""
    normalized = re.sub(r"\D", "", str(code or ""))
    return PORT_CODES.get(normalized)
PORT_ALIASES = {
    "SYDNEY": ("SYDNEY",), "MELBOURNE": ("MELBOURNE",),
    "BRISBANE": ("BRISBANE",), "PERTH": ("PERTH",),
    "AUCKLAND": ("AUCKLAND",),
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
                port = _resolve_port_code(code)
                if not port:
                    supported = ", ".join(f"{k}={v}" for k, v in PORT_CODES.items())
                    raise ValueError(
                        f"Pack {pack['pack_no']}: অজানা LOCN code {code}; "
                        f"সমর্থিত Port code: {supported}।"
                    )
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



def _find_rule_table_columns(ws):
    """Detect the SIZE + Unit Qty + Blister Qty rule columns across split/merged two-row headers."""
    size_pattern = re.compile(r"^(?:\\d+(?:\\.\\d+)?|XXS|XS|S|M|L|XL|XXL|\\d+XL)$", re.I)
    scan_rows = min(ws.max_row, 80)
    scan_cols = min(ws.max_column, 50)

    # A customer format may put SIZE on the lower header row while Unit/Blister
    # are on the upper row. Inspect each adjacent row pair as one header.
    for header_row in range(1, scan_rows):
        candidates = {"size": [], "unit": [], "blister": []}
        for col in range(1, scan_cols + 1):
            here = _norm(ws.cell(header_row, col).value)
            below = _norm(ws.cell(header_row + 1, col).value)
            combined = here + below

            if "SIZE" in combined and "KEYCODE" not in combined:
                candidates["size"].append(col)
            if "UNIT" in combined and "QTY" in combined and "TTL" not in combined:
                candidates["unit"].append(col)
            if "BLISTER" in combined and "QTY" in combined and "TTL" not in combined:
                # Do not mistake the separate "Unit blister PER CTN" field
                # for the actual per-carton Blister Qty rule column.
                if "UNITBLISTERPERCTN" not in combined:
                    candidates["blister"].append(col)

        if not all(candidates.values()):
            continue

        # Select the actual garment-size column by checking its data values,
        # not merely the text in its header (KEY CODE may also contain SIZE).
        size_scores = {}
        for col in candidates["size"]:
            score = 0
            for row in range(header_row + 2, min(ws.max_row, header_row + 35) + 1):
                value = str(ws.cell(row, col).value or "").strip().replace('"', "").upper().replace(" ", "")
                if size_pattern.fullmatch(value):
                    score += 1
            size_scores[col] = score
        size_col = max(size_scores, key=size_scores.get)
        if size_scores[size_col] == 0:
            continue

        # Some templates repeat headers across ports; use the first valid
        # Unit Qty / Blister Qty pair found in this same header band.
        return size_col, candidates["unit"][0], candidates["blister"][0], header_row

    # Legacy fallback: find the columns independently, then validate the
    # candidate size column using actual size-like values beneath the header.
    unit_col, blister_col, _ = _find_rule_columns_legacy(ws)
    size_candidates = []
    for row in range(1, scan_rows + 1):
        for col in range(1, scan_cols + 1):
            combined = _norm(ws.cell(row, col).value) + (
                _norm(ws.cell(row + 1, col).value) if row < ws.max_row else ""
            )
            if "SIZE" in combined and "KEYCODE" not in combined:
                score = sum(
                    1 for rr in range(row + 2, min(ws.max_row, row + 35) + 1)
                    if size_pattern.fullmatch(
                        str(ws.cell(rr, col).value or "").strip().replace('"', "").upper().replace(" ", "")
                    )
                )
                if score:
                    size_candidates.append((score, col, row))
    if unit_col and blister_col and size_candidates:
        _, size_col, header_row = max(size_candidates)
        return size_col, unit_col, blister_col, header_row
    return None, None, None, None


def _find_rule_columns_legacy(ws):
    """Legacy header detection retained as a fallback."""
    unit_col = blister_col = carton_qty_col = None
    scan_to = min(ws.max_row, 100)
    for col in range(1, ws.max_column + 1):
        for row in range(1, scan_to + 1):
            here = _norm(ws.cell(row, col).value)
            below = _norm(ws.cell(row + 1, col).value) if row < ws.max_row else ""
            combined = here + below
            if "TTL" not in combined:
                if "UNITQTY" in combined or ("UNIT" in here and "QTY" in below):
                    unit_col = col
                if ("BLISTERQTY" in combined or "UNITBLISTERPERCTN" in combined
                    or "BLISTERPERCTN" in combined or "UNITBLISTER" in combined
                    or ("BLISTER" in here and ("QTY" in below or "PERCTN" in below))):
                    blister_col = col
            if "QTYIN" in combined and "CTN" in combined:
                carton_qty_col = col
    return unit_col, blister_col, carton_qty_col



def _find_unit_blister_per_ctn_col(ws):
    """Find the separate Unit blister PER CTN output column."""
    for col in range(1, ws.max_column + 1):
        for row in range(1, min(ws.max_row, 90) + 1):
            here = _norm(ws.cell(row, col).value)
            below = _norm(ws.cell(row + 1, col).value) if row < ws.max_row else ""
            if "UNITBLISTERPERCTN" in (here + below):
                return col
    return None


def _find_rule_columns(ws):
    """Return output columns from the visible two-level template headers."""
    unit_col = _header_col(ws, "UNITQTY")
    blister_col = _header_col(ws, "BLISTERQTY")
    if not blister_col:
        # Fallback for legacy/customer wording such as "UNIT BLISTER PER CTN".
        _, legacy_blister_col, _ = _find_rule_columns_legacy(ws)
        blister_col = legacy_blister_col
    qty_in_ctn_col = None
    for col in range(1, ws.max_column + 1):
        for row in range(1, min(ws.max_row, 65)):
            here = _norm(ws.cell(row, col).value)
            below = _norm(ws.cell(row + 1, col).value)
            combined = here + below
            if "QTYIN" in combined and "CTN" in combined and "TTL" not in combined:
                qty_in_ctn_col = col
    return unit_col, blister_col, qty_in_ctn_col



def extract_carton_rules(wb):
    """Derive maximum full-carton blister capacity per SIZE + Unit Qty across all port sheets."""
    rules = {}
    size_pattern = re.compile(r"^(?:\d+(?:\.\d+)?|XXS|XS|S|M|L|XL|XXL|\d+XL)$", re.I)

    for ws in wb.worksheets:
        size_col, unit_col, blister_col, header_row = _find_rule_table_columns(ws)
        if not size_col or not unit_col or not blister_col or not header_row:
            continue

        previous_size = ""
        for row in range(header_row + 2, ws.max_row + 1):
            if "TOTAL" in str(ws.cell(row, 1).value or "").upper():
                break
            raw_size = str(ws.cell(row, size_col).value or "").strip().replace('"', "")
            normalized_size = raw_size.upper().replace(" ", "")
            if size_pattern.fullmatch(normalized_size):
                previous_size = normalized_size
            unit = _num(ws.cell(row, unit_col).value)
            blister = _num(ws.cell(row, blister_col).value)
            if previous_size and unit > 0 and blister > 0:
                key = (previous_size, unit)
                rules[key] = max(rules.get(key, 0), blister)

    if not rules:
        raise ValueError(
            "Format-এর Port Sheet-এ SIZE, Unit Qty ও Blister Qty-এর দুই সারির Header "
            "অথবা Header-এর নিচে বৈধ carton rule পাওয়া যায়নি।"
        )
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
    """Resolve output columns from the supplied template, including the revised
    layout where the SIZE sub-label beneath KEY CODE has been removed."""
    scan_to = min(ws.max_row, 90)

    if token == "SIZE":
        # The real garment SIZE is a separate column to the RIGHT of KEY CODE.
        # Do not treat a removed/old sub-label under KEY CODE as the SIZE field.
        for row in range(1, scan_to + 1):
            key_col = None
            for col in range(1, ws.max_column + 1):
                if _norm(ws.cell(row, col).value) == "KEYCODE":
                    key_col = col
                    break
            if key_col is None:
                continue
            for col in range(key_col + 1, ws.max_column + 1):
                if _norm(ws.cell(row, col).value) == "SIZE":
                    return col

        # Fallback for templates where KEY CODE is split over two header rows
        # or the header cells are merged.
        candidates = []
        for row in range(1, scan_to + 1):
            for col in range(1, ws.max_column + 1):
                if _norm(ws.cell(row, col).value) != "SIZE":
                    continue
                key_nearby = any(
                    "KEYCODE" in _norm(ws.cell(row, c).value)
                    for c in range(1, col)
                )
                candidates.append((0 if key_nearby else 1, row, col))
        if candidates:
            return min(candidates)[2]
        return None

    matches = []
    for col in range(1, ws.max_column + 1):
        for row in range(1, scan_to + 1):
            here = _norm(ws.cell(row, col).value)
            below = _norm(ws.cell(row + 1, col).value) if row < ws.max_row else ""
            combined = here + below
            if token == "TTLCTN" and here == "TTL" and below == "CTN":
                matches.append((row, col))
            elif token == "TTLQTY" and here == "TTL" and below == "QTY":
                # Port sheets have two TTL QTY headers: the left one is a
                # summary field; the rightmost one is the per-carton line total.
                matches.append((row, col))
            elif token == "BLISTERQTY" and "TTL" not in combined and (
                (("BLISTER" in combined and "QTY" in combined)
                 or "BLISTERPERCTN" in combined
                 or "UNITBLISTER" in combined
                 or "BLISTERCTN" in combined)
                and "UNITBLISTERPERCTN" not in combined
            ):
                # Use the distinct Blister Qty field; Unit blister PER CTN is separate.
                matches.append((row, col))
            elif token == "CORTONMAS" and ("CORTONMAS" in combined or "CARTONMAS" in combined):
                matches.append((row, col))
            elif token == "KEYCODE" and (here == "KEYCODE" or ("KEY" in here and "CODE" in below)):
                matches.append((row, col))
            elif token == "COLOUR" and "COLOUR" in combined:
                matches.append((row, col))
            elif token == "TTLBLISTERQTY" and "TTLBLISTERQTY" in combined:
                matches.append((row, col))
            elif token not in ("TTLCTN", "TTLQTY", "CORTONMAS", "KEYCODE", "COLOUR", "SIZE", "TTLBLISTERQTY") and token in combined:
                matches.append((row, col))
    if not matches:
        return None
    if token == "TTLQTY":
        # In MELBOURNE / BRISBANE / PERTH, choose P (per-carton TTL QTY),
        # not G (the top summary TTL QTY). SYDNEY has only one match (N).
        return max(matches, key=lambda item: item[1])[1]
    return min(matches, key=lambda item: (item[0], item[1]))[1]



def _build_carton_measure_lookup(wb):
    """Read carton measurements from the matching SIZE + Unit Qty + Blister Qty rows."""
    exact = defaultdict(list)
    by_size_unit = defaultdict(list)
    for ws in wb.worksheets:
        size_col, unit_col, blister_col, header_row = _find_rule_table_columns(ws)
        dim_col = _header_col(ws, "CORTONMAS")
        if not size_col or not unit_col or not blister_col or not dim_col:
            continue
        previous_size = ""
        for row in range(header_row + 2, ws.max_row + 1):
            if "TOTAL" in str(ws.cell(row, 1).value or "").upper():
                break
            raw_size = str(ws.cell(row, size_col).value or "").strip().replace('"', "")
            if raw_size and raw_size != '"':
                previous_size = raw_size
            size = previous_size.upper().replace(" ", "")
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

    return (
        {key: majority(values) for key, values in exact.items()},
        {key: majority(values) for key, values in by_size_unit.items()},
    )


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


def _set_cell_value(ws, row, col, value, data_start=44):
    """Write safely: use the anchor for header merges; unmerge only body merges."""
    cell = ws.cell(row, col)
    if isinstance(cell, MergedCell):
        for merged_range in list(ws.merged_cells.ranges):
            if (merged_range.min_row <= row <= merged_range.max_row
                    and merged_range.min_col <= col <= merged_range.max_col):
                if merged_range.min_row < data_start:
                    # Header/summary merged cells keep their original merge and
                    # receive values only through the top-left anchor cell.
                    cell = ws.cell(merged_range.min_row, merged_range.min_col)
                else:
                    ws.unmerge_cells(str(merged_range))
                    cell = ws.cell(row, col)
                break
    if isinstance(cell, MergedCell):
        raise ValueError(
            f"{ws.title}: merged cell write blocked at {cell.coordinate}; "
            f"value={value!r}; merge ranges={','.join(str(r) for r in ws.merged_cells.ranges if r.min_row <= row <= r.max_row and r.min_col <= col <= r.max_col)}"
        )
    cell.value = value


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

    # Keep any formulas from the Format's first detail row. When Quantity
    # requires more rows than the sample template, every added row must follow
    # the same template formula pattern as well as its formatting.
    formula_templates = {
        col: ws.cell(data_start, col).value
        for col in range(1, ws.max_column + 1)
        if isinstance(ws.cell(data_start, col).value, str)
        and ws.cell(data_start, col).value.startswith("=")
    }

    for row in range(data_start, total_row):
        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row, col)
            if not isinstance(cell, MergedCell):
                cell.value = None

    # Restore and translate template formulas into every generated detail row.
    # This prevents quantity-driven row expansion from silently dropping
    # calculated fields that are part of the customer's supplied Format.
    for row in range(data_start, data_start + needed):
        if row != data_start:
            _copy_row_style(ws, data_start, row)
        for col, formula in formula_templates.items():
            target = ws.cell(row, col)
            if not isinstance(target, MergedCell):
                source_coordinate = ws.cell(data_start, col).coordinate
                target.value = Translator(
                    formula, origin=source_coordinate
                ).translate_formula(target.coordinate)

    # Optional output columns: if a template header is not recognized,
    # leave that field blank and continue generating the Packing List.
    unit_col, blister_col, carton_qty_col = _find_rule_columns(ws)
    unit_blister_per_ctn_col = _find_unit_blister_per_ctn_col(ws)

    # Required fields must map correctly; never silently produce a malformed list.
    colour_col = _header_col(ws, "COLOUR")
    keycode_col = _header_col(ws, "KEYCODE")
    size_col = _header_col(ws, "SIZE")
    if not all((colour_col, keycode_col, size_col, unit_col, blister_col, carton_qty_col)):
        raise ValueError(
            f"{ws.title}: Required output columns not detected "
            f"(Colour={colour_col}, KeyCode={keycode_col}, Size={size_col}, "
            f"UnitQty={unit_col}, BlisterQty={blister_col}, QtyInCTN={carton_qty_col}). "
            "ভুল Packing List তৈরি বন্ধ করা হয়েছে।"
        )

    previous_key_size = None
    for i, group in enumerate(groups):
        row = data_start + i
        _set_cell_value(ws, row, 1, group["carton_start"])
        _set_cell_value(ws, row, 2, group["carton_end"])
        _set_cell_value(ws, row, 3, group["pack_no"])
        if colour_col:
            _set_cell_value(ws, row, colour_col, group["colour"])

        current_key_size = (str(group["keycode"]).strip(), str(group["size"]).strip())
        if current_key_size == previous_key_size:
            # Template convention: repeated Key Code + Size are shown as ditto marks.
            if keycode_col:
                _set_cell_value(ws, row, keycode_col, '"')
            if size_col:
                _set_cell_value(ws, row, size_col, '"')
        else:
            if keycode_col:
                _set_cell_value(ws, row, keycode_col, group["keycode"])
            if size_col:
                _set_cell_value(ws, row, size_col, group["size"])
        previous_key_size = current_key_size

        if unit_col:
            _set_cell_value(ws, row, unit_col, group["unit_qty"])
        if unit_blister_per_ctn_col:
            _set_cell_value(ws, row, unit_blister_per_ctn_col, 0)
        if blister_col:
            _set_cell_value(ws, row, blister_col, group["blister_qty"])
        if carton_qty_col:
            _set_cell_value(ws, row, carton_qty_col, group["qty_per_carton"])

        ttl_ctn_col = _header_col(ws, "TTLCTN")
        ttl_qty_col = _header_col(ws, "TTLQTY")
        if ttl_ctn_col and ttl_ctn_col not in (unit_col, blister_col, carton_qty_col):
            _set_cell_value(ws, row, ttl_ctn_col, group["carton_count"])
        if ttl_qty_col and ttl_qty_col not in (unit_col, blister_col, carton_qty_col):
            _set_cell_value(ws, row, ttl_qty_col, group["qty_per_carton"] * group["carton_count"])

        ttl_blister_col = _header_col(ws, "TTLBLISTERQTY")
        if ttl_blister_col and ttl_blister_col not in (unit_col, blister_col, carton_qty_col, ttl_ctn_col, ttl_qty_col):
            _set_cell_value(ws, row, ttl_blister_col, group["blister_qty"] * group["carton_count"])

        carton_measure_col = _header_col(ws, "CORTONMAS")
        if carton_measure_col:
            exact_map, size_map = measurement_lookup
            key = (group["size"].upper(), group["unit_qty"], group["blister_qty"])
            fallback_key = (group["size"].upper(), group["unit_qty"])
            measurement = exact_map.get(key) or size_map.get(fallback_key)
            _set_cell_value(ws, row, carton_measure_col, measurement)

    # Remove unused blank template rows so the summary has no empty carton lines.
    surplus = max(0, (total_row - data_start) - needed)
    if surplus:
        lower_merges = []
        for rng in list(ws.merged_cells.ranges):
            if rng.min_row >= total_row:
                lower_merges.append((rng.min_col, rng.min_row - surplus, rng.max_col, rng.max_row - surplus))
                ws.unmerge_cells(str(rng))
        delete_at = data_start + needed
        ws.delete_rows(delete_at, surplus)
        for min_col, min_row, max_col, max_row in lower_merges:
            ws.merge_cells(start_row=min_row, start_column=min_col,
                           end_row=max_row, end_column=max_col)
        total_row -= surplus

    # Colour formatting is optional when the template has no recognizable Colour header.
    if colour_col:
        colour_font_candidates = []
        for sample_row in range(44, min(ws.max_row, 44 + max(needed, 1)) + 1):
            sample_cell = ws.cell(sample_row, colour_col)
            if sample_cell.value not in (None, ""):
                colour_font_candidates.append(copy(sample_cell.font))
        if not colour_font_candidates:
            for sample_row in range(44, min(total_row, 60) + 1):
                sample_cell = ws.cell(sample_row, colour_col)
                if sample_cell.has_style:
                    colour_font_candidates.append(copy(sample_cell.font))
        uniform_colour_font = max(
            colour_font_candidates,
            key=lambda f: ((f.sz or 0), bool(f.bold), bool(f.italic))
        ) if colour_font_candidates else Font(name="Arial", size=11, bold=True)

        # Merge Colour by consecutive Pack No. group, matching the supplied format.
        row = data_start
        while row < data_start + needed:
            end_row = row
            colour = str(ws.cell(row, colour_col).value or "").strip()
            pack_no = str(ws.cell(row, 3).value or "").strip()
            while end_row + 1 < data_start + needed:
                next_colour = str(ws.cell(end_row + 1, colour_col).value or "").strip()
                next_pack_no = str(ws.cell(end_row + 1, 3).value or "").strip()
                if next_colour != colour or next_pack_no != pack_no:
                    break
                end_row += 1
            if end_row > row and colour:
                ws.merge_cells(start_row=row, start_column=colour_col, end_row=end_row, end_column=colour_col)
            if colour:
                ws.cell(row, colour_col).font = copy(uniform_colour_font)
                ws.cell(row, colour_col).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            row = end_row + 1

    port_qty = sum(g["qty_per_carton"] * g["carton_count"] for g in groups)
    carton_total = sum(g["carton_count"] for g in groups)
    # Populate the upper description/order/style/department block on EVERY
    # port sheet. Some customer templates do not carry working cross-sheet
    # formulas in Melbourne/Brisbane/Perth, which left those three headers blank.
    # Keep all other port-specific header, weight, formula and print-layout cells
    # untouched (especially the fixed G38/I38 fields).
    _set_cell_value(ws, 37, 1, order.get("description") or ws["A37"].value, data_start)
    _set_cell_value(ws, 38, 1, f"ORDER NO.{order['order_no']}", data_start)
    _set_cell_value(ws, 39, 1, f"STYLE NO. {order['style']}", data_start)
    _set_cell_value(ws, 40, 1, f"DEPT NO :{order['department']}", data_start)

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
                    _set_cell_value(ws, 38, weight_col, f"=+{get_column_letter(total_ctn_col)}{total_row}*{multiplier.group(1)}", data_start)

    _set_cell_value(ws, total_row, 1, "TOTAL=", data_start)
    total_ctn_col = _header_col(ws, "TTLCTN")
    total_qty_col = _header_col(ws, "TTLQTY")
    if total_ctn_col:
        _set_cell_value(ws, total_row, total_ctn_col, carton_total, data_start)
    if total_qty_col and total_qty_col != total_ctn_col:
        _set_cell_value(ws, total_row, total_qty_col, port_qty, data_start)
    ttl_blister_col = _header_col(ws, "TTLBLISTERQTY")
    if ttl_blister_col:
        _set_cell_value(ws, total_row, ttl_blister_col, sum(g["blister_qty"] * g["carton_count"] for g in groups), data_start)
    carton_measure_col = _header_col(ws, "CORTONMAS")
    if carton_measure_col:
        _set_cell_value(ws, total_row, carton_measure_col, None, data_start)