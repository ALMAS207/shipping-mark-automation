import re
from io import BytesIO
from copy import copy
from pathlib import Path
from collections import defaultdict

import streamlit as st
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.cell.cell import MergedCell
from openpyxl.utils.cell import range_boundaries


PORT_CODES = {"9251": "SYDNEY", "9324": "MELBOURNE", "9402": "BRISBANE", "9601": "PERTH", "9751": "AUCKLAND"}
PORT_ALIASES = {
    "SYDNEY": ("SYDNEY",), "MELBOURNE": ("MELBOURNE",),
    "BRISBANE": ("BRISBANE",), "PERTH": ("PERTH",), "AUCKLAND": ("AUCKLAND",),
}


def _norm(value):
    return re.sub(r"[^A-Z0-9]", "", str(value or "").upper())


def _num(value):
    if value is None:
        return 0
    m = re.search(r"\d+(?:\.\d+)?", str(value).replace(",", ""))
    return int(float(m.group())) if m else 0


def parse_order_pdf(upload):
    try:
        import fitz
    except ImportError as exc:
        raise RuntimeError("PDF reader dependency PyMuPDF is missing. Check requirements.txt and reboot Streamlit Cloud.") from exc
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
        # PDF text extraction may split COLOUR / SIZE across lines or
        # insert irregular spaces. Flatten whitespace before reading fields.
        block_flat = re.sub(r"\s+", " ", block).strip()
        key_match = re.search(r"KEY\s*CODE\s*:\s*(\d+)\s+([A-Z0-9]+)", block_flat, re.I)
        colour_size = re.search(
            r"(?:COLOUR|COLOR)\s*:\s*(.*?)\s+SIZE\s*:\s*([A-Z0-9]+)",
            block_flat, re.I
        )
        outer = re.search(r"OUTER\s*PACK\s*:\s*(\d+)\s+UNITS", block_flat, re.I)
        if not key_match or not colour_size:
            raise ValueError(
                f"Pack {pack['pack_no']}: PDF থেকে KEY CODE / COLOUR / SIZE পড়া যায়নি। "
                "PDF-এ এই তিনটি তথ্যের অবস্থান যাচাই করুন।"
            )
        keycode, style = key_match.group(1), key_match.group(2).upper()
        colour, size = colour_size.group(1).strip(" :;-"), colour_size.group(2).strip()
        if not colour:
            raise ValueError(f"Pack {pack['pack_no']}: PDF-এ COLOUR-এর মান ফাঁকা পাওয়া গেছে।")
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


def _rule_size(value):
    raw = str(value or "").strip().replace('"', "").upper()
    if re.fullmatch(r"\d+(?:\.0+)?", raw):
        return str(int(float(raw)))
    return raw


def extract_carton_rules(wb):
    """
    Discover the blister-rule table from the uploaded workbook headers.
    No fixed column letters, row numbers, or assumed template positions.
    """
    def norm_header(value):
        return re.sub(r"[^A-Z0-9]", "", str(value or "").upper())

    aliases = {
        "keycode": ("KEYCODE", "KEY CODE"),
        "size": ("SIZE",),
        "unit": ("UNITQTY", "UNIT QUANTITY"),
        "blister": ("BLISTERQTY", "BLISTER QUANTITY"),
    }
    aliases = {k: tuple(norm_header(x) for x in v) for k, v in aliases.items()}
    keycode_values = defaultdict(list)
    generic_values = defaultdict(list)
    discovered_sheets = []

    for ws in wb.worksheets:
        text_cells = {}
        for rr in range(1, ws.max_row + 1):
            for cc in range(1, ws.max_column + 1):
                value = norm_header(ws.cell(rr, cc).value)
                if value:
                    text_cells[(rr, cc)] = value

        candidates = {}
        for field, names in aliases.items():
            found = []
            for (rr, cc), value in text_cells.items():
                if value in names:
                    found.append((rr, cc, 5))
                elif any(len(name) >= 7 and name in value for name in names):
                    found.append((rr, cc, 3))
            # Detect two-line / vertically stacked header labels in the same column.
            for cc in range(1, ws.max_column + 1):
                for rr in range(1, ws.max_row + 1):
                    combined = "".join(text_cells.get((r2, cc), "") for r2 in range(rr, min(ws.max_row, rr + 2) + 1))
                    if any(name and name in combined for name in names):
                        found.append((rr, cc, 2))
            best = {}
            for rr, cc, score in found:
                best[(rr, cc)] = max(score, best.get((rr, cc), 0))
            candidates[field] = [(rr, cc, score) for (rr, cc), score in best.items()]

        rows = sorted({rr for items in candidates.values() for rr, _, _ in items})
        best_mapping = None
        best_rank = None
        for anchor in rows:
            window = [
                (field, rr, cc, score)
                for field, items in candidates.items()
                for rr, cc, score in items
                if anchor <= rr <= anchor + 3
            ]
            # Require four distinct header fields and four distinct columns.
            for key_item in [x for x in window if x[0] == "keycode"]:
                for size_item in [x for x in window if x[0] == "size" and x[2] != key_item[2]]:
                    for unit_item in [x for x in window if x[0] == "unit" and x[2] not in (key_item[2], size_item[2])]:
                        for blister_item in [x for x in window if x[0] == "blister" and x[2] not in (key_item[2], size_item[2], unit_item[2])]:
                            chosen = (key_item, size_item, unit_item, blister_item)
                            rank = (sum(x[3] for x in chosen), -max(x[1] for x in chosen), -anchor)
                            if best_rank is None or rank > best_rank:
                                best_rank = rank
                                best_mapping = {
                                    "keycode": key_item[2], "size": size_item[2],
                                    "unit": unit_item[2], "blister": blister_item[2],
                                    "header_bottom": max(x[1] for x in chosen),
                                }

        if not best_mapping:
            continue

        header_bottom = best_mapping["header_bottom"]
        discovered_sheets.append(ws.title)
        prev_size = prev_unit = prev_keycode = None
        for row in range(header_bottom + 1, ws.max_row + 1):
            row_text = "".join(norm_header(ws.cell(row, col).value) for col in range(1, ws.max_column + 1))
            if "TOTAL" in row_text or "SUMMARY" in row_text:
                break

            raw_size = str(ws.cell(row, best_mapping["size"]).value or "").strip().replace('"', "")
            size = _rule_size(raw_size) or prev_size
            unit = _num(ws.cell(row, best_mapping["unit"]).value) or prev_unit

            raw_keycode = str(ws.cell(row, best_mapping["keycode"]).value or "").strip()
            if raw_keycode in ('"', "''"):
                raw_keycode = ""
            keycode = re.sub(r"\.0$", "", raw_keycode) or prev_keycode
            blister = _num(ws.cell(row, best_mapping["blister"]).value)

            if size:
                prev_size = size
            if unit:
                prev_unit = unit
            if keycode:
                prev_keycode = keycode

            if not (size and unit > 0 and blister > 0):
                continue
            generic_values[(size, unit)].append(blister)
            if keycode:
                keycode_values[(keycode, size, unit)].append(blister)

    if not generic_values:
        raise ValueError(
            "আপনার Format-এ Key Code, Size, Unit Qty ও Blister Qty Header একসঙ্গে থাকা Rule Table পাওয়া যায়নি। "
            "কোনো Fixed Column বা Row ব্যবহার করা হয়নি; Format-এর Header শনাক্ত করা যায়নি বলে ভুল Packing List বন্ধ করা হয়েছে।"
        )

    return {"keycode": keycode_values, "generic": generic_values}

def _resolve_blister_rule(rules, rec, size, unit):
    # First prefer the Order Sheet keycode + size + unit. Colour is ignored.
    keycode = re.sub(r"\.0$", "", str(rec.get("keycode", "")).strip())
    if keycode:
        values = rules["keycode"].get((keycode, size, unit), [])
        if values:
            return max(values)

    # If the template does not repeat/store that order keycode, use the
    # template's own Size + Unit Qty blister rule. Never invent a capacity.
    values = rules["generic"].get((size, unit), [])
    return max(values) if values else None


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


def _port_for_sheet(sheet_name):
    n = _norm(sheet_name)
    for port in PORT_ALIASES:
        if port in n:
            return port
    return None

    n = _norm(sheet_name)
    for port in PORT_ALIASES:
        if port in n:
            return port
    return None


def _size_sort_key(value):
    """Sort numeric garment sizes ascending, then standard alpha sizes small-to-large."""
    raw = _rule_size(value)
    alpha_order = {
        "XXXS": 0, "XXS": 1, "2XS": 1, "XS": 2, "S": 3,
        "M": 4, "L": 5, "XL": 6, "2XL": 7, "XXL": 7,
        "3XL": 8, "XXXL": 8, "4XL": 9, "5XL": 10, "6XL": 11,
    }
    if raw in alpha_order:
        return (0, alpha_order[raw], raw)
    try:
        return (1, float(raw), "")
    except (TypeError, ValueError):
        return (2, raw)


def _carton_groups(records, port, rules):
    groups = []
    carton_no = 1
    missing_rules = []
    # The PDF can list sizes in any order. Packing List carton numbering and
    # rows must always follow ascending size, while preserving source order
    # for records that have the same size.
    # Keep each colour together and sort sizes small-to-large within that
    # colour block so the Colour cell can span all sizes of that colour.
    ordered_records = sorted(
        records,
        key=lambda rec: (
            str(rec.get("colour", "")).strip().upper(),
            _size_sort_key(rec.get("size", "")),
            int(rec.get("pack_no", 0)),
        )
    )
    for rec in ordered_records:
        qty = rec["locations"].get(port, 0)
        if qty <= 0:
            continue
        unit = rec["unit_qty"]
        size_key = _rule_size(rec["size"])
        rule = _resolve_blister_rule(rules, rec, size_key, unit)
        if not rule:
            missing_rules.append(
                f"Pack {rec['pack_no']}: Keycode {rec['keycode']} / Colour {rec['colour']} / "
                f"Size {rec['size']} / Unit Qty {unit}"
            )
            continue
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
    if missing_rules:
        available = sorted({size for size, unit in rules["generic"] if unit > 0}, key=lambda x: (not x.isdigit(), int(x) if x.isdigit() else x))
        details = "\\n".join(f"• {item}" for item in missing_rules)
        raise ValueError(
            "আপলোড করা Format-এ নিচের Size/Keycode/Colour-এর Blister Qty পাওয়া যায়নি:\\n"
            f"{details}\\nFormat-এ পাওয়া Size: {', '.join(available)}"
        )
    return groups


def _write_sheet(ws, port, order, groups):
    # Discover the detail table and all required columns from the uploaded
    # template itself. No fixed column letters or fixed header-row numbers.
    import re
    def _norm_header(value):
        return re.sub(r"[^A-Z0-9]", "", str(value or "").upper())

    # Header aliases support common wording/abbreviations used by different
    # buyer styles. All aliases are normalized before matching, so spaces,
    # dots, hyphens and punctuation do not matter.
    aliases = {
        "ctn_no": (
            "CTN NO", "CTN NO.", "CTN NUMBER", "CARTON NO", "CARTON NO.",
            "CARTON NUMBER", "CARTON SERIAL", "CARTON SERIAL NO",
            "CARTON S.NO", "BOX NO", "BOX NUMBER",
        ),
        "pack_no": (
            "PACK NO", "PACK NO.", "PACK NUMBER", "PACKING NO",
            "PACKING NUMBER", "PACK NO#", "PACKING LIST NO",
        ),
        "colour": ("COLOUR", "COLOR", "COLOUR NAME", "COLOR NAME", "SHADE", "SHADE NAME"),
        "keycode": ("KEY CODE", "KEYCODE", "KEY CODE NO", "KEYCODE NO", "KEY CODE NUMBER"),
        "size": ("SIZE", "GARMENT SIZE", "ITEM SIZE", "SIZE CODE"),
        "unit_qty": (
            "UNIT QTY", "UNIT QUANTITY", "PCS PER UNIT", "PIECES PER UNIT",
            "QTY PER UNIT", "UNITS", "UNIT PCS",
        ),
        "unit_blister": (
            "UNIT BLISTER PER CTN", "UNIT BLISTER PER CARTON",
            "UNIT BLISTER", "BLISTER PER CTN", "BLISTER PER CARTON",
        ),
        "blister_qty": (
            "BLISTER QTY", "BLISTER QUANTITY", "BLISTER", "QTY BLISTER",
            "NO OF BLISTER", "NUMBER OF BLISTER", "BLISTERS PER CTN",
        ),
        "qty_in_ctn": (
            "QTY IN CTN", "QUANTITY IN CTN", "QTY IN CARTON",
            "QUANTITY IN CARTON", "PCS IN CTN", "PCS PER CTN",
            "PCS PER CARTON", "CARTON QTY", "CTN QTY",
        ),
        "ttl_ctn": (
            "TTL CTN", "TOTAL CTN", "TOTAL CARTONS", "TTL CARTON",
            "TOTAL CARTON", "NO OF CTN", "NO OF CARTONS", "CARTON COUNT",
        ),
        "ttl_qty": (
            "TTL QTY", "TOTAL QTY", "TOTAL QUANTITY", "TOTAL PCS",
            "TTL PCS", "TOTAL PIECES", "QUANTITY TOTAL",
        ),
        "ttl_blister": (
            "TTL BLISTER QTY", "TOTAL BLISTER QTY", "TTL BLISTER",
            "TOTAL BLISTER", "TOTAL BLISTERS", "BLISTER TOTAL",
        ),
        "carton_mas": (
            "CORTON MAS", "CARTON MAS", "CARTON MEASUREMENT",
            "CORTON MEASUREMENT", "CARTON MEAS", "CTN MEAS",
            "CTN MEASUREMENT", "CARTON DIMENSION", "CTN DIMENSION",
        ),
    }
    normalized_aliases = {k: tuple(_norm_header(x) for x in v) for k, v in aliases.items()}

    # Build normalized text for every cell; merged header labels are stored
    # in their top-left anchor. Also combine vertical header fragments.
    cell_text = {}
    for rr in range(1, ws.max_row + 1):
        for cc in range(1, ws.max_column + 1):
            val = _norm_header(ws.cell(rr, cc).value)
            if val:
                cell_text[(rr, cc)] = val


    def _col_candidates(field):
        names = normalized_aliases[field]
        found = []
        for (rr, cc), val in cell_text.items():
            # A physical column is accepted only when its own cell contains
            # the complete header label. Partial overlaps such as KEYCODE
            # inside KEYCODESIZE are not treated as separate columns.
            if val in names:
                found.append((rr, cc, 10))
        # Support vertically stacked header fragments (for example TTL / CTN)
        # only within the same physical column and a short header band.
        for cc in range(1, ws.max_column + 1):
            for rr in range(1, ws.max_row + 1):
                combined = "".join(cell_text.get((r2, cc), "") for r2 in range(rr, min(ws.max_row, rr + 2) + 1))
                if any(name and name in combined for name in names):
                    found.append((rr, cc, 5))
        strongest = {}
        for rr, cc, score in found:
            strongest[(rr, cc)] = max(score, strongest.get((rr, cc), 0))
        return [(rr, cc, score) for (rr, cc), score in strongest.items()]

    candidates_by_field = {field: _col_candidates(field) for field in aliases}
    all_candidate_rows = sorted({
        rr for candidates in candidates_by_field.values()
        for rr, _, _ in candidates
    })
    if not all_candidate_rows:
        raise ValueError(f"{ws.title}: Format-এর কোনো Table Header শনাক্ত হয়নি.")

    best_cluster = []
    best_score = -1
    for anchor_row in all_candidate_rows:
        cluster = [
            (field, item)
            for field, candidates in candidates_by_field.items()
            for item in candidates
            if anchor_row <= item[0] <= anchor_row + 3
        ]
        score = len({field for field, _ in cluster})
        if score > best_score:
            best_score = score
            best_cluster = cluster
    if best_score < 8:
        raise ValueError(
            f"{ws.title}: Format-এর Table Header একসঙ্গে শনাক্ত হয়নি। "
            "সব প্রয়োজনীয় Header একই Table-এর মধ্যে থাকতে হবে।"
        )

    header_bottom = max(item[0] for _, item in best_cluster)
    columns = {}
    # Do not allow two logical fields to resolve to the same physical column.
    # This was the cause of SIZE overwriting KEY CODE in combined headers.
    ordered_fields = (
        "ctn_no", "pack_no", "colour", "size", "keycode", "unit_qty",
        "unit_blister", "blister_qty", "qty_in_ctn", "ttl_ctn",
        "ttl_blister", "carton_mas", "ttl_qty",
    )
    used_columns = set()
    for field in ordered_fields:
        field_candidates = [item for name, item in best_cluster if name == field]
        if field == "colour":
            # When a template contains both "COLOR" and "COLOUR", the
            # explicit British "COLOUR" header is the actual data field.
            # Prefer that exact label over the secondary "COLOR" label.
            def _colour_header_rank(item):
                rr, cc, score = item
                label = cell_text.get((rr, cc), "")
                return (
                    1 if label == "COLOUR" else 0,
                    score,
                    -abs(rr - header_bottom),
                    -cc,
                )
            field_candidates.sort(key=_colour_header_rank, reverse=True)
        else:
            field_candidates.sort(
                key=lambda item: (-item[2], abs(item[0] - header_bottom), item[1])
            )
        for candidate in field_candidates:
            if candidate[1] not in used_columns:
                columns[field] = candidate[1]
                used_columns.add(candidate[1])
                break

    required_fields = (
        "ctn_no", "pack_no", "colour", "keycode", "size", "unit_qty",
        "unit_blister", "blister_qty", "qty_in_ctn", "ttl_ctn", "ttl_qty",
        "ttl_blister", "carton_mas",
    )
    missing = [field for field in required_fields if field not in columns]
    if missing:
        raise ValueError(
            f"{ws.title}: Format-এর Header থেকে এই ঘরগুলো শনাক্ত হয়নি: "
            f"{', '.join(missing)}। Header-এর লেখা ঠিক রেখে আবার Upload করুন।"
        )

    header_row = header_bottom
    data_start = header_bottom + 1

    # The TOTAL row follows the detail rows; locate it in the discovered
    # CTN NO column rather than assuming column A.
    total_row = None
    for rr in range(data_start, ws.max_row + 1):
        if "TOTAL" in str(ws.cell(rr, columns["ctn_no"]).value or "").upper():
            total_row = rr
            break
    if total_row is None:
        # Some templates have a separate TOTAL label in the first column.
        for rr in range(data_start, ws.max_row + 1):
            if any("TOTAL" in str(ws.cell(rr, cc).value or "").upper()
                   for cc in range(1, ws.max_column + 1)):
                total_row = rr
                break
    if total_row is None:
        raise ValueError(f"{ws.title}: Summary-এর TOTAL row পাওয়া যায়নি।")

    needed = len(groups)
    available = total_row - data_start

    ttl_blister_col = columns["ttl_blister"]
    carton_mas_col = columns["carton_mas"]
    carton_mas_value = None
    for template_row in range(data_start, total_row):
        value = ws.cell(template_row, carton_mas_col).value
        if value not in (None, ""):
            carton_mas_value = value
            break
    if carton_mas_value in (None, ""):
        for template_row in range(1, header_row):
            value = ws.cell(template_row, carton_mas_col).value
            if value not in (None, ""):
                carton_mas_value = value
                break

    # Use one canonical Colour font size from the supplied template.
    # This prevents old sample rows with mixed font sizes from leaking into output.
    template_colour_font_size = None
    for template_row in range(data_start, total_row):
        template_colour_value = ws.cell(template_row, columns["colour"]).value
        if template_colour_value not in (None, ""):
            template_colour_font_size = ws.cell(template_row, columns["colour"]).font.sz
            if template_colour_font_size:
                break
    if not template_colour_font_size:
        template_colour_font_size = ws.cell(data_start, columns["colour"]).font.sz or 11

    # Existing templates merge repeated Colour cells vertically. Unmerge only
    # the old sample data area so each newly generated row can carry its own data.
    # Unmerge EVERY range that intersects the generated detail-body rows.
    # Some supplied templates have merges that begin in the header or extend
    # to the TOTAL boundary; checking only fully-contained merges leaves
    # read-only MergedCell objects inside the data area.
    body_merges = [
        str(rng) for rng in list(ws.merged_cells.ranges)
        if rng.max_row >= data_start and rng.min_row < total_row
    ]
    for merge_ref in body_merges:
        ws.unmerge_cells(merge_ref)

    # If the template has fewer detail rows than required, create only
    # the missing rows by cloning the template's own detail-row formatting.
    # Shift merged summary/header blocks below the insertion point so the
    # original summary, borders and print layout remain in the same order.
    extra = max(0, needed - available)
    if extra:
        shifted_merges = []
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
        for new_row in range(total_row, total_row + extra):
            _copy_row_style(ws, data_start, new_row)
        # Restore the template's row heights for all generated detail rows.
        source_height = ws.row_dimensions[data_start].height
        for new_row in range(total_row, total_row + extra):
            if source_height is not None:
                ws.row_dimensions[new_row].height = source_height
        total_row += extra

    # Remove unused template detail rows. Keep exactly the number of rows
    # required by the generated data, then move Summary upward without
    # disturbing merged cells below it.
    surplus = max(0, (total_row - data_start) - needed)
    if surplus:
        delete_at = data_start + needed
        shifted_merges = []
        for rng in list(ws.merged_cells.ranges):
            if rng.min_row >= delete_at:
                shifted_merges.append((
                    rng.min_col, rng.min_row - surplus,
                    rng.max_col, rng.max_row - surplus
                ))
                ws.unmerge_cells(str(rng))
            elif rng.max_row >= delete_at:
                # A merge crossing into the removed detail area is not valid
                # for the output table; preserve only the upper part.
                ws.unmerge_cells(str(rng))
                if rng.min_row < delete_at:
                    ws.merge_cells(
                        start_row=rng.min_row, start_column=rng.min_col,
                        end_row=delete_at - 1, end_column=rng.max_col
                    )
        ws.delete_rows(delete_at, surplus)
        for min_col, min_row, max_col, max_row in shifted_merges:
            ws.merge_cells(start_row=min_row, start_column=min_col,
                           end_row=max_row, end_column=max_col)
        total_row -= surplus

    for row in range(data_start, total_row):
        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row, col)
            if not isinstance(cell, MergedCell):
                cell.value = None

    cols = columns
    ctn_no_col = cols["ctn_no"]
    pack_no_col = cols["pack_no"]
    colour_col = cols["colour"]
    keycode_col = cols["keycode"]
    size_col = cols["size"]
    unit_col = cols["unit_qty"]
    unit_blister_col = cols["unit_blister"]
    blister_col = cols["blister_qty"]
    carton_qty_col = cols["qty_in_ctn"]
    ttl_ctn_col = cols["ttl_ctn"]
    ttl_qty_col = cols["ttl_qty"]

    # If CTN NO spans multiple columns in the supplied template, detect
    # that exact merged range instead of assuming the next column.
    ctn_end_col = ctn_no_col
    for merged in ws.merged_cells.ranges:
        if merged.min_row <= header_row <= merged.max_row and merged.min_col <= ctn_no_col <= merged.max_col:
            ctn_end_col = merged.max_col
            break
    previous_keycode = previous_size = previous_colour = None
    for i, group in enumerate(groups):
        row = data_start + i
        # Detail-body merges were removed above, so both carton range
        # endpoints now target writable cells even if the header is merged.
        ws.cell(row, ctn_no_col).value = group["carton_start"]
        if ctn_end_col != ctn_no_col and ctn_end_col <= ws.max_column and ctn_end_col not in (
            pack_no_col, colour_col, keycode_col, size_col, unit_col,
            unit_blister_col, blister_col, carton_qty_col, ttl_ctn_col,
            ttl_qty_col, ttl_blister_col, carton_mas_col
        ):
            ws.cell(row, ctn_end_col).value = group["carton_end"]
        ws.cell(row, pack_no_col).value = group["pack_no"]
        ws.cell(row, colour_col).value = group["colour"]

        keycode_text = str(group["keycode"])
        size_text = str(group["size"])
        same_colour = str(group["colour"]).strip().upper() == str(previous_colour or "").strip().upper()
        ws.cell(row, keycode_col).value = '"' if same_colour and keycode_text == str(previous_keycode) else group["keycode"]
        ws.cell(row, size_col).value = '"' if same_colour and size_text == str(previous_size) else group["size"]

        ws.cell(row, unit_col).value = group["unit_qty"]
        ws.cell(row, unit_blister_col).value = 0
        ws.cell(row, blister_col).value = group["blister_qty"]
        ws.cell(row, carton_qty_col).value = group["qty_per_carton"]
        ws.cell(row, ttl_ctn_col).value = group["carton_count"]
        ws.cell(row, ttl_qty_col).value = group["qty_per_carton"] * group["carton_count"]
        ws.cell(row, ttl_blister_col).value = group["blister_qty"] * group["carton_count"]
        if carton_mas_value not in (None, ""):
            ws.cell(row, carton_mas_col).value = carton_mas_value

        previous_keycode = group["keycode"]
        previous_size = group["size"]
        previous_colour = group["colour"]

    # Merge one Colour cell for each consecutive Colour + Size group.
    # Compare the original group records, not worksheet cells: repeated Size
    # values are intentionally printed as quotation marks in the template.
    row = data_start
    group_index = 0
    while group_index < needed:
        end_index = group_index
        colour = str(groups[group_index].get("colour", "")).strip()
        size_value = _rule_size(groups[group_index].get("size", ""))
        while end_index + 1 < needed:
            next_group = groups[end_index + 1]
            next_colour = str(next_group.get("colour", "")).strip()
            next_size = _rule_size(next_group.get("size", ""))
            if next_colour.upper() != colour.upper() or next_size != size_value:
                break
            end_index += 1
        end_row = data_start + end_index
        row = data_start + group_index
        if end_row > row and colour:
            ws.merge_cells(start_row=row, start_column=colour_col, end_row=end_row, end_column=colour_col)
        if colour:
            colour_cell = ws.cell(row, colour_col)
            # Preserve the exact font size/type from the supplied template.
            # Only make the Colour label bold; do not force a larger font.
            colour_font = copy(colour_cell.font)
            colour_font = Font(
                name=colour_font.name,
                sz=template_colour_font_size,
                b=True,
                i=colour_font.i,
                color=colour_font.color,
                underline=colour_font.underline,
                strike=colour_font.strike,
                vertAlign=colour_font.vertAlign,
                charset=colour_font.charset,
                family=colour_font.family,
                scheme=colour_font.scheme,
                outline=colour_font.outline,
                shadow=colour_font.shadow,
                condense=colour_font.condense,
                extend=colour_font.extend,
            )
            colour_cell.font = colour_font
            colour_cell.alignment = Alignment(
                horizontal="center", vertical="center",
                wrap_text=True,
            )
        group_index = end_index + 1

    port_qty = sum(g["qty_per_carton"] * g["carton_count"] for g in groups)
    carton_total = sum(g["carton_count"] for g in groups)

    # Safe merged-cell access: always redirect a coordinate inside a
    # merged range to its writable top-left anchor cell.
    def _merged_anchor(row_idx, col_idx):
        for merged in ws.merged_cells.ranges:
            if (merged.min_row <= row_idx <= merged.max_row
                    and merged.min_col <= col_idx <= merged.max_col):
                return merged.min_row, merged.min_col
        return row_idx, col_idx

    def _safe_set_value(row_idx, col_idx, value):
        anchor_row, anchor_col = _merged_anchor(row_idx, col_idx)
        ws.cell(anchor_row, anchor_col).value = value

    # Update summary values by locating their labels above the detail table.
    # Neither the label nor its value cell uses a fixed row/column address.
    def _set_summary_value(label_aliases, value):
        aliases_norm = tuple(_norm_header(x) for x in label_aliases)
        for rr in range(1, header_row + 1):
            for cc in range(1, ws.max_column + 1):
                label = _norm_header(ws.cell(rr, cc).value)
                if label and any(alias in label for alias in aliases_norm):
                    right_col = cc + 1
                    label_row, label_col = _merged_anchor(rr, cc)
                    for merged in ws.merged_cells.ranges:
                        if merged.min_row <= rr <= merged.max_row and merged.min_col <= cc <= merged.max_col:
                            right_col = merged.max_col + 1
                            break
                    if right_col <= ws.max_column:
                        target_row, target_col = _merged_anchor(label_row, right_col)
                        # Do not overwrite another labelled header if the
                        # neighbouring cell is part of a merged title block.
                        if target_col > label_col:
                            _safe_set_value(target_row, target_col, value)
                            return True
        return False

    _set_summary_value(("DESCRIPTION OF GOODS", "DESCRIPTION"), order.get("description"))
    _set_summary_value(("ORDER NO", "ORDER NUMBER"), f"ORDER NO.{order['order_no']}")
    _set_summary_value(("STYLE NO", "STYLE NUMBER"), f"STYLE NO. {order['style']}")
    _set_summary_value(("DEPT NO", "DEPARTMENT NO"), f"DEPT NO :{order['department']}")
    _set_summary_value(("TTL QTY", "TOTAL QTY"), port_qty)
    _set_summary_value(("TTL CTN", "TOTAL CTN"), carton_total)

    # Clear gross/net weight values beneath their labels when such fields exist.
    for rr in range(1, header_row + 1):
        for cc in range(1, ws.max_column + 1):
            label = _norm_header(ws.cell(rr, cc).value)
            if ("GROSSWT" in label or "NETWT" in label) and rr + 1 <= ws.max_row:
                _safe_set_value(rr + 1, cc, None)

    _safe_set_value(total_row, ctn_no_col, "TOTAL=")
    _safe_set_value(total_row, ttl_ctn_col, carton_total)
    _safe_set_value(total_row, ttl_qty_col, port_qty)

    if ws.print_area and (extra or surplus):
        try:
            area_ref = str(ws.print_area).split("!")[-1].replace("$", "")
            min_col, min_row, max_col, max_row = range_boundaries(area_ref)
            row_delta = extra - surplus
            ws.print_area = f"{get_column_letter(min_col)}{min_row}:{get_column_letter(max_col)}{max_row + row_delta}"
        except Exception:
            pass
    return port_qty, carton_total

def _load_template_workbook(template_upload):
    """Load .xlsx/.xlsm directly; convert legacy .xls while preserving workbook layout and cell formatting."""
    raw = template_upload.getvalue()
    filename = str(getattr(template_upload, "name", "")).lower()

    if filename.endswith((".xlsx", ".xlsm")) or raw[:2] == b"PK":
        return load_workbook(BytesIO(raw), keep_vba=filename.endswith(".xlsm"))

    if not (filename.endswith(".xls") or raw[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"):
        raise ValueError("Packing List Format .xls, .xlsx অথবা .xlsm হতে হবে।")

    try:
        import xlrd
        from openpyxl.styles import Font as XLFont, PatternFill as XLPatternFill
        from openpyxl.styles import Border as XLBorder, Side as XLSide, Alignment as XLAlignment
        from openpyxl.worksheet.page import PageMargins
    except ImportError as exc:
        raise RuntimeError("পুরোনো .xls Format পড়ার জন্য xlrd প্রয়োজন। requirements.txt-এ xlrd>=2.0.1 যোগ করে Streamlit Reboot দিন।") from exc

    source = xlrd.open_workbook(file_contents=raw, formatting_info=True)
    target = Workbook()
    target.remove(target.active)

    def colour(book, index):
        if index in (None, 0):
            return None
        try:
            rgb = book.colour_map.get(index)
            if rgb:
                return "%02X%02X%02X" % tuple(max(0, min(255, int(v))) for v in rgb)
        except Exception:
            pass
        return None

    for sheet_index in range(source.nsheets):
        src = source.sheet_by_index(sheet_index)
        dst = target.create_sheet(src.name[:31])
        for row in range(src.nrows):
            for col in range(src.ncols):
                cell = src.cell(row, col)
                out = dst.cell(row + 1, col + 1)
                if cell.ctype == xlrd.XL_CELL_DATE:
                    try:
                        out.value = xlrd.xldate.xldate_as_datetime(cell.value, source.datemode)
                    except Exception:
                        out.value = cell.value
                elif cell.ctype == xlrd.XL_CELL_BOOLEAN:
                    out.value = bool(cell.value)
                elif cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                    out.value = None
                else:
                    out.value = cell.value

                xf = source.xf_list[cell.xf_index]
                font = source.font_list[xf.font_index]
                out.font = XLFont(
                    name=font.name or "Arial", sz=font.height / 20 if font.height else 10,
                    bold=bool(font.bold), italic=bool(font.italic), underline="single" if font.underline_type else None,
                    strike=bool(font.struck_out), color=colour(source, font.colour_index),
                )
                # xlrd stores the XF background directly on xf.background;
                # there is no Book.background_list/background_index attribute.
                # Safely read the XF fill object. Never access the non-existent
                # Book.background_list attribute (the source of the reported crash).
                bg = getattr(xf, "background", None)
                fg = colour(source, getattr(bg, "pattern_colour_index", None)) if bg is not None else None
                fill_pattern = getattr(bg, "fill_pattern", 0) if bg is not None else 0
                if fg and fill_pattern:
                    out.fill = XLPatternFill(fill_type="solid", fgColor=fg)
                # xlrd exposes the border on each XF record; Book.border_list
                # is not available in some xlrd releases.
                borders = getattr(xf, "border", None)
                def side(style, colour_index):
                    names = {0: None, 1: "thin", 2: "medium", 3: "dashed", 4: "dotted", 5: "thick", 6: "double", 7: "hair"}
                    return XLSide(style=names.get(style), color=colour(source, colour_index))
                if borders is not None:
                    out.border = XLBorder(
                        left=side(getattr(borders, "left_line_style", 0), getattr(borders, "left_colour_index", None)),
                        right=side(getattr(borders, "right_line_style", 0), getattr(borders, "right_colour_index", None)),
                        top=side(getattr(borders, "top_line_style", 0), getattr(borders, "top_colour_index", None)),
                        bottom=side(getattr(borders, "bottom_line_style", 0), getattr(borders, "bottom_colour_index", None)),
                    )
                align = xf.alignment
                out.alignment = XLAlignment(
                    horizontal={0: "general", 1: "left", 2: "center", 3: "right", 4: "fill", 5: "justify", 6: "centerContinuous", 7: "distributed"}.get(align.hor_align, "general"),
                    vertical={0: "top", 1: "center", 2: "bottom"}.get(align.vert_align, "bottom"),
                    wrap_text=bool(align.text_wrapped), shrink_to_fit=bool(align.shrink_to_fit),
                    text_rotation=align.rotation,
                )
                fmt = source.format_map[xf.format_key].format_str
                if fmt:
                    out.number_format = fmt

        for rlo, rhi, clo, chi in src.merged_cells:
            dst.merge_cells(start_row=rlo + 1, end_row=rhi, start_column=clo + 1, end_column=chi)
        for col, info in src.colinfo_map.items():
            letter = get_column_letter(col + 1)
            dst.column_dimensions[letter].width = max(0.1, info.width / 256) if info.width else 13
            dst.column_dimensions[letter].hidden = bool(info.hidden)
        for row, info in src.rowinfo_map.items():
            dst.row_dimensions[row + 1].height = info.height / 20 if info.height else None
            dst.row_dimensions[row + 1].hidden = bool(info.hidden)
        dst.sheet_view.showGridLines = False
        try:
            dst.page_setup.orientation = "landscape" if src.portrait == 0 else "portrait"
            dst.page_setup.paperSize = str(src.paper_size)
            dst.page_setup.fitToWidth = 1 if src.fit_width_to_pages else 0
            dst.page_setup.fitToHeight = 0 if src.fit_height_to_pages == 0 else src.fit_height_to_pages
            dst.sheet_properties.pageSetUpPr.fitToPage = True
            dst.page_margins = PageMargins(left=0.25, right=0.25, top=0.5, bottom=0.5, header=0.2, footer=0.2)
        except Exception:
            pass

    return target


def generate_packing_list(order_upload, template_upload):
    order = parse_order_pdf(order_upload)
    wb = _load_template_workbook(template_upload)
    rules = extract_carton_rules(wb)

    # Work out which ports actually occur in this Order PDF.
    active_ports = [
        port for port in PORT_ALIASES
        if sum(rec["locations"].get(port, 0) for rec in order["records"]) > 0
    ]
    if not active_ports:
        raise ValueError("Order PDF-এ কোনো স্বীকৃত Port Quantity পাওয়া যায়নি।")

    groups_by_port = {
        port: _carton_groups(order["records"], port, rules)
        for port in active_ports
    }

    # Carton numbering is continuous across the complete order:
    # SYDNEY -> MELBOURNE -> BRISBANE -> PERTH -> AUCKLAND.
    # Each port starts after the previous active port's last carton.
    next_carton_no = 1
    for port in active_ports:
        for group in groups_by_port[port]:
            count = group["carton_count"]
            group["carton_start"] = next_carton_no
            group["carton_end"] = next_carton_no + count - 1
            next_carton_no += count

    # Every active order port must have a matching template sheet. Unused
    # ports are optional; e.g. an Auckland-only order needs only AUCKLAND.
    sheet_by_port = {}
    for ws in wb.worksheets:
        port = _port_for_sheet(ws.title)
        if port and port not in sheet_by_port:
            sheet_by_port[port] = ws

    missing_active = [port for port in active_ports if port not in sheet_by_port]
    if missing_active:
        raise ValueError(
            "Order PDF-এ থাকা Port-এর Format Sheet পাওয়া যায়নি: "
            + ", ".join(missing_active)
        )

    port_totals = {}
    for port in active_ports:
        ws = sheet_by_port[port]
        port_totals[port] = _write_sheet(ws, port, order, groups_by_port[port])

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
    for port in active_ports:
        expected = sum(rec["locations"].get(port, 0) for rec in order["records"])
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
    for col in range(1, qc.max_column + 1):
        qc.column_dimensions[get_column_letter(col)].width = 20

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output.getvalue(), order, port_totals, sum(len(v) for v in groups_by_port.values())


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
            help="আপনার .xls / .xlsx / .xlsm Packing List Format সরাসরি Upload করুন।"
        )
    st.caption("Carton Rule: আপনার Upload করা Format-এর প্রতিটি Size + Unit Qty-এর পাশে থাকা Blister Qty অনুসরণ করে Full Carton ও Loose Carton হিসাব হবে।")
    if st.button("🚀 Packing List তৈরি করুন", type="primary", use_container_width=True, key="generate_packing_list"):
        if not order_file or not template_file:
            st.error("Order Sheet PDF এবং Packing List Format—দুইটি ফাইলই Upload করুন।")
        else:
            try:
                with st.spinner("Order Pack, Port Split, Carton ও Loose Carton হিসাব করা হচ্ছে..."):
                    output, order, port_totals, row_count = generate_packing_list(order_file, template_file)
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
                    file_name=f"{order['order_no']}_{order['style']}_Packing_List.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key="download_packing_list",
                )
                st.info("QC REPORT Sheet-এ Order Total, Port-wise Quantity এবং Carton Check দেখুন।")
            except Exception as exc:
                st.error(f"Packing List তৈরি হয়নি: {exc}")
                st.warning("Format-এ সংশ্লিষ্ট Size + Unit Qty-এর Blister Qty না থাকলে Software অনুমান করে Carton তৈরি করবে না।")
