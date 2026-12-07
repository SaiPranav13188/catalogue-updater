"""Builds the human-readable 'Update Report' workbook."""
from __future__ import annotations

from pathlib import Path
from typing import List

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from .matcher import MATCHED, REVIEW, UNMATCHED
from .normalize import clean_number
from .pipeline import RunResult

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF")
FILLS = {
    "green": PatternFill("solid", fgColor="E2EFDA"),
    "amber": PatternFill("solid", fgColor="FFF2CC"),
    "red": PatternFill("solid", fgColor="FCE4D6"),
    "grey": PatternFill("solid", fgColor="F2F2F2"),
    "blue": PatternFill("solid", fgColor="DDEBF7"),
}
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def _n(v):
    return clean_number(v) if isinstance(v, (int, float)) else v


def _table(ws, headers: List[str], rows: List[list], widths: dict = None, fills: List[str] = None):
    ws.append(headers)
    for c in ws[1]:
        c.fill, c.font, c.border = HEADER_FILL, HEADER_FONT, BORDER
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for i, r in enumerate(rows):
        ws.append([_n(v) for v in r])
        for c in ws[ws.max_row]:
            c.border = BORDER
            c.alignment = Alignment(wrap_text=True, vertical="top")
            if fills and fills[i]:
                c.fill = FILLS[fills[i]]
    ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{ws.max_row}"
    for idx, h in enumerate(headers, start=1):
        width = (widths or {}).get(h)
        if width is None:
            longest = max([len(str(h))] + [len(str(r[idx - 1])) for r in rows if idx - 1 < len(r) and r[idx - 1] is not None])
            width = min(max(10, longest + 2), 45)
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.row_dimensions[1].height = 32


def write_report(res: RunResult, path: Path) -> None:
    wb = Workbook()
    _summary(wb.active, res)
    _changes(wb.create_sheet("Updated Products"), res)
    _review(wb.create_sheet("Manual Review"), res)
    _unmatched(wb.create_sheet("Unmatched Products"), res)
    _issues(wb.create_sheet("Data Quality"), res)
    _audit(wb.create_sheet("Match Audit"), res)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


# --------------------------------------------------------------------------- #
def _summary(ws, res: RunResult):
    ws.title = "Summary"
    counts = {s: sum(1 for o in res.outcomes if o.status == s) for s in (MATCHED, REVIEW, UNMATCHED, "INVALID")}
    farmer_rows = sum(len(o.line.rows) for o in res.outcomes)
    ws["A1"] = "Product Catalogue Update - Run Summary"
    ws["A1"].font = Font(bold=True, size=14, color="1F4E78")
    rows = [
        ("Prepared by", "Sai Pranav"),
        ("Run at", res.started.strftime("%Y-%m-%d %H:%M:%S")),
        ("Product file", f"{res.products.path.name}  (sheet '{res.products.sheet_name}', {len(res.catalogue)} catalogue rows)"),
        ("Farmer extract", f"{res.farmer.path.name}  (sheet '{res.farmer.sheet_name}', {farmer_rows} product rows)"),
        ("Updated product file", res.output_path.name if res.output_path else "(dry run - nothing written)"),
        ("", ""),
        ("Products updated automatically", counts[MATCHED]),
        ("Held for manual review", counts[REVIEW]),
        ("Not in catalogue (new / unmatched)", counts[UNMATCHED]),
        ("Invalid farmer rows skipped", counts["INVALID"]),
        ("Catalogue cells changed", len(res.updates)),
        ("Catalogue rows untouched", len(res.catalogue) - len({r for r, _ in res.updates})),
        ("Data-quality notes", len(res.issues)),
        ("", ""),
        ("Update rules", "Sale Price -> overwritten   |   MRP -> overwritten   |   Stock -> existing + delivered"),
        ("Stock mode", "packs: Delivered Qty / Pack Size (= farmer 'Count of Pack') added to the SKU's stock"
         if res.settings["stock_mode"] == "packs" else "delivered: raw Delivered Qty added to stock"),
        ("Write engine", f"{res.engine} (only the changed cells are rewritten; all other content is byte-identical)"
         if res.engine == "xml-patch" else res.engine),
        ("Integrity check", res.integrity.get("status")),
    ]
    integ = res.integrity
    if "cells_changed" in integ:
        rows += [
            ("  - cells changed vs expected", f"{integ['cells_changed']} / {integ['cells_expected']}"),
            ("  - unexpected changes", len(integ["unexpected_changes"])),
            ("  - hidden rows before / after", " / ".join(map(str, integ["hidden_rows_before_after"]))),
            ("  - workbook parts changed", ", ".join(integ["package_parts_changed"]) if isinstance(
                integ["package_parts_changed"], list) else integ["package_parts_changed"]),
        ]
    rows += [("", ""), ("How to read this report", "")]
    rows += [
        ("Updated Products", "every catalogue row that was changed, with old -> new values and why it matched"),
        ("Manual Review", "ambiguous rows NOT applied; pick a candidate in 'Decision' and re-run with --mappings"),
        ("Unmatched Products", "farmer products that do not exist in the catalogue (additional products)"),
        ("Data Quality", "missing values / inconsistencies found in either file and what was done"),
        ("Match Audit", "top candidates and scores for every farmer row (transparency)"),
    ]
    for i, (k, v) in enumerate(rows, start=3):
        ws.cell(i, 1, k).font = Font(bold=bool(k) and not k.startswith("  "))
        ws.cell(i, 2, _n(v))
        if k == "Integrity check":
            ws.cell(i, 2).fill = FILLS["green"] if v == "PASSED" else FILLS["red"]
        if k in ("Products updated automatically",):
            ws.cell(i, 2).fill = FILLS["green"]
        if k == "Held for manual review" and counts[REVIEW]:
            ws.cell(i, 2).fill = FILLS["amber"]
        if k == "Not in catalogue (new / unmatched)" and counts[UNMATCHED]:
            ws.cell(i, 2).fill = FILLS["red"]
    r = ws.max_row + 2
    ws.cell(r, 1, "Settings").font = Font(bold=True)
    for k, v in res.settings.items():
        r += 1
        ws.cell(r, 1, k)
        ws.cell(r, 2, ", ".join(map(str, v)) if isinstance(v, list) else v)
    ws.column_dimensions["A"].width = 38
    ws.column_dimensions["B"].width = 110
    for row in ws.iter_rows(min_col=2, max_col=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, horizontal="left")


def _changes(ws, res: RunResult):
    headers = ["Farmer Row", "Farmer Product", "Farmer Pack", "Catalogue Row", "product_id", "item_code",
               "Catalogue Product", "Variant", "Match Score", "Match Reason",
               "Old Sale Price", "New Sale Price", "Old MRP", "New MRP",
               "Old Stock", "Delivered Qty", "Packs Added", "New Stock", "Warnings"]
    rows, fills = [], []
    for o in res.outcomes:
        if o.status != MATCHED:
            continue
        it, ln = o.item, o.line
        rows.append([ln.row_label, ln.name, ln.pack_label, it.row, it.product_id, it.item_code,
                     it.parent_name.strip(), it.variant_label, round(o.result.score, 3), o.reason,
                     it.price, o.new_price, it.mrp, o.new_mrp, it.stock,
                     f"{clean_number(ln.delivered)} {ln.unit}" if ln.delivered is not None else "(missing)",
                     o.packs_added, o.new_stock, "; ".join(o.warnings)])
        fills.append("amber" if o.warnings else "green")
    _table(ws, headers, rows, {"Match Reason": 45, "Warnings": 40, "Catalogue Product": 32}, fills)


def _cand_items(o, limit):
    """Flatten candidate products into candidate SKUs for the reviewer."""
    out = []
    if not o.result:
        return out
    for c in o.result.candidates:
        for it in (c.compatible or c.group.items):
            out.append((c, it))
    seen, uniq = set(), []
    for c, it in out:
        if it.row not in seen:
            seen.add(it.row)
            uniq.append((c, it))
    return uniq[:limit]


def _unit_price(price, measure) -> str:
    """'(180/kg)' style hint so reviewers can compare packs of different sizes."""
    if price is None or measure is None or not measure.mid:
        return ""
    if measure.family == "weight_g":
        return f" ({_n(round(price / measure.mid * 1000, 1))}/kg)"
    if measure.family == "volume_ml":
        return f" ({_n(round(price / measure.mid * 1000, 1))}/ltr)"
    return ""


def _suggest(reason: str) -> str:
    r = reason.lower()
    if "no variant has pack size" in r:
        return ("Pack size not in catalogue: add a new variant for this pack size, or MATCH to an existing "
                "variant (prices are per pack - check the per-kg prices first)")
    if "ambiguous" in r:
        return "Several products fit: choose the right catalogue row and mark MATCH"
    if "unit differs" in r:
        return "Same name but sold in a different unit: confirm it is the same product before MATCH"
    if "held" in r or "conflict" in r:
        return "Fix the farmer data (or confirm it) and re-run"
    return "Confirm the suggested candidate (MATCH) or mark NEW"


def _review(ws, res: RunResult):
    headers = ["Farmer Row", "Farmer Product", "Farmer Pack", "Farmer Sale Price", "Farmer MRP",
               "Delivered Qty", "Why held for review", "Suggested action"]
    for i in (1, 2, 3):
        headers += [f"Candidate {i}: Row", f"Candidate {i}: item_code", f"Candidate {i}: Product | Variant",
                    f"Candidate {i}: Current Price / MRP / Stock", f"Candidate {i}: Score"]
    headers += ["Decision (MATCH / NEW / IGNORE)", "Approved catalogue_row"]
    rows = []
    for o in res.outcomes:
        if o.status != REVIEW:
            continue
        ln = o.line
        r = [ln.row_label, ln.name, ln.pack_label,
             f"{_n(ln.sale_price)}{_unit_price(ln.sale_price, ln.measure)}" if ln.sale_price is not None else None,
             ln.mrp, f"{clean_number(ln.delivered)} {ln.unit}" if ln.delivered is not None else "(missing)",
             o.reason, _suggest(o.reason)]
        cands = _cand_items(o, 3)
        for i in range(3):
            if i < len(cands):
                c, it = cands[i]
                m = it.measures[-1] if it.measures else None
                r += [it.row, it.item_code, it.display,
                      f"{_n(it.price)}{_unit_price(it.price, m)} / {_n(it.mrp)} / {_n(it.stock)}",
                      round(c.name_score, 3)]
            else:
                r += [None] * 5
        r += [None, None]
        rows.append(r)
    _table(ws, headers, rows, {"Why held for review": 55, "Suggested action": 45, "Candidate 1: Product | Variant": 40,
                               "Candidate 2: Product | Variant": 40, "Candidate 3: Product | Variant": 40},
           ["amber"] * len(rows))
    if rows:
        dv = DataValidation(type="list", formula1='"MATCH,NEW,IGNORE"', allow_blank=True)
        ws.add_data_validation(dv)
        col = get_column_letter(len(headers) - 1)
        dv.add(f"{col}2:{col}{ws.max_row}")
        for c in (len(headers) - 1, len(headers)):
            for rr in range(2, ws.max_row + 1):
                ws.cell(rr, c).fill = FILLS["blue"]


def _unmatched(ws, res: RunResult):
    headers = ["Farmer Row", "Farmer Product", "Farmer Category", "Unit", "Pack Size", "Ordered Qty",
               "Delivered Qty", "Cost Price", "Sale Price", "MRP", "Reason", "Closest catalogue names (score)",
               "Suggested action"]
    rows = []
    for o in res.outcomes:
        if o.status != UNMATCHED:
            continue
        ln = o.line
        near = "; ".join(f"{c.group.name.strip()} ({c.name_score:.2f})" for c in (o.result.candidates[:3] if o.result else []))
        rows.append([ln.row_label, ln.name, ln.category, ln.unit, ln.pack_size, ln.ordered, ln.delivered,
                     ln.cost, ln.sale_price, ln.mrp, o.reason, near or "(none)",
                     "Create new catalogue product, or map it via mappings file if it is an existing item"])
    _table(ws, headers, rows, {"Reason": 50, "Closest catalogue names (score)": 55, "Suggested action": 40},
           ["red"] * len(rows))


def _issues(ws, res: RunResult):
    headers = ["Source", "Row", "Field", "Value", "Issue", "Action taken"]
    order = {"Farmer": 0, "Product": 1}
    issues = sorted(res.issues, key=lambda i: (order.get(i.source, 2), str(i.field)))
    rows = [[i.source, i.row, i.field, i.value, i.issue, i.action] for i in issues]
    fills = ["amber" if i.source == "Farmer" else "grey" for i in issues]
    _table(ws, headers, rows, {"Issue": 45, "Action taken": 55, "Row": 14}, fills)


def _audit(ws, res: RunResult):
    headers = ["Farmer Row", "Farmer Product", "Farmer Pack", "Status", "Decision Reason",
               "Rank", "Candidate Product", "Name Score", "Rank Score", "Pack-compatible Variants", "Scoring Detail"]
    rows, fills = [], []
    colour = {MATCHED: "green", REVIEW: "amber", UNMATCHED: "red", "INVALID": "grey"}
    for o in res.outcomes:
        cands = o.result.candidates[:3] if o.result and o.result.candidates else [None]
        for k, c in enumerate(cands, start=1):
            rows.append([o.line.row_label, o.line.name, o.line.pack_label, o.status, o.reason if k == 1 else "",
                         k if c else None, c.group.name.strip() if c else None,
                         round(c.name_score, 3) if c else None, round(c.rank_score, 3) if c else None,
                         ", ".join(it.variant_label or "-" for it in c.compatible) if c else None,
                         c.reason if c else None])
            fills.append(colour[o.status])
    _table(ws, headers, rows, {"Decision Reason": 50, "Scoring Detail": 45, "Candidate Product": 40}, fills)
