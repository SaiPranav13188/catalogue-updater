"""End-to-end update pipeline: read -> validate -> match -> apply -> verify."""
from __future__ import annotations

import csv
import hashlib
import json
import logging
import math
import zipfile
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from .excel_io import InputError, Table, read_table, write_updates
from .matcher import (MATCHED, REVIEW, UNMATCHED, CatalogueItem, Matcher, MatchResult)
from .normalize import (Measure, TextNormaliser, UnitTable, clean_number, is_blank,
                        parse_number)

log = logging.getLogger("catalog_updater")

FARMER_REQUIRED = ["name", "delivered_qty", "sale_price", "mrp"]
PRODUCT_REQUIRED = ["parent_name", "price", "mrp", "stock"]


@dataclass
class Issue:
    source: str
    row: object
    field: str
    value: object
    issue: str
    action: str


@dataclass
class FarmerLine:
    rows: List[int]
    name: str
    category: str
    ordered: Optional[float]
    delivered: Optional[float]
    unit: str
    cost: Optional[float]
    pack_size: Optional[float]
    pack_count_sheet: Optional[float]
    sale_price: Optional[float]
    mrp: Optional[float]
    measure: Optional[Measure]
    hold_reasons: List[str] = field(default_factory=list)
    warnings: List[str] = field(default_factory=list)

    @property
    def row_label(self) -> str:
        return ", ".join(str(r) for r in self.rows)

    @property
    def pack_label(self) -> str:
        if self.pack_size is None:
            return f"? {self.unit}".strip()
        return f"{clean_number(self.pack_size)} {self.unit}".strip()


@dataclass
class Outcome:
    line: FarmerLine
    status: str                      # MATCHED | REVIEW | UNMATCHED | INVALID
    result: Optional[MatchResult]
    reason: str
    item: Optional[CatalogueItem] = None
    packs_added: Optional[float] = None
    new_price: Optional[float] = None
    new_mrp: Optional[float] = None
    new_stock: Optional[float] = None
    warnings: List[str] = field(default_factory=list)


@dataclass
class RunResult:
    outcomes: List[Outcome]
    issues: List[Issue]
    products: Table
    farmer: Table
    catalogue: List[CatalogueItem]
    updates: Dict[Tuple[int, int], float]
    output_path: Optional[Path]
    engine: str
    integrity: Dict[str, object]
    settings: Dict[str, object]
    started: datetime
    duplicate_ledger_hit: bool = False


# --------------------------------------------------------------------------- #
def load_config(path: Optional[Path]) -> dict:
    default = Path(__file__).resolve().parent.parent / "config" / "default_config.json"
    with open(default, encoding="utf-8") as fh:
        cfg = json.load(fh)
    if path:
        with open(path, encoding="utf-8") as fh:
            user = json.load(fh)
        for k, v in user.items():  # shallow-merge nested dicts
            if isinstance(v, dict) and isinstance(cfg.get(k), dict):
                cfg[k].update(v)
            else:
                cfg[k] = v
    return cfg


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 16), b""):
            h.update(chunk)
    return h.hexdigest()


def _text(v) -> str:
    return "" if is_blank(v) else str(v).strip()


# --------------------------------------------------------------------------- #
# Catalogue
# --------------------------------------------------------------------------- #
def build_catalogue(t: Table, units: UnitTable, issues: List[Issue]) -> List[CatalogueItem]:
    items: List[CatalogueItem] = []
    seen_ids, seen_codes = defaultdict(list), defaultdict(list)
    for row, vals in t.rows:
        parent = _text(t.get(vals, "parent_name"))
        if not parent:
            issues.append(Issue("Product", row, "parent_name", None, "blank product name",
                                "row ignored for matching (left unchanged)"))
            continue
        child = _text(t.get(vals, "child_name"))
        measures = []
        m = units.measure(t.get(vals, "quantity"), t.get(vals, "unit"))
        if m:
            measures.append(m)
        m2 = units.measure_from_text(child)
        if m2 and m2 not in measures:
            measures.append(m2)
        if not is_blank(t.get(vals, "unit")) and units.resolve(t.get(vals, "unit")) is None:
            issues.append(Issue("Product", row, "unit", t.get(vals, "unit"), "unrecognised unit",
                                "pack size ignored for this row; add unit to config if needed"))
        elif _text(t.get(vals, "unit")) and parse_number(t.get(vals, "unit")) is not None:
            issues.append(Issue("Product", row, "unit", t.get(vals, "unit"),
                                "unit contains a number (e.g. '250gm')", "interpreted as size+unit; not modified"))
        price, mrp, stock = (parse_number(t.get(vals, f)) for f in ("price", "mrp", "stock"))
        for f, v in (("price", price), ("mrp", mrp), ("stock", stock)):
            if v is None:
                issues.append(Issue("Product", row, f, t.get(vals, f), "missing/non-numeric value",
                                    "treated as 0 if this row is updated" if f == "stock" else "reported only"))
        if price is not None and mrp is not None and price > mrp:
            issues.append(Issue("Product", row, "price", price, f"sale price {clean_number(price)} > MRP {clean_number(mrp)}",
                                "reported only; fixed automatically if the farmer extract updates this row"))
        if "brand" in t.columns and is_blank(t.get(vals, "brand")):
            issues.append(Issue("Product", row, "brand", None, "blank brand", "reported only"))
        pid, code = t.get(vals, "product_id"), t.get(vals, "item_code")
        if not is_blank(pid):
            seen_ids[str(pid)].append(row)
        if not is_blank(code):
            seen_codes[str(code)].append(row)
        items.append(CatalogueItem(row, pid, code, parent, child, price, mrp, stock,
                                   _text(t.get(vals, "category")), _text(t.get(vals, "sub_category")), measures))
    for label, seen in (("product_id", seen_ids), ("item_code", seen_codes)):
        for key, rows in seen.items():
            if len(rows) > 1:
                issues.append(Issue("Product", ", ".join(map(str, rows)), label, key,
                                    f"duplicate {label} shared by {len(rows)} rows",
                                    "matching uses the Excel row, so updates stay row-exact"))
    return items


# --------------------------------------------------------------------------- #
# Farmer extract
# --------------------------------------------------------------------------- #
def build_farmer_lines(t: Table, units: UnitTable, norm: TextNormaliser, cfg: dict,
                       issues: List[Issue]) -> Tuple[List[FarmerLine], List[Outcome]]:
    lines: List[FarmerLine] = []
    invalid: List[Outcome] = []
    v = cfg["validation"]
    for row, vals in t.rows:
        name = _text(t.get(vals, "name"))
        raw = {f: t.get(vals, f) for f in ("ordered_qty", "delivered_qty", "cost_price", "pack_size",
                                           "pack_count", "sale_price", "mrp")}
        num = {f: parse_number(x) for f, x in raw.items()}
        unit = _text(t.get(vals, "unit"))
        line = FarmerLine([row], name, _text(t.get(vals, "category")), num["ordered_qty"],
                          num["delivered_qty"], unit, num["cost_price"], num["pack_size"],
                          num["pack_count"], num["sale_price"], num["mrp"], None)
        if not name:
            issues.append(Issue("Farmer", row, "Product name", None, "blank product name", "row skipped"))
            invalid.append(Outcome(line, "INVALID", None, "blank product name"))
            continue
        for f in raw:
            if not is_blank(raw[f]) and num[f] is None:
                issues.append(Issue("Farmer", row, f, raw[f], "non-numeric value", "treated as missing"))
            if num[f] is not None and num[f] < 0:
                issues.append(Issue("Farmer", row, f, raw[f], "negative value", "row held for manual review"))
                line.hold_reasons.append(f"negative {f.replace('_', ' ')}")
        if line.sale_price is None:
            line.warnings.append("Sale Price missing - existing price kept")
            issues.append(Issue("Farmer", row, "Sale Price", raw["sale_price"], "missing", "existing price kept"))
        if line.mrp is None:
            line.warnings.append("MRP missing - existing MRP kept")
            issues.append(Issue("Farmer", row, "MRP", raw["mrp"], "missing", "existing MRP kept"))
        if line.delivered is None:
            line.warnings.append("Delivered quantity missing - stock not changed")
            issues.append(Issue("Farmer", row, "Delivered Qnty", raw["delivered_qty"], "missing",
                                "stock not changed; prices still updated"))
        if (line.sale_price is not None and line.mrp is not None and line.sale_price > line.mrp
                and v.get("hold_if_sale_price_above_mrp", True)):
            line.hold_reasons.append(f"Sale Price {clean_number(line.sale_price)} > MRP {clean_number(line.mrp)}")
            issues.append(Issue("Farmer", row, "Sale Price", line.sale_price, "sale price above MRP",
                                "row held for manual review"))
        if line.ordered is not None and line.delivered is not None and line.delivered > line.ordered:
            line.warnings.append(f"delivered {clean_number(line.delivered)} > ordered {clean_number(line.ordered)}")
            issues.append(Issue("Farmer", row, "Delivered Qnty", line.delivered,
                                f"delivered more than ordered ({clean_number(line.ordered)})", "applied; please verify"))
        if line.pack_size is not None and line.pack_size == 0:
            issues.append(Issue("Farmer", row, "Pack Size", 0, "zero pack size", "treated as missing"))
            line.pack_size = None
        if unit and units.resolve(unit) is None:
            issues.append(Issue("Farmer", row, "Unit", unit, "unrecognised unit",
                                "pack size cannot be compared; add it to config 'units'"))
        if line.pack_size is None and unit and units.resolve(unit) and units.resolve(unit)[0] in (
                "count", "bundle", "punnet", "dozen"):
            line.pack_size = 1.0  # one piece / bundle per pack
        line.measure = units.measure(line.pack_size, unit) if line.pack_size is not None else None
        lines.append(line)
    return _merge_duplicates(lines, norm, issues), invalid


def _merge_duplicates(lines: List[FarmerLine], norm: TextNormaliser, issues: List[Issue]) -> List[FarmerLine]:
    """Same product + same pack listed twice: add deliveries; conflicting prices -> review."""
    merged: Dict[Tuple, FarmerLine] = {}
    order: List[Tuple] = []
    for ln in lines:
        key = (tuple(sorted(norm.tokens(ln.name))), ln.measure)
        if key not in merged:
            merged[key] = ln
            order.append(key)
            continue
        base = merged[key]
        issues.append(Issue("Farmer", ln.rows[0], "Product name", ln.name,
                            f"duplicate of row {base.rows[0]} ('{base.name}')",
                            "delivered quantities added together"))
        base.rows += ln.rows
        if ln.delivered is not None:
            base.delivered = (base.delivered or 0) + ln.delivered
        if ln.pack_count_sheet is not None or base.pack_count_sheet is not None:
            base.pack_count_sheet = (base.pack_count_sheet or 0) + (ln.pack_count_sheet or 0)
        for f in ("sale_price", "mrp"):
            a, b = getattr(base, f), getattr(ln, f)
            if a is None:
                setattr(base, f, b)
            elif b is not None and a != b:
                base.hold_reasons.append(f"duplicate rows give different {f.replace('_', ' ')}: "
                                         f"{clean_number(a)} vs {clean_number(b)}")
        base.hold_reasons += ln.hold_reasons
        base.warnings += [w for w in ln.warnings if w not in base.warnings]
    return [merged[k] for k in order]


# --------------------------------------------------------------------------- #
# Manual mappings (decisions taken during manual review, re-used on later runs)
# --------------------------------------------------------------------------- #
def load_mappings(path: Optional[Path], norm: TextNormaliser) -> Dict[str, dict]:
    """Manual decisions from a CSV (see config/manual_mappings.csv) or straight from the
    'Manual Review' sheet of a previous Update Report (Decision + Approved catalogue_row)."""
    if not path:
        return {}
    if not path.exists():
        raise InputError(f"Mappings file not found: {path}")
    records: List[dict] = []
    if path.suffix.lower() in {".xlsx", ".xlsm"}:
        import openpyxl

        wb = openpyxl.load_workbook(path, data_only=True)
        if "Manual Review" not in wb.sheetnames:
            raise InputError(f"{path.name} has no 'Manual Review' sheet")
        grid = [list(r) for r in wb["Manual Review"].iter_rows(values_only=True)]
        head = [str(h or "") for h in grid[0]]
        col = {h: i for i, h in enumerate(head)}
        for r in grid[1:]:
            decision = str(r[col["Decision (MATCH / NEW / IGNORE)"]] or "").strip()
            if not decision:
                continue
            pack = str(r[col["Farmer Pack"]] or "").split(" ", 1)
            records.append({"farmer_product_name": str(r[col["Farmer Product"]] or ""),
                            "pack_size": pack[0] if pack[0] != "?" else "",
                            "unit": pack[1] if len(pack) > 1 else "",
                            "decision": decision,
                            "catalogue_row": str(r[col["Approved catalogue_row"]] or ""), "item_code": ""})
    else:
        with open(path, newline="", encoding="utf-8-sig") as fh:
            records = list(csv.DictReader(fh))
    out = {}
    for rec in records:
        name = (rec.get("farmer_product_name") or "").strip()
        if not name or name.startswith("#"):
            continue
        key = _mapping_key(norm, name, rec.get("pack_size"), rec.get("unit"))
        out[key] = {k: str(v or "").strip() for k, v in rec.items()}
    return out


def _mapping_key(norm: TextNormaliser, name, pack, unit) -> str:
    p = parse_number(pack)
    return " ".join(sorted(norm.tokens(name))) + "|" + (str(clean_number(p)) if p is not None else "") + "|" + norm.basic(unit or "")


def _apply_mapping(rec: dict, catalogue: List[CatalogueItem]) -> Tuple[str, Optional[CatalogueItem], str]:
    decision = rec.get("decision", "").upper() or "MATCH"
    if decision in {"NEW", "IGNORE", "SKIP"}:
        return UNMATCHED, None, f"manual mapping: marked {decision}"
    if rec.get("catalogue_row"):
        hits = [c for c in catalogue if str(c.row) == rec["catalogue_row"].split(".")[0]]
    else:
        hits = [c for c in catalogue if str(c.item_code) == rec.get("item_code")]
    if len(hits) == 1:
        return MATCHED, hits[0], f"manual mapping -> row {hits[0].row}"
    return REVIEW, None, (f"manual mapping points to {len(hits)} catalogue rows "
                          f"(item_code '{rec.get('item_code')}'); give catalogue_row instead")


# --------------------------------------------------------------------------- #
def _packs_to_add(line: FarmerLine, item: CatalogueItem, units: UnitTable, stock_mode: str,
                  warnings: List[str]) -> Optional[float]:
    if line.delivered is None:
        return 0.0
    if stock_mode == "delivered":
        return line.delivered
    pack = line.pack_size
    if pack is None:
        # Infer the pack from the matched catalogue variant (same unit family).
        fam = units.resolve(line.unit)
        sizes = [m for m in item.measures if fam and m.family == fam[0] and m.low == m.high]
        if fam and sizes:
            pack = sizes[0].low / fam[1]
            warnings.append(f"pack size missing - inferred {clean_number(pack)} {line.unit} from catalogue variant")
        else:
            return None
    packs = line.delivered / pack
    packs_r = round(packs, 6)
    if line.pack_count_sheet is not None and abs(line.pack_count_sheet - packs_r) > 1e-6:
        warnings.append(f"sheet 'Count of Pack' {clean_number(line.pack_count_sheet)} differs from "
                        f"Delivered/Pack Size {clean_number(packs_r)}; recomputed value used")
    if not float(packs_r).is_integer():
        whole = math.floor(packs_r)
        warnings.append(f"{clean_number(packs_r)} packs is not a whole number - {whole} added, "
                        f"remainder {clean_number(round(packs_r - whole, 6))} pack not stocked")
        return float(whole)
    return packs_r


def run(products_path: Path, farmer_path: Path, out_dir: Path, cfg: dict,
        mappings_path: Optional[Path] = None, force: bool = False, dry_run: bool = False) -> RunResult:
    started = datetime.now()
    issues: List[Issue] = []
    units = UnitTable(cfg["units"])
    norm = TextNormaliser(cfg["stopwords"], cfg["synonyms"])
    stock_mode = cfg.get("stock_mode", "packs")
    if stock_mode not in {"packs", "delivered"}:
        raise InputError("stock_mode must be 'packs' or 'delivered'")

    products = read_table(products_path, cfg["product_columns"], PRODUCT_REQUIRED, "Product file")
    farmer = read_table(farmer_path, cfg["farmer_columns"], FARMER_REQUIRED, "Farmer extract")
    log.info("Product file: sheet '%s', header row %d, %d rows", products.sheet_name, products.header_row, len(products.rows))
    log.info("Farmer extract: sheet '%s', header row %d, %d rows", farmer.sheet_name, farmer.header_row, len(farmer.rows))
    if stock_mode == "packs" and "pack_size" not in farmer.columns:
        issues.append(Issue("Farmer", "-", "Pack Size", None, "column not found",
                            "packs inferred from catalogue variants where possible"))

    catalogue = build_catalogue(products, units, issues)
    lines, outcomes = build_farmer_lines(farmer, units, norm, cfg, issues)
    matcher = Matcher(catalogue, norm, units, cfg["matching"])
    mappings = load_mappings(mappings_path, norm)

    for line in lines:
        mkey = _mapping_key(norm, line.name, line.pack_size, line.unit)
        if mkey in mappings:
            status, item, reason = _apply_mapping(mappings[mkey], catalogue)
            res = MatchResult(status, item, 1.0, reason, [], method="manual")
        else:
            res = matcher.match(line.name, line.category, line.measure)
        oc = Outcome(line, res.status, res, res.reason, res.item, warnings=list(line.warnings))
        if res.status == MATCHED and line.hold_reasons:
            oc.status = REVIEW
            oc.reason = f"matched to row {res.item.row} but held: " + "; ".join(line.hold_reasons)
            oc.item = None
        outcomes.append(oc)

    # Two farmer lines must never silently write to the same catalogue row.
    claims = defaultdict(list)
    for oc in outcomes:
        if oc.status == MATCHED:
            claims[oc.item.row].append(oc)
    for row, ocs in claims.items():
        if len(ocs) > 1:
            names = ", ".join(f"'{o.line.name}' (row {o.line.row_label})" for o in ocs)
            for o in ocs:
                o.status, o.item = REVIEW, None
                o.reason = f"conflict: {names} all match catalogue row {row}"

    # Compute new values.
    updates: Dict[Tuple[int, int], float] = {}
    col_price, col_mrp, col_stock = (products.columns[f] for f in ("price", "mrp", "stock"))
    v = cfg["validation"]
    for oc in outcomes:
        if oc.status != MATCHED:
            continue
        it, ln = oc.item, oc.line
        packs = _packs_to_add(ln, it, units, stock_mode, oc.warnings)
        if packs is None:
            oc.status, oc.item = REVIEW, None
            oc.reason = f"matched row {it.row} but cannot convert {clean_number(ln.delivered)} {ln.unit} into packs (pack size unknown)"
            continue
        oc.packs_added = packs
        oc.new_price = ln.sale_price if ln.sale_price is not None else it.price
        oc.new_mrp = ln.mrp if ln.mrp is not None else it.mrp
        oc.new_stock = (it.stock or 0) + packs
        if it.stock is None:
            oc.warnings.append("existing stock blank - treated as 0")
        if oc.new_price is not None and it.price:
            pct = (oc.new_price - it.price) / it.price * 100
            if abs(pct) >= v.get("price_change_warning_pct", 40):
                oc.warnings.append(f"large price change {pct:+.0f}% ({clean_number(it.price)} -> {clean_number(oc.new_price)})")
        if v.get("warn_if_sale_below_cost", True) and ln.cost is not None and oc.new_price is not None:
            pack = ln.pack_size or 1
            if oc.new_price < ln.cost * pack:
                oc.warnings.append(f"sale price {clean_number(oc.new_price)} below cost {clean_number(ln.cost * pack)} per pack")
        if oc.new_price is not None and oc.new_price != it.price:
            updates[(it.row, col_price)] = oc.new_price
        if oc.new_mrp is not None and oc.new_mrp != it.mrp:
            updates[(it.row, col_mrp)] = oc.new_mrp
        if packs:
            updates[(it.row, col_stock)] = oc.new_stock

    # Protect against applying the same extract twice to an already-updated catalogue.
    ledger_path = out_dir / "processed_extracts.json"
    farmer_hash, product_hash = sha256(farmer_path), sha256(products_path)
    ledger = json.loads(ledger_path.read_text()) if ledger_path.exists() else []
    hit = any(e["farmer_sha256"] == farmer_hash and e["output_sha256"] == product_hash for e in ledger)
    if hit and not force:
        raise InputError("This farmer extract has ALREADY been applied to this product file (it is the output "
                         "of an earlier run). Re-applying would double-count stock. Use --force to override.")

    out_path, engine, integrity = None, "dry-run", {"status": "not run (dry run)"}
    if not dry_run:
        out_dir.mkdir(parents=True, exist_ok=True)
        ext = ".csv" if products.fmt == "csv" else ".xlsx"
        out_path = out_dir / f"{products_path.stem} - Updated{ext}"
        engine = write_updates(products, updates, out_path)
        integrity = verify_integrity(products, out_path, updates, engine)
        ledger.append({"run_at": started.isoformat(timespec="seconds"), "farmer_file": farmer_path.name,
                       "farmer_sha256": farmer_hash, "product_file": products_path.name,
                       "product_sha256": product_hash, "output_file": out_path.name,
                       "output_sha256": sha256(out_path)})
        ledger_path.write_text(json.dumps(ledger, indent=2))

    settings = {"stock_mode": stock_mode,
                **{f"matching.{k}": (f"{len(v)} words (see config)" if isinstance(v, list) and len(v) > 5 else v)
                   for k, v in cfg["matching"].items()},
                "mappings_file": mappings_path.name if mappings_path else "(none)",
                "farmer_sha256": farmer_hash[:16], "product_sha256": product_hash[:16]}
    return RunResult(outcomes, issues, products, farmer, catalogue, updates, out_path, engine,
                     integrity, settings, started, hit)


# --------------------------------------------------------------------------- #
def verify_integrity(products: Table, out_path: Path, updates, engine: str) -> Dict[str, object]:
    """Re-open both workbooks and prove that ONLY the intended cells changed."""
    if products.fmt != "xlsx":
        return {"status": "skipped (non-xlsx input)"}
    import openpyxl
    import warnings

    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        with open(products.path, "rb") as fa, open(out_path, "rb") as fb:
            a, b = openpyxl.load_workbook(fa), openpyxl.load_workbook(fb)
    diffs = []
    for ws_a in a.worksheets:
        ws_b = b[ws_a.title]
        max_r, max_c = max(ws_a.max_row, ws_b.max_row), max(ws_a.max_column, ws_b.max_column)
        for r in range(1, max_r + 1):
            for c in range(1, max_c + 1):
                va, vb = ws_a.cell(r, c).value, ws_b.cell(r, c).value
                if va != vb:
                    diffs.append((ws_a.title, r, c, va, vb))
    expected = {(products.sheet_name, r, c) for (r, c) in updates}
    actual = {(s, r, c) for s, r, c, _, _ in diffs}
    wrong_vals = [d for d in diffs if (d[0], d[1], d[2]) in expected and d[4] != clean_number(updates[(d[1], d[2])])
                  and d[4] != updates[(d[1], d[2])]]
    hidden_a = sum(1 for d in a[products.sheet_name].row_dimensions.values() if d.hidden)
    hidden_b = sum(1 for d in b[products.sheet_name].row_dimensions.values() if d.hidden)
    same_parts = None
    if engine == "xml-patch":
        with zipfile.ZipFile(products.path) as za, zipfile.ZipFile(out_path) as zb:
            names_a, names_b = za.namelist(), zb.namelist()
            changed = [n for n in names_a if n in names_b and za.read(n) != zb.read(n)]
            same_parts = (names_a == names_b, changed)
    ok = actual == expected and not wrong_vals and hidden_a == hidden_b
    return {
        "status": "PASSED" if ok else "FAILED",
        "cells_changed": len(actual),
        "cells_expected": len(expected),
        "unexpected_changes": sorted(actual - expected)[:20],
        "missing_changes": sorted(expected - actual)[:20],
        "hidden_rows_before_after": (hidden_a, hidden_b),
        "package_parts_changed": same_parts[1] if same_parts else "n/a",
    }
