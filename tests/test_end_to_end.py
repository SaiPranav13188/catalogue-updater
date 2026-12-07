"""End-to-end tests on the real files plus deliberately messy inputs."""
import csv
import zipfile
from pathlib import Path

import openpyxl
import pytest

from catalog_updater.cli import main
from catalog_updater.excel_io import InputError
from catalog_updater.pipeline import load_config, run

ROOT = Path(__file__).resolve().parent.parent
PRODUCTS = ROOT / "Product Details XL.xls"
FARMER = ROOT / "Farmer Extract XL.xls"

# (row, column letter) -> expected value after the update
EXPECTED_CHANGES = {
    (89, "G"): 1035,   # Palak stock 990 + 45
    (517, "E"): 55,    # Yellow Capsicum 250 gm price 69 -> 55
    (517, "F"): 55,    # MRP 70 -> 55
    (517, "G"): 8,     # stock 0 + (2 kg / 0.25 kg = 8 packs)
    (522, "G"): 8,     # Papaya stock 3 + 5
    (527, "E"): 21,    # Raw Banana price 25 -> 21
    (527, "G"): 5,     # stock 1 + 4
}


def _cells(path):
    with open(path, "rb") as fh:
        ws = openpyxl.load_workbook(fh).active
    return {(c.row, c.column_letter): c.value for row in ws.iter_rows() for c in row}


def test_real_files_exact_changes(tmp_path):
    res = run(PRODUCTS, FARMER, tmp_path, load_config(None))
    before, after = _cells(PRODUCTS), _cells(res.output_path)
    changed = {k: after[k] for k in after if before.get(k) != after[k]}
    assert changed == EXPECTED_CHANGES
    assert res.integrity["status"] == "PASSED"
    status = {o.line.name: o.status for o in res.outcomes}
    assert status == {"Cauliflower, 1 pc": "UNMATCHED", "Palak": "MATCHED", "Yellow Capsicum": "MATCHED",
                      "Lettuce Green": "UNMATCHED", "Mint Leaves": "UNMATCHED", "Raw Banana": "MATCHED",
                      "Papaya": "MATCHED", "Beetroot Ooty": "UNMATCHED", "Rose Apple": "REVIEW"}


def test_everything_else_byte_identical(tmp_path):
    res = run(PRODUCTS, FARMER, tmp_path, load_config(None))
    with zipfile.ZipFile(PRODUCTS) as a, zipfile.ZipFile(res.output_path) as b:
        assert a.namelist() == b.namelist()
        assert [n for n in a.namelist() if a.read(n) != b.read(n)] == ["xl/worksheets/sheet1.xml"]
        xml = b.read("xl/worksheets/sheet1.xml").decode()
    assert xml.count('hidden="1"') == 792 and "<autoFilter" in xml


def test_stock_mode_delivered(tmp_path):
    cfg = load_config(None)
    cfg["stock_mode"] = "delivered"
    res = run(PRODUCTS, FARMER, tmp_path, cfg)
    assert _cells(res.output_path)[(517, "G")] == 2


def test_inputs_not_modified(tmp_path):
    before = (PRODUCTS.read_bytes(), FARMER.read_bytes())
    run(PRODUCTS, FARMER, tmp_path, load_config(None))
    assert (PRODUCTS.read_bytes(), FARMER.read_bytes()) == before


def test_refuses_to_apply_same_extract_twice(tmp_path):
    first = run(PRODUCTS, FARMER, tmp_path, load_config(None))
    with pytest.raises(InputError, match="ALREADY been applied"):
        run(first.output_path, FARMER, tmp_path, load_config(None))


def test_review_decision_round_trip(tmp_path):
    """Reviewer approves Rose Apple in the report; the re-run applies it (no code changes)."""
    assert main(["--products", str(PRODUCTS), "--farmer", str(FARMER), "--out", str(tmp_path)]) == 0
    report = tmp_path / "Update Report.xlsx"
    wb = openpyxl.load_workbook(report)
    ws = wb["Manual Review"]
    head = [c.value for c in ws[1]]
    ws.cell(2, head.index("Decision (MATCH / NEW / IGNORE)") + 1, "MATCH")
    ws.cell(2, head.index("Approved catalogue_row") + 1, 68)        # Rose Apple 500 gm row
    wb.save(report)
    out2 = tmp_path / "rerun"
    assert main(["--products", str(PRODUCTS), "--farmer", str(FARMER), "--out", str(out2),
                 "--mappings", str(report)]) == 0
    after = _cells(out2 / "Product Details XL - Updated.xlsx")
    assert (after[(68, "E")], after[(68, "F")], after[(68, "G")]) == (45, 50, 8)


def _write_messy_extract(path: Path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Delivery"
    ws.append(["Weekly farmer delivery"])                 # title row: header is NOT on row 1
    ws.append([])
    ws.append(["Item Name", "Category", "Qty Ordered", "Qty Delivered", "UOM", "Cost", "Pack Size",
               "Selling Price", "M.R.P."])
    rows = [
        ["  yelow capsicm ", "Vegetables", 2, "2", "KG", 150, "0.25", "₹55", "55"],   # typo + text numbers
        ["Spinach (Palak)", "Leafy", 50, 20, "bundle", 25, None, 29, 30],                  # pack size missing
        ["Spinach (Palak)", "Leafy", 10, 25, "bundle", 25, None, 29, 30],                  # duplicate row -> merged
        ["Raw Banana", "Vegetables", 5, None, "Piece", 16, 1, 21, 25],                     # delivered missing
        ["Papaya", "Fruits", 5, 5, "kg", 45, 1, 60, 55],                                   # SP > MRP -> held
        [None, "Fruits", 1, 1, "kg", 1, 1, 1, 1],                                          # blank name -> invalid
        ["Dragon Fruit", "Fruits", 3, 3, "Piece", 80, 1, 120, 130],                        # new product
        ["Broccoli", "Vegetables", 1, 1.6, "kg", 100, 0.35, "NA", 70],                     # SP missing, 4.57 packs
    ]
    for r in rows:
        ws.append(r)
    wb.save(path)


def test_messy_extract(tmp_path):
    messy = tmp_path / "messy farmer.xlsx"
    _write_messy_extract(messy)
    res = run(PRODUCTS, messy, tmp_path / "out", load_config(None))
    by_name = {o.line.name.strip(): o for o in res.outcomes}
    after = _cells(res.output_path)

    cap = by_name["yelow capsicm"]
    assert cap.status == "MATCHED" and cap.item.row == 517 and cap.packs_added == 8
    spinach = by_name["Spinach (Palak)"]
    assert spinach.status == "MATCHED" and spinach.packs_added == 45 and len(spinach.line.rows) == 2
    banana = by_name["Raw Banana"]
    assert banana.status == "MATCHED" and banana.packs_added == 0 and after[(527, "E")] == 21
    assert after[(527, "G")] == 1                                    # stock untouched
    assert by_name["Papaya"].status == "REVIEW" and "Sale Price 60 > MRP 55" in by_name["Papaya"].reason
    assert after[(522, "E")] == 55                                   # held row not applied
    assert by_name["Dragon Fruit"].status == "UNMATCHED"
    assert any(o.status == "INVALID" for o in res.outcomes)
    broc = by_name["Broccoli"]
    assert broc.status == "MATCHED" and broc.packs_added == 4         # 1.6 / 0.35 = 4.57 -> 4 whole packs
    assert after[(broc.item.row, "E")] == 65 and after[(broc.item.row, "F")] == 70   # SP kept, MRP updated
    assert any("not a whole number" in w for w in broc.warnings)
    assert res.integrity["status"] == "PASSED"


def test_csv_extract(tmp_path):
    p = tmp_path / "farmer.csv"
    with open(p, "w", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["Product name", "Delivered Qnty", "Unit", "Pack Size", "Sale Price", "MRP"])
        w.writerow(["Palak", 10, "Bundle", 1, 28, 30])
    res = run(PRODUCTS, p, tmp_path / "out", load_config(None))
    assert _cells(res.output_path)[(89, "G")] == 1000


def test_missing_required_column(tmp_path):
    p = tmp_path / "bad.xlsx"
    wb = openpyxl.Workbook()
    wb.active.append(["Product name", "Sale Price", "MRP"])
    wb.active.append(["Palak", 29, 30])
    wb.save(p)
    with pytest.raises(InputError, match="delivered_qty"):
        run(PRODUCTS, p, tmp_path / "out", load_config(None))
