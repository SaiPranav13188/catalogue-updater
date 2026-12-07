"""Unit tests: normalisation, parsing and matching accuracy on the real catalogue."""
from pathlib import Path

import pytest

from catalog_updater.excel_io import read_table
from catalog_updater.matcher import MATCHED, REVIEW, UNMATCHED, Matcher
from catalog_updater.normalize import TextNormaliser, UnitTable, parse_number
from catalog_updater.pipeline import PRODUCT_REQUIRED, build_catalogue, load_config

ROOT = Path(__file__).resolve().parent.parent
PRODUCTS = ROOT / "Product Details XL.xls"


@pytest.fixture(scope="module")
def env():
    cfg = load_config(None)
    units = UnitTable(cfg["units"])
    norm = TextNormaliser(cfg["stopwords"], cfg["synonyms"])
    table = read_table(PRODUCTS, cfg["product_columns"], PRODUCT_REQUIRED, "Product file")
    catalogue = build_catalogue(table, units, [])
    return cfg, units, norm, Matcher(catalogue, norm, units, cfg["matching"])


# ----------------------------------------------------------------- parsing
@pytest.mark.parametrize("raw,expected", [
    (55, 55.0), ("55", 55.0), (" ₹55.00 ", 55.0), ("1,200", 1200.0), ("55/-", 55.0),
    ("2 kg", 2.0), ("0,25", 0.25), ("Rs. 29", 29.0), (None, None), ("", None), ("NA", None),
    ("-", None), ("#N/A", None), ("abc", None), (float("nan"), None),
])
def test_parse_number(raw, expected):
    assert parse_number(raw) == expected


def test_units_and_ranges(env):
    _, units, _, _ = env
    assert units.measure(0.25, "kg").low == 250
    assert units.measure(250, "gm").low == 250
    assert units.measure(250, "250gm").low == 250          # malformed unit in catalogue row 795
    m = units.measure_from_text("950 - 1050 gm")
    assert (m.family, m.low, m.high) == ("weight_g", 950, 1050)
    assert units.measure(1, "Bundle").family == "bundle"


def test_normalisation(env):
    _, _, norm, _ = env
    assert norm.tokens("Cauliflower, 1 pc") == ["cauliflower"]
    assert norm.tokens("Palak / Spinach - Natural") == ["spinach"]
    assert norm.tokens("Shimla Mirch (Yellow)") == ["capsicum", "yellow"]
    assert norm.tokens("Papaya 1kg") == ["papaya"]
    aliases = [a for a, _ in norm.aliases("Rose Apple/Panneer - Natural")]
    assert ["rose", "apple"] in aliases and ["panneer"] in aliases


# ------------------------------------------------- the assignment's 9 rows
ASSIGNMENT_EXPECTED = [
    # name, category, pack, unit, status, expected catalogue row
    ("Cauliflower, 1 pc", "Vegetables", 1, "Piece", UNMATCHED, None),
    ("Palak", "Leafy Vegetables", 1, "Bundle", MATCHED, 89),
    ("Yellow Capsicum", "Vegetables", 0.25, "kg", MATCHED, 517),   # 250 gm variant, NOT the 500 gm row 518
    ("Lettuce Green", "Salads", 1, "Bundle", UNMATCHED, None),
    ("Mint Leaves", "Leafy Vegetables", 1, "Bundle", UNMATCHED, None),
    ("Raw Banana", "Vegetables", 1, "Piece", MATCHED, 527),
    ("Papaya", "Fruits", 1, "kg", MATCHED, 522),                   # catalogue: 1 Piece '950 - 1050 gm'
    ("Beetroot Ooty", "Vegetables", 0.5, "kg", UNMATCHED, None),   # only a beetroot *drink* exists
    ("Rose Apple", "Fruits", 0.25, "kg", REVIEW, None),            # no 250 gm variant -> human decides
]


@pytest.mark.parametrize("name,cat,pack,unit,status,row", ASSIGNMENT_EXPECTED)
def test_assignment_rows(env, name, cat, pack, unit, status, row):
    _, units, _, matcher = env
    res = matcher.match(name, cat, units.measure(pack, unit))
    assert res.status == status, res.reason
    assert (res.item.row if res.item else None) == row


# --------------------------- robustness: spelling, wording, order, synonyms
VARIANTS_SHOULD_MATCH = [
    ("Capsicum Yellow", 0.25, "kg", 517),          # word order
    ("Yelow Capsicm", 0.25, "kg", 517),            # spelling mistakes
    ("YellowCapsicum", 0.25, "kg", 517),           # glued words
    ("Shimla Mirch Yellow", 250, "gm", 517),       # Hindi synonym + grams
    ("YELLOW CAPSICUM - NATURAL", 0.25, "kg", 517),
    ("Yellow Capsicum", 0.5, "kg", 518),           # other pack size -> other variant
    ("Spinach (Palak)", 1, "Bundle", 89),
    ("PALAK  bunch", 1, "Bundle", 89),
    ("Spinach", 1, "Bundle", 89),
    ("Banana Raw", 1, "Piece", 527),
    ("Raw Banana for curry", 1, "Piece", 527),
    ("Papita", 1, "kg", 522),
    ("Rose Apple", 0.5, "kg", 68),
    ("Rose-Apple", 1, "kg", 69),
    ("Chikoo", 1, "kg", None),
    ("Malabar Spinach", 1, "Bundle", None),
]


@pytest.mark.parametrize("name,pack,unit,row", VARIANTS_SHOULD_MATCH)
def test_variants_match(env, name, pack, unit, row):
    _, units, _, matcher = env
    res = matcher.match(name, "", units.measure(pack, unit))
    assert res.status == MATCHED, res.reason
    if row is not None:
        assert res.item.row == row


@pytest.mark.parametrize("name,pack,unit", [
    ("Capsicum", 0.25, "kg"),        # red or yellow?
    ("Cucumber", 0.5, "kg"),         # snack or sambhar cucumber?
    ("Mushroom", 0.2, "kg"),         # milky or oyster?
    ("Guava", 0.5, "kg"),            # Safeda has no 500 gm; Thai Guava is another product
    ("Lauki", 1, "Piece"),           # 3 bottle-gourd products: Long / Desi-Native / Desi
])
def test_ambiguous_goes_to_review(env, name, pack, unit):
    _, units, _, matcher = env
    assert matcher.match(name, "", units.measure(pack, unit)).status == REVIEW


@pytest.mark.parametrize("name,pack,unit", [
    ("Dragon Fruit", 1, "Piece"), ("Green Peas", 0.5, "kg"), ("Curry Leaves", 1, "Bundle"),
    ("Beetroot", 0.5, "kg"), ("Coriander", 1, "Bundle"), ("Mint", 1, "Bundle"),
])
def test_new_products_not_forced(env, name, pack, unit):
    """Look-alike names must never be auto-matched (Banana *Flower*, Kanji *Beetroot* drink...)."""
    _, units, _, matcher = env
    assert matcher.match(name, "", units.measure(pack, unit)).status != MATCHED
