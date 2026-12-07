# Product Catalogue Updater

**Author:** Sai Pranav

Updates the **Product Excel** from the **Farmer Extract Excel** automatically:

| Field | Rule |
|---|---|
| Sale Price (`price`) | overwritten with the farmer's *Sale Price* |
| MRP (`mrp_price`) | overwritten with the farmer's *MRP* |
| Stock (`stock`) | existing stock **+** delivered quantity (converted to catalogue packs, see below) |
| Every other field | left untouched, down to the byte |

It matches products even when the names are spelled, worded or ordered differently. It chooses the right pack variant, sends ambiguous rows to manual review, reports products that are not in the catalogue, and records every data problem it finds.

---

## 1. Results for the supplied files

| # | Farmer product | Result | Catalogue row (Excel) | Change applied |
|---|---|---|---|---|
| 1 | Cauliflower, 1 pc | **Unmatched**: not in catalogue | – | none ("Banana Flower" is *not* accepted as a match) |
| 2 | Palak | **Updated** | 89 · Palak / Spinach – Natural | stock 990 → **1035** (prices already 29 / 30) |
| 3 | Yellow Capsicum (0.25 kg pack) | **Updated** | 517 · Yellow Capsicum **250 gm** | price 69 → **55**, MRP 70 → **55**, stock 0 → **8** |
| 4 | Lettuce Green | **Unmatched** | – | none |
| 5 | Mint Leaves | **Unmatched** | – | none ("Rosemary/Mango *Leaves*" is not accepted) |
| 6 | Raw Banana | **Updated** | 527 · Raw Banana (For Curry) | price 25 → **21**, stock 1 → **5** |
| 7 | Papaya (1 kg) | **Updated** | 522 · Papaya "950 – 1050 gm" | stock 3 → **8** |
| 8 | Beetroot Ooty | **Unmatched** | – | none (the only "beetroot" item is a *Kanji drink* sold in ml) |
| 9 | Rose Apple (0.25 kg pack) | **Manual review** | candidates 68 / 69 / 77 | none: the catalogue only has 500 gm and 1 kg variants |

**7 cells changed in total.** The integrity check confirms that no other cell changed, the 792 hidden (filtered) rows and the "Veggies & Fruits" filter are kept, and only one internal part of the workbook (the sheet data) differs.

Why each tricky row was decided this way:
- **Yellow Capsicum** has two variants (250 gm and 500 gm). The farmer's *Pack Size 0.25 kg* selects the 250 gm SKU. The new price of 55 also fits that pack, since its cost is ₹150/kg × 0.25 = ₹37.5.
- **Papaya** is a "1 Piece" SKU in the catalogue but "1 kg" in the extract. The variant name "950 – 1050 gm" is read as a weight range, so the two match.
- **Rose Apple** is held because the farmer's 250 gm pack has no matching variant. The farmer's price is ₹45 per 250 gm (₹180/kg), while the catalogue's 500 gm pack is ₹290/kg. Writing ₹45 onto either variant would misprice it. "Water Apple 500 gm" happens to have exactly the farmer's prices (45/50), so a person has to decide. The report lists all three candidates with per-kg prices.

## 2. Deliverables

| Path | What it is |
|---|---|
| `output/Product Details XL - Updated.xlsx` | **Updated Product Excel** (the original file is never modified) |
| `output/Update Report.xlsx` | Report with sheets: Summary · Updated Products (old → new) · Manual Review · Unmatched Products · Data Quality · Match Audit |
| `output/run.log` | Log of the run |
| `output/processed_extracts.json` | Ledger that blocks applying the same extract twice |
| `catalog_updater/` | Source code (Python) |
| `config/default_config.json` | All business rules: thresholds, column-name variants, synonyms, units |
| `config/manual_mappings.csv` | Reviewer decisions that are reused on every later run |
| `tests/` | 62 automated tests |

## 3. How to run

Requires Python 3.9 or newer.

```bash
# one-time setup
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt          # Windows: .venv\Scripts\pip install -r requirements.txt

# run (finds the *product* and *farmer* files in the current folder)
.venv/bin/python -m catalog_updater

# or with explicit paths / options
.venv/bin/python -m catalog_updater --products "Product Details XL.xls" --farmer "Farmer Extract XL.xls" --out output
```

`./run.sh` (macOS/Linux) and `run.bat` (Windows) do the setup and the run in one step.

| Option | Purpose |
|---|---|
| `--dry-run` | match and write the report only; the catalogue is not written |
| `--stock-mode delivered` | add the raw Delivered Qty instead of packs |
| `--mappings FILE` | apply reviewer decisions (a CSV, or the reviewed `Update Report.xlsx`) |
| `--config FILE` | JSON that overrides any setting in `config/default_config.json` |
| `--force` | allow re-applying an extract that was already applied |

**Manual-review loop.** In `Update Report.xlsx → Manual Review`, set *Decision* to MATCH, NEW or IGNORE and, for MATCH, fill *Approved catalogue_row*. Then re-run with `--mappings "output/Update Report.xlsx"`. For decisions that should apply every week, add a line to `config/manual_mappings.csv`; that file is loaded automatically.

**Tests:** `.venv/bin/python -m pytest`

## 4. Approach

```
read & validate ──► match product ──► choose variant ──► compute updates ──► write only changed cells ──► verify ──► report
```

**Reading.**
- The file format is detected from the file's content, not its extension (both supplied ".xls" files are really .xlsx).
- `.xlsx`, legacy binary `.xls` and `.csv` are all supported.
- The header row is found automatically, even when it is not row 1, by matching configurable column-name variants ("Delivered Qnty", "Qty Delivered", "Delivered Quantity" and so on).

**Name matching (stage 1: which product).**
1. *Normalisation.* Lower-case the name; remove punctuation, quantities ("1 pc", "1kg") and filler words ("Natural", "Organic", "Fresh", "bunch").
2. *Synonyms.* Regional names are mapped to one word: Palak→Spinach, Shimla Mirch→Capsicum, Papita→Papaya, Lauki↔Bottle Gourd, Chikoo→Sapota, Suran→Elephant Foot Yam, and so on.
3. *Aliases.* Catalogue names are split into their alternative names: "Palak / Spinach", "Rose Apple/Panneer", "Raw Banana (For Curry)". Text in brackets counts less, because it is often an ingredient or origin ("Kanji Drink (Beetroot)").
4. *Scoring.* Each word is weighted by how rare it is in the catalogue (IDF), and recall and precision are combined into an F1 score. A distinctive word such as "mint" or "capsicum" therefore counts far more than "leaves", "green" or "apple". This is why "Mint Leaves" does **not** match "Mango Leaves".
5. *Tolerance.* Word order is ignored. Spelling mistakes are tolerated per word ("Yelow Capsicm" scores 0.92). A whole-string check catches joined words ("YellowCapsicum").
6. *Context.* A small bonus for the same sub-category or the catalogue's active category, and a penalty for "Not Used" items, break near-ties.

**Variant matching (stage 2: which pack).** The farmer's *Pack Size + Unit* (0.25 kg) is turned into a measure (250 g). It is compared with each variant's `quantity/unit` and with ranges written in the variant name ("450-550 gm", "950 - 1050 gm"), with ±10% tolerance. Units are grouped into families (weight, volume, piece, bundle, punnet), so kg and gm are compared correctly.

**Decision.**

| Situation | Outcome |
|---|---|
| Name score ≥ 0.85, a clear winner, and exactly one pack-compatible variant | **MATCHED**: applied automatically |
| Two products within 0.08 of each other (e.g. "Capsicum": red or yellow?) | **REVIEW** |
| Name score between 0.60 and 0.85 | **REVIEW** |
| Product found but no variant or several variants fit the pack | **REVIEW** |
| Name score < 0.60, or the only look-alike is sold in another unit type | **UNMATCHED**: new product |

Two farmer rows are never allowed to write to the same catalogue row; a conflict goes to review.

**Stock: why packs.** Catalogue stock is counted per SKU (a 250 gm capsicum pack is one unit of stock). The extract's own *Count of Pack* column is `Delivered ÷ Pack Size`. So 2 kg of capsicum delivered = **8** packs of 250 gm, not 2. For pack size 1 the two numbers are the same. The tool recomputes this value, checks it against the sheet's cached formula result, and flags any mismatch. `--stock-mode delivered` switches to adding the raw quantity.

**Writing.** Instead of re-saving the workbook with a library, which silently drops formatting, filters and metadata, the tool edits only the changed cells inside the worksheet XML and copies every other part of the file as-is. Afterwards it re-opens both files and compares **every cell** (the result appears in the Summary as *Integrity check: PASSED*). Legacy `.xls` and `.csv` inputs use a fallback writer.

## 5. Missing values and data inconsistencies

| Situation | Handling |
|---|---|
| Sale Price or MRP missing | existing value kept; the other fields are still updated |
| Delivered quantity missing | stock unchanged; prices still updated |
| Sale Price > MRP, or negative numbers | row held for **review**, nothing applied |
| Text numbers (`"₹55"`, `" 45 "`, `"1,200"`, `"NA"`) | parsed, or treated as missing |
| Pack size missing | 1 for piece/bundle units; otherwise inferred from the matched variant |
| Fractional packs (1.6 kg ÷ 0.35 kg) | whole packs added, remainder reported |
| Same product listed twice | deliveries added together; conflicting prices go to review |
| Blank product name | row skipped and reported |
| Delivered > ordered, price change ≥ 40%, sale below cost | applied with a warning |
| Catalogue: duplicate product_id/item_code, price > MRP, odd units ("250gm"), blank brand | reported in *Data Quality*; updates are addressed by Excel row, so duplicate IDs cannot cause a wrong update |
| Missing required column / unreadable file | clear error message, nothing written |
| Same extract applied twice to an updated file | refused (hash ledger) unless `--force` |

## 6. Reusability

- No hard-coded file names, columns, thresholds or synonyms: everything is in `config/default_config.json`.
- New column spellings, units, synonyms or regional names are config changes, not code changes.
- Reviewer decisions are kept (`manual_mappings.csv`), so each product needs to be reviewed only once.
- A weekly run is one command. The inputs are never modified, the outputs are reproducible, and the exit code is non-zero on failure, so it can be scheduled.

## 7. Tools

Python 3 · **rapidfuzz** (fast fuzzy string similarity) · **openpyxl** (reading .xlsx and writing the report) · **xlrd** (legacy .xls) · **pytest**. No paid or online services are used, so data never leaves the machine.

## 8. Tests (62, all passing)

- The 9 assignment rows, each with its expected status and catalogue row.
- 16 name variants that must match (typos, word order, joined words, Hindi synonyms, upper case, other pack sizes).
- 5 ambiguous names that must go to review.
- 6 look-alike new products that must never be auto-matched.
- End-to-end checks:
  - exactly the expected 7 cells change and the workbook is otherwise byte-identical;
  - the inputs are never modified;
  - the double-apply guard works;
  - the review → re-run loop applies a reviewer's decision;
  - a deliberately messy extract (header on row 3, renamed columns, "₹55", typos, duplicates, SP > MRP, blank name, missing values);
  - CSV input;
  - a missing required column.

## Project layout

```
catalog_updater/
  cli.py          command line, auto-discovery of inputs, logging
  pipeline.py     validation, duplicate merge, update rules, ledger, integrity check
  matcher.py      two-stage product + variant matching
  normalize.py    text / number / unit normalisation
  excel_io.py     format sniffing, header detection, cell-level XML patch writer
  report.py       Update Report workbook
config/           default_config.json, manual_mappings.csv
tests/            test_matching.py, test_end_to_end.py
```
