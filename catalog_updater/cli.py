"""Command-line entry point.

    python -m catalog_updater                       # auto-detects the two files in the current folder
    python -m catalog_updater --products P.xlsx --farmer F.xlsx --out output
"""
from __future__ import annotations

import argparse
import logging
import sys
from pathlib import Path
from typing import List, Optional

from .excel_io import InputError
from .pipeline import load_config, run

log = logging.getLogger("catalog_updater")
SPREADSHEET_EXT = {".xlsx", ".xlsm", ".xls", ".csv"}


def _discover(folder: Path, keywords: List[str]) -> Optional[Path]:
    hits = [p for p in sorted(folder.iterdir())
            if p.suffix.lower() in SPREADSHEET_EXT and not p.name.startswith(("~$", "."))
            and "updated" not in p.name.lower() and "report" not in p.name.lower()
            and any(k in p.name.lower() for k in keywords)]
    if len(hits) > 1:
        raise InputError(f"Several files look like {keywords[0]} files ({', '.join(h.name for h in hits)}); "
                         f"pass the one to use explicitly.")
    return hits[0] if hits else None


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(prog="catalog_updater",
                                 description="Update the product catalogue from a farmer extract.")
    ap.add_argument("--products", type=Path, help="Product catalogue workbook (default: auto-detect '*product*')")
    ap.add_argument("--farmer", type=Path, help="Farmer extract workbook (default: auto-detect '*farmer*')")
    ap.add_argument("--out", type=Path, default=Path("output"), help="Output folder (default: ./output)")
    ap.add_argument("--config", type=Path, help="JSON file overriding config/default_config.json")
    ap.add_argument("--mappings", type=Path,
                    help="Manual decisions: config/manual_mappings.csv or a reviewed 'Update Report.xlsx'")
    ap.add_argument("--stock-mode", choices=["packs", "delivered"],
                    help="packs = Delivered/Pack Size (default); delivered = raw Delivered Qty")
    ap.add_argument("--dry-run", action="store_true", help="Match and report only; do not write the updated file")
    ap.add_argument("--force", action="store_true", help="Allow re-applying an extract already applied")
    ap.add_argument("-v", "--verbose", action="store_true")
    args = ap.parse_args(argv)

    args.out.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(level=logging.DEBUG if args.verbose else logging.INFO,
                        format="%(asctime)s %(levelname)-7s %(message)s", datefmt="%H:%M:%S",
                        handlers=[logging.StreamHandler(sys.stdout),
                                  logging.FileHandler(args.out / "run.log", mode="w", encoding="utf-8")])
    try:
        cwd = Path.cwd()
        products = args.products or _discover(cwd, ["product", "catalog"])
        farmer = args.farmer or _discover(cwd, ["farmer", "extract", "delivery", "supplier"])
        if not products or not farmer:
            raise InputError("Could not find the input files; pass --products and --farmer.")
        cfg = load_config(args.config)
        if args.stock_mode:
            cfg["stock_mode"] = args.stock_mode
        mappings = args.mappings
        default_map = Path(__file__).resolve().parent.parent / "config" / "manual_mappings.csv"
        if mappings is None and default_map.exists():
            mappings = default_map

        log.info("Products: %s", products.name)
        log.info("Farmer  : %s", farmer.name)
        res = run(products, farmer, args.out, cfg, mappings, force=args.force, dry_run=args.dry_run)

        from .report import write_report  # imported late: keeps CLI start-up light
        report_path = args.out / "Update Report.xlsx"
        write_report(res, report_path)

        for o in res.outcomes:
            target = f"-> row {o.item.row}: {o.item.display}" if o.item else ""
            log.info("  %-9s %-22s %s", o.status, o.line.name[:22], target or o.reason[:90])
        counts = {s: sum(o.status == s for o in res.outcomes) for s in ("MATCHED", "REVIEW", "UNMATCHED", "INVALID")}
        log.info("Updated %d | Review %d | Unmatched %d | Invalid %d | cells changed %d",
                 counts["MATCHED"], counts["REVIEW"], counts["UNMATCHED"], counts["INVALID"], len(res.updates))
        log.info("Integrity check: %s", res.integrity.get("status"))
        if res.output_path:
            log.info("Updated catalogue: %s", res.output_path)
        log.info("Report           : %s", report_path)
        return 0 if res.integrity.get("status") in ("PASSED", "not run (dry run)", "skipped (non-xlsx input)") else 2
    except InputError as exc:
        log.error("%s", exc)
        return 1


if __name__ == "__main__":
    sys.exit(main())
