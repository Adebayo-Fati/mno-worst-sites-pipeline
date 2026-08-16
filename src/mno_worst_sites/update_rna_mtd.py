"""Maintain a fast RNA MTD cache for the Generic MNO worst-sites reports.

The shared tracker (`data/shared/rna/*.xlsb` in this repo's local convention;
in the original production setup this synced from a shared network-wide
tracker location outside the project — see the README) only keeps a rolling
window of the newest few days, while the reports need month-to-date RNA
values. Older versions of this script appended new days into the local MTD
`.xlsb` through Excel COM; that preserved the workbook but made the daily run
wait several minutes whenever a new day arrived.

This version keeps the same data integrity rules but moves automation onto a
cache file:

  * `data/input/rna/rna_mtd_cache.csv` is keyed by `(Site ID, Cell ID)`.
  * The cache is seeded from the local MTD workbook when it does not exist.
  * Future runs append missing current-month day(s) from the shared source
    tracker into the cache, leaving unmatched local rows blank.
  * Source rows not already present in the local tracker/cache are reported but
    not added, preserving the original row-scope policy.
  * On month rollover, stale month date columns are dropped from the cache and
    the new month starts from source/local current-month days.

The local workbook remains available for human review, but report correctness no
longer depends on slow Excel COM writes. The reports read this cache first and
fall back to the local workbook only if the cache is missing.
"""

from __future__ import annotations

import argparse
import csv
import sys
from datetime import date, timedelta
from pathlib import Path

import yaml
from pyxlsb import open_workbook as open_xlsb

# repo root: src/mno_worst_sites/update_rna_mtd.py -> parents[2]
PROJECT_ROOT = Path(__file__).resolve().parents[2]
EXCEL_EPOCH = date(1899, 12, 30)
EXCEL_SERIAL_MIN = 40000
CACHE_NAME = "rna_mtd_cache.csv"
META_COLUMNS = ["Site ID", "Cell ID", "TowerCo"]


def resolve(rel_path: str) -> Path:
    return (PROJECT_ROOT / rel_path).resolve()


def load_config(config_path: str = "config/config.yaml") -> dict:
    path = Path(config_path)
    if not path.is_absolute():
        path = PROJECT_ROOT / path
    with open(path, encoding="utf-8") as fh:
        return yaml.safe_load(fh)


def newest_file(folder: Path, pattern: str) -> Path:
    files = [f for f in folder.glob(pattern) if not f.name.startswith("~$")]
    if not files:
        sys.exit(f"No files matching {pattern!r} in {folder}")
    return max(files, key=lambda f: f.stat().st_mtime)


def month_key(d: date) -> tuple[int, int]:
    return d.year, d.month


def _key(site, cell) -> tuple[str, str]:
    return str(site).strip().upper(), str(cell).strip().upper()


def _serialize(value) -> str:
    return "" if value is None else str(value)


def _parse_date_header(value: str) -> date | None:
    try:
        return date.fromisoformat(value)
    except (TypeError, ValueError):
        return None


def read_dates(path: Path, sheet: str) -> dict[date, int]:
    """date -> 0-based header column index, via one cheap pyxlsb header read."""
    with open_xlsb(str(path)) as wb:
        with wb.get_sheet(sheet) as sh:
            header = [c.v for c in next(sh.rows())]
    return {
        EXCEL_EPOCH + timedelta(days=int(h)): i
        for i, h in enumerate(header)
        if isinstance(h, (int, float)) and h > EXCEL_SERIAL_MIN
    }


def read_cache(path: Path) -> tuple[list[dict], list[date]]:
    if not path.exists():
        return [], []
    with open(path, newline="", encoding="utf-8-sig") as fh:
        reader = csv.DictReader(fh)
        if not reader.fieldnames:
            return [], []
        dates = [d for h in reader.fieldnames for d in [_parse_date_header(h)] if d]
        rows = list(reader)
    return rows, dates


def write_cache(path: Path, rows: list[dict], dates: list[date]) -> None:
    headers = META_COLUMNS + [d.isoformat() for d in sorted(dates)]
    tmp = path.with_suffix(".tmp")
    with open(tmp, "w", newline="", encoding="utf-8-sig") as fh:
        writer = csv.DictWriter(fh, fieldnames=headers, extrasaction="ignore")
        writer.writeheader()
        for row in rows:
            writer.writerow({h: row.get(h, "") for h in headers})
    tmp.replace(path)


def seed_cache_from_workbook(
    path: Path,
    sheet: str,
    site_col: str,
    cell_col: str,
    towerco_col: str,
    target_month: tuple[int, int],
) -> tuple[list[dict], list[date]]:
    """Build cache rows from the current local MTD workbook."""
    rows_out: list[dict] = []
    with open_xlsb(str(path)) as wb:
        with wb.get_sheet(sheet) as sh:
            rows = sh.rows()
            header = [c.v for c in next(rows)]
            site_idx = header.index(site_col)
            cell_idx = header.index(cell_col)
            towerco_idx = header.index(towerco_col)
            date_cols = [
                (i, EXCEL_EPOCH + timedelta(days=int(h)))
                for i, h in enumerate(header)
                if isinstance(h, (int, float))
                and h > EXCEL_SERIAL_MIN
                and month_key(EXCEL_EPOCH + timedelta(days=int(h))) == target_month
            ]
            dates = [d for _, d in date_cols]
            for row in rows:
                values = [c.v for c in row]
                site = values[site_idx] if len(values) > site_idx else None
                cell = values[cell_idx] if len(values) > cell_idx else None
                if site is None or cell is None:
                    continue
                out = {
                    "Site ID": _key(site, cell)[0],
                    "Cell ID": _key(site, cell)[1],
                    "TowerCo": _serialize(values[towerco_idx] if len(values) > towerco_idx else None),
                }
                for idx, d in date_cols:
                    out[d.isoformat()] = _serialize(values[idx] if len(values) > idx else None)
                rows_out.append(out)
    return rows_out, dates


def read_source_day_values(
    path: Path,
    sheet: str,
    site_col: str,
    cell_col: str,
    day_idx: list[int],
) -> dict[tuple[str, str], list]:
    values: dict[tuple[str, str], list] = {}
    with open_xlsb(str(path)) as wb:
        with wb.get_sheet(sheet) as sh:
            rows = sh.rows()
            header = [c.v for c in next(rows)]
            site_idx = header.index(site_col)
            cell_idx = header.index(cell_col)
            for row in rows:
                vals = [c.v for c in row]
                key = _key(vals[site_idx], vals[cell_idx])
                values[key] = [vals[i] if len(vals) > i else None for i in day_idx]
    return values


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Top up the local RNA MTD cache from the shared source tracker folder."
    )
    parser.add_argument("--config", default="config/config.yaml", help="Config file, relative to the project root unless absolute.")
    parser.add_argument("--dry-run", action="store_true", help="Report what would change without writing the cache.")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    cfg = load_config(args.config)
    r_cfg = cfg["rna"]
    sheet = r_cfg["sheet"]
    site_col = r_cfg["site_column"]
    cell_col = r_cfg["cell_column"]
    towerco_col = r_cfg["towerco_column"]

    local_dir = resolve(cfg["paths"]["rna_folder"])
    local_path = newest_file(local_dir, r_cfg["file_pattern"])
    source_path = newest_file(resolve(cfg["paths"]["rna_source_folder"]), r_cfg["file_pattern"])
    cache_path = local_dir / CACHE_NAME

    local_dates = read_dates(local_path, sheet)
    source_dates = read_dates(source_path, sheet)
    target_month = month_key(max(source_dates))

    print(f"Local workbook: {local_path.name} -> newest {max(local_dates):%d-%b-%Y}")
    print(f"Source tracker: {source_path.name} -> newest {max(source_dates):%d-%b-%Y}")
    print(f"Cache: {cache_path.name}")

    rows, cache_dates = read_cache(cache_path)
    if rows:
        print(f"Cache currently has {len(rows)} row(s), newest {max(cache_dates):%d-%b-%Y}" if cache_dates else f"Cache currently has {len(rows)} row(s), no date columns")
    else:
        print("Cache missing or empty - seeding from local MTD workbook.")
        rows, cache_dates = seed_cache_from_workbook(local_path, sheet, site_col, cell_col, towerco_col, target_month)
        print(f"Seeded cache from local workbook: {len(rows)} row(s), {len(cache_dates)} date column(s).")

    stale = sorted(d for d in cache_dates if month_key(d) != target_month)
    if stale:
        print(
            f"Month rollover: {len(stale)} cache date column(s) from {stale[0]:%B %Y} "
            f"will be removed for {date(*target_month, 1):%B %Y}."
        )
        stale_headers = {d.isoformat() for d in stale}
        for row in rows:
            for h in stale_headers:
                row.pop(h, None)
        cache_dates = [d for d in cache_dates if d not in stale]

    if not cache_dates:
        source_current = sorted(d for d in source_dates if month_key(d) == target_month)
        print("Cache has no current-month dates - seeding current month from source tracker row scope.")
        missing = source_current
    else:
        missing = sorted(d for d in source_dates if month_key(d) == target_month and d not in cache_dates)

    if not missing and not stale and cache_path.exists():
        print("RNA MTD cache is already up to date - nothing to append.")
        return

    if missing:
        print(f"Missing day(s) to append to cache: {', '.join(f'{d:%d-%b-%Y}' for d in missing)}")
        day_idx = [source_dates[d] for d in missing]
        source_values = read_source_day_values(source_path, sheet, site_col, cell_col, day_idx)
        cache_keys = [_key(row["Site ID"], row["Cell ID"]) for row in rows]
        cache_key_set = set(cache_keys)

        unmatched = sum(1 for k in cache_keys if k not in source_values)
        if unmatched:
            print(f"Note: {unmatched} cache row(s) have no match in the source for the new day(s) - left blank.")
        source_only = sum(1 for k in source_values if k not in cache_key_set)
        if source_only:
            print(f"Note: {source_only} row(s) in the source aren't in the cache/local tracker yet - not added (out of scope).")

        for row, key in zip(rows, cache_keys):
            vals = source_values.get(key, [None] * len(missing))
            for d, v in zip(missing, vals):
                row[d.isoformat()] = _serialize(v)
        cache_dates = sorted(set(cache_dates) | set(missing))

    if args.dry_run:
        print("[DRY RUN] Cache was not written.")
        return

    write_cache(cache_path, rows, cache_dates)
    print(f"Saved {cache_path.name}: {len(rows)} row(s), {len(cache_dates)} date column(s), newest {max(cache_dates):%d-%b-%Y}.")


if __name__ == "__main__":
    main()
