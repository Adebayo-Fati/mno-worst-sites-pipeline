"""Generic MNO Worst Posh Sites pipeline.

Steps (each a single pass over its data source):
  1. Load the posh site list into a hash set                     -> O(p)
  2. Load the newest incident ticket, keep only posh sites; MTTR is
     derived per ticket as (Recovery Time - Fault Last Occur Time)
     in minutes, not read from the source MTTR column            -> O(n)
  3. Stream the newest RNA tracker's 2G CA sheet once, computing
     each candidate site's daily RNA (avg of its cells per day),
     pooled MTD average (all cell-day values) and Tower Co       -> O(r)
  4. Keep every site from the posh-site master list in the final report
  5. Reclassify Passive tickets to Cascade Passive when the POF
     (field, or extracted from Reason For Outage) differs from
     the Site ID
  6. Restrict aggregation input per site: Site Outage(Yes) tickets
     win; a site's Cell Outage(Yes) tickets are only used when it
     has no Site Outage(Yes) ticket at all
  7. Per site: Level 1 counts, Predominant Level 1 (highest
     count, ties -> highest MTTR) and Predominant RCA / POF (RCA
     and POF of the highest-MTTR incident in that group)          -> O(n)
  8. Load the read-only master template, insert a column per RNA
     date before "Average", add/remove rows to match the analysis,
     re-anchor the conditional-formatting range / column widths
     (openpyxl does not shift these on insert), and save as a
     dated report in Output ("Posh Worst Site 14th July 2026").
  9. Email the report through the MNO NetOps Portal REST API (config
     `email:` section): the body is rendered by the sealed Email
     Template Builder engine (which reads the workbook this run just
     wrote) and the workbook itself is attached. Pass --no-email to
     skip sending on a test run.
"""

from __future__ import annotations

import argparse
import csv
import re
import sys
from collections.abc import Mapping
from copy import copy
from datetime import date, datetime, timedelta
from pathlib import Path

import openpyxl
import pandas as pd
import yaml
from openpyxl.utils import get_column_letter
from pyxlsb import open_workbook

from .api_emailer import send_report

# repo root: src/mno_worst_sites/worst_posh_sites.py -> parents[2] is the repo
# root (config/, data/ live there). Paths resolve from the file location, not
# the working directory, so the pipeline behaves the same run from anywhere.
PROJECT_ROOT = Path(__file__).resolve().parents[2]

# Site IDs look like two letters + four digits (e.g. LG0504).
SITE_ID_RE = re.compile(r"\b[A-Z]{2}\d{4}\b")
# The POF is preferentially the site where the work was done: "... at LG0504".
# \b prevents matching the "AT" inside words like "ATC".
AT_SITE_RE = re.compile(r"\bAT\s+([A-Z]{2}\d{4})\b")

EXCEL_EPOCH = date(1899, 12, 30)
EXCEL_SERIAL_MIN = 40000  # header cells above this are date serials

# incident columns that hold timestamps rather than plain text/numbers
DATETIME_INCIDENT_COLUMNS = {"fault_last_occur", "recovery_time"}


# ---------------------------------------------------------------- loading

def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Build the Generic MNO worst-sites report.")
    parser.add_argument(
        "--config",
        default="config/config.yaml",
        help="Config file path, relative to the project root unless absolute.",
    )
    parser.add_argument(
        "--no-email",
        action="store_true",
        help="Write the workbook but skip sending mail.",
    )
    parser.add_argument(
        "--preview-email",
        action="store_true",
        help="Render the email HTML preview without sending mail.",
    )
    return parser.parse_args()


def load_config(config_path: str = "config/config.yaml") -> dict:
    path = Path(config_path)
    if not path.is_absolute():
        path = PROJECT_ROOT / path
    with open(path, encoding="utf-8") as fh:
        return yaml.safe_load(fh)


def resolve(rel_path: str) -> Path:
    return (PROJECT_ROOT / rel_path).resolve()


def newest_file(folder: Path, pattern: str) -> Path:
    """Most recently modified matching file, ignoring Excel lock files (~$...)."""
    files = [f for f in folder.glob(pattern) if not f.name.startswith("~$")]
    if not files:
        sys.exit(f"No files matching {pattern!r} in {folder}")
    return max(files, key=lambda f: f.stat().st_mtime)


def norm_sites(series: pd.Series) -> pd.Series:
    return series.astype(str).str.strip().str.upper()


def site_list_config(cfg: dict) -> dict:
    return cfg.get("site_list") or cfg["posh"]


def site_list_path(cfg: dict) -> Path:
    paths = cfg["paths"]
    if "site_list_file" in paths:
        return resolve(paths["site_list_file"])
    if "site_list_folder" in paths:
        pattern = paths.get("site_list_file_pattern", "*.xlsx")
        return newest_file(resolve(paths["site_list_folder"]), pattern)
    return resolve(paths["posh_sites_file"])


def load_site_list(cfg: dict) -> tuple[set[str], Path]:
    s_cfg = site_list_config(cfg)
    col = s_cfg["site_column"]
    path = site_list_path(cfg)
    df = pd.read_excel(path, sheet_name=s_cfg["sheet"], usecols=[col])
    sites = norm_sites(df[col].dropna())
    return set(sites[sites != col.upper()]), path  # drop duplicated header rows


def load_incidents(cfg: dict, posh: set[str]) -> tuple[pd.DataFrame, Path]:
    i_cfg = cfg["incident"]
    cols = i_cfg["columns"]
    path = newest_file(resolve(cfg["paths"]["incident_folder"]), i_cfg["file_pattern"])
    df = pd.read_excel(path, usecols=list(cols.values()))
    # work with short internal names; the config is the single source of truth
    df = df.rename(columns={v: k for k, v in cols.items()})
    df["site"] = norm_sites(df["site"])
    df["fault_last_occur"] = pd.to_datetime(df["fault_last_occur"], errors="coerce")
    df["recovery_time"] = pd.to_datetime(df["recovery_time"], errors="coerce")
    df["mttr"] = ((df["recovery_time"] - df["fault_last_occur"]).dt.total_seconds() / 60).round(2)
    return df[df["site"].isin(posh)].copy(), path


def _to_number(value):
    if value is None or value == "":
        return None
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def load_rna_cache(cfg: dict, sites: set[str]) -> tuple[dict, list[date], Path] | None:
    """Load RNA from the local rna_mtd_cache.csv when available.

    The cache has one row per cell, so this mirrors load_rna(): average all
    numeric cell values per site/day and compute pooled MTD across cell-days.
    """
    r_cfg = cfg["rna"]
    cache_path = resolve(cfg["paths"]["rna_folder"]) / "rna_mtd_cache.csv"
    if not cache_path.exists():
        return None

    with open(cache_path, newline="", encoding="utf-8-sig") as fh:
        reader = csv.DictReader(fh)
        if not reader.fieldnames:
            return None
        date_headers = []
        for header in reader.fieldnames:
            try:
                date_headers.append((header, date.fromisoformat(header)))
            except (TypeError, ValueError):
                pass
        if not date_headers:
            return None

        acc: dict[str, dict] = {}
        site_col = r_cfg["site_column"]
        towerco_col = "TowerCo"
        for row in reader:
            site = str(row.get(site_col, "")).strip().upper()
            if site not in sites:
                continue
            entry = acc.setdefault(site, {"towerco": row.get(towerco_col), "days": {}})
            days = entry["days"]
            for header, day in date_headers:
                raw = row.get(header, "")
                value = _to_number(raw)
                bucket = days.setdefault(day, [0.0, 0, None])
                if value is not None:
                    bucket[0] += value
                    bucket[1] += 1
                elif raw not in (None, "") and bucket[2] is None:
                    bucket[2] = raw

    rna = {}
    for site, entry in acc.items():
        days = entry["days"]
        total = sum(s for s, c, _ in days.values() if c)
        count = sum(c for _, c, _ in days.values())
        daily = {
            d: (s / c if c else raw)
            for d, (s, c, raw) in days.items()
            if c or raw is not None
        }
        rna[site] = {
            "daily": daily,
            "mtd": total / count if count else float("nan"),
            "towerco": entry["towerco"],
        }

    return rna, [d for _, d in date_headers], cache_path

def load_rna(cfg: dict, sites: set[str]) -> tuple[dict, list[date], Path]:
    """One streaming pass over RNA data, preferring the fast MTD cache.

    Returns ({site: {"daily": {date: avg_or_raw}, "mtd": pooled avg, "towerco": str}},
    sorted list of dates present in the sheet/cache, path used). Numeric values
    are averaged per site/day; if a site/day has no numeric value but has a text
    marker, that marker is preserved for the output template.
    """
    cached = load_rna_cache(cfg, sites)
    if cached is not None:
        return cached

    r_cfg = cfg["rna"]
    path = newest_file(resolve(cfg["paths"]["rna_folder"]), r_cfg["file_pattern"])
    acc: dict[str, dict] = {}

    with open_workbook(str(path)) as wb:
        with wb.get_sheet(r_cfg["sheet"]) as sheet:
            rows = sheet.rows()
            header = [c.v for c in next(rows)]
            site_idx = header.index(r_cfg["site_column"])
            towco_idx = header.index(r_cfg["towerco_column"])
            date_cols = [
                (i, EXCEL_EPOCH + timedelta(days=int(h)))
                for i, h in enumerate(header)
                if isinstance(h, (int, float)) and h > EXCEL_SERIAL_MIN
            ]
            for row in rows:
                vals = [c.v for c in row]
                site = str(vals[site_idx]).strip().upper()
                if site not in sites:
                    continue
                entry = acc.setdefault(
                    site, {"towerco": vals[towco_idx], "days": {}}
                )
                days = entry["days"]  # date -> [numeric_sum, numeric_count, raw_text]
                for i, d in date_cols:
                    v = vals[i]
                    bucket = days.setdefault(d, [0.0, 0, None])
                    if isinstance(v, (int, float)) and not isinstance(v, bool):
                        bucket[0] += v
                        bucket[1] += 1
                    elif v is not None:
                        raw = str(v).strip()
                        if raw and bucket[2] is None:
                            bucket[2] = raw

    rna = {}
    for site, entry in acc.items():
        days = entry["days"]
        total = sum(s for s, c, _ in days.values() if c)
        count = sum(c for _, c, _ in days.values())
        daily = {
            d: (s / c if c else raw)
            for d, (s, c, raw) in days.items()
            if c or raw is not None
        }
        rna[site] = {
            "daily": daily,
            "mtd": total / count if count else float("nan"),
            "towerco": entry["towerco"],
        }
    return rna, sorted(d for _, d in date_cols), path


# ---------------------------------------------------------------- analysis

def extract_pof(text) -> str | None:
    """POF from Reason For Outage: the ID after 'at' wins, else the first ID."""
    t = str(text).upper()
    m = AT_SITE_RE.search(t)
    if m:
        return m.group(1)
    m = SITE_ID_RE.search(t)
    return m.group(0) if m else None


def apply_cascade(df: pd.DataFrame, cfg: dict) -> pd.DataFrame:
    """Reclassify Passive tickets whose point of failure is another site."""
    c_cfg = cfg["cascade"]
    passive = df["level1"].astype(str).str.strip() == c_cfg["level1_value"]
    pof = norm_sites(df["pof"]).where(df["pof"].notna(), "")

    # Rule 1: POF field filled and different from the site itself.
    by_field = passive & (pof != "") & (pof != df["site"])

    # Rule 2: POF field blank -> extract a site ID from the Reason For Outage.
    blank_pof = passive & (pof == "")
    extracted = df.loc[blank_pof, "reason"].map(extract_pof)
    by_reason = extracted.notna() & (extracted != df.loc[blank_pof, "site"])

    df.loc[by_field, "level1"] = c_cfg["cascade_label"]
    df.loc[by_reason[by_reason].index, "level1"] = c_cfg["cascade_label"]

    # Rule-1 cascades (explicit POF field) whose reason text never names the
    # POF site read ambiguously ("Flooded site" instead of "Flooded site at
    # LG1450"). Rule-2 cascades already name a site by construction, so this
    # only touches rows classified via Rule 1.
    for i in df.index[by_field]:
        reason = str(df.at[i, "reason"]).strip() if pd.notna(df.at[i, "reason"]) else ""
        pof_id = pof.at[i]
        if pof_id and pof_id not in reason.upper():
            df.at[i, "reason"] = f"{reason} at {pof_id}".strip()
    return df


def filter_for_aggregation(df: pd.DataFrame) -> pd.DataFrame:
    """Site-outage incidents drive per-site aggregation; a site's cell-outage
    incidents are only used when it has no site-outage incident at all."""
    is_site_outage = df["site_outage"].astype(str).str.strip().str.casefold() == "yes"
    is_cell_outage = df["cell_outage"].astype(str).str.strip().str.casefold() == "yes"
    sites_with_site_outage = set(df.loc[is_site_outage, "site"])
    fallback = is_cell_outage & ~df["site"].isin(sites_with_site_outage)
    return df[is_site_outage | fallback].copy()


def site_stats(df: pd.DataFrame, cfg: dict) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Per-site Level 1 counts + predominant Level 1 / RCA / POF.

    Returns (counts pivot indexed by site with raw Level 1 columns,
    frame indexed by site with columns l1_rca / pred_rca / pred_pof).
    """
    df["level1"] = df["level1"].fillna("Unknown").astype(str).str.strip()
    counts = df.groupby(["site", "level1"]).size().unstack(fill_value=0)

    # Predominant Level 1: highest count per site, ties -> highest max MTTR.
    work = df.assign(mttr=df["mttr"].fillna(-1.0))
    grp = (
        work.groupby(["site", "level1"], as_index=False)
        .agg(count=("level1", "size"), max_mttr=("mttr", "max"))
        .sort_values(["site", "count", "max_mttr"], ascending=[True, False, False])
        .drop_duplicates("site")
        .set_index("site")
    )

    # Predominant RCA / POF: fields of the highest-MTTR incident in that group.
    rca_col = cfg["analysis"]["predominant_rca_column"]
    best_idx = work.groupby(["site", "level1"])["mttr"].idxmax()
    best_rca = df.loc[best_idx.values, rca_col]
    best_rca.index = best_idx.index
    best_pof = df.loc[best_idx.values, "pof"]
    best_pof.index = best_idx.index
    key = pd.MultiIndex.from_frame(grp["level1"].reset_index())
    pred = pd.DataFrame(
        {
            "l1_rca": grp["level1"],
            "pred_rca": best_rca.loc[key].to_numpy(),
            "pred_pof": best_pof.loc[key].to_numpy(),
        }
    )
    return counts, pred


# ---------------------------------------------------------------- template

def _copy_style(src, dst) -> None:
    dst._style = copy(src._style)


def _snapshot_col_widths(ws) -> dict[int, float]:
    return {
        openpyxl.utils.column_index_from_string(letter): dim.width
        for letter, dim in ws.column_dimensions.items()
        if dim.width
    }


def _restore_col_widths(ws, widths: dict[int, float], ops: list[tuple[int, int]]) -> None:
    """Re-create column widths at their post-insert positions.

    openpyxl's insert_cols neither shifts column_dimensions nor tolerates
    re-keyed dimension objects (they cache their own position), so widths
    are snapshotted before structural changes and rebuilt fresh afterwards.
    `ops` is the ordered list of (insert_at, amount) column insertions.
    """
    ws.column_dimensions.clear()
    for idx, width in widths.items():
        for at, amount in ops:
            if idx >= at:
                idx += amount
        ws.column_dimensions[get_column_letter(idx)].width = width


def _insert_styled_cols(ws, at: int, amount: int, style_from: int, n_rows: int) -> None:
    """Insert columns at `at`, cloning per-cell style from column `style_from`."""
    if amount <= 0:
        return
    ws.insert_cols(at, amount)
    for r in range(1, n_rows + 1):
        src = ws.cell(r, style_from)
        for c in range(at, at + amount):
            _copy_style(src, ws.cell(r, c))


def _sync_row_count(ws, n_data_rows: int) -> None:
    """Grow/shrink the data region to n_data_rows, cloning styles on grow."""
    current = ws.max_row - 1
    if current > n_data_rows:
        ws.delete_rows(2 + n_data_rows, current - n_data_rows)
    elif current < n_data_rows:
        add = n_data_rows - current
        style_row = 1 + max(current, 1)  # last existing data row
        ws.insert_rows(style_row + 1, add)
        for r in range(style_row + 1, style_row + 1 + add):
            for c in range(1, ws.max_column + 1):
                _copy_style(ws.cell(style_row, c), ws.cell(r, c))


def _ordinal(n: int) -> str:
    suffix = "th" if 10 <= n % 100 <= 20 else {1: "st", 2: "nd", 3: "rd"}.get(n % 10, "th")
    return f"{n}{suffix}"


def report_date(cfg: dict) -> date:
    """Run date minus the configured n-1 offset."""
    return date.today() - timedelta(days=cfg["output"]["report_date_offset_days"])


def report_label(cfg: dict) -> str:
    """Filename style, e.g. '14th July 2026'."""
    d = report_date(cfg)
    return f"{_ordinal(d.day)} {d:%B %Y}"


def subject_label(cfg: dict) -> str:
    """Subject style, e.g. 'July 14th 2026'."""
    d = report_date(cfg)
    return f"{d:%B} {_ordinal(d.day)} {d:%Y}"


def site_label(cfg: dict) -> str:
    return cfg.get("report", {}).get("site_label", "Posh sites")

def output_path(cfg: dict) -> Path:
    name = f"{cfg['output']['filename_prefix']} {report_label(cfg)}.xlsx"
    out_dir = resolve(cfg["paths"]["output_folder"])
    out_dir.mkdir(parents=True, exist_ok=True)
    return out_dir / name


def _header_map(ws) -> dict:
    return {
        ws.cell(1, c).value: c
        for c in range(1, ws.max_column + 1)
        if not isinstance(ws.cell(1, c).value, datetime)
    }


def write_template(cfg: dict, order: list[str], counts: pd.DataFrame,
                   pred: pd.DataFrame, rna: dict, rna_dates: list[date],
                   inc: pd.DataFrame) -> Path:
    t_cfg = cfg["template"]
    threshold = cfg["rna"]["good_threshold"]
    # the master template is read-only; the result is a dated copy in Output
    wb = openpyxl.load_workbook(resolve(cfg["paths"]["template_file"]))

    # ----- summary sheet -------------------------------------------------
    ws = wb[t_cfg["summary_sheet"]]
    output_sheet_name = t_cfg.get("output_summary_sheet", t_cfg["summary_sheet"])
    n = len(order)

    hdr = _header_map(ws)
    widths = _snapshot_col_widths(ws)
    col_ops: list[tuple[int, int]] = []
    existing_dates = {
        ws.cell(1, c).value.date(): c
        for c in range(1, ws.max_column + 1)
        if isinstance(ws.cell(1, c).value, datetime)
    }
    first_date_col = min(existing_dates.values())

    # 1. new date columns slot in just before "Average"
    missing = [d for d in rna_dates if d not in existing_dates]
    _insert_styled_cols(ws, hdr["Average"], len(missing), first_date_col, ws.max_row)
    col_ops.append((hdr["Average"], len(missing)))

    # 2. any Level 1 value with no template column slots in before "L1 RCA"
    hdr = _header_map(ws)
    l1_map = dict(t_cfg["level1_headers"])  # header -> data value
    extras = [v for v in counts.columns if v not in l1_map.values()]
    _insert_styled_cols(
        ws, hdr["L1 RCA"], len(extras), hdr[list(l1_map)[-1]], ws.max_row
    )
    col_ops.append((hdr["L1 RCA"], len(extras)))
    for i, v in enumerate(extras):
        ws.cell(1, hdr["L1 RCA"] + i).value = v
        l1_map[v] = v
    _restore_col_widths(ws, widths, col_ops)

    # 3. grow/shrink rows to today's site count
    _sync_row_count(ws, n)

    # final geometry
    hdr = _header_map(ws)
    all_dates = sorted(set(existing_dates) | set(missing))
    date_col = {d: first_date_col + i for i, d in enumerate(all_dates)}
    for d, c in date_col.items():  # rewrite the whole block: keeps it sorted
        ws.cell(1, c).value = datetime(d.year, d.month, d.day)
    first_l, last_l = (
        get_column_letter(first_date_col),
        get_column_letter(hdr["Average"] - 1),
    )

    # 4. re-anchor conditional formatting to the new shape (openpyxl does
    #    not shift CF ranges when rows/columns are inserted or deleted)
    old_cf = list(ws.conditional_formatting)
    ws.conditional_formatting = type(ws.conditional_formatting)()
    new_range = f"{first_l}2:{get_column_letter(hdr['L1 RCA'])}{n + 1}"
    for cf in old_cf:
        for rule in cf.rules:
            ws.conditional_formatting.add(new_range, rule)

    # 5. values
    blank_cols = ["COLO ID", "Priority", "Action Plan/Progress", "Timeline", "Status"]
    for i, site in enumerate(order):
        r = i + 2
        info = rna.get(site, {})
        daily = info.get("daily", {})
        ws.cell(r, hdr["Site ID"]).value = site
        ws.cell(r, hdr["TOWERCO"]).value = info.get("towerco")
        ws.cell(r, hdr["Frequency"]).value = sum(
            1 for v in daily.values() if isinstance(v, (int, float)) and not isinstance(v, bool) and v < threshold
        )
        for col in blank_cols:
            ws.cell(r, hdr[col]).value = None
        for d, c in date_col.items():
            ws.cell(r, c).value = daily.get(d)
        has_numeric_day = any(
            isinstance(v, (int, float)) and not isinstance(v, bool) for v in daily.values()
        )
        ws.cell(r, hdr["Average"]).value = (
            f"=AVERAGE({first_l}{r}:{last_l}{r})" if has_numeric_day else None
        )
        row_counts = counts.loc[site] if site in counts.index else None
        for header, value in l1_map.items():
            cnt = int(row_counts.get(value, 0)) if row_counts is not None else 0
            ws.cell(r, hdr[header]).value = cnt if cnt else None
        pred_pof = pred.at[site, "pred_pof"] if site in pred.index else None
        ws.cell(r, hdr["L1 RCA"]).value = pred.at[site, "l1_rca"] if site in pred.index else None
        ws.cell(r, hdr["POF"]).value = None if pd.isna(pred_pof) else pred_pof
        ws.cell(r, hdr["Predominant RCA"]).value = pred.at[site, "pred_rca"] if site in pred.index else None

    # ----- incidents sheet ------------------------------------------------
    ws2 = wb[t_cfg["incidents_sheet"]]
    inc_headers = t_cfg["incident_headers"]  # template header -> internal name
    _sync_row_count(ws2, len(inc))
    hdr2 = {ws2.cell(1, c).value: c for c in range(1, ws2.max_column + 1)}
    for i, (_, row) in enumerate(inc.iterrows()):
        r = i + 2
        for header, col_name in inc_headers.items():
            v = row[col_name]
            cell = ws2.cell(r, hdr2[header])
            cell.value = None if pd.isna(v) else v
            if col_name in DATETIME_INCIDENT_COLUMNS and cell.value is not None:
                cell.number_format = "yyyy-mm-dd hh:mm:ss"

    if ws.title != output_sheet_name:
        ws.title = output_sheet_name

    out = output_path(cfg)
    try:
        wb.save(out)
    except PermissionError:
        sys.exit(f"PermissionError saving {out}: close the workbook if it is open, then rerun.")
    return out


# ---------------------------------------------------------------- email

def _merge_dict(base: dict, override: Mapping | None) -> dict:
    """Deep-merge report-specific email text without mutating the base config."""
    merged = {k: copy(v) for k, v in base.items()}
    for key, value in (override or {}).items():
        if isinstance(value, Mapping) and isinstance(merged.get(key), dict):
            merged[key] = _merge_dict(merged[key], value)
        else:
            merged[key] = copy(value)
    return merged


def build_email_body(cfg: dict) -> str:
    """Render the body with the sealed Email Template Builder engine.

    The fixed builder config is loaded read-only, then report-specific source
    and wording changes are merged in memory. This lets Posh and Top 10 City
    share one renderer while keeping their mail previews visually distinct.

    TODO: this imports `dashboard_script` from the folder configured at
    `paths.email_template_builder`. That engine is NOT vendored into this
    repo — it lives in the sibling `email-template-builder` project. Install
    it (e.g. `pip install -e ../email-template-builder`) or point
    `paths.email_template_builder` at a local copy/checkout of that repo's
    module before running with email rendering enabled. See the README
    section "Email body rendering" for setup details.
    """
    builder_dir = str(resolve(cfg["paths"]["email_template_builder"]))
    if builder_dir not in sys.path:
        sys.path.insert(0, builder_dir)
    import dashboard_script as engine

    e_cfg = engine.load_config()
    source = {
        "folder": cfg["paths"]["output_folder"],
        "file_pattern": f"{cfg['output']['filename_prefix']}*.xlsx",
        "fallback": cfg["paths"]["template_file"],
        "sheet": cfg["template"].get("output_summary_sheet", cfg["template"]["summary_sheet"]),
    }
    e_cfg = _merge_dict(e_cfg, {"source": source})
    e_cfg = _merge_dict(e_cfg, cfg.get("email_body"))
    sites, dates = engine.read_sheet(e_cfg)
    html = engine.render(e_cfg, sites, dates)
    preview = engine.resolve(e_cfg["output"]["file"])
    preview.write_text(html, encoding="utf-8")
    return html


# ---------------------------------------------------------------- main

def main() -> None:
    args = parse_args()
    cfg = load_config(args.config)
    label = site_label(cfg)
    label_lower = label.lower()

    sites, site_path = load_site_list(cfg)
    print(f"{label}: {len(sites)} ({site_path.name})")

    inc, inc_path = load_incidents(cfg, sites)
    print(f"Incident file: {inc_path.name} -> {len(inc)} {label_lower} rows")

    rna, rna_dates, rna_path = load_rna(cfg, sites)
    print(
        f"RNA file: {rna_path.name} -> {len(rna)} sites, "
        f"days {rna_dates[0]:%d-%b}..{rna_dates[-1]:%d-%b}"
    )

    # Keep every site from the configured master list in the final report.
    # Incident data is optional: sites without incident tickets still get RNA,
    # Average and Frequency values, while RCA/count fields stay blank.
    incident_sites = set(inc["site"].unique())
    no_incident_sites = sites - incident_sites
    missing_rna = sites - set(rna)
    print(
        f"{label} kept in report: {len(sites)}"
        f" | with incident tickets: {len(incident_sites)}"
        f" | without incident tickets: {len(no_incident_sites)}"
        + (f" | not in RNA sheet: {len(missing_rna)}" if missing_rna else "")
    )

    inc = apply_cascade(inc, cfg)
    agg_inc = filter_for_aggregation(inc)
    counts, pred = site_stats(agg_inc, cfg)

    # Sites with RCA come first. Within that RCA group, sort from most
    # critical to least critical by MTD RNA, then put no-RCA sites after.
    order = sorted(
        sites,
        key=lambda s: (
            s not in pred.index,
            rna[s]["mtd"] if s in rna else float("inf"),
            s,
        ),
    )
    out = write_template(cfg, order, counts, pred, rna, rna_dates, inc)
    print(f"Report written: {out} ({len(order)} sites)")

    e_cfg = cfg.get("email") or {}
    if e_cfg.get("enabled") and not args.no_email:
        subject = f"{e_cfg['subject_prefix']} {subject_label(cfg)}"
        send_report(e_cfg, out, subject, build_email_body(cfg))
    elif args.preview_email:
        build_email_body(cfg)
        print("Email: preview written")
    else:
        print("Email: skipped")


if __name__ == "__main__":
    main()
