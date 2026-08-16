"""Run the daily Generic MNO worst-sites reports sequentially.

Default behavior sends both enabled report emails:
  1. Posh Worst Sites using config/config.yaml
  2. Top 10 City Worst Sites using config/config_top10_city.yaml

Use --no-email for a dry workbook run. Add --preview-email to write both HTML
previews without sending.

The runner reuses compatible incident/RNA reads across both reports. The report
analysis, template writing, and email sending still use worst_posh_sites.py's
existing functions so outputs stay aligned with single-report runs.
"""

from __future__ import annotations

import argparse
import subprocess
import sys
import time
from contextlib import contextmanager
from pathlib import Path

from . import worst_posh_sites as pipeline

# repo root: src/mno_worst_sites/run_daily_worst_sites.py -> parents[2]
PROJECT_ROOT = Path(__file__).resolve().parents[2]
REPORTS = [
    ("Posh Worst Sites", "config/config.yaml"),
    ("Top 10 City Worst Sites", "config/config_top10_city.yaml"),
]


@contextmanager
def timed(label: str):
    start = time.perf_counter()
    print(f"{label}...", flush=True)
    try:
        yield
    finally:
        elapsed = time.perf_counter() - start
        print(f"{label}: {elapsed:.1f}s", flush=True)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Run Posh and Top 10 City worst-site reports one after the other."
    )
    parser.add_argument(
        "--no-email",
        action="store_true",
        help="Write workbooks but skip sending both emails.",
    )
    parser.add_argument(
        "--preview-email",
        action="store_true",
        help="Write HTML previews for both reports. Use with --no-email for a safe preview run.",
    )
    return parser.parse_args()


def _same_incident_source(configs: list[dict]) -> bool:
    first = configs[0]
    first_key = (
        first["paths"]["incident_folder"],
        first["incident"]["file_pattern"],
        first["incident"]["columns"],
    )
    return all(
        (
            cfg["paths"]["incident_folder"],
            cfg["incident"]["file_pattern"],
            cfg["incident"]["columns"],
        ) == first_key
        for cfg in configs[1:]
    )


def _same_rna_source(configs: list[dict]) -> bool:
    first = configs[0]
    first_key = (
        first["paths"]["rna_folder"],
        first["rna"]["file_pattern"],
        first["rna"]["sheet"],
        first["rna"]["site_column"],
        first["rna"]["towerco_column"],
    )
    return all(
        (
            cfg["paths"]["rna_folder"],
            cfg["rna"]["file_pattern"],
            cfg["rna"]["sheet"],
            cfg["rna"]["site_column"],
            cfg["rna"]["towerco_column"],
        ) == first_key
        for cfg in configs[1:]
    )


def _send_or_preview(cfg: dict, out: Path, args: argparse.Namespace) -> None:
    e_cfg = cfg.get("email") or {}
    if e_cfg.get("enabled") and not args.no_email:
        subject = f"{e_cfg['subject_prefix']} {pipeline.subject_label(cfg)}"
        pipeline.send_report(e_cfg, out, subject, pipeline.build_email_body(cfg))
    elif args.preview_email:
        pipeline.build_email_body(cfg)
        print("Email: preview written", flush=True)
    else:
        print("Email: skipped", flush=True)


def _run_report(
    label: str,
    cfg: dict,
    sites: set[str],
    site_path: Path,
    inc,
    inc_path: Path,
    rna: dict,
    rna_dates: list,
    rna_path: Path,
    args: argparse.Namespace,
) -> None:
    report_label = pipeline.site_label(cfg)
    label_lower = report_label.lower()

    print(f"{report_label}: {len(sites)} ({site_path.name})", flush=True)
    print(f"Incident file: {inc_path.name} -> {len(inc)} {label_lower} rows", flush=True)
    print(
        f"RNA file: {rna_path.name} -> {len(rna)} sites, "
        f"days {rna_dates[0]:%d-%b}..{rna_dates[-1]:%d-%b}",
        flush=True,
    )

    incident_sites = set(inc["site"].unique())
    no_incident_sites = sites - incident_sites
    missing_rna = sites - set(rna)
    print(
        f"{report_label} kept in report: {len(sites)}"
        f" | with incident tickets: {len(incident_sites)}"
        f" | without incident tickets: {len(no_incident_sites)}"
        + (f" | not in RNA sheet: {len(missing_rna)}" if missing_rna else ""),
        flush=True,
    )

    with timed(f"{label}: cascade/stat analysis"):
        inc = pipeline.apply_cascade(inc.copy(), cfg)
        counts, pred = pipeline.site_stats(inc, cfg)
        order = sorted(
            sites,
            key=lambda s: (
                s not in pred.index,
                rna[s]["mtd"] if s in rna else float("inf"),
                s,
            ),
        )

    with timed(f"{label}: workbook write"):
        out = pipeline.write_template(cfg, order, counts, pred, rna, rna_dates, inc)
    print(f"Report written: {out} ({len(order)} sites)", flush=True)

    with timed(f"{label}: email body/send"):
        _send_or_preview(cfg, out, args)


def main() -> None:
    args = parse_args()

    print("\n=== RNA MTD sync ===", flush=True)
    with timed("RNA MTD sync"):
        subprocess.run(
            [sys.executable, "-m", "mno_worst_sites.update_rna_mtd"],
            cwd=PROJECT_ROOT,
            check=True,
        )

    report_cfgs = []
    for label, config_path in REPORTS:
        cfg = pipeline.load_config(config_path)
        report_cfgs.append((label, config_path, cfg))

    site_payloads = []
    with timed("Load site lists"):
        for label, _, cfg in report_cfgs:
            sites, site_path = pipeline.load_site_list(cfg)
            site_payloads.append((label, sites, site_path))

    all_sites = set().union(*(sites for _, sites, _ in site_payloads))
    cfgs = [cfg for _, _, cfg in report_cfgs]

    incident_payloads = {}
    if _same_incident_source(cfgs):
        with timed(f"Load shared incident workbook for {len(all_sites)} unique sites"):
            inc_all, inc_path = pipeline.load_incidents(cfgs[0], all_sites)
        for label, sites, _ in site_payloads:
            incident_payloads[label] = (inc_all[inc_all["site"].isin(sites)].copy(), inc_path)
    else:
        for label, _, cfg in report_cfgs:
            sites = next(s for l, s, _ in site_payloads if l == label)
            with timed(f"{label}: load incident workbook"):
                incident_payloads[label] = pipeline.load_incidents(cfg, sites)

    rna_payloads = {}
    if _same_rna_source(cfgs):
        with timed(f"Load shared RNA workbook for {len(all_sites)} unique sites"):
            rna_all, rna_dates, rna_path = pipeline.load_rna(cfgs[0], all_sites)
        for label, _, _ in site_payloads:
            rna_payloads[label] = (rna_all, rna_dates, rna_path)
    else:
        for label, _, cfg in report_cfgs:
            sites = next(s for l, s, _ in site_payloads if l == label)
            with timed(f"{label}: load RNA workbook"):
                rna_payloads[label] = pipeline.load_rna(cfg, sites)

    for label, _, cfg in report_cfgs:
        print(f"\n=== {label} ===", flush=True)
        _, sites, site_path = next(payload for payload in site_payloads if payload[0] == label)
        inc, inc_path = incident_payloads[label]
        rna, rna_dates, rna_path = rna_payloads[label]
        with timed(f"{label}: total"):
            _run_report(label, cfg, sites, site_path, inc, inc_path, rna, rna_dates, rna_path, args)


if __name__ == "__main__":
    main()
