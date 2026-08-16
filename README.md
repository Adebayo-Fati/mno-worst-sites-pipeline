# MNO Worst Sites Pipeline

One command produces and emails two daily reports, one after the other:
**Posh Worst Sites** first, then **Top 10 City Worst Sites**. The standard
entry point is `mno_worst_sites.run_daily_worst_sites`; each report is still
driven by its own config and by the shared report functions in
`mno_worst_sites.worst_posh_sites`.

The daily runner is optimized to preserve integrity while reducing duplicate
work: it syncs RNA MTD once into a local cache
(`data/input/rna/rna_mtd_cache.csv`), loads both site lists, loads the shared
incident workbook once when both report configs use the same incident source,
loads the shared RNA cache/workbook once when both configs use the same RNA
source, then writes and emails each report in order. If configs diverge
later, the runner falls back to separate per-report loads.

## About this repo

This is a scrubbed, genericized public copy of a real production pipeline
that emails daily "worst performing sites" reports for a mobile network
operator (MNO). All references to the original operator's brand have been
replaced with the placeholder "Generic MNO" / "GMNO", the original
telecom-ops portal name has been replaced with "MNO NetOps Portal", and every
real email address, API credential, session cookie, and recipient name has
been removed or replaced with placeholders. The pipeline logic, config
schema, and Excel/report-generation behavior are otherwise unchanged and
reflect a real working system.

## Project layout

```
config/
  config.example.yaml            # Posh report config (copy to config.yaml)
  config_top10_city.example.yaml # Top 10 City report config (copy to config_top10_city.yaml)
src/mno_worst_sites/
  run_daily_worst_sites.py       # one-command daily runner (shared reads + timing logs)
  worst_posh_sites.py            # shared report pipeline/functions + manual single-report entry point
  update_rna_mtd.py              # RNA MTD cache sync + month rollover, run automatically first
  worst_site_pull.py             # optional: Selenium download of the monthly incident export from the portal
  api_emailer/                   # NetOps portal REST API sender used by the pipeline
data/                            # not tracked in git - your local inputs/outputs go here
  input/                         # daily incident tickets, site lists, local RNA MTD workbook + cache
  shared/rna/                    # local placeholder for a shared RNA tracker source (see note below)
  template/                      # read-only master workbook template (never written to)
  output/                        # dated reports, e.g. "Posh Worst Site 14th July 2026.xlsx"
```

In the original production deployment, `paths.rna_source_folder` pointed at a
shared, network-wide RNA tracker location that lived *outside* the project
folder (a company-wide dependency mount shared by several pipelines). This
public copy replaces that with a local `data/shared/rna` placeholder folder
so the repo is self-contained — point it at your own shared tracker location
in a real deployment.

## What the pipeline does

1. Runs the RNA MTD sync first (`update_rna_mtd.py`) so
   `data/input/rna/rna_mtd_cache.csv` has the newest MTD date columns before
   either report reads RNA. The cache is keyed by `(Site ID, Cell ID)` and
   preserves the original policy: local/cache rows missing in source are left
   blank; source-only rows are reported but not added.
2. Loads both configured site lists into hash sets: Posh Worst Sites and Top
   10 City Worst Sites.
3. Loads the **newest** `*.xlsx` in the configured incident ticket folder
   once for the union of both site lists when configs are compatible, then
   splits the rows back to each report. This preserves the exact same filter
   rule (`Site ID(Create TT)` in the report site set) while avoiding a second
   workbook read. Per ticket, MTTR is derived as `Fault Recovery Time -
   Fault Last Occur Time` in minutes (not read from the source MTTR column),
   which is more accurate than the source's own interruption-time figure.
4. Reads the generated RNA MTD cache once for the union of both site lists
   when configs are compatible, falling back to the newest local MTD RNA
   `*.xlsb` in `data/input/rna/` only if the cache is missing. It computes
   per site: daily RNA (average of its cells per day), pooled MTD average
   (all cell-day values), and Tower Co.
5. Keeps every configured site in each report. Sites absent from the RNA
   sheet are kept (health unconfirmed); no site is silently dropped just
   because it is healthy.
6. Cascade Passive reclassification, **Passive tickets only**:
   - POF field filled and != Site ID -> `Cascade Passive`
   - POF field blank -> extract a site ID from Reason For Outage: the ID
     after the word "at" wins, else the first `[A-Z]{2}\d{4}` match; if found
     and != Site ID -> `Cascade Passive`. No ID found -> stays Passive.
7. Aggregation input per site is restricted before Level 1/RCA stats are
   computed: tickets with `Site Outage(Create TT)` = `Yes` win; a site's
   `Cell Down(Create TT)` = `Yes` tickets are only used as a fallback when
   that site has no `Site Outage` = `Yes` ticket at all. This does not affect
   the raw `Worst Site Incidents` listing, only the per-site stats below.
8. Per site: Level 1 counts, Predominant Level 1 (highest count, ties broken
   by highest MTTR), Predominant RCA and Predominant POF (Reason For Outage
   and POF Site ID of the highest-MTTR incident in that group).
9. Loads the read-only master template
   `data/template/posh_worst_site_template.xlsx` and saves the result as a
   dated report in `data/output/` named `Posh Worst Site 14th July 2026.xlsx`
   (report date = run date minus `output.report_date_offset_days`, the n-1
   convention). While writing it:
   - inserts a column for each RNA date not already in the sheet, just
     before `Average` (styles cloned, conditional formatting and column
     widths re-anchored - openpyxl does not shift these itself);
   - grows/shrinks the data rows to the day's configured site count;
   - `Average` = live `=AVERAGE()` formula over the date columns;
     `Frequency` = count of that site's daily values below `rna.good_threshold`;
   - `COLO ID, Priority, Action Plan/Progress, Timeline, Status` stay blank;
   - `POF` (between `L1 RCA` and `Predominant RCA` on `Worst Site P2`) is the
     Predominant POF from step 8;
   - filtered raw tickets go to the `Worst Site Incidents` sheet, which also
     carries `Fault Last Occur Time`, `Fault Recovery Time(...)` (in that
     order, right after `MTTR`, formatted as `yyyy-mm-dd hh:mm:ss`), and the
     raw `Cell Down(Create TT)` / `Site Outage(Create TT)` values per ticket.
10. Emails the report through the MNO NetOps Portal REST API (`email:`
    section of each report config): dynamic subject from `subject_prefix` +
    report date, the day's workbook attached, sent to the configured to/cc
    recipients. The HTML body is rendered by the sealed Email Template
    Builder engine — see "Email body rendering" below.

## Reports

The daily runner sends these in order:

1. **Posh Worst Sites** - `config/config.yaml`, output prefix
   `Posh Worst Site`, email preview
   `data/output/previews/worst_posh_sites_email.html`.
2. **Top 10 City Worst Sites** - `config/config_top10_city.yaml`, newest
   `*.xlsb` site list, sheet `2G`, column `SITE ID`, output prefix
   `Top 10 City Worst Site`, summary sheet renamed to
   `Worst Sites Top 10 Cities`, email preview
   `data/output/previews/top10_city_worst_sites_email.html`.

## Email body rendering (sibling repo dependency)

The HTML email body is rendered by a separate **Email Template Builder**
engine that is *not* vendored into this repo — it lives in the sibling
`email-template-builder` project. `worst_posh_sites.build_email_body()`
does a local import of `dashboard_script` from the folder configured at
`paths.email_template_builder` in each config
(`# TODO:` comment left in place at that import site).

To make email rendering work locally:

- Install/vendor `email-template-builder` next to this repo, e.g.
  `pip install -e ../email-template-builder`, or copy its module into a local
  folder, and
- point `paths.email_template_builder` in `config/config.yaml` /
  `config/config_top10_city.yaml` at that install/checkout.

Without it, `--no-email` workbook-only runs still work; anything that renders
or sends the email body (`--preview-email`, or a real send) will fail at the
`import dashboard_script` line until the sibling project is available.

## How to run

Install in editable mode from the repo root first:

```powershell
pip install -e .
```

Standard daily run - writes both workbooks and sends both emails, one after
the other:

```powershell
python -m mno_worst_sites.run_daily_worst_sites
```

Safe test run - writes both workbooks, renders both email previews, sends no
mail:

```powershell
python -m mno_worst_sites.run_daily_worst_sites --no-email --preview-email
```

Manual single-report runs remain available:

```powershell
python -m mno_worst_sites.worst_posh_sites                                          # Posh only, sends if enabled
python -m mno_worst_sites.worst_posh_sites --config config/config_top10_city.yaml    # Top 10 City only, sends if enabled
python -m mno_worst_sites.worst_posh_sites --config config/config_top10_city.yaml --no-email --preview-email
```

Optional monthly incident export download (requires `selenium` +
a Chrome/Chromedriver install; `pip install -e ".[pull]"`):

```powershell
python -m mno_worst_sites.worst_site_pull
```

All scripts resolve paths from their own file location plus the configured
`paths:` block, so the working directory does not matter as long as the
package was installed with `pip install -e .` from the repo root.
Use `--no-email` for any test or re-run you do not want the recipients to
receive; `email.enabled: false` in the relevant config disables that report's
send path entirely. **Never trigger a real send unless you actually intend
the mail to go out.**

**Prerequisites** (Python 3.10+): `pandas`, `openpyxl`, `pyxlsb`, `pyyaml`,
`requests` (installed automatically via `pip install -e .`); `selenium` is
only needed for the optional `worst_site_pull.py` downloader
(`pip install -e ".[pull]"`). The RNA MTD cache sync does not use Excel COM
for the normal automated path; Excel is only needed if a human opens/reviews
a workbook manually.

**Before running, confirm the day's inputs exist:**
- a fresh incident ticket export in `data/input/incident_tickets/`
- a fresh RNA tracker in your configured `rna_source_folder`

The script always takes the newest file by modification time in each folder
(Excel lock files `~$...` are ignored). A stale newest file silently produces
a stale report - check file dates if numbers look unchanged.

## Verify success

The daily runner must show `=== RNA MTD sync ===`, then timing lines such as
`RNA MTD sync: Ns`, `Load site lists: Ns`, `Load shared incident workbook...`,
and `Load shared RNA workbook...`. It must then show `=== Posh Worst Sites ===`
and complete that report, followed by `=== Top 10 City Worst Sites ===` and
complete that report. For each report the console must show site count,
incident file name with filtered-row count, RNA file name with date range,
kept-site count, timed analysis/workbook/email stages, `Report written: ...`,
and finally either `Email sent to <recipient> (cc: ...)`, `Email: preview
written`, or `Email: skipped`. Then spot-check:

- header date columns run contiguously from the 1st of **this** month to the
  RNA file's last day, with `Average` immediately after the last date - no
  stray prior-month date column at the front (see Month rollover below);
- conditional formatting range spans first date column -> `L1 RCA` column,
  rows 2 -> N+1 (N = posh-site count);
- data rows equal the reported posh-site count; the row after the last data
  row is empty;
- one row's `Frequency` equals a manual count of its daily cells below the
  configured `good_threshold`;
- `Worst Site Incidents` row count = posh incident rows for worst sites;
- both email preview HTML files are freshly written on preview runs and name
  their matching workbook - open them in a browser to review the bodies.

## Failure modes

- **RNA MTD sync fails / run stops before `Load site lists` or `=== Posh Worst Sites ===`** -
  `update_rna_mtd.py` exited non-zero, most often because the local RNA
  tracker file is open in Excel (its `~$...` lock file exists). Close it and
  rerun `run_daily_worst_sites` - the sync step is idempotent, so nothing is
  lost by retrying.
- **`No files matching ...`** - the input folder is empty or a configured
  path moved; fix the folder or config paths.
- **KeyError / ValueError on a column name** - the source changed a header;
  update the matching name in the config (`incident.columns`, `rna.*`,
  `template.*`), never in the script.
- **Slow run with no visible failure** - read the timing lines. If `RNA MTD
  sync` is slow, the cache may be seeding from the local MTD workbook or
  appending a new source day, but it should normally be seconds rather than
  Excel-COM minutes. If `Top 10 City Worst Sites: workbook write` is slow,
  that is the expected heavy step: thousands of sites, date columns,
  formulas, styles, and incident rows are being written with integrity
  preserved.
- **PermissionError saving the report** - the day's output workbook is open
  in Excel; close it and rerun (the run is idempotent: same day, same
  result, same filename overwritten).
- **A new Level 1 value** appears automatically as an inserted count column
  before `L1 RCA` in the report; this is expected behavior, not an error. If
  the email body should categorize it too, add it (or an alias) to the
  `rca:` list in the Email Template Builder's config, per its own README.
- **`CONFIG ERROR: ...` from the body engine** - the report sheet is missing
  a header the builder's `columns:` block names; align the two configs.
- **`Email send failed (401/403/...)`** - the API `auth` token or WAF
  `cookie` has expired; refresh them from a working NetOps portal session
  and update your environment/local secret store (never the committed
  config). The report file is already written at that point, so after
  fixing credentials just rerun (or resend manually) - no data is lost.
- **Month rollover**: the master template is per-month. `write_template()`
  only ever *inserts* RNA dates missing from the sheet before `Average` - it
  never removes a stale existing date column, and it anchors column styling
  on `first_date_col = min(existing_dates)`, which requires the template to
  always carry exactly one seed date header. If that header is left on last
  month's 1st, every report grows a leading blank column (last month's date,
  no data under it) in front of the real dates. Fix: edit that **one**
  header cell in the master template in place to the new month's 1st (do not
  delete the column - deleting it removes the anchor and breaks the insert
  logic). Never write data into the master otherwise - the script treats it
  as read-only.

## Editable knobs

- `rna.good_threshold` - the cutoff used for `Frequency`.
- `output.filename_prefix` / `output.report_date_offset_days` - report name
  and its date (run date minus offset).
- `email.*` in each config - `to`/`cc` recipients, `subject_prefix`, API
  credentials, and the `enabled` toggle.
- `analysis.predominant_rca_column` - `reason` (Reason For Outage text) or
  `level2` (Level 2 category).
- `template.level1_headers` - template count-column header -> Level 1 value
  mapping (note the template spells `Fibre`, the data says `Fiber`).
- `template.incident_headers` - template header -> internal field name for
  `Worst Site Incidents` (also drives which raw incident columns exist there,
  e.g. `Cell Down(Create TT)` / `Site Outage(Create TT)`). Column *order* on
  that sheet is entirely template-driven - `write_template()` looks up each
  header by name, ignoring the config dict's order - so reordering columns
  there means editing the template in Excel, not the config.
- `paths.email_template_builder` - where the sibling body-rendering engine
  lives (see "Email body rendering" above).

## Security notes

This is a public, scrubbed copy. Before adapting it for real use:

- Never commit `config/config.yaml` or `config/config_top10_city.yaml`
  (both are gitignored) — only the `.example.yaml` versions are tracked.
- Load `email.api.auth` / `email.api.cookie` from environment variables or a
  local untracked secrets file, not from a committed config value.
- Replace the placeholder `email.to` / `email.cc` addresses and
  `email.api.url` domain with your own before running against a real portal.
