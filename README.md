# BridgeReport

Generate `.docx` reports per bridge, using data from the `bridge_api` endpoint.

## Install

```cmd
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

### Secrets

Copy the example environment file and fill in real values:

```cmd
copy secrets\.env.example secrets\.env
```

The `secrets/.env` file contains credentials and is **git-ignored** — never commit it.

## Input

1. **Excel** (`.xlsx`) with one column of `code_name` values, e.g.:

   | code_name   |
   | ----------- |
   | ΚΜΑ*006*Α07 |
   | ΚΜΑ*006*Α08 |

2. **Bridges text file** (`.txt`) with one `code_name` per line (comments with `#`, blank lines ignored).

3. **DOCX template** with placeholders in `{TAG}` form (uppercase).

## Available tags

Tags come from the API JSON (`http://lms4.globiled.com/Bridges_api/bridge_api.php?code_name=...`).

Shortcut tags (from `bridge_info`):

- `{CODE_NAME}`
- `{NAME}`
- `{DHMOS}`
- `{XWROTHETHSH}`
- `{DIASTASEIS_ODOSTRWMATOS}`
- `{MESH_HMERHSIA_KYKLOFORIA}`
- `{EIDOS_GEFURAS}`
- `{GEOMETRIA_A3ONA}`
- `{LO3OTHTA}`
- `{MORFOLOGIA}`
- `{DESCRIPTION}`
- `{LNG}`, `{LAT}`

Also available as `{BRIDGE_INFO_<FIELD>}`.

Run with `--dump-tags` to get a full `.tags.json` per bridge listing every
available tag for that record.

## Run

### From Excel

```cmd
python main.py --excel bridges.xlsx --template template.docx --out output
```

Options:

- `--column` : column holding `code_name` (1-based index or letter, default `1`).
- `--sheet` : worksheet name (default: active).
- `--no-header` : use if first row is data.
- `--dump-tags` : also dump a JSON file with resolved tags per bridge.

Output: one `<code_name>.docx` per row in `--out`.

### From bridges.txt

```cmd
python main.py --bridges bridges.txt --template template.docx
```

With a main report wrapper and global placeholders:

```cmd
python main.py --bridges bridges.txt --template template.docx --report main_report.docx --out output/report_final.docx --region "Κεντρική Μακεδονία" --start-date 01/01/2025 --end-date 31/12/2025
```

Options:

- `--bridges` : path to `.txt` file with one `code_name` per line.
- `--template` : per-bridge `.docx` template with `{TAG}` placeholders.
- `--report` : (optional) main `.docx` report; bridge sections are appended into it.
- `--out` : output `.docx` path (default `output/report_final.docx`).
- `--region` : value for `{REGION_NAME}`.
- `--start-date` : value for `{START_DATE}`.
- `--end-date` : value for `{END_DATE}`.

If `--report` is omitted, only individual per-bridge `.docx` files are generated.

The bridges are generated one at a time, by the same rules as `region_report.py` (08/12/2026):
a bridge the server could not serve is generated again after the others, and a bridge still
without a report is left out of the combined report and named in the log (`[INCOMPLETE]`).
The command exits with code 2 only when no bridge has a report. Before, four bridges ran in
parallel on one shared download-failure count, so one bridge's failure withheld the others,
and a missing bridge was left out without a word.


---

## Region report (`region_report.py`)

Generates a **combined region report** by fetching all bridges in a region (via API or a `bridges.txt` file), producing per-bridge `.docx` sections, and assembling them into `region_template.docx`.

### Cover page

The region report opens with the same title block as the TER and Bimonthly
reports (`cover_page.py`): the template's two floating text boxes are replaced
by a right-aligned block after the logo table — kicker «ΤΕΧΝΙΚΗ ΕΚΘΕΣΗ ΠΙΛΟΤΙΚΗΣ
ΛΕΙΤΟΥΡΓΙΑΣ», «ΠΕΡΙΦΕΡΕΙΑ {REGION}» as the dominant line, «Περίοδος Αναφοράς:
{DATE_RANGE}» — and the official table's empty «ΠΕΡΙΟΔΟΣ ΑΝΑΦΟΡΑΣ:» cell is
filled. Both templates had their Greek stored double-encoded (UTF-8 read as
cp1253, so «Πίνακας 1» rendered as «Ξ Ξ―Ξ½Ξ±ΞΊΞ±Ο‚ 1» in delivered reports); the
files are repaired and the loaders repair again defensively at run time.

### What the assembly adds (23/12/2026)

- **Contents list** before the first heading: a Word TOC field (Heading 1–3) written with its
  titles; Word fills the page numbers when the document is opened and the update accepted.
- **Page numbers**, centred in the footer of the body (not on the cover).
- **One page break between bridge chapters**: a chapter's own trailing page break is removed
  (`main._strip_trailing_page_breaks`), so no blank page follows a chapter.
- **Closing chapter «Γ. Προβλήματα που εντοπίστηκαν και προτάσεις αντιμετώπισης»**: one table
  row per bridge, read from that bridge's own chapter, then one proposal per kind of finding.
  Only three kinds are reported, on purpose: a sensor without a measurement at the end of the
  period, a status outside the accepted limits, a bridge without registered sensors. A bridge
  with none reads «Δεν διαπιστώθηκαν προβλήματα.» Influence lines, battery readings and data
  the program could not fetch are never listed.
- Each bridge chapter states its period before section N.1: «Η περίοδος της Πιλοτικής
  Λειτουργίας της γέφυρας … είναι από … έως … (UTC).»

### Placeholders replaced in `region_template.docx`

| Placeholder | Value |
|---|---|
| `{REGION}` | `region_name_el_report` from the API (e.g. `ΔΥΤΙΚΗΣ ΕΛΛΑΔΑΣ`) |
| `{DATE_RANGE}` | `min(Pilot_Date_Start)` – `max(Pilot_Date_Finish)` across all bridges |
| `{CONTENTS}` | Word TOC field (update on first open in Word with F9) |

The first two inline images in pages 1–2 of the region template are replaced with the correct consortium logo based on the region:

| Region | Logo |
|---|---|
| ΑΤΤΙΚΗ, ΘΕΣΣΑΛΙΑΣ, ΔΥΤΙΚΗ ΜΑΚΕΔΟΝΙΑ, ΝΟΤΙΟ ΑΙΓΑΙΟ | `logos/nuro.png` |
| ΚΡΗΤΗ, ΑΜΘ, ΗΠΕΙΡΟΣ, ΚΕΝΤΡΙΚΗ ΜΑΚΕΔΟΝΙΑ | `logos/terna.png` |
| ΔΥΤΙΚΗ ΕΛΛΑΔΑ, ΙΟΝΙΩΝ ΝΗΣΩΝ, ΣΤΕΡΕΑ ΕΛΛΑΔΑ, ΠΕΛΟΠΟΝΝΗΣΟΣ, ΒΟΡΕΙΟΥ ΑΙΓΑΙΟΥ | `logos/cosmote.png` |

### Run — all bridges in a region via API

```cmd
python region_report.py --region ΚΡ --template template.docx
```

### Run — selected bridges from a .txt file

```cmd
python region_report.py --bridges bridges.txt --template template.docx
```

### Options

- `--region` : region code/name passed to the API (e.g. `ΚΡ`, `ΔΕ`). Mutually exclusive with `--bridges`.
- `--bridges` : path to `.txt` file (one `code_name` per line). Region meta is fetched from the first bridge.
- `--template` : per-bridge `.docx` template (**required**).
- `--region-template` : region `.docx` template (default: `region_template.docx` next to the script).
- `--out` : output `.docx` path (default: `output/region_<code>.docx`).

### Output

- One `<code_name>.docx` per bridge in the output directory (same full pipeline as `main.py`).
- One combined `region_<code>.docx` with the region template cover + TOC + all bridge sections.
- **A missing bridge is named, and does not hold back the region** (08/12/2026). A bridge the
  server could not serve is generated again after the others (`report_batch.run_with_deferral`).
  A bridge still without a chapter is left out and the region report is assembled with the
  others: the log says `[INCOMPLETE] … left out: <bridges>` and the bridges and the reason are
  listed in `region_<code>_issues.xlsx` beside the report (`issue_log.py`, from Globiled's copy
  of this project); `run_all_regions.py` prints `[OK, INCOMPLETE]`. Run the same command again
  later to add them: the chapters already made are reused (unless `--force`), only the missing
  ones are generated, and the old `_issues.xlsx` is removed once nothing is missing. Before, such
  a bridge was left out without a word. Only a region where no bridge has a chapter is not
  assembled: `region_report.py` then exits with code 2 and a previous `region_<code>.docx` is
  renamed `region_<code>_ΠΡΟΗΓΟΥΜΕΝΗ.docx`, so that it is not taken for this run's report.
  The app's Pilot region report follows the same rule.
- **Bridge photos python-docx refuses are re-encoded** (08/12/2026, `bridge_common/docx_pictures.py`).
  python-docx recognises a JPEG only by "JFIF" or "Exif" at byte 6; photos saved by Adobe software
  start with an "Adobe" segment and were rejected: 11 of the 16 Epirus bridges showed «[Η εικόνα δεν
  είναι διαθέσιμη]». The photo, the influence-line plot and the logos now go in through the shared
  module, which re-encodes such a picture with Pillow. A server status `undefined` (a device the
  server cannot type) counts as no verdict.
- **Each bridge is its own chapter in a region report** (08/12/2026, `region_report._renumber_bridge_chapter`).
  Every bridge heading read «1.», because the lookup ran before the opening chapters were stripped
  and matched «1. Πλαίσιο ερμηνείας…» instead; region reports made in the app also kept «1.x» on
  every subheading. The heading and the numbered subheadings now take the bridge's place in the
  region (1–16 for Epirus), whichever number the chapter was generated with. Test:
  `test_region_numbering.py`.
- **Typos in the region introduction fixed** (08/12/2026, `region_template.docx`): «της εγκατάστασης
  του συστήματος», «λειτουργίας» (×2), «εγκαταστάθηκαν», «αυξημένο όγκο», «καθώς και η επαλήθευση»,
  «τις μετρήσεις», «την επιτάχυνση», Greek «Το» for a Latin «T», «την αξιολόγηση», «την αδιάλειπτη»,
  «την τυπική», «οι παράμετροι αυτές», five stray commas, two double spaces, «SenScope»;
  `template.docx`: «Πίνακας 1: Γενικά στοιχεία» without the space before the colon; `main.py`:
  «εκτός αν υπάρξει υπέρβαση», «τρεις», «ελήφθη», «στα οποία σημειώθηκε υπέρβαση», «τα τέσσερα
  σημαντικότερα Γεγονότα», «κατά τη διάρκεια της περιόδου», «Ώρα» for «Time» in the strain quality
  table; «Αισθητήρας» with its accent in the acceleration table (`sensor_data.py`,
  `bridge_common/accel_fetcher.py`).
- **The «14:00» values: Greek time, last day only, zero shown** (08/12/2026, `sensor_data.py`, `main.py`).
  Strain took 14:00 in the computer's own time zone (a naive `.timestamp()`) and acceleration 14:00
  UTC; both are now 14:00 Europe/Athens on the last pilot day, and the times in the quality tables
  are Greek time (they were UTC, unlabelled: «10:59» next to «κοντά στις 14:00»). The accelerometer
  search had no last-day limit: ΗΠΕ_016_ΒΩΒ AC-01, silent after 17/03, showed a 17/03 sample for a
  period ending 28/04; now it says there is no value near 14:00 of the last day. A strain reading of
  exactly 0.000 με was shown as an empty cell (ΗΠΕ_001_ΑΡΑ SG-03).
  The accelerometer value is the mean of the burst samples that share the nearest timestamp: the
  server returns them in any order, and two runs of the same data differed by up to 0.6 mg.
- **Water-level sensors without a chart say so** (08/12/2026): «Οι καταγραφές στάθμης υδάτων δεν
  ήταν διαθέσιμες κατά τη σύνταξη της αναφοράς», instead of «Παρακάτω παρουσιάζονται…» followed by
  nothing. They need the portal login: the app passes its own, and a command-line run now takes it
  from the app's `credentials.json` when RESENSYS_USERNAME / RESENSYS_PASSWORD are not set
  (`bridge_common/resensys_hosts.py`); before, a command-line run had none of these charts.
- **Do not run the same bridges from the app and the command line at once**: both use
  `Pilot/graphs/<bridge>` and one clears the other's charts (ΗΠΕ_002_ΑΝΝ SG-03 lost its three
  charts on 08/12/2026).
- **Region chapters keep the order the bridges were asked for** in the app (08/12/2026,
  `GUI_Smart_Bridges/bridge_report_adapter.py`): a bridge set aside and retried used to come last.
- **Bridge headings keep their formatting** when renumbered (only the number changes; they stay
  black Arial).
- **A chapter file exists only when finished.** `generate_bridge_docx` renders the cover to
  `.<code>.cover.docx` and writes `<code>.docx` only at the end (`save_docx_atomically`).
  Before, the cover was written under the final name first, so a run that stopped half way
  left a cover-only file that the next region run reused as a finished chapter.

## One bridge / one whole region (`run_bridge.py`, `run_region.py`)

From Globiled's copy of this project (Fotis Gkenas, 30/10/2026), merged 08/12/2026.
The one change from their copy: `run_bridge.py` puts `bridge_common/` on `sys.path` itself
(it imports `bridge_info` before `main.py` has done so).

```cmd
python run_bridge.py ΚΜΑ_001_Β01              :: skipped if output\ΚΜΑ\ΚΜΑ_001_Β01.docx exists
python run_bridge.py ΚΜΑ_001_Β01 --force      :: regenerate anyway
python run_bridge.py ΚΜΑ_001_Β01 --dry-run    :: print name, pilot window, sensors, paths; no report
python run_region.py ΚΜΑ                      :: every bridge of the region, then region_ΚΜΑ.docx
python run_region.py ΚΜΑ --no-regional        :: per-bridge reports only
python run_region.py ΚΜΑ --force              :: regenerate every bridge
python run_region.py ΚΜΑ --dry-run            :: the plan for every bridge; no reports
```

- `run_bridge.py` writes `output/<REGION>/<code_name>.docx` with `main.generate_bridge_docx`,
  retries once on failure and saves `batches/issue_log_<code_name>_<time>.xlsx`. Exit code 0/1.
- `run_region.py` reads `regions/region_<REGION>.txt` (written from `bridges.txt` by the region
  prefix when missing, as `split_by_region.py` does), runs each bridge as above (failures retried
  once at the end), then assembles `output/<REGION>/region_<REGION>.docx` with
  `region_report.py --bridges … --skip-bridge-gen`. Log `batches/run_region_<REGION>.log`, issues
  `batches/issue_log_<REGION>_<time>.xlsx`. Exit code 0 (all done), 1 (a bridge or the region
  report failed), 2 (no bridges for the region). Sets `MAX_API_WORKERS=1` (one API request at a
  time, `api_rate_limiter.py`) unless it is already set.
- `EXTRA_SAVE_DIR` (environment variable, optional): one more copy of every report in
  `<EXTRA_SAVE_DIR>/<REGION>/`.
- `--dry-run` fetches only the bridge metadata, but still writes the issue log when that fails.

## Project Structure

| Path | Purpose |
|------|---------|
| `main.py` | Per-bridge report generator (entry point) |
| `region_report.py` | Combined per-region report (`region_template.docx`) |
| `bridge_info.py` | Bridge API fetching + tag-map building |
| `sensor_data.py` | Sensor data processing |
| `deformation_report_section.py` | Deformation report section |
| `strain_comp_charts.py`, `accel_highrate_charts.py`, `wls_raw_charts.py` | Chart generators |
| `rms_event_detection.py` | The GUI's "Detect events" (RMS energy) method used for the high-rate acceleration charts — byte-identical copy in `bimonthly-bridge-reports-main`; all detector parameters live here and are adjustable with the `--rms-*` flags of `main.py` or `RMS_*` environment variables (table in the Bimonthly README) |
| `cover_page.py` | Cover title block shared with the TER and Bimonthly reports, plus the repair for Greek stored double-encoded in the templates — byte-identical copy in `bimonthly-bridge-reports-main` |
| `strain_cleaning_guard.py` | Guard around `strain_cleaning`: skips cleaning (and says so) on records where its nominal-interval estimate is wrong — byte-identical copy in `bimonthly-bridge-reports-main` |
| `thermal_compensation.py` | The GUI's thermal compensation of strain (trimmed Theil-Sen, referenced to mean temperature) — byte-identical copy in `bimonthly-bridge-reports-main`; needs `scipy` |
| `strain_cleaning.py` | Cleaning of the raw strain record as its own step in `sensor_data.process_strain_data`, before the raw chart, the table statistics and the thermal compensation: gaps split it, burst-rate samples are set aside, settling around restarts and re-zeros is blanked, fragments are dropped. Byte-identical copy in `GUI_Smart_Bridges` (the original) and `bimonthly-bridge-reports-main` |
| `*_checker.py` | Battery / charge / HPA / signal / strain / WLS checkers |
| `data_consumption.py`, `device_type_counter.py` | MySQL consumption / device counting |
| `run_3batches.py`, `run_all_batches.py`, `run_batch.py`, `run_all_regions.py`, `split_bridges.py`, `split_by_region.py` | Batch / region orchestration (inputs: `bridges.txt`) |
| `run_bridge.py`, `run_region.py` | One bridge / one whole region, with one retry and an issue log (section above) |
| `bridges_api_new.php` | Server-side bridge API (credentials via environment) |
| `template.docx`, `region_template.docx` | Report templates (tracked) |
| `logos/`, `ellada2/` | Logos and Greece 2.0 branding used in reports |
| `secrets/.env.example` | Environment variable template (copy to `secrets/.env`) |

## Notes

- **Every report records which code produced it** (08/12/2026, `bridge_common/report_stamp.py`).
  Just before the final save (`main.py`, `region_report.py`), Word's File ▸ Info ▸ Properties ▸ Comments gets e.g.
  `SmartBridges 1.1.45 · Pilot <commit> (<commit date>) · <date time>`; «εκτός εφαρμογής» when run
  outside the app, «+ τοπικές αλλαγές» when tracked files differ from the commit. The log prints the
  same text as `Version: …`. A report without it was not produced by our current code.
- **Shared modules live in this project's `bridge_common/` folder and are edited in
  `75 Software/bridge_common`, not here.** `python bridge_common/sync_common.py` overwrites
  the copies, and refuses to overwrite one edited here by hand. The project's files that
  import a shared module start with a short header that puts `bridge_common/` on the
  import path. `75 Software/bridge_common/README.md` explains the arrangement.
- **Strain, temperature and acceleration are fetched through the shared `resensys_v3.py`**
  (block cache, pacing, retries), the fetcher the Bimonthly project and the GUI use.
  `sensor_data._v3_response` is the one entry point; the chart modules call it too. The
  cache is `output/cache/` here, or `DATA_CACHE_DIR`; a GUI run shares the GUI's cache.
  Two errors of the direct requests this replaced are fixed, so reports produced after this
  change differ from earlier ones:
  - **Acceleration X and Y were the Z axis.** The server ignores the `Q` field, so the old
    request (DF 33000 with `Q=HPA-X`) returned Z-axis data for every axis. Each axis now
    uses its own DF code: 32800 for X, 32900 for Y, 33000 for Z.
  - **Request windows were 2-3 h late.** The report period is in Greek local time, but it
    was sent as UTC. It is now converted, which also applies to the water-level and portal
    acceleration charts (`resensys_time.py`); those also used to drop the last day.
  Checked against the server on 27/09/2026: for one strain gauge and one accelerometer, the
  new path returns exactly the rows a direct request for the same local window returns.

- **A server outage no longer leaves silent holes or lost reports** (`report_batch.py`,
  byte-identical in every bridge-report project and the GUI). Every fetcher calls
  `note_gave_up()` when it abandons a request after its last retry on a server error (not on
  a 4xx). A bridge during which that happened is set aside, the run continues with the next,
  and the set-aside ones are generated again afterwards, `DEFER_RETRY_ROUNDS` (2) times, each
  after `DEFER_COOLDOWN_S` (10 min); after `DEFER_PAUSE_AFTER` (3) consecutive unavailable
  bridges the run pauses for the cool-down. A bridge still unavailable on the last retry is
  named in the log as NOT issued. Before, this project wrote the report with the missing
  data simply absent.
- **No report with missing data** (17/11/2026, the same rule in every generator):
  `report_batch.download_failures()` counts the downloads given up on and, where the shared
  v3 fetcher is used, every block it could not fetch (4xx included; an empty answer is not a
  failure). The generator reads it before and after one report and, when it rose, prints
  `[NOT ISSUED] … data missing` and saves nothing — a document with a hole in its data is not
  a report, and one on disk would be taken for finished. Server failures are retried by the
  batch runner; a 4xx needs the request or the credentials corrected. Documents are saved
  atomically (`report_batch.save_docx_atomically`: temporary file, then rename), so a failed
  save leaves no partial file.
  In this project the rule also covers a sensor whose strain/acceleration fetch failed
  (`fetch_failed` from `sensor_data.process_all_sensor_data`, an exception or a give-up, not
  "no data"); the cover `render_docx` had written is removed with the rest.

- **Installation date.** A bridge's sensors were installed on the first day of its
  pilot report period (`Pilot_Date_Start`, after the manual overrides in
  `bridge_info.py`); there are no measurements before it. `bridge_info.installation_date()`
  reads it and `clamp_window()` truncates any report window that starts earlier to that
  day, printing a warning (and another when the whole window ends before it). The same
  rule lives in the Bimonthly, TER and Monthly projects.
- Generated reports, charts, logs, batch splits and secrets are not tracked by git (see `.gitignore`)
- `secrets/.env` is required locally for API access (see Secrets above)
- **Each run starts from an empty `graphs/<bridge>/`.** The sections pick up charts and
  statistics from that folder by file pattern, so the charts, `*_stats.csv` files and event
  plots of the previous run are deleted before anything is fetched. Left in place, they went
  into the new report unmarked whenever a fetch failed or the period changed. The data
  itself is not lost: it is in the block cache, and a rerun rebuilds the charts from there.
- **A failed fetch is reported as a failed fetch.** A sensor left without data because the
  server did not answer (error, timeout, no API key) is tracked separately from a sensor the
  server answered for with nothing (`sensor_data.process_all_sensor_data` returns the names
  under `fetch_failed`). An empty section then says the data were not available when the
  report was written, a table missing some sensors names them underneath, and the status
  tables give the reason a check gave no verdict in words instead of the upstream error.
- **The status tables show each reading's own time**, or "—" when there is none, instead of
  the last day of the period at 14:00 on every row.
- **A bad verdict is printed as a bad verdict** (04/11/2026). When the server answers a status
  check with a reading it judges bad, the row shows the value, the verdict («ΑΔΥΝΑΜΗ» for the
  battery, «Κακή»/«Κακό» elsewhere) and the reading's time (`main._checked_bad`). Before, only
  a good verdict reached the table and a weak battery was printed like a failed check, "—  N/A
  Ο έλεγχος δεν ολοκληρώθηκε", so its voltage was lost. Pointed out in Globiled's review of
  03/11/2026.
- **Three verdicts: good, bad, or none** (08/12/2026, taken from Globiled's `status_client.py`
  of 03/11/2026). For a device with no recent reading the server answers
  `{"status": "no_data", "reason": "No battery reading in the last 24 hours"}`. That used to
  count as bad and was printed as «ΑΔΥΝΑΜΗ». Now `status_checker` returns `verdict` True,
  False or None, and a row without a verdict shows the value and time if any, «N/A» and the
  server's reason in Greek (`status_checker.REASONS_EL`; an unknown English reason becomes
  a general Greek sentence). Status words are matched at the start of a word with accents
  and case ignored («ΑΔΥΝΑΜΗ», "abnormal", "offline", "not ok" are bad; "below", "slow" are
  not "low"). A status word the module does not know is shown as «Απάντηση του διακομιστή:
  «…»» instead of claiming there was no verdict. A 200 answer that is not an object or
  carries `error` is a failed check. The status requests go through `api_rate_limiter`, and
  429/5xx answers are retried 5 times (1-2-4-8 s with jitter; a Retry-After is honoured up
  to 300 s); the last failure counts as a failed download, so the report is set aside and
  redone later. The strain and HPA checks are not run when their table shows 14:00 values,
  so a failure in a check whose answer is not used cannot withhold the report.
  Tests: `test_status_checker.py`.
- **A 14:00 value shows that the sensor was measuring, nothing more.** In a past period the
  strain and acceleration tables take the sample nearest 14:00 of the last day. Since
  24/12/2026 (the user's decision) the status is «Καλή» when there is such a value, with
  «Μέτρηση κοντά στις 14:00 της τελευταίας ημέρας» (strain: «χωρίς αντιστάθμιση
  θερμοκρασίας», since the value is the cleaned series, not the compensated one), and «—» with
  «Δεν υπάρχει τιμή κοντά στις 14:00 της τελευταίας ημέρας» when there is none. From 08/12 to
  24/12/2026 these rows said «N/A … δεν έγινε αξιολόγηση ποιότητας».
- **The battery table is today's battery.** The check reads the current state, so a sentence
  under the table says the values are those of the day the report was written. A check the
  server did not answer (mostly HTTP 503) reads «Μη διαθέσιμη κατά τη σύνταξη της αναφοράς».
- **The last column of the summary tables is "Διακύμανση (μέγ. − ελάχ.)"**: maximum minus
  minimum over the whole period, which is what it always held under the former name
  "Ημερήσια διακύμανση".
- **The strain charts of the main text are the four sensors with the largest variation**,
  `|max − min|` in με over the period (`main._strain_selection`), not the four
  with the largest absolute reading, which ranked the gauges by their zero offset. The text
  states how many sensors have data ("από τους Χ αισθητήρες παρουσιάζονται ενδεικτικά οι
  τέσσερις με τη μεγαλύτερη διακύμανση"). A gauge whose span exceeds 2000 με
  (`_STRAIN_CHART_MAX_RANGE`) is not chosen, since such a span is a fault of the gauge, not
  the bridge's response; its table row is unchanged (24/12/2026).
- **Two gauges with one and the same strain series: only one is reported**
  (`sensor_data._series_fingerprint`, 25/12/2026). The Resensys server answers some pairs of
  device IDs with identical rows (ΑΤΤ_007, ΑΤΤ_047, ΑΤΤ_050, ΔΕ_023). The gauge without a
  temperature series of its own is taken for the copy, otherwise the later one; it is treated
  as a gauge without data, the log names it, and the report says nothing about it. Which of
  the two really owns the data is not known until the server is corrected.
- **The compensated-strain chart pairs its two series by position**, not by timestamp: a join
  on timestamps that could not be read asked for n × n rows («Unable to allocate 934 GiB»).
- **Acceleration is cleaned before statistics, charts and events** (`sensor_data._clean_accel`;
  constants `ACCEL_SETTLING_HOURS`, `ACCEL_SATURATION_MG`, `ACCEL_FLAT_STD_MG`): the first 48 h
  after the installation date are set aside, readings at the sensor's range limit (±1900 mg; 1950 until 24/12/2026)
  are dropped, and an axis whose reading does not vary is left out with a note under the table.
- **Acceleration events are only what the RMS detection finds.** The fallbacks that cut windows
  by sample count are no longer used; when no event clears the threshold the report says so.
- **Data consumption has no fallback figure.** When the MySQL reading is not available the
  report says so; the "(est.)" value it used to print was the size of this program's own API
  downloads, not the gateways' cellular consumption. The MySQL server is `20.123.85.147:3306`
  (`SQL_HOST`; since 24/12/2026, `resensys.net` is read as that host) with the login in
  `SQL_USERNAME` / `SQL_PASSWORD`, which the app exports.

## Measurement source

Pilot reports default to `--measurement-source db`. The bridge and regional
runners can select the Resensys API with `--measurement-source api`. Legacy
batch scripts read `PILOT_MEASUREMENT_SOURCE`.

Database mode uses the demo service's read-only reader and its TLS configuration.
It verifies sensor registration and uses the selected database for figures and
historical status tables. The status tables show the last available sample on
the final reporting day (UTC) without assigning a condition verdict. Charts and
temporary caches are isolated by run. Bridge metadata, photos and OneDrive
influence lines retain their own sources.

Use `--influence-lines-dir` on `region_report.py` to load validated PNG/TXT
pairs and notes from a local export. Otherwise the runners stage OneDrive
influence lines for the requested bridges.

Where Globiled's database and OneDrive sync are not installed (the Smart
Bridges app, the PCs outside Globiled), run with `--measurement-source api`;
the app sets `PILOT_MEASUREMENT_SOURCE=api` itself. Without
`../bridges_excell/daily_sync.py` the influence lines come from the Bridges
API, as before 24/12/2026, and the log says so.

## Server: Old server / New server

API mode supports two Resensys v3 servers. **New server** is Resensys's
read-only staging API,
`https://greece-api.resensys.cloud/staging/api/v3`, with its own key (sent in
the same `X-API-Key` header). **Old server** is the server used until then,
`https://greece-api.resensys.cloud/api/v3`.

Run from the Smart Bridges GUI, the choice is made there (Settings ▸ Server)
and passed to this project; nothing needs setting here. Run on its own:

| Variable | Meaning |
| --- | --- |
| `RESENSYS_API_SERVER` | `live` (`old`) is the default in API mode; select `staging` (`new`) explicitly |
| `API_KEY_NEW` | the New server's key; if unset, `API_KEY_NEW` from the GUI's `credentials.json`. |
| `RESENSYS_API_ROOT_NEW` | optional: another New server root (default above) |
| `RESENSYS_API_KEY_HEADER` | optional: the header the key is sent in (default `X-API-Key`) |

The switch is in `bridge_common/resensys_hosts.py`. Staging requests use the
staging key from the selected profile.

The staging base URL is `https://greece-api.resensys.cloud/staging`, but its
v3 routes are under `/api/v3`; the bare `/staging/...` answers "This route is
disabled". It is read-only, and it answers HTTP 500 (not 204 "no data") to a
request whose window holds no samples.
