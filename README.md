# ABET Survey Automation

MATLAB processes legacy `2023` scanned ABET course surveys, while a fast parallel Python reader processes the new `optical_v1` forms (no MATLAB license required for optical forms). Both align scans to the templates and export response counts and averages for course learning outcomes, student outcomes, and attendance.

## Requirements

- **Python** 3.10 or newer with dependencies from `requirements.txt` (used for generating printable optical forms **and** running the parallel `optical_v1` reader):

```powershell
pip install -r requirements.txt
```

- **MATLAB** R2022b or newer with **Image Processing Toolbox** and **Computer Vision Toolbox** (needed only for legacy `2023` forms via `run_abet.m`; optional **Parallel Computing Toolbox** accelerates legacy extraction).

## Process a semester

1. Scan one page per TIFF at 200 DPI or higher. Use grayscale or black and white.
2. Put individual optical TIFFs directly in `terms/2026_Fall/raw/`. For legacy forms, use a batch subfolder under `raw/` and keep each batch to one course. A batch can contain both form formats. The batch folder can use any name unique within the semester.

### Optical forms (`optical_v1`) — Python (parallel, recommended)

Run from the project root (substitute another semester as needed):

```powershell
python run_optical.py 2026_Fall
```

Optional flags:

- `--workers N`: number of parallel worker processes (default: CPU count, capped at scan count)
- `--debug`: write alignment overlay PNGs and per-bubble fill fraction CSVs
- `--template-dir <path>`: custom directory of `*_Survey.json` coordinate files

Any scan in a batch subfolder that is not recognized as an `optical_v1` form is marked `Review` so you can process legacy batches with MATLAB below.

### Legacy forms (`2023`) — MATLAB

Open this project in MATLAB and run:

```matlab
runDir = run_abet("2026_Fall");
```

Run the same command again after adding scans or correcting course assignments. Each call processes all the current semester scans and writes to a new run directory. MATLAB can call `run_abet` from any current folder once the ABET project root is on its search path.

## Review a run

`run_abet` returns the path to the run directory.

- `reports/ABET_ME303.xlsx` is an example of a legacy report. Undergraduate optical forms go to `reports/ME303_Optical.xlsx`. Graduate optical forms produce one report per program (for example `reports/ME511_Optical_BSc.xlsx`, `reports/ME511_Optical_MS.xlsx`, `reports/ME511_Optical_PhD.xlsx` for 500-level courses, and `_MS` / `_PhD` for 600-level courses), each containing `Summary` and `Responses` sheets for that program.
- `manifest.csv` records each scan's original TIFF path, course, template version, status, and report. The `Original` column gives the full path and `Staged` gives the original file's path relative to the run folder.
- Filter `manifest.csv` for `Status=Review` to find scans needing review and open the TIFF at its `Original` path. Legacy OCR needs three agreeing pages per batch. Optical forms use the four corner marks for orientation and read the course code from each aligned header. A missing or multiply marked program choice sends the optical scan to review. Multiple marks on a question leave that answer blank and appear in the manifest detail.
- The readers open scans directly from the semester's `raw/` folder. Runs contain reports and status files, plus diagnostics when requested.
- `run_status.txt` records whether processing completed and how many scans were reported, need review, or failed extraction.

Assign a known course to a review batch or loose optical scan by adding a row like the one below to the semester's `course_overrides.csv` (see `examples/course_overrides.csv`) and running the semester again (for loose optical TIFFs, use the filename stem without extension as `Batch`; overrides also replace misread header codes). If a batch contains multiple legacy courses, split it into separate `raw/` batch folders first.

```csv
Batch,Course
scanner_batch_07,ME303
```

Turn on optional alignment overlays and raw response measurements for both legacy and optical forms with `run_abet("2026_Fall", Debug=true)`.

## Project files

- `run_optical.py` is the parallel Python entry point for `optical_v1` forms (`src/abet_process_optical_scans.py`).
- `run_abet.m` is the MATLAB entry point for legacy `2023` forms (and mixed batches). `src/` contains the shared OCR, optical/legacy extraction, and form generation functions.
- `examples/` provides a complete, anonymized starter kit: CSV mappings (`course_mapping.csv`, `course_overrides.csv`), editable Excel workbooks (`examples/source_forms/Excel/{Undergraduate,Graduate,ProgramEvaluation}`), `legacy_courses.json`, generated sample optical outputs (`examples/generated/`), and a setup guide (`examples/README.md`).
- `templates/optical_v1/` (local, gitignored) contains the coordinate JSON files used by MATLAB.
- `templates/source_forms/PDF/optical_v1/` (local, gitignored) contains the printable optical forms and `missing_courses.csv`.
- `templates/source_forms/Typst/optical_v1/` (local, gitignored) contains the generated Typst sources.
- `templates/2023/` (local, gitignored) contains the JPEG form templates and `course_mapping.csv` (see `examples/course_mapping.csv` for format). Keep the mapping and templates together. A later set can use `templates/YYYY/`, filenames such as `ABET_ME303_YYYY.jpg`, and the `TemplateVersion="YYYY"` option.
- `templates/source_forms/Excel/` (local, gitignored) contains the editable source workbooks organized into:
  - `Undergraduate/` (`ABET_ME*_*.xlsx` with `clo` grading and `Survey` sheets)
  - `Graduate/` (`ABET_ME*_Survey.xlsx`)
  - `ProgramEvaluation/` (`YuksekLisansDegerlendirme.xlsx` and `DoktoraDegerlendirme.xlsx`)
  - `legacy_courses.json` (optional definitions for courses without an Excel workbook)
- `templates/source_forms/PDF/` contains the printable forms exported from those workbooks.
- `Archive/` (local, gitignored) stores historical snapshots, course assessment files, exported zips, and earlier Typst pilot drafts.

## Generate optical forms

From the project root, with `requirements.txt` dependencies installed in Python, run:

```powershell
python src/generate_optical_surveys.py --all
```

To try the generator immediately using the anonymized starter kit (no private files required):

```powershell
python src/generate_optical_surveys.py --examples --all
```

The generator reads the course Excel forms under `templates/source_forms/Excel/Undergraduate/` and `templates/source_forms/Excel/Graduate/` (falling back to flat `templates/source_forms/Excel/` if present) and the MS and PhD `Etki` sheets under `templates/source_forms/Excel/ProgramEvaluation/` (falling back to the project root if present). Close any open course or MS workbook first if Excel has it locked. You can generate selected courses by passing their codes instead of `--all`.

Workbook filenames, subfolder names, the `Etki` sheet name, and the printed institution/department headers can be edited in the configuration block at the top of `src/generate_optical_surveys.py` or overridden via CLI flags:

- `--catalog`: use a unified course catalog instead of per-course Excel forms — accepts:
  - a single tabular Excel workbook (`course_catalog.xlsx` with `Courses`, `CLOs`, `Course_SOs`, and optional `SO_Wordings` sheets)
  - a YAML file (`courses.yaml` with optional sibling `outcomes.yaml`) or directory containing it
  - a CSV directory (`courses.csv`, `clos.csv`, `course_sos.csv`, and optional `outcomes.csv`)
- `--source-dir`: custom `Excel/` root directory
- `--ms-workbook` / `--phd-workbook`: custom paths for the MS and PhD program evaluation workbooks
- `--effects-sheet`: worksheet name containing course-to-SO weights (default: `Etki`)
- `--institution` / `--department`: custom header text printed on the optical forms
- `--output-dir`: write all generated `.pdf`, `.typ`, and `.json` files into one directory

See [examples/README.md](examples/README.md) for runnable starter files covering all four source formats.

An SO marked in either Etki sheet appears on the combined form. SO 1 and SO 4 each have an MS row and a PhD row when included. All other SOs use one shared row. On 500-level forms, BSc students use the MS rows. The optical reader identifies the marked program first and counts the applicable rows.

## Data & Privacy

Local scan batches, reports, manifests, archives, department workbooks, and institution-specific templates (`terms/`, `templates/`, `Archive/`, and root `*.xlsx` / `*.xls` / `*.csv`) are excluded via `.gitignore` so real survey scans, student records, and accreditation data are never committed to version control.

## License

This project is licensed under the **GNU General Public License v3.0 (GPL-3.0)**. See [LICENSE](LICENSE) for the full license text.
