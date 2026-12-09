# ABET Survey Automation

MATLAB sorts scanned ABET course surveys, aligns them to the form templates, and exports response counts and averages for course learning outcomes, student outcomes, and attendance.

## Requirements

- **MATLAB** R2022b or newer with **Image Processing Toolbox** and **Computer Vision Toolbox** (optional **Parallel Computing Toolbox** accelerates legacy extraction).
- **Python** 3.10 or newer with dependencies from `requirements.txt` (needed only when generating printable optical forms):

```powershell
pip install -r requirements.txt
```

## Process a semester

1. Scan one page per TIFF at 200 DPI or higher. Use grayscale or black and white.
2. Put individual optical TIFFs directly in `terms/2026_Fall/raw/`. For legacy forms, use a batch subfolder under `raw/` and keep each batch to one course. A batch can contain both form formats. The batch folder can use any name unique within the semester.
3. Open this project in MATLAB and run the command below. For another semester, substitute its name. Calling `run_abet` for an empty semester creates its `raw` and `runs` folders and prints the intake path.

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

- `run_abet.m` is the entry point. `src/` contains the shared OCR, optical/legacy extraction, and form generation functions.
- `examples/` provides synthetic starter CSVs (`examples/course_mapping.csv`, `examples/course_overrides.csv`) to set up local `templates/` and `terms/` directories.
- `templates/optical_v1/` (local, gitignored) contains the coordinate JSON files used by MATLAB.
- `templates/source_forms/PDF/optical_v1/` (local, gitignored) contains the printable optical forms and `missing_courses.csv`.
- `templates/source_forms/Typst/optical_v1/` (local, gitignored) contains the generated Typst sources.
- `templates/2023/` (local, gitignored) contains the JPEG form templates and `course_mapping.csv` (see `examples/course_mapping.csv` for format). Keep the mapping and templates together. A later set can use `templates/YYYY/`, filenames such as `ABET_ME303_YYYY.jpg`, and the `TemplateVersion="YYYY"` option.
- `templates/source_forms/Excel/` (local, gitignored) contains the editable ABET course form workbooks (and optional `legacy_courses.json` for courses without an Excel workbook). `templates/source_forms/PDF/` contains the printable forms exported from those workbooks.

## Generate optical forms

From the project root, with `requirements.txt` dependencies installed in Python, run:

```powershell
python src/generate_optical_surveys.py --all
```

The generator reads the current course Excel forms (under `templates/source_forms/Excel/` and `templates/source_forms/Excel/Graduate/`) and the MS and PhD Etki sheets. Close any open course or MS workbook first if Excel has it locked. You can generate selected courses by passing their codes instead of `--all`.

An SO marked in either Etki sheet appears on the combined form. SO 1 and SO 4 each have an MS row and a PhD row when included. All other SOs use one shared row. On 500-level forms, BSc students use the MS rows. The optical reader identifies the marked program first and counts the applicable rows.

## Data & Privacy

Local scan batches, reports, manifests, archives, department workbooks, and institution-specific templates (`terms/`, `templates/`, `Archive/`, and root `*.xlsx` / `*.xls` / `*.csv`) are excluded via `.gitignore` so real survey scans, student records, and accreditation data are never committed to version control.

## License

This project is licensed under the **GNU General Public License v3.0 (GPL-3.0)**. See [LICENSE](LICENSE) for the full license text.
