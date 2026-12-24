# Example Starter Kit

This folder contains a **100% synthetic, anonymized** starter kit showing the exact Excel workbooks, JSON configs, CSV mappings, and generated optical survey outputs used by this repository. You can open, inspect, edit, and run the generator on these files without any real department or student data.

## Folder layout

```text
examples/
├── course_mapping.csv                                  # Legacy template CLO/SO mapping example
├── course_overrides.csv                                # Per-batch or per-scan course override example
├── catalogs/                                           # Alternative single-source catalog formats (same 5 courses)
│   ├── excel/course_catalog.xlsx                       # Single tabular Excel workbook (Courses, CLOs, Course_SOs, SO_Wordings)
│   ├── yaml/                                           # Git-friendly YAML catalog (courses.yaml + outcomes.yaml)
│   └── csv/                                            # UTF-8 CSV catalog (courses.csv, clos.csv, course_sos.csv, outcomes.csv)
├── source_forms/
│   └── Excel/
│       ├── legacy_courses.json                         # Course defined without an Excel workbook (ME301)
│       ├── Undergraduate/
│       │   ├── ABET_ME101_2023.xlsx                    # 3 CLOs, SOs 1 & 2 (clo grading + Survey sheets)
│       │   └── ABET_ME201_2023.xlsx                    # 4 CLOs, SOs 1, 3 & 7 (clo grading + Survey sheets)
│       ├── Graduate/
│       │   ├── ABET_ME501_Survey.xlsx                  # 500-level combined BSc / MS / PhD survey
│       │   └── ABET_ME601_Survey.xlsx                  # 600-level combined MS / PhD survey
│       └── ProgramEvaluation/
│           ├── YuksekLisansDegerlendirme.xlsx          # MS main evaluation workbook (live formulas)
│           └── DoktoraDegerlendirme.xlsx               # PhD main evaluation workbook (live formulas)
└── generated/                                          # Output from --examples --all
    ├── PDF/                                            # Printable A4 optical survey PDFs + missing_courses.csv
    ├── Typst/                                          # Editable Typst source snapshots
    └── optical_v1/                                     # Bubble/marker coordinate JSON files for MATLAB
```

## Quick start (test the examples)

Install Python dependencies from the project root and run:

```powershell
python src/generate_optical_surveys.py --examples --all
```

This generates:

- `ME101`, `ME201` (undergraduate `BSc` optical forms)
- `ME301` (undergraduate form from `legacy_courses.json`)
- `ME501` (500-level combined `BSc / MS / PhD` form; SO 1 & SO 4 have separate MS and PhD rows)
- `ME601` (600-level combined `MS / PhD` form)
- `examples/generated/PDF/missing_courses.csv` listing `ME502` (in `Etki` but missing a Survey workbook) and `ME602` (listed without a Survey workbook or `Etki` weights)

### Try the alternative catalog formats

All three catalog examples describe the exact same 5 courses (`ME101`, `ME201`, `ME301`, `ME501`, `ME601`) and produce identical optical forms:

```powershell
# Single tabular Excel workbook
python src/generate_optical_surveys.py --catalog examples/catalogs/excel/course_catalog.xlsx --all --institution "EXAMPLE UNIVERSITY"

# YAML catalog (pass either courses.yaml or the folder)
python src/generate_optical_surveys.py --catalog examples/catalogs/yaml/courses.yaml --all --institution "EXAMPLE UNIVERSITY"

# CSV catalog directory
python src/generate_optical_surveys.py --catalog examples/catalogs/csv --all --institution "EXAMPLE UNIVERSITY"
```

## Adapt for your own department

1. Copy `examples/source_forms/Excel/` to `templates/source_forms/Excel/` (which is gitignored so your real data stays private).
2. Replace the example course workbooks with your own courses:
   - **Undergraduate (`Undergraduate/`)**: Filename pattern `ABET_<COURSE>_<VERSION>.xlsx` with a `Survey` sheet. The optional `clo` sheet demonstrates how instructors can compute 4–1 CLO and SO scores from assignment grades using Excel formulas.
   - **Graduate (`Graduate/`)**: Filename pattern `ABET_<COURSE>_Survey.xlsx` with a `Survey` sheet.
   - **No-Excel fallback (`legacy_courses.json`)**: Define courses directly in JSON instead of creating an `.xlsx` file.
   - **Main evaluation workbooks (`ProgramEvaluation/`)**: Keep `YuksekLisansDegerlendirme.xlsx` and `DoktoraDegerlendirme.xlsx` with sheets `PÇ`, `MezunAnket`, `Not Temelli`, `Etki`, and `Hesap` — or rename them freely and update the generator config/CLI flags.
3. Customize filenames, worksheet name, and printed university/department headers either by editing the configuration block at the top of `src/generate_optical_surveys.py` or by passing CLI flags:

```powershell
python src/generate_optical_surveys.py --all `
  --source-dir templates/source_forms/Excel `
  --ms-workbook path/to/MS_Evaluation.xlsx `
  --phd-workbook path/to/PhD_Evaluation.xlsx `
  --effects-sheet Etki `
  --institution "YOUR UNIVERSITY" `
  --department "YOUR DEPARTMENT"
```

## Notes on Excel sheets

- **`clo` sheet (Undergraduate workbooks)**: Green cells are assignment-to-CLO weights (each row sums to `1.00`). Blue cells are minimum grade thresholds for scores `4 / 3 / 2 / 1`. All 100–0 scores, 4–1 ratings, CLO averages, and outcome averages are live formulas.
- **`ProgramEvaluation/` workbooks**:
  - `PÇ`: Program outcome definitions (`PÇ1`–`PÇ8`).
  - `MezunAnket`: Alumni survey averages (0–4 scale).
  - `Not Temelli`: Grade-based outcome scores per course (`B:I`) and auto-calculated active flags (`J:Q`).
  - `Etki`: Impact weights (`1`–`5`) in `B:I`, effective weights (`J:Q`), and total weight row. Any non-zero entry links that outcome to the course.
  - `Hesap`: Weighted course scores and `IFERROR`-guarded weighted averages per outcome.
