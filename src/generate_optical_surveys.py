"""Build optical survey PDFs, editable Typst snapshots, and reader coordinates."""

import argparse
import csv
import json
import math
import re
from pathlib import Path
from tempfile import TemporaryDirectory

import typst
from openpyxl import load_workbook

try:
    import yaml
except ImportError:  # Zero-dependency fallback parser is used for catalog YAML files.
    yaml = None


# ---------------------------------------------------------------------------
# Editable configuration (filenames, folder layout, sheet name, and headers)
# ---------------------------------------------------------------------------
ROOT = Path(__file__).resolve().parents[1]

DEFAULT_EXCEL_ROOT = ROOT / "templates" / "source_forms" / "Excel"
EXAMPLES_EXCEL_ROOT = ROOT / "examples" / "source_forms" / "Excel"

UNDERGRAD_SUBDIR = "Undergraduate"
GRADUATE_SUBDIR = "Graduate"
PROGRAM_EVAL_SUBDIR = "ProgramEvaluation"
LEGACY_COURSES_FILENAME = "legacy_courses.json"

MS_WORKBOOK_FILENAME = "YuksekLisansDegerlendirme.xlsx"
PHD_WORKBOOK_FILENAME = "DoktoraDegerlendirme.xlsx"
EFFECTS_SHEET_NAME = "Etki"

INSTITUTION_NAME = "BOĞAZİÇİ UNIVERSITY"
DEPARTMENT_NAME = "DEPARTMENT OF MECHANICAL ENGINEERING"
EXAMPLE_INSTITUTION_NAME = "EXAMPLE UNIVERSITY"
EXAMPLE_DEPARTMENT_NAME = "DEPARTMENT OF MECHANICAL ENGINEERING"

DEFAULT_OUTPUT_DIRS = {
    ".pdf": ROOT / "templates" / "source_forms" / "PDF" / "optical_v1",
    ".typ": ROOT / "templates" / "source_forms" / "Typst" / "optical_v1",
    ".json": ROOT / "templates" / "optical_v1",
}
EXAMPLES_OUTPUT_DIRS = {
    ".pdf": ROOT / "examples" / "generated" / "PDF",
    ".typ": ROOT / "examples" / "generated" / "Typst",
    ".json": ROOT / "examples" / "generated" / "optical_v1",
}
# ---------------------------------------------------------------------------

BUBBLE_RADIUS_MM = 1.7
RATINGS = (4, 3, 2, 1)
ATTENDANCE = ("0–25%", "25–50%", "50–75%", "75–100%")

EXCLUDED_GRADUATE_COURSES = {
    "ME579", "ME599", "ME690", "ME699", "ME69A", "ME69B", "ME69C", "ME69D",
}
COURSE_CODE = re.compile(r"ME[1-6]\d[\dA-Z]")

UNDERGRAD_SO_WORDINGS = {
    1: "Have an ability to identify, formulate, and solve complex engineering problems by applying principles of engineering, science, and mathematics",
    2: "Have an ability to apply engineering design to produce solutions that meet specified needs with consideration of public health, safety, and welfare, as well as global, cultural, social, environmental, and economic factors",
    3: "Have an ability to communicate effectively with a range of audiences",
    4: "Have an ability to recognize ethical and professional responsibilities in engineering situations and make informed judgments",
    5: "Have an ability to function effectively on a team whose members together provide leadership, create a collaborative and inclusive environment, establish goals, plan tasks, and meet objectives",
    6: "Have an ability to develop and conduct appropriate experimentation, analyze and interpret data, and use engineering judgment to draw conclusions",
    7: "Have an ability to acquire and apply new knowledge as needed, using appropriate learning strategies",
}

GRADUATE_SO_WORDINGS = {
    "MS": {
        1: "An ability to acquire fundamental scientific and mathematical knowledge required to analyze and solve advanced-level problems in mechanical engineering and related fields",
        2: "An ability to conduct literature review, identify original contributions and propose a research plan",
        3: "An ability to conduct independent research within their area of expertise, following a research plan and taking responsibility for strategically overcoming challenges",
        4: "An ability to apply theoretical, computational and experimental techniques as well as information and communication technologies to solve advanced problems, contributing to the relevant literature",
        5: "An ability to engage in effective collaborations with other engineers and researchers, and show leadership",
        6: "An ability to critically evaluate the knowledge and skills acquired at the level of expertise in the field and demonstrate self-learning skills",
        7: "An ability to effectively communicate research processes and results through written and oral presentations, journal articles, conference papers and patents",
        8: "An ability to act in accordance with universal principles of ethics",
    },
    "PhD": {
        1: "An ability to acquire fundamental and advanced scientific and mathematical knowledge required to analyze and solve highly complex problems in mechanical engineering and related fields",
        4: "An ability to apply and develop novel theoretical, computational, and experimental techniques, while using cutting-edge information and communication technologies to address complex problems and make significant contributions to the relevant literature",
    },
}


TYPST_LAYOUT = r"""
#set document(title: survey.course + " | " + survey.title, author: survey.institution)

#let marker-size = 4mm
#let marker-inset = 8mm
#let marker-center = marker-inset + marker-size / 2
#let marker-shape(shape) = {
  if shape == "circle" {
    circle(radius: marker-size / 2, fill: black, stroke: none)
  } else if shape == "triangle" {
    polygon(
      (marker-size / 2, 0mm), (marker-size, marker-size), (0mm, marker-size),
      fill: black, stroke: none,
    )
  } else {
    rect(width: marker-size, height: marker-size, fill: black, stroke: none)
  }
}

#let markers = (
  (corner: "top_left", shape: "square", align: top + left, dx: marker-inset, dy: marker-inset, x: marker-center, y: marker-center),
  (corner: "top_right", shape: "circle", align: top + right, dx: -marker-inset, dy: marker-inset, x: 210mm - marker-center, y: marker-center),
  (corner: "bottom_left", shape: "triangle", align: bottom + left, dx: marker-inset, dy: -marker-inset, x: marker-center, y: 297mm - marker-center),
  (corner: "bottom_right", shape: "square", align: bottom + right, dx: -marker-inset, dy: -marker-inset, x: 210mm - marker-center, y: 297mm - marker-center),
)

#set page(
  paper: "a4",
  margin: (x: 16mm, y: 15mm),
  background: {
    for mark in markers {
      place(mark.align, dx: mark.dx, dy: mark.dy, marker-shape(mark.shape))
    }
  },
)
#set text(font: "Arial", size: 9.4pt, lang: "en")
#set par(leading: 0.37em, spacing: 0pt)

#for mark in markers [
  #metadata((
    corner: mark.corner,
    shape: mark.shape,
    page: 1,
    x_mm: mark.x / 1mm,
    y_mm: mark.y / 1mm,
    size_mm: marker-size / 1mm,
  )) <omr-marker>
]

#let bubble-radius = survey.bubble_radius_mm * 1mm
#let answer-column = 10mm
#let answer-columns = (answer-column,) * 4
#let answer-align = (center + horizon,) * 4
#let border = 0.35pt + luma(173)
#let panel = luma(240)

// Query <omr-bubble> for printed circle centers measured from the top-left of the page.
#let bubble(item, value, programs) = box(
  width: 2 * bubble-radius,
  height: 2 * bubble-radius,
)[
  #place(top + left, circle(radius: bubble-radius, fill: white, stroke: 0.65pt + black))
  #place(top + left, context {
    let pos = here().position()
    [#metadata((
      item: item,
      value: value,
      programs: programs,
      page: pos.page,
      x_mm: (pos.x + bubble-radius) / 1mm,
      y_mm: (pos.y + bubble-radius) / 1mm,
      radius_mm: bubble-radius / 1mm,
    )) <omr-bubble>]
  })
]

#let program-option(name) = grid(
  columns: (2 * bubble-radius, 6.4mm),
  column-gutter: 1.1mm,
  align: left + horizon,
  bubble("program", name, (name,)),
  text(size: 8.8pt, weight: "bold", top-edge: "cap-height", bottom-edge: "baseline", name),
)

#let outcome-cells(item) = {
  let tag = if item.programs == survey.programs {
    strong(item.name)
  } else {
    let audience = if item.programs.len() == 1 { item.programs.first() + " only" } else { item.programs.join(" / ") }
    [#strong(item.name) #linebreak() #text(size: 8pt, weight: "bold", audience)]
  }

  (
    table.cell(fill: if item.programs != survey.programs { panel })[#tag],
    [#item.wording],
    ..survey.ratings.map(value => bubble(item.id, value, item.programs)),
  )
}

#let outcome-table(title, items) = table(
  columns: (17mm, 1fr, ..answer-columns),
  align: (left + horizon, left + horizon, ..answer-align),
  inset: (x: 2mm, y: 1.65mm),
  stroke: (x, y) => (bottom: border),
  table.cell(colspan: 2, fill: panel)[#strong(title)],
  ..survey.ratings.map(value => table.cell(fill: panel)[#strong(str(value))]),
  ..items.map(outcome-cells).flatten(),
)

#align(center)[
  #text(size: 10pt, weight: "bold", tracking: 0.5pt)[#survey.institution] #linebreak()
  #text(size: 9pt, tracking: 0.45pt)[#survey.department] #linebreak()
  #v(1.8mm)
  #text(size: 19pt, weight: "bold", survey.title)
]

#v(3mm)
#grid(
  columns: (1fr, auto),
  align: horizon,
  [#text(size: 11pt, weight: "bold")[#survey.course_label #h(1mm) #survey.course_title]],
  grid(
    columns: (auto, 24mm),
    column-gutter: 1.5mm,
    align: left + horizon,
    [Semester],
    box(width: 24mm, height: 3mm, stroke: (bottom: 0.45pt + black)),
  ),
)
#v(2.5mm)
Thank you for your time and effort to respond to this survey. Your answers will be used to assess the
outcomes of our Mechanical Engineering program.

#if survey.programs.len() > 1 {
  let count = survey.programs.len()
  let program-columns = (4 * answer-column / count,) * count
  v(3mm)
  block(width: 100%, fill: panel, inset: (y: 2.6mm))[
    #grid(
      columns: (1fr, ..program-columns),
      align: (left + horizon, ..((center + horizon,) * count)),
      pad(left: 3mm)[*Degree program* #h(2mm) Fill one circle.],
      ..survey.programs.map(program-option),
    )
  ]
}

#v(3mm)
Fill one circle completely per item.#if survey.programs.len() > 1 [ Answer the rows marked for your program.]
#v(1.2mm)
#text(size: 9pt)[*4* Strongly agree #h(4mm) *3* Agree #h(4mm) *2* Disagree #h(4mm) *1* Strongly disagree]

#v(3mm)
#outcome-table("Course Learning Outcomes", survey.clos)

#v(3.4mm)
#outcome-table("Student Outcomes", survey.sos)

#v(4mm)
#block(width: 100%, inset: (top: 2.4mm, bottom: 2mm))[
  #grid(
    columns: (1fr, ..answer-columns),
    align: (left + horizon, ..answer-align),
    [*Attendance* #linebreak() Fill one circle for your attendance this semester.],
    ..survey.attendance.map(value => grid(
      rows: (auto, auto),
      row-gutter: 1.5mm,
      align: center,
      text(size: 6.6pt, value.replace("–", "\u{2060}–\u{2060}")),
      bubble("attendance", value, survey.programs),
    )),
  )
]
"""


def resolve_undergrad_dirs(excel_root):
    dirs = []
    undergrad_dir = excel_root / UNDERGRAD_SUBDIR
    if undergrad_dir.is_dir():
        dirs.append(undergrad_dir)
    if excel_root.is_dir():
        dirs.append(excel_root)
    return dirs


def resolve_graduate_dir(excel_root):
    return excel_root / GRADUATE_SUBDIR


def resolve_legacy_file(excel_root):
    candidates = (
        excel_root / LEGACY_COURSES_FILENAME,
        excel_root / UNDERGRAD_SUBDIR / LEGACY_COURSES_FILENAME,
    )
    for path in candidates:
        if path.is_file():
            return path
    return None


def resolve_degree_workbook(excel_root, filename, override_path=None, allow_root_fallback=True):
    if override_path is not None:
        if not override_path.is_file():
            raise FileNotFoundError(f"Program evaluation workbook not found: {override_path}")
        return override_path
    primary = excel_root / PROGRAM_EVAL_SUBDIR / filename
    if primary.is_file():
        return primary
    if allow_root_fallback:
        fallback = ROOT / filename
        if fallback.is_file():
            return fallback
    raise FileNotFoundError(
        f"Could not find {filename} under {excel_root / PROGRAM_EVAL_SUBDIR}. "
        "Update MS_WORKBOOK_FILENAME / PHD_WORKBOOK_FILENAME or pass --ms-workbook / --phd-workbook."
    )


def read_survey(path):
    with path.open("rb") as source:
        workbook = load_workbook(source, read_only=True, data_only=True)
        try:
            rows = list(workbook["Survey"].iter_rows(max_col=3, values_only=True))
        finally:
            workbook.close()

    title = next(
        (
            match.group(1)
            for label, _, _ in rows
            if isinstance(label, str)
            and (match := re.fullmatch(r"ME\s*\d{2}[\dA-Z]\s*[-–:]?\s+(.+)", label.strip(), re.IGNORECASE))
        ),
        "",
    )
    clos, sos = {}, {}
    for _, number, wording in rows:
        if not isinstance(wording, str) or not wording.strip():
            continue
        wording = " ".join(wording.split())
        if match := re.fullmatch(r"CLO\s*(\d+)", str(number), re.IGNORECASE):
            clos[int(match.group(1))] = wording
        elif match := re.fullmatch(r"(?:SO\s*)?(\d+)", str(number), re.IGNORECASE):
            sos[int(match.group(1))] = wording
    if not title or not clos or not sos:
        raise ValueError(f"Could not find the course title, CLOs, and SOs in {path}")
    return title, clos, sos


def read_effects(path, sheet_name=EFFECTS_SHEET_NAME):
    with path.open("rb") as source:
        workbook = load_workbook(source, read_only=True, data_only=True)
        try:
            if sheet_name not in workbook.sheetnames:
                available = ", ".join(workbook.sheetnames)
                raise ValueError(
                    f"Sheet '{sheet_name}' not found in {path}. Available sheets: {available}"
                )
            rows = workbook[sheet_name].iter_rows(min_row=2, max_col=9, values_only=True)
            return {
                "".join(course.split()).upper(): {
                    index
                    for index, weight in enumerate(weights, 1)
                    if isinstance(weight, (int, float))
                    and not isinstance(weight, bool)
                    and not math.isnan(weight)
                    and weight != 0
                }
                for course, *weights in rows
                if isinstance(course, str) and course.strip()
            }
        finally:
            workbook.close()


def question(prefix, number, wording, programs):
    return {
        "id": f"{prefix}{number}",
        "name": f"{prefix} {number}",
        "wording": wording,
        "programs": programs,
    }


def load_legacy_courses(excel_root):
    legacy_file = resolve_legacy_file(excel_root)
    if legacy_file is None:
        return {}
    data = json.loads(legacy_file.read_text(encoding="utf-8"))
    return {
        course.upper(): (
            entry["title"],
            {int(k): v for k, v in entry["clos"].items()},
            {int(k): v for k, v in entry["sos"].items()},
        )
        for course, entry in data.items()
    }


def find_undergrad_form(course, excel_root):
    candidates = []
    for directory in resolve_undergrad_dirs(excel_root):
        found = sorted(directory.glob(f"ABET_{course}_*.xlsx"))
        if found:
            candidates = found
            break
    if len(candidates) != 1:
        raise ValueError(
            f"Expected one source Excel form for {course} under "
            f"{excel_root / UNDERGRAD_SUBDIR} (or {excel_root}), found {len(candidates)}"
        )
    return candidates[0]


def _default_outcome_wordings():
    return {
        "BSc": dict(UNDERGRAD_SO_WORDINGS),
        "MS": dict(GRADUATE_SO_WORDINGS["MS"]),
        "PhD": dict(GRADUATE_SO_WORDINGS["PhD"]),
    }


def _normalize_course(raw):
    return "".join(str(raw).split()).upper()


def _parse_int_key(raw, prefix=""):
    if isinstance(raw, bool):
        raise ValueError(f"Invalid integer value: {raw!r}")
    if isinstance(raw, int):
        return raw
    if isinstance(raw, float) and raw.is_integer():
        return int(raw)
    text = str(raw).strip()
    if prefix:
        text = re.sub(rf"^{prefix}\s*", "", text, flags=re.IGNORECASE)
    match = re.fullmatch(r"(\d+)", text)
    if not match:
        raise ValueError(f"Could not parse number from {raw!r}")
    return int(match.group(1))


def _parse_so_values(raw):
    if raw is None or raw == "":
        return set()
    if isinstance(raw, bool):
        raise ValueError(f"Invalid SO value: {raw!r}")
    if isinstance(raw, (int, float)):
        return {_parse_int_key(raw)}
    if isinstance(raw, (list, tuple, set)):
        values = set()
        for item in raw:
            values |= _parse_so_values(item)
        return values
    text = str(raw).strip()
    if not text:
        return set()
    tokens = [tok for tok in re.split(r"[,;\s]+", text) if tok]
    values = set()
    i = 0
    while i < len(tokens):
        tok = tokens[i]
        if tok.upper() in ("SO", "PÇ", "PC") and i + 1 < len(tokens):
            i += 1
            tok = tokens[i]
        values.add(_parse_int_key(tok, prefix=r"(?:SO|PÇ|PC)"))
        i += 1
    return values


def _is_active(raw):
    if raw is None or raw == "":
        return True
    if isinstance(raw, bool):
        return raw
    if isinstance(raw, (int, float)):
        return raw != 0
    return str(raw).strip().lower() not in ("false", "0", "no", "n", "inactive")


def _unescape_yaml_scalar(token):
    token = token.strip()
    if len(token) >= 2 and token[0] == '"' and token[-1] == '"':
        inner = token[1:-1]
        return inner.replace(r"\"", '"').replace(r"\\", "\\").replace(r"\n", "\n")
    if len(token) >= 2 and token[0] == "'" and token[-1] == "'":
        return token[1:-1].replace("''", "'")
    if token.lower() == "true":
        return True
    if token.lower() == "false":
        return False
    if token.lower() in ("null", "~"):
        return None
    if re.fullmatch(r"-?\d+", token):
        return int(token)
    if re.fullmatch(r"-?\d+\.\d+", token):
        return float(token)
    return token


def _split_inline_list(text):
    items = []
    current = []
    quote = None
    escaped = False
    for ch in text:
        if escaped:
            current.append(ch)
            escaped = False
            continue
        if quote:
            if ch == "\\" and quote == '"':
                escaped = True
                current.append(ch)
            elif ch == quote:
                quote = None
                current.append(ch)
            else:
                current.append(ch)
        else:
            if ch in ('"', "'"):
                quote = ch
                current.append(ch)
            elif ch == ",":
                item = "".join(current).strip()
                if item:
                    items.append(_unescape_yaml_scalar(item))
                current = []
            else:
                current.append(ch)
    tail = "".join(current).strip()
    if tail:
        items.append(_unescape_yaml_scalar(tail))
    return items


def _strip_yaml_comment(line):
    quote = None
    escaped = False
    for idx, ch in enumerate(line):
        if escaped:
            escaped = False
            continue
        if quote:
            if ch == "\\" and quote == '"':
                escaped = True
            elif ch == quote:
                quote = None
        else:
            if ch in ('"', "'"):
                quote = ch
            elif ch == "#" and (idx == 0 or line[idx - 1].isspace()):
                return line[:idx].rstrip()
    return line.rstrip()


def _split_yaml_kv(content):
    quote = None
    escaped = False
    for idx, ch in enumerate(content):
        if escaped:
            escaped = False
            continue
        if quote:
            if ch == "\\" and quote == '"':
                escaped = True
            elif ch == quote:
                quote = None
        else:
            if ch in ('"', "'"):
                quote = ch
            elif ch == ":" and (idx + 1 == len(content) or content[idx + 1].isspace()):
                key = content[:idx].strip()
                val = content[idx + 1 :].strip()
                return _unescape_yaml_scalar(key), val
    raise ValueError(f"Unsupported YAML line: {content!r}")


def _parse_yaml_scalar(raw):
    raw = raw.strip()
    if raw.startswith("[") and raw.endswith("]"):
        return _split_inline_list(raw[1:-1])
    return _unescape_yaml_scalar(raw)


def _parse_simple_yaml(text):
    """Minimal indentation-based YAML parser for the catalog schema (used when PyYAML is absent)."""
    lines = []
    for raw_line in text.splitlines():
        if "\t" in raw_line[: len(raw_line) - len(raw_line.lstrip(" \t"))]:
            raise ValueError("Tabs are not supported for indentation in YAML catalog files.")
        cleaned = _strip_yaml_comment(raw_line)
        if not cleaned.strip():
            continue
        indent = len(cleaned) - len(cleaned.lstrip(" "))
        lines.append((indent, cleaned.lstrip(" ")))

    if not lines:
        return {}

    def parse_block(index, min_indent):
        if lines[index][1].startswith("- "):
            items = []
            while index < len(lines) and lines[index][0] == min_indent and lines[index][1].startswith("- "):
                item_text = lines[index][1][2:].strip()
                index += 1
                if item_text == "":
                    if index < len(lines) and lines[index][0] > min_indent:
                        nested, index = parse_block(index, lines[index][0])
                        items.append(nested)
                    else:
                        items.append(None)
                else:
                    items.append(_parse_yaml_scalar(item_text))
            return items, index

        mapping = {}
        while index < len(lines):
            indent, content = lines[index]
            if indent < min_indent:
                break
            if indent > min_indent:
                raise ValueError(f"Unexpected indentation in YAML near: {content!r}")
            key, val_text = _split_yaml_kv(content)
            index += 1
            if val_text == "":
                if index < len(lines) and lines[index][0] > min_indent:
                    nested, index = parse_block(index, lines[index][0])
                    mapping[key] = nested
                else:
                    mapping[key] = None
            else:
                mapping[key] = _parse_yaml_scalar(val_text)
        return mapping, index

    parsed, _ = parse_block(0, lines[0][0])
    return parsed


def _load_yaml_file(path):
    text = path.read_text(encoding="utf-8-sig")
    if yaml is not None:
        return yaml.safe_load(text) or {}
    return _parse_simple_yaml(text)


def _merge_outcome_wordings(wordings, program, so_num, text):
    prog_raw = str(program).strip().lower()
    prog_map = {"bsc": "BSc", "undergraduate": "BSc", "ug": "BSc", "ms": "MS", "msc": "MS", "phd": "PhD"}
    prog_key = prog_map.get(prog_raw)
    if prog_key is None:
        raise ValueError(f"Unknown program {program!r} in outcome wordings (expected BSc, MS, or PhD).")
    cleaned = " ".join(str(text).split())
    if cleaned:
        wordings[prog_key][_parse_int_key(so_num, prefix=r"(?:SO|PÇ|PC)")] = cleaned


def _row_dicts(rows, sheet_label):
    if not rows:
        return []
    headers = [str(cell).strip().lower() if cell is not None else "" for cell in rows[0]]
    result = []
    for row in rows[1:]:
        if all(cell is None or str(cell).strip() == "" for cell in row):
            continue
        item = {}
        for idx, header in enumerate(headers):
            if header:
                item[header] = row[idx] if idx < len(row) else None
        result.append(item)
    return result


def _load_tabular_catalog(course_rows, clo_rows, so_rows, outcome_rows=None, source_label="catalog"):
    courses = {}
    outcome_wordings = _default_outcome_wordings()

    for row in course_rows:
        raw_course = row.get("course")
        if raw_course is None or str(raw_course).strip() == "":
            continue
        if not _is_active(row.get("active")):
            continue
        code = _normalize_course(raw_course)
        title = " ".join(str(row.get("title") or "").split())
        if not title:
            raise ValueError(f"Missing Title for {code} in {source_label}")
        courses[code] = {"title": title, "clos": {}, "sos": set()}

    for row in clo_rows:
        raw_course = row.get("course")
        if raw_course is None or str(raw_course).strip() == "":
            continue
        code = _normalize_course(raw_course)
        if code not in courses:
            continue
        clo_num = _parse_int_key(row.get("clo"), prefix="CLO")
        wording = " ".join(str(row.get("wording") or "").split())
        if wording:
            courses[code]["clos"][clo_num] = wording

    for row in so_rows:
        raw_course = row.get("course")
        if raw_course is None or str(raw_course).strip() == "":
            continue
        code = _normalize_course(raw_course)
        if code not in courses:
            continue
        courses[code]["sos"] |= _parse_so_values(row.get("so"))

    if outcome_rows:
        for row in outcome_rows:
            prog = row.get("program")
            so_num = row.get("so")
            wording = row.get("wording")
            if prog is None or so_num is None or wording is None:
                continue
            if str(prog).strip() and str(wording).strip():
                _merge_outcome_wordings(outcome_wordings, prog, so_num, wording)

    return courses, outcome_wordings


def load_excel_catalog(path):
    with path.open("rb") as source:
        workbook = load_workbook(source, read_only=True, data_only=True)
        try:
            required = ("Courses", "CLOs", "Course_SOs")
            missing = [name for name in required if name not in workbook.sheetnames]
            if missing:
                raise ValueError(
                    f"Excel catalog {path} is missing required sheet(s): {', '.join(missing)}. "
                    f"Found: {', '.join(workbook.sheetnames)}"
                )
            course_rows = _row_dicts(list(workbook["Courses"].iter_rows(values_only=True)), "Courses")
            clo_rows = _row_dicts(list(workbook["CLOs"].iter_rows(values_only=True)), "CLOs")
            so_rows = _row_dicts(list(workbook["Course_SOs"].iter_rows(values_only=True)), "Course_SOs")
            outcome_rows = None
            if "SO_Wordings" in workbook.sheetnames:
                outcome_rows = _row_dicts(list(workbook["SO_Wordings"].iter_rows(values_only=True)), "SO_Wordings")
        finally:
            workbook.close()
    return _load_tabular_catalog(course_rows, clo_rows, so_rows, outcome_rows, source_label=str(path))


def load_csv_catalog(directory):
    def read_csv_rows(filename):
        csv_path = directory / filename
        with csv_path.open("r", encoding="utf-8-sig", newline="") as file:
            reader = csv.DictReader(file)
            return [
                {k.strip().lower(): v for k, v in row.items() if k is not None}
                for row in reader
                if any((v or "").strip() for v in row.values())
            ]

    for name in ("courses.csv", "clos.csv", "course_sos.csv"):
        if not (directory / name).is_file():
            raise FileNotFoundError(f"CSV catalog {directory} is missing required file: {name}")

    outcome_rows = read_csv_rows("outcomes.csv") if (directory / "outcomes.csv").is_file() else None
    return _load_tabular_catalog(
        read_csv_rows("courses.csv"),
        read_csv_rows("clos.csv"),
        read_csv_rows("course_sos.csv"),
        outcome_rows,
        source_label=str(directory),
    )


def load_yaml_catalog(path):
    if path.is_dir():
        for name in ("courses.yaml", "courses.yml"):
            candidate = path / name
            if candidate.is_file():
                courses_file = candidate
                break
        else:
            raise FileNotFoundError(f"YAML catalog directory {path} has no courses.yaml or courses.yml")
        base_dir = path
    else:
        courses_file = path
        base_dir = path.parent

    raw_data = _load_yaml_file(courses_file)
    if not isinstance(raw_data, dict):
        raise ValueError(f"YAML catalog {courses_file} must be a mapping.")

    outcome_wordings = _default_outcome_wordings()
    raw_outcomes = raw_data.get("outcomes") if isinstance(raw_data.get("outcomes"), dict) else None
    if raw_outcomes is None:
        for name in ("outcomes.yaml", "outcomes.yml"):
            candidate = base_dir / name
            if candidate.is_file():
                loaded = _load_yaml_file(candidate)
                if isinstance(loaded, dict):
                    raw_outcomes = loaded
                break
    if raw_outcomes:
        for program, entries in raw_outcomes.items():
            if not isinstance(entries, dict):
                continue
            for so_num, wording in entries.items():
                _merge_outcome_wordings(outcome_wordings, program, so_num, wording)

    raw_courses = raw_data["courses"] if "courses" in raw_data and isinstance(raw_data["courses"], dict) else {
        k: v for k, v in raw_data.items() if k != "outcomes"
    }
    courses = {}
    for raw_code, entry in raw_courses.items():
        if not isinstance(entry, dict):
            continue
        if not _is_active(entry.get("active")):
            continue
        code = _normalize_course(raw_code)
        title = " ".join(str(entry.get("title") or "").split())
        if not title:
            raise ValueError(f"Missing title for {code} in {courses_file}")
        raw_clos = entry.get("clos") or {}
        if not isinstance(raw_clos, dict):
            raise ValueError(f"CLOs for {code} in {courses_file} must be a mapping of number -> wording")
        clos = {
            _parse_int_key(k, prefix="CLO"): " ".join(str(v).split())
            for k, v in raw_clos.items()
            if v is not None and str(v).strip()
        }
        sos = _parse_so_values(entry.get("sos"))
        courses[code] = {"title": title, "clos": clos, "sos": sos}

    return courses, outcome_wordings


def load_catalog(path):
    if not path.exists():
        raise FileNotFoundError(f"Catalog path not found: {path}")
    if path.is_file():
        suffix = path.suffix.lower()
        if suffix == ".xlsx":
            return load_excel_catalog(path)
        if suffix in (".yaml", ".yml"):
            return load_yaml_catalog(path)
        raise ValueError(f"Unsupported catalog file format: {path.suffix} (use .xlsx, .yaml, .yml, or a directory)")
    if (path / "courses.yaml").is_file() or (path / "courses.yml").is_file():
        return load_yaml_catalog(path)
    if (path / "courses.csv").is_file():
        return load_csv_catalog(path)
    if (path / "course_catalog.xlsx").is_file():
        return load_excel_catalog(path / "course_catalog.xlsx")
    raise ValueError(
        f"Could not detect catalog format in {path}. Expected courses.yaml, courses.csv, or course_catalog.xlsx."
    )


def build_survey(
    course,
    effects,
    variants,
    excel_root,
    legacy_courses=None,
    catalog_courses=None,
    institution=INSTITUTION_NAME,
    department=DEPARTMENT_NAME,
):
    level = int(course[2])
    if catalog_courses is not None and course in catalog_courses:
        entry = catalog_courses[course]
        title = entry["title"]
        clos = entry["clos"]
        bsc_wordings = variants["BSc"]
        if level < 5:
            sos = {
                n: bsc_wordings[n]
                for n in sorted(entry["sos"])
                if n in bsc_wordings
            }
            missing_so = sorted(n for n in entry["sos"] if n not in bsc_wordings)
            if missing_so:
                raise ValueError(f"No BSc wording defined for {course} SO(s): {missing_so}")
        else:
            sos = {n: variants["MS"].get(n, "") for n in sorted(entry["sos"])}
    elif legacy_courses and course in legacy_courses:
        title, clos, sos = legacy_courses[course]
    else:
        if level >= 5:
            source_form = resolve_graduate_dir(excel_root) / f"ABET_{course}_Survey.xlsx"
        else:
            source_form = find_undergrad_form(course, excel_root)
        try:
            title, clos, sos = read_survey(source_form)
        except PermissionError as exc:
            raise PermissionError(f"{source_form.name} is open in Excel. Close it and run again.") from exc

    if not clos:
        raise ValueError(f"No CLOs found for {course}")

    if level < 5:
        programs = ("BSc",)
        if not sos:
            raise ValueError(f"No SOs found for {course}")
        outcomes = [question("SO", n, wording, programs) for n, wording in sorted(sos.items())]
    else:
        ms_programs = ("BSc", "MS") if level == 5 else ("MS",)
        phd_programs = ("PhD",)
        programs = ms_programs + phd_programs
        included = set(sos) if sos else (effects["MS"].get(course, set()) | effects["PhD"].get(course, set()))
        if not included:
            raise ValueError(f"No graduate SOs found for {course}")

        outcomes = []
        for n in sorted(included):
            if n in (1, 4):
                outcomes.extend((
                    question("SO", n, variants["MS"][n], ms_programs),
                    question("SO", n, variants["PhD"][n], phd_programs),
                ))
            else:
                wording = sos.get(n) or variants["MS"].get(n)
                if not wording:
                    raise ValueError(f"No English wording for {course} SO {n}")
                outcomes.append(question("SO", n, wording, programs))

    return {
        "institution": institution,
        "department": department,
        "course": course,
        "course_label": f"ME {course[2:]}",
        "course_title": title,
        "title": "ABET Survey" if level < 5 else "Course Outcomes Survey",
        "programs": programs,
        "ratings": RATINGS,
        "attendance": ATTENDANCE,
        "bubble_radius_mm": BUBBLE_RADIUS_MM,
        "clos": [question("CLO", n, wording, programs) for n, wording in sorted(clos.items())],
        "sos": outcomes,
    }


def query_geometry(source, label):
    return json.loads(typst.query(source, label, field="value"))


def render(survey, output):
    basename = output / f"{survey['course']}_Survey"
    source_data = json.dumps(survey, ensure_ascii=False)
    typst_string = json.dumps(source_data, ensure_ascii=False)
    source = basename.with_suffix(".typ")
    source.write_text(
        "// Generated by src/generate_optical_surveys.py.\n"
        f"#let survey = json(bytes({typst_string}))\n"
        + TYPST_LAYOUT,
        encoding="utf-8",
    )
    markers = query_geometry(source, "<omr-marker>")
    bubbles = query_geometry(source, "<omr-bubble>")
    if len(markers) != 4 or any(item["page"] != 1 for item in markers + bubbles):
        raise ValueError(f"{survey['course']} does not fit on one page")
    program_count = len(survey["programs"]) if len(survey["programs"]) > 1 else 0
    expected_count = (
        len(survey["ratings"]) * (len(survey["clos"]) + len(survey["sos"]))
        + len(survey["attendance"])
        + program_count
    )
    if len(bubbles) != expected_count:
        raise ValueError(f"{survey['course']} has {len(bubbles)} bubbles, expected {expected_count}")
    columns = {
        item["value"]: item["x_mm"]
        for item in bubbles
        if item["item"] == survey["clos"][0]["id"]
    }
    column_centers = sorted(columns.values())
    half_column = (column_centers[1] - column_centers[0]) / 2
    left, right = column_centers[0] - half_column, column_centers[-1] + half_column
    for item in bubbles:
        x, radius = item["x_mm"], item["radius_mm"]
        if item["item"] == "program":
            if not (left < x - radius and x + radius < right):
                raise ValueError(f"{survey['course']} has a program bubble outside the answer area: {item}")
        elif not any(abs(x - center) < 0.01 for center in column_centers):
            raise ValueError(f"{survey['course']} has a bubble outside the four answer columns: {item}")
    for item, rating in zip(
        (item for item in bubbles if item["item"] == "attendance"), survey["ratings"],
        strict=True,
    ):
        if abs(item["x_mm"] - columns[rating]) >= 0.01:
            raise ValueError(f"{survey['course']} attendance columns do not match the outcome columns")
    bounds = {
        "left_mm": min(item["x_mm"] - item["radius_mm"] for item in bubbles) - 0.5,
        "top_mm": min(item["y_mm"] - item["radius_mm"] for item in bubbles) - 0.5,
        "right_mm": max(item["x_mm"] + item["radius_mm"] for item in bubbles) + 0.5,
        "bottom_mm": max(item["y_mm"] + item["radius_mm"] for item in bubbles) + 0.5,
    }
    geometry = {
        "course": survey["course"],
        "page_mm": {"width": 210, "height": 297},
        "programs": survey["programs"],
        "default_program": survey["programs"][0] if len(survey["programs"]) == 1 else None,
        "marker_reference": "bounding_box_center",
        "reading_area_mm": bounds,
        "markers": markers,
        "bubbles": bubbles,
    }
    typst.compile(source, output=basename.with_suffix(".pdf"))
    basename.with_suffix(".json").write_text(
        json.dumps(geometry, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    return len(bubbles), len(markers)


def generate(survey, output_dirs):
    basename = f"{survey['course']}_Survey"
    with TemporaryDirectory(dir=output_dirs[".json"]) as temp:
        staging = Path(temp)
        bubble_count, marker_count = render(survey, staging)
        # Publish the PDF first so a PDF viewer lock leaves the existing source and map together.
        for extension, directory in output_dirs.items():
            filename = basename + extension
            (staging / filename).replace(directory / filename)
    print(f"{survey['course']}: {bubble_count} bubbles, {marker_count} orientation markers")


def load_degree_inputs(
    excel_root,
    ms_effects=None,
    ms_workbook=None,
    phd_workbook=None,
    effects_sheet=EFFECTS_SHEET_NAME,
    allow_root_fallback=True,
):
    effects = {}
    degree_config = {
        "MS": (MS_WORKBOOK_FILENAME, ms_workbook),
        "PhD": (PHD_WORKBOOK_FILENAME, phd_workbook),
    }
    for degree, (filename, override_path) in degree_config.items():
        if degree == "MS" and ms_effects is not None:
            data = json.loads(ms_effects.read_text(encoding="utf-8-sig"))
            effects[degree] = {row["Course"]: set(row["SO"]) for row in data}
        else:
            path = resolve_degree_workbook(
                excel_root,
                filename,
                override_path=override_path,
                allow_root_fallback=allow_root_fallback,
            )
            effects[degree] = read_effects(path, sheet_name=effects_sheet)
    return effects, GRADUATE_SO_WORDINGS


def courses_from_forms(pattern, directory):
    if not directory.is_dir():
        return set()
    return {
        match.group()
        for form in directory.glob(pattern)
        if (match := COURSE_CODE.search(form.name))
    }


def all_courses(effects, legacy_courses, excel_root):
    undergraduate = set(legacy_courses)
    for directory in resolve_undergrad_dirs(excel_root):
        undergraduate |= courses_from_forms("ABET_ME*.xlsx", directory)
    graduate = courses_from_forms("ABET_ME*_Survey.xlsx", resolve_graduate_dir(excel_root))
    listed = {
        course for degree in effects.values() for course in degree
        if COURSE_CODE.fullmatch(course) and int(course[2]) >= 5
    }
    return sorted((undergraduate | graduate | listed) - EXCLUDED_GRADUATE_COURSES)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("courses", nargs="*", help="Course codes, for example ME303 ME511 ME622")
    parser.add_argument("--all", action="store_true", help="Generate all courses with source data")
    parser.add_argument(
        "--catalog",
        type=Path,
        help="Path to a unified course catalog: .xlsx workbook, .yaml/.yml file, or directory with YAML/CSV catalog files",
    )
    parser.add_argument(
        "--examples",
        action="store_true",
        help="Use the synthetic starter kit in examples/source_forms/Excel and write to examples/generated/",
    )
    parser.add_argument(
        "--source-dir",
        type=Path,
        help="Custom Excel source root containing Undergraduate/, Graduate/, ProgramEvaluation/",
    )
    parser.add_argument("--ms-workbook", type=Path, help=f"Path to MS workbook (default: {MS_WORKBOOK_FILENAME})")
    parser.add_argument("--phd-workbook", type=Path, help=f"Path to PhD workbook (default: {PHD_WORKBOOK_FILENAME})")
    parser.add_argument(
        "--effects-sheet",
        default=EFFECTS_SHEET_NAME,
        help=f"Worksheet name with course-to-SO weights (default: {EFFECTS_SHEET_NAME})",
    )
    parser.add_argument("--institution", help="Override institution name printed in the survey header")
    parser.add_argument("--department", help="Override department name printed in the survey header")
    parser.add_argument("--ms-effects", type=Path, help="JSON export of MS Etki rows if the workbook is open")
    parser.add_argument("--output-dir", type=Path, help="Put all outputs in one custom directory")
    args = parser.parse_args()
    if args.all == bool(args.courses):
        parser.error("provide course codes or --all")
    courses = list(dict.fromkeys(course.upper() for course in args.courses))
    if any(not COURSE_CODE.fullmatch(course) for course in courses):
        parser.error("course codes must be in the form ME303 or ME58X")

    if args.source_dir is not None:
        excel_root = args.source_dir
    elif args.examples:
        excel_root = EXAMPLES_EXCEL_ROOT
    else:
        excel_root = DEFAULT_EXCEL_ROOT

    allow_root_fallback = not args.examples and args.source_dir is None
    institution = args.institution or (EXAMPLE_INSTITUTION_NAME if args.examples else INSTITUTION_NAME)
    department = args.department or (EXAMPLE_DEPARTMENT_NAME if args.examples else DEPARTMENT_NAME)

    if args.output_dir is not None:
        output_dirs = dict.fromkeys(DEFAULT_OUTPUT_DIRS, args.output_dir)
    elif args.examples:
        output_dirs = EXAMPLES_OUTPUT_DIRS
    else:
        output_dirs = DEFAULT_OUTPUT_DIRS

    catalog_courses = None
    variants = _default_outcome_wordings()
    effects = {"MS": {}, "PhD": {}}
    legacy_courses = {}

    if args.catalog is not None:
        catalog_courses, variants = load_catalog(args.catalog)
        explicit_effects = (
            args.ms_effects is not None
            or args.ms_workbook is not None
            or args.phd_workbook is not None
        )
        if explicit_effects:
            effects, _ = load_degree_inputs(
                excel_root,
                ms_effects=args.ms_effects,
                ms_workbook=args.ms_workbook,
                phd_workbook=args.phd_workbook,
                effects_sheet=args.effects_sheet,
                allow_root_fallback=allow_root_fallback,
            )
        if args.all:
            courses = sorted(
                code for code in catalog_courses
                if COURSE_CODE.fullmatch(code) and code not in EXCLUDED_GRADUATE_COURSES
            )
    else:
        legacy_courses = load_legacy_courses(excel_root)
        if args.all or any(int(course[2]) >= 5 for course in courses):
            effects, grad_variants = load_degree_inputs(
                excel_root,
                ms_effects=args.ms_effects,
                ms_workbook=args.ms_workbook,
                phd_workbook=args.phd_workbook,
                effects_sheet=args.effects_sheet,
                allow_root_fallback=allow_root_fallback,
            )
            variants["MS"].update(grad_variants["MS"])
            variants["PhD"].update(grad_variants["PhD"])
        if args.all:
            courses = all_courses(effects, legacy_courses, excel_root)

    for directory in set(output_dirs.values()):
        directory.mkdir(parents=True, exist_ok=True)
    graduate_dir = resolve_graduate_dir(excel_root)
    missing = []
    for course in courses:
        if catalog_courses is not None:
            if args.all:
                entry = catalog_courses.get(course)
                reasons = []
                if entry is None or not entry["clos"]:
                    reasons.append("No CLOs in catalog")
                has_so = bool(entry and entry["sos"]) or (
                    int(course[2]) >= 5 and any(degree.get(course, set()) for degree in effects.values())
                )
                if not has_so:
                    reasons.append("No SOs in catalog")
                if reasons:
                    missing.append((course, " / ".join(reasons)))
                    continue
        elif args.all and int(course[2]) >= 5:
            reasons = []
            if not (graduate_dir / f"ABET_{course}_Survey.xlsx").is_file():
                reasons.append("No source form with verified CLOs")
            if not any(degree.get(course, set()) for degree in effects.values()):
                reasons.append(f"No SO weights in MS or PhD {args.effects_sheet}")
            if reasons:
                missing.append((course, " / ".join(reasons)))
                continue
        survey = build_survey(
            course,
            effects,
            variants,
            excel_root,
            legacy_courses=legacy_courses,
            catalog_courses=catalog_courses,
            institution=institution,
            department=department,
        )
        generate(survey, output_dirs)

    if args.all:
        with (output_dirs[".pdf"] / "missing_courses.csv").open("w", encoding="utf-8", newline="") as file:
            writer = csv.writer(file)
            writer.writerow(("Course", "Reason"))
            writer.writerows(missing)
        print(f"Generated {len(courses) - len(missing)} courses. Missing source data: {len(missing)}.")


if __name__ == "__main__":
    main()
