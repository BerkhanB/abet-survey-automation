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


ROOT = Path(__file__).resolve().parents[1]
EXCEL_FORMS = ROOT / "templates" / "source_forms" / "Excel"
LEGACY_COURSES_FILE = EXCEL_FORMS / "legacy_courses.json"
OUTPUT_DIRS = {
    ".pdf": ROOT / "templates" / "source_forms" / "PDF" / "optical_v1",
    ".typ": ROOT / "templates" / "source_forms" / "Typst" / "optical_v1",
    ".json": ROOT / "templates" / "optical_v1",
}
BUBBLE_RADIUS_MM = 1.7
RATINGS = (4, 3, 2, 1)
ATTENDANCE = ("0–25%", "25–50%", "50–75%", "75–100%")
DEGREE_WORKBOOKS = {
    "MS": ROOT / "YuksekLisansDegerlendirme.xlsx",
    "PhD": ROOT / "DoktoraDegerlendirme.xlsx",
}

EXCLUDED_GRADUATE_COURSES = {
    "ME579", "ME599", "ME690", "ME699", "ME69A", "ME69B", "ME69C", "ME69D",
}
COURSE_CODE = re.compile(r"ME[1-6]\d[\dA-Z]")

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
#set document(title: survey.course + " | " + survey.title, author: "Boğaziçi University")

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
  #text(size: 10pt, weight: "bold", tracking: 0.5pt)[BOĞAZİÇİ UNIVERSITY] #linebreak()
  #text(size: 9pt, tracking: 0.45pt)[DEPARTMENT OF MECHANICAL ENGINEERING] #linebreak()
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


def read_effects(path):
    with path.open("rb") as source:
        workbook = load_workbook(source, read_only=True, data_only=True)
        try:
            rows = workbook["Etki"].iter_rows(min_row=2, max_col=9, values_only=True)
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


def load_legacy_courses():
    if not LEGACY_COURSES_FILE.is_file():
        return {}
    data = json.loads(LEGACY_COURSES_FILE.read_text(encoding="utf-8"))
    return {
        course.upper(): (
            entry["title"],
            {int(k): v for k, v in entry["clos"].items()},
            {int(k): v for k, v in entry["sos"].items()},
        )
        for course, entry in data.items()
    }


def build_survey(course, effects, variants, legacy_courses=None):
    level = int(course[2])
    if legacy_courses and course in legacy_courses:
        title, clos, sos = legacy_courses[course]
    else:
        if level >= 5:
            source_form = EXCEL_FORMS / "Graduate" / f"ABET_{course}_Survey.xlsx"
        else:
            candidates = sorted(EXCEL_FORMS.glob(f"ABET_{course}_*.xlsx"))
            if len(candidates) != 1:
                raise ValueError(f"Expected one source Excel form for {course}, found {len(candidates)}")
            source_form = candidates[0]
        try:
            title, clos, sos = read_survey(source_form)
        except PermissionError as exc:
            raise PermissionError(f"{source_form.name} is open in Excel. Close it and run again.") from exc

    if level < 5:
        programs = ("BSc",)
        outcomes = [question("SO", n, wording, programs) for n, wording in sorted(sos.items())]
    else:
        ms_programs = ("BSc", "MS") if level == 5 else ("MS",)
        phd_programs = ("PhD",)
        programs = ms_programs + phd_programs
        included = effects["MS"].get(course, set()) | effects["PhD"].get(course, set())
        if not included:
            raise ValueError(f"No graduate Etki outcomes found for {course}")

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


def load_degree_inputs(ms_effects):
    effects = {}
    for degree, path in DEGREE_WORKBOOKS.items():
        if degree == "MS" and ms_effects is not None:
            data = json.loads(ms_effects.read_text(encoding="utf-8-sig"))
            effects[degree] = {row["Course"]: set(row["SO"]) for row in data}
        else:
            effects[degree] = read_effects(path)
    return effects, GRADUATE_SO_WORDINGS


def courses_from_forms(pattern, directory):
    return {
        match.group()
        for form in directory.glob(pattern)
        if (match := COURSE_CODE.search(form.name))
    }


def all_courses(effects, legacy_courses):
    undergraduate = courses_from_forms("ABET_ME*.xlsx", EXCEL_FORMS) | set(legacy_courses)
    graduate = courses_from_forms("ABET_ME*_Survey.xlsx", EXCEL_FORMS / "Graduate")
    listed = {
        course for degree in effects.values() for course in degree
        if COURSE_CODE.fullmatch(course) and int(course[2]) >= 5
    }
    return sorted((undergraduate | graduate | listed) - EXCLUDED_GRADUATE_COURSES)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("courses", nargs="*", help="Course codes, for example ME303 ME511 ME622")
    parser.add_argument("--all", action="store_true", help="Generate all courses with source data")
    parser.add_argument("--ms-effects", type=Path, help="JSON export of MS Etki rows if the workbook is open")
    parser.add_argument("--output-dir", type=Path, help="Put all outputs in one custom directory")
    args = parser.parse_args()
    if args.all == bool(args.courses):
        parser.error("provide course codes or --all")
    courses = list(dict.fromkeys(course.upper() for course in args.courses))
    if any(not COURSE_CODE.fullmatch(course) for course in courses):
        parser.error("course codes must be in the form ME303 or ME58X")

    legacy_courses = load_legacy_courses()
    effects, variants = {}, {}
    if args.all or any(int(course[2]) >= 5 for course in courses):
        effects, variants = load_degree_inputs(args.ms_effects)
    if args.all:
        courses = all_courses(effects, legacy_courses)

    output_dirs = OUTPUT_DIRS if args.output_dir is None else dict.fromkeys(OUTPUT_DIRS, args.output_dir)
    for directory in set(output_dirs.values()):
        directory.mkdir(parents=True, exist_ok=True)
    missing = []
    for course in courses:
        if args.all and int(course[2]) >= 5:
            reasons = []
            if not (EXCEL_FORMS / "Graduate" / f"ABET_{course}_Survey.xlsx").is_file():
                reasons.append("No source form with verified CLOs")
            if not any(degree.get(course, set()) for degree in effects.values()):
                reasons.append("No SO weights in MS or PhD Etki")
            if reasons:
                missing.append((course, " / ".join(reasons)))
                continue
        generate(build_survey(course, effects, variants, legacy_courses), output_dirs)

    if args.all:
        with (output_dirs[".pdf"] / "missing_courses.csv").open("w", encoding="utf-8", newline="") as file:
            writer = csv.writer(file)
            writer.writerow(("Course", "Reason"))
            writer.writerows(missing)
        print(f"Generated {len(courses) - len(missing)} courses. Missing source data: {len(missing)}.")


if __name__ == "__main__":
    main()
