"""Parallel Python reader for optical_v1 ABET/graduate survey TIFF scans.

Keeps exact geometric, calibration, OCR, manifest, and Excel report parity
with src/abet_process_optical_scans.m while scaling across CPU cores with
ProcessPoolExecutor. Legacy 2023 forms remain handled by MATLAB (run_abet.m).
"""

from __future__ import annotations

import csv
import json
import math
import os
import re
import tempfile
import time
from concurrent.futures import ProcessPoolExecutor
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

import cv2
import numpy as np
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from PIL import Image

try:
    from rapidocr_onnxruntime import RapidOCR
except ImportError:
    RapidOCR = None

try:
    import pytesseract
except ImportError:
    pytesseract = None


MARKER_ORDER = ("top_left", "top_right", "bottom_right", "bottom_left")
COURSE_CODE_RE = re.compile(r"(?<![A-Z0-9])ME[ \t]*\d{2}[\dA-Z](?![A-Z0-9])", re.IGNORECASE)
ATTENDANCE_LABELS = ("0-25%", "25-50%", "50-75%", "75-100%")
DASH_RE = re.compile(r"[\u2013\u2014]")
TIFF_EXTS = {".tif", ".tiff"}

# Per-process state initialized once per worker to avoid reloading ONNX models per page.
_WORKER_STATE: dict[str, Any] = {}


def _create_ocr_engine():
    if RapidOCR is not None:
        return ("rapidocr", RapidOCR(intra_op_num_threads=1, inter_op_num_threads=1))
    if pytesseract is not None:
        return ("pytesseract", pytesseract)
    raise RuntimeError(
        "No OCR backend installed. Install 'rapidocr-onnxruntime' (recommended) "
        "via `pip install -r requirements.txt`."
    )


def _init_worker(
    run_dir: str,
    term_dir: str,
    template_dir: str,
    course_codes: list[str],
    overrides: dict[str, str],
    reference: dict[str, Any] | None,
    debug_mode: bool,
) -> None:
    os.environ["OMP_NUM_THREADS"] = "1"
    cv2.setNumThreads(1)
    _WORKER_STATE.clear()
    _WORKER_STATE["run_dir"] = Path(run_dir)
    _WORKER_STATE["term_dir"] = Path(term_dir)
    _WORKER_STATE["template_dir"] = Path(template_dir)
    _WORKER_STATE["course_codes"] = set(course_codes)
    _WORKER_STATE["overrides"] = overrides
    _WORKER_STATE["reference"] = reference
    _WORKER_STATE["debug_mode"] = debug_mode
    _WORKER_STATE["geometry_cache"] = {}
    _WORKER_STATE["ocr_engine"] = None


def _get_ocr_engine(state: dict[str, Any]):
    engine = state.get("ocr_engine")
    if engine is None:
        engine = _create_ocr_engine()
        state["ocr_engine"] = engine
    return engine


def _get_geometry(state: dict[str, Any], course: str) -> dict[str, Any]:
    cache = state["geometry_cache"]
    if course not in cache:
        geom_path = state["template_dir"] / f"{course}_Survey.json"
        cache[course] = json.loads(geom_path.read_text(encoding="utf-8"))
    return cache[course]


def load_overrides(term_dir: Path) -> dict[str, str]:
    """Load and validate per-batch/per-scan course overrides (mirrors abet_load_overrides.m)."""
    override_file = term_dir / "course_overrides.csv"
    if not override_file.is_file():
        return {}

    overrides: dict[str, str] = {}
    with override_file.open("r", encoding="utf-8-sig", newline="") as file:
        reader = csv.DictReader(file)
        if not reader.fieldnames or not {"Batch", "Course"}.issubset(reader.fieldnames):
            raise ValueError(f"Use Batch and Course columns in {override_file}.")
        for row in reader:
            batch = (row.get("Batch") or "").strip()
            course = (row.get("Course") or "").strip().upper()
            if not batch or not course:
                raise ValueError(f"Use one row per batch and a non-empty course in {override_file}.")
            key = batch.lower()
            if key in overrides:
                raise ValueError(f"Duplicate Batch '{batch}' in {override_file}.")
            overrides[key] = course
    return overrides


def load_grayscale_scan(path: Path) -> np.ndarray:
    """Read a TIFF scan as uint8 grayscale, falling back to Pillow for CCITT/indexed TIFFs."""
    try:
        # cv2.imread fails on non-ASCII Windows paths, so use imdecode via read_bytes first.
        data = np.frombuffer(path.read_bytes(), dtype=np.uint8)
        image = cv2.imdecode(data, cv2.IMREAD_GRAYSCALE)
    except Exception:
        image = None
    if image is not None:
        return image

    with Image.open(path) as pil_img:
        gray = pil_img.convert("L")
        return np.asarray(gray, dtype=np.uint8)


def _ordered_markers(reference: dict[str, Any]) -> list[dict[str, Any]]:
    by_corner = {m["corner"]: m for m in reference["markers"]}
    return [by_corner[name] for name in MARKER_ORDER]


def _hull_pixel_area(hull: np.ndarray, bbox_w: int, bbox_h: int, offset_x: int, offset_y: int) -> float:
    mask = np.zeros((bbox_h + 2, bbox_w + 2), dtype=np.uint8)
    shifted = np.rint(hull - np.array([[[offset_x - 1, offset_y - 1]]], dtype=np.float32)).astype(np.int32)
    cv2.fillConvexPoly(mask, shifted, 1)
    return float(np.count_nonzero(mask))


def find_corners(image: np.ndarray, reference: dict[str, Any]) -> tuple[np.ndarray, np.ndarray, bool]:
    """Detect the four corner orientation markers (square, circle, square, triangle)."""
    h, w = image.shape
    ordered = _ordered_markers(reference)
    px_per_mm = min(h, w) / float(reference["page_mm"]["width"])
    marker_size = float(ordered[0]["size_mm"]) * px_per_mm
    inset_x = float(ordered[0]["x_mm"]) * px_per_mm
    inset_y = float(ordered[0]["y_mm"]) * px_per_mm
    margin = min(round(38.0 * px_per_mm), h, w)

    xs = (0, w - margin, w - margin, 0)
    ys = (0, 0, h - margin, h - margin)
    targets = (
        (inset_x, inset_y),
        (w - inset_x, inset_y),
        (w - inset_x, h - inset_y),
        (inset_x, h - inset_y),
    )

    detected = np.full((4, 2), np.nan, dtype=np.float64)
    observed = ["", "", "", ""]
    min_area = 0.18 * (marker_size ** 2)
    max_area = 2.6 * (marker_size ** 2)

    for k in range(4):
        x0, y0 = xs[k], ys[k]
        patch = image[y0 : y0 + margin, x0 : x0 + margin]
        hi = float(np.percentile(patch, 90))
        lo = float(patch.min())
        if hi - lo < 35.0:
            continue
        thr = hi - 0.45 * (hi - lo)
        binary = (patch < thr).astype(np.uint8)
        num_labels, labels, stats, _ = cv2.connectedComponentsWithStats(binary, connectivity=8)

        best_distance = 28.0 * px_per_mm
        tx, ty = targets[k]
        for label in range(1, num_labels):
            area = float(stats[label, cv2.CC_STAT_AREA])
            if area < min_area or area > max_area:
                continue
            bx = int(stats[label, cv2.CC_STAT_LEFT])
            by = int(stats[label, cv2.CC_STAT_TOP])
            bw = int(stats[label, cv2.CC_STAT_WIDTH])
            bh = int(stats[label, cv2.CC_STAT_HEIGHT])
            sub = labels[by : by + bh, bx : bx + bw] == label
            ry, rx = np.nonzero(sub)
            pts = np.column_stack((rx + bx, ry + by)).astype(np.float32)
            hull = cv2.convexHull(pts)
            if len(hull) < 3:
                continue
            hull_area = _hull_pixel_area(hull, bw, bh, bx, by)
            if hull_area <= 0 or area / hull_area < 0.86:
                continue
            (rcx, rcy), (rw, rh), _ = cv2.minAreaRect(hull)
            # Pixel coordinates are centers, so add 1 px to convert span to full pixel extent.
            rot_w = rw + 1.0
            rot_h = rh + 1.0
            if (
                rot_w <= 0
                or rot_h <= 0
                or rot_w < 0.62 * marker_size
                or rot_w > 1.48 * marker_size
                or rot_h < 0.62 * marker_size
                or rot_h > 1.48 * marker_size
                or min(rot_w, rot_h) / max(rot_w, rot_h) < 0.72
            ):
                continue
            rot_ext = area / (rot_w * rot_h)
            if rot_ext > 0.87:
                shape = "square"
            elif 0.68 <= rot_ext <= 0.87:
                shape = "circle"
            elif 0.40 <= rot_ext <= 0.63:
                shape = "triangle"
            else:
                continue
            cx = rcx + x0
            cy = rcy + y0
            distance = math.hypot(cx - tx, cy - ty)
            if distance < best_distance:
                detected[k] = (cx, cy)
                observed[k] = shape
                best_distance = distance

    expected = [m["shape"] for m in ordered]
    counts: list[int] = []
    matches_per_shift: list[list[bool]] = []
    for shift in range(4):
        row = [observed[(shift + i) % 4] == expected[i] for i in range(4)]
        matches_per_shift.append(row)
        counts.append(sum(row))

    best = max(counts)
    orientation = counts.index(best)
    recognized = best >= 3 or (best == 2 and "circle" in observed and "triangle" in observed)
    order = [(orientation + i) % 4 for i in range(4)]
    points = detected[order]
    usable = np.array(matches_per_shift[orientation], dtype=bool)
    if best < 3 or counts.count(best) != 1:
        usable[:] = False
    return points, usable, recognized


def align_page(
    image: np.ndarray,
    corners: np.ndarray,
    usable: np.ndarray,
    reference: dict[str, Any],
) -> tuple[np.ndarray, float]:
    """Warp the scanned page to a standard 200 DPI upright A4 image."""
    px_per_mm = 200.0 / 25.4
    ordered = _ordered_markers(reference)
    target = np.array([[m["x_mm"], m["y_mm"]] for m in ordered], dtype=np.float32) * px_per_mm
    src = corners[usable].astype(np.float32)
    dst = target[usable].astype(np.float32)
    out_w = math.ceil(float(reference["page_mm"]["width"]) * px_per_mm)
    out_h = math.ceil(float(reference["page_mm"]["height"]) * px_per_mm)

    if bool(np.all(usable)):
        matrix = cv2.getPerspectiveTransform(src, dst)
        upright = cv2.warpPerspective(image, matrix, (out_w, out_h), borderValue=255)
    else:
        matrix = cv2.getAffineTransform(src[:3], dst[:3])
        upright = cv2.warpAffine(image, matrix, (out_w, out_h), borderValue=255)
    return upright, px_per_mm


def _extract_codes_from_image(
    img: np.ndarray,
    ocr_engine: tuple[str, Any],
    rec_only: bool = False,
) -> list[str]:
    backend, engine = ocr_engine
    if backend == "rapidocr":
        if rec_only and hasattr(engine, "text_recognizer"):
            bgr = cv2.cvtColor(img, cv2.COLOR_GRAY2BGR) if img.ndim == 2 else img
            rec_result, _ = engine.text_recognizer([bgr])
            text = " ".join(item[0] for item in (rec_result or []) if item and item[0])
        else:
            result, _ = engine(img)
            text = " ".join(item[1] for item in (result or []) if len(item) >= 2 and item[1])
    else:
        text = engine.image_to_string(img)
    matches = COURSE_CODE_RE.findall(text)
    normalized = {re.sub(r"\s+", "", m).upper() for m in matches}
    return sorted(normalized)


def identify_course(
    upright: np.ndarray,
    px_per_mm: float,
    batch: str,
    overrides: dict[str, str],
    course_codes: set[str],
    state: dict[str, Any],
) -> tuple[str, str]:
    """Identify the course code from overrides or aligned header OCR."""
    assigned = overrides.get(batch.lower())
    if assigned is not None:
        if assigned not in course_codes:
            return "", f"Course override has no optical template: {assigned}"
        return assigned, "Optical course override."

    h, w = upright.shape
    engine = _get_ocr_engine(state)

    # Fast path (~11 ms): direct text recognition on the aligned course-code box (skips DBNet detector).
    ty1, ty2 = max(0, round(29.0 * px_per_mm)), min(h, round(36.0 * px_per_mm))
    tx1, tx2 = max(0, round(14.0 * px_per_mm)), min(w, round(36.0 * px_per_mm))
    observed = _extract_codes_from_image(upright[ty1:ty2, tx1:tx2], engine, rec_only=True)

    # Fallback: full detection + recognition on the wider header if the tight crop didn't confirm a code.
    if not (len(observed) == 1 and observed[0] in course_codes):
        y1, y2 = max(0, round(22.0 * px_per_mm)), min(h, round(43.0 * px_per_mm))
        x1, x2 = max(0, round(14.0 * px_per_mm)), min(w, round(145.0 * px_per_mm))
        header = upright[y1:y2, x1:x2]
        observed = _extract_codes_from_image(header, engine, rec_only=False)
        if not observed:
            stretched = cv2.normalize(header, None, 0, 255, cv2.NORM_MINMAX)
            _, binarized = cv2.threshold(stretched, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
            observed = _extract_codes_from_image(binarized, engine, rec_only=False)

    if len(observed) == 1 and observed[0] in course_codes:
        return observed[0], "Optical course code read from the aligned header."
    detail = "Could not confirm the optical course code."
    if observed:
        detail += " Read: " + ", ".join(observed)
    return "", detail


def read_responses(
    upright: np.ndarray,
    px_per_mm: float,
    geometry: dict[str, Any],
    usable: np.ndarray,
) -> tuple[dict[str, Any] | None, str, dict[str, Any]]:
    """Calibrate ink threshold from square markers and extract bubble marks."""
    img_h, img_w = upright.shape
    bubbles = geometry["bubbles"]
    items = [str(b["item"]) for b in bubbles]
    inner_ratio = 0.70
    fill_cutoff = 0.24

    ordered = _ordered_markers(geometry)
    cal_idx = [i for i, m in enumerate(ordered) if m["shape"] == "square" and usable[i]]
    if not cal_idx:
        cal_idx = [i for i in range(4) if usable[i]]

    d = max(1, round(px_per_mm))
    half_page_mm = float(geometry["page_mm"]["height"]) / 2.0
    blacks: list[float] = []
    whites: list[float] = []
    for i in cal_idx:
        m = ordered[i]
        cx = round(float(m["x_mm"]) * px_per_mm)
        cy = round(float(m["y_mm"]) * px_per_mm)
        x1 = max(0, cx - d)
        x2 = min(img_w, cx + d + 1)
        by1 = max(0, cy - d)
        by2 = min(img_h, cy + d + 1)
        if float(m["y_mm"]) < half_page_mm:
            wy1 = max(0, cy + 3 * d)
            wy2 = min(img_h, cy + 4 * d + 1)
        else:
            wy1 = max(0, cy - 4 * d)
            wy2 = min(img_h, cy - 3 * d + 1)
        blacks.append(float(np.median(upright[by1:by2, x1:x2])))
        whites.append(float(np.median(upright[wy1:wy2, x1:x2])))

    black_level = float(np.median(blacks)) if blacks else 0.0
    white_level = float(np.median(whites)) if whites else 255.0
    ink_cutoff = 0.5 * (black_level + white_level) if white_level > black_level + 15.0 else 145.0

    fractions = np.zeros(len(bubbles), dtype=np.float64)
    for k, bubble in enumerate(bubbles):
        bx = float(bubble["x_mm"]) * px_per_mm
        by = float(bubble["y_mm"]) * px_per_mm
        r = inner_ratio * float(bubble["radius_mm"]) * px_per_mm
        xs = np.arange(max(0, math.ceil(bx - r)), min(img_w, math.floor(bx + r) + 1))
        ys = np.arange(max(0, math.ceil(by - r)), min(img_h, math.floor(by + r) + 1))
        if xs.size == 0 or ys.size == 0:
            continue
        disk = (xs[None, :] - bx) ** 2 + (ys[:, None] - by) ** 2 <= r * r
        if not np.any(disk):
            continue
        patch = upright[np.ix_(ys, xs)]
        fractions[k] = float(np.mean(patch[disk] < ink_cutoff))

    marked = fractions >= fill_cutoff
    has_program = any(item == "program" for item in items)
    if has_program:
        program_marks = [k for k, item in enumerate(items) if marked[k] and item == "program"]
        if len(program_marks) != 1:
            diag = {
                "fractions": fractions,
                "marked": marked,
                "applicable": np.ones(len(bubbles), dtype=bool),
                "ink_cutoff": ink_cutoff,
                "fill_cutoff": fill_cutoff,
                "program": "Unconfirmed",
            }
            return None, "Review program selection: expected one BSc/MS/PhD mark.", diag
        program = str(bubbles[program_marks[0]]["value"])
    else:
        program = str(geometry["default_program"])

    questions: list[str] = []
    seen_q: set[str] = set()
    for item in items:
        if item not in ("program", "attendance") and item not in seen_q:
            questions.append(item)
            seen_q.add(item)

    applicable = np.array([program in [str(p) for p in b["programs"]] for b in bubbles], dtype=bool)
    diag = {
        "fractions": fractions,
        "marked": marked,
        "applicable": applicable,
        "ink_cutoff": ink_cutoff,
        "fill_cutoff": fill_cutoff,
        "program": program,
    }

    answers: dict[str, int | None] = {}
    multiple: list[str] = []
    for q in questions:
        selected = [k for k, item in enumerate(items) if marked[k] and applicable[k] and item == q]
        if len(selected) == 1:
            answers[q] = int(bubbles[selected[0]]["value"])
        elif len(selected) > 1:
            answers[q] = None
            multiple.append(q)
        else:
            answers[q] = None

    att_indices = [k for k, item in enumerate(items) if item == "attendance"]
    marked_att = [idx for idx, k in enumerate(att_indices) if marked[k]]
    if len(marked_att) == 1:
        raw_att = DASH_RE.sub("-", str(bubbles[att_indices[marked_att[0]]]["value"]))
        if raw_att in ATTENDANCE_LABELS:
            answers["Attendance"] = ATTENDANCE_LABELS.index(raw_att) + 1
        else:
            answers["Attendance"] = marked_att[0] + 1
    elif len(marked_att) > 1:
        answers["Attendance"] = None
        multiple.append("Attendance")
    else:
        answers["Attendance"] = None

    if all(v is None for v in answers.values()):
        return None, f"No unambiguous answers for {program}.", diag

    detail = f"Optical {program}."
    if multiple:
        detail += " Multiple marks left blank: " + ", ".join(multiple) + "."

    ignored_items: list[str] = []
    for k, item in enumerate(items):
        if marked[k] and not applicable[k] and item not in ("program", "attendance"):
            if item not in ignored_items:
                ignored_items.append(item)
    if ignored_items:
        detail += " Ignored marks for other program: " + ", ".join(ignored_items) + "."

    return {"Program": program, "Columns": questions + ["Attendance"], "Answers": answers}, detail, diag


def write_diagnostics(
    run_dir: Path,
    batch: str,
    name: str,
    loose: bool,
    upright: np.ndarray,
    px_per_mm: float,
    geometry: dict[str, Any],
    diag: dict[str, Any],
) -> None:
    folder = run_dir / "debug" / "optical" if loose else run_dir / "debug" / "optical" / batch
    folder.mkdir(parents=True, exist_ok=True)
    stem = Path(name).stem
    if Path(name).suffix.lower() == ".tiff":
        stem += "_tiff"

    bubbles = geometry["bubbles"]
    csv_path = folder / f"{stem}.csv"
    with csv_path.open("w", encoding="utf-8", newline="") as file:
        writer = csv.writer(file)
        writer.writerow(("Item", "Programs", "Value", "FillFraction", "Marked", "Applicable", "InkCutoff"))
        ink_rounded = round(float(diag["ink_cutoff"]), 2)
        for k, b in enumerate(bubbles):
            writer.writerow((
                b["item"],
                "/".join(str(p) for p in b["programs"]),
                b["value"],
                round(float(diag["fractions"][k]), 6),
                bool(diag["marked"][k]),
                bool(diag["applicable"][k]),
                ink_rounded,
            ))

    rgb = cv2.cvtColor(upright, cv2.COLOR_GRAY2BGR)
    # BGR colors matching MATLAB RGB groups: green, yellow, red, gray.
    groups = (
        (diag["marked"] & diag["applicable"], (0, 200, 0)),
        (diag["marked"] & ~diag["applicable"], (0, 180, 230)),
        (~diag["marked"] & diag["applicable"], (40, 40, 220)),
        (~diag["marked"] & ~diag["applicable"], (150, 150, 150)),
    )
    for mask, color in groups:
        for k in np.nonzero(mask)[0]:
            b = bubbles[int(k)]
            cx = round(float(b["x_mm"]) * px_per_mm)
            cy = round(float(b["y_mm"]) * px_per_mm)
            r = max(1, round(float(b["radius_mm"]) * px_per_mm))
            cv2.circle(rgb, (cx, cy), r, color, 2)

    banner = (
        f"{geometry['course']} | Program: {diag['program']} | "
        f"InkCutoff: {diag['ink_cutoff']:.1f} | FillCutoff: {diag['fill_cutoff']:.2f}"
    )
    font = cv2.FONT_HERSHEY_SIMPLEX
    scale = 0.55
    thickness = 1
    (tw, th), baseline = cv2.getTextSize(banner, font, scale, thickness)
    h, w = rgb.shape[:2]
    tx = max(8, (w - tw) // 2)
    ty = h - 18
    cv2.rectangle(rgb, (tx - 6, ty - th - 6), (tx + tw + 6, ty + baseline + 4), (0, 0, 0), -1)
    cv2.putText(rgb, banner, (tx, ty), font, scale, (255, 255, 255), thickness, cv2.LINE_AA)

    overlay_path = folder / f"{stem}_overlay.png"
    ok, encoded = cv2.imencode(".png", rgb)
    if ok:
        overlay_path.write_bytes(encoded.tobytes())


def _process_one_scan(scan_path_str: str, state: dict[str, Any] | None = None) -> dict[str, Any]:
    if state is None:
        state = _WORKER_STATE

    scan_path = Path(scan_path_str)
    term_dir: Path = state["term_dir"]
    run_dir: Path = state["run_dir"]
    reference: dict[str, Any] | None = state["reference"]
    course_codes: set[str] = state["course_codes"]
    overrides: dict[str, str] = state["overrides"]
    debug_mode: bool = state["debug_mode"]

    raw_dir = term_dir / "raw"
    loose = scan_path.parent.resolve() == raw_dir.resolve()
    name = scan_path.name
    if loose:
        batch = scan_path.stem
        source_rel = str(Path("raw") / name)
    else:
        batch = scan_path.parent.name
        source_rel = str(Path("raw") / batch / name)

    recognized = False
    usable = np.zeros(4, dtype=bool)
    corners = np.full((4, 2), np.nan, dtype=np.float64)
    image: np.ndarray | None = None
    read_error = ""

    try:
        image = load_grayscale_scan(scan_path)
    except Exception as exc:
        read_error = str(exc)

    if read_error == "" and image is not None and reference is not None:
        corners, usable, recognized = find_corners(image, reference)

    course = ""
    status = "Review"
    version = ""
    response_row: dict[str, Any] | None = None

    if recognized:
        version = "optical_v1"
        detail = "Optical orientation markers incomplete or ambiguous."
    elif read_error:
        detail = f"Could not read TIFF: {read_error}"
    elif loose:
        detail = "Form could not be recognized from page markers. Put legacy scans in a course batch subfolder."
    else:
        detail = "Not recognized as an optical_v1 form. Run run_abet in MATLAB for legacy 2023 templates."

    if recognized and image is not None and reference is not None and int(np.count_nonzero(usable)) >= 3:
        try:
            upright, px_per_mm = align_page(image, corners, usable, reference)
            course, detail = identify_course(upright, px_per_mm, batch, overrides, course_codes, state)
            if course:
                geometry = _get_geometry(state, course)
                parsed, detail, diag = read_responses(upright, px_per_mm, geometry, usable)
                if debug_mode:
                    write_diagnostics(run_dir, batch, name, loose, upright, px_per_mm, geometry, diag)
                if parsed is not None:
                    status = "Sorted"
                    response_row = {
                        "Source": source_rel,
                        "Program": parsed["Program"],
                        "Columns": parsed["Columns"],
                        "Answers": parsed["Answers"],
                    }
        except Exception as exc:
            status = "ExtractionFailed"
            detail = str(exc)

    return {
        "Batch": batch,
        "Source": source_rel,
        "Course": course,
        "Status": status,
        "Staged": str(Path("..") / ".." / source_rel),
        "Report": "",
        "Detail": detail,
        "TemplateVersion": version,
        "Original": str(term_dir / source_rel),
        "_Response": response_row,
    }


def _write_program_report(rows: list[dict[str, Any]], report_path: Path) -> None:
    columns: list[str] = rows[0]["Columns"]
    wb = Workbook()

    # Sheet 1: Summary
    ws_sum = wb.active
    ws_sum.title = "Summary"
    ws_sum.append(["State", *columns])

    counts: dict[str, list[int]] = {col: [0, 0, 0, 0] for col in columns}
    for row in rows:
        for col in columns:
            val = row["Answers"].get(col)
            if val in (1, 2, 3, 4):
                counts[col][val - 1] += 1

    for score in range(1, 5):
        ws_sum.append([str(score), *(counts[col][score - 1] for col in columns)])

    avg_row: list[Any] = ["Average"]
    total_row: list[Any] = ["TOTAL"]
    for col in columns:
        c = counts[col]
        tot = sum(c)
        total_row.append(tot)
        avg_row.append(round((c[0] + 2 * c[1] + 3 * c[2] + 4 * c[3]) / tot, 2) if tot > 0 else None)
    ws_sum.append(avg_row)
    ws_sum.append(total_row)

    # Sheet 2: Responses
    ws_res = wb.create_sheet("Responses")
    ws_res.append(["Source", "Program", *columns])
    for row in rows:
        ws_res.append([row["Source"], row["Program"], *(row["Answers"].get(col) for col in columns)])

    for ws in (ws_sum, ws_res):
        for col_idx in range(1, ws.max_column + 1):
            ws.column_dimensions[get_column_letter(col_idx)].width = 12 if col_idx > 2 else 22

    report_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(report_path)


def discover_scans(raw_dir: Path) -> list[Path]:
    scans: list[Path] = []
    if not raw_dir.is_dir():
        return scans
    for entry in sorted(raw_dir.iterdir()):
        if entry.is_dir():
            for child in sorted(entry.iterdir()):
                if child.is_file() and child.suffix.lower() in TIFF_EXTS:
                    scans.append(child)
        elif entry.is_file() and entry.suffix.lower() in TIFF_EXTS:
            scans.append(entry)
    return scans


def _write_manifest(records: list[dict[str, Any]], manifest_path: Path) -> None:
    fields = ("Batch", "Source", "Course", "Status", "Staged", "Report", "Detail", "TemplateVersion", "Original")
    ordered = sorted(records, key=lambda r: (r["Batch"], r["Source"]))
    with manifest_path.open("w", encoding="utf-8", newline="") as file:
        writer = csv.DictWriter(file, fieldnames=fields, quoting=csv.QUOTE_ALL, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(ordered)


def _write_status(status_path: Path, state: str, term: str, debug_mode: bool, counts: dict[str, int] | None = None, message: str = "") -> None:
    lines = [
        f"Status={state}",
        f"Term={term}",
        "TemplateVersion=optical_v1",
        f"Debug={'true' if debug_mode else 'false'}",
    ]
    if counts is not None:
        lines.extend([
            f"Reported={counts['Reported']}",
            f"Review={counts['Review']}",
            f"ExtractionFailed={counts['ExtractionFailed']}",
        ])
    if message:
        lines.append(message)
    status_path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def process_optical_term(
    term: str,
    term_dir: Path,
    template_dir: Path,
    debug_mode: bool = False,
    workers: int | None = None,
) -> Path | None:
    """Process all optical_v1 TIFF scans under term_dir/raw in parallel."""
    t0 = time.perf_counter()
    raw_dir = term_dir / "raw"
    runs_dir = term_dir / "runs"
    raw_dir.mkdir(parents=True, exist_ok=True)
    runs_dir.mkdir(parents=True, exist_ok=True)

    scans = discover_scans(raw_dir)
    if not scans:
        print(f"No TIFF scans found. Put optical TIFFs under {raw_dir}.")
        return None

    started_at = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    token = Path(tempfile.mktemp(dir=runs_dir)).name
    run_dir = runs_dir / f"{started_at}_{token}"
    (run_dir / "reports").mkdir(parents=True, exist_ok=True)
    status_file = run_dir / "run_status.txt"
    _write_status(status_file, "Running", term, debug_mode)
    print(f"Run folder: {run_dir}")

    try:
        maps = sorted(template_dir.glob("*_Survey.json"))
        course_codes = sorted(p.name[: -len("_Survey.json")] for p in maps)
        reference = json.loads(maps[0].read_text(encoding="utf-8")) if maps else None
        overrides = load_overrides(term_dir)

        cpu_count = os.cpu_count() or 1
        if workers is None:
            # Avoid Windows process-spawn overhead on small batches.
            max_workers = max(1, min(cpu_count, len(scans))) if len(scans) >= 16 else 1
        else:
            max_workers = max(1, min(workers, len(scans)))
        scan_strs = [str(p) for p in scans]

        if max_workers > 1 and len(scans) > 1:
            print(f"Processing {len(scans)} scans across {max_workers} worker processes...")
            with ProcessPoolExecutor(
                max_workers=max_workers,
                initializer=_init_worker,
                initargs=(
                    str(run_dir),
                    str(term_dir),
                    str(template_dir),
                    course_codes,
                    overrides,
                    reference,
                    debug_mode,
                ),
            ) as executor:
                records = list(executor.map(_process_one_scan, scan_strs))
        else:
            state: dict[str, Any] = {
                "run_dir": run_dir,
                "term_dir": term_dir,
                "template_dir": template_dir,
                "course_codes": set(course_codes),
                "overrides": overrides,
                "reference": reference,
                "debug_mode": debug_mode,
                "geometry_cache": {},
                "ocr_engine": None,
            }
            records = [_process_one_scan(p, state=state) for p in scan_strs]

        # Group sorted records by course and write Excel reports.
        sorted_by_course: dict[str, list[dict[str, Any]]] = {}
        for rec in records:
            if rec["Status"] == "Sorted" and rec["Course"]:
                sorted_by_course.setdefault(rec["Course"], []).append(rec)

        for course in sorted(sorted_by_course):
            course_records = sorted_by_course[course]
            geometry = json.loads((template_dir / f"{course}_Survey.json").read_text(encoding="utf-8"))
            programs = [str(p) for p in geometry["programs"]]

            if len(programs) > 1:
                for prog in programs:
                    prog_records = [r for r in course_records if r["_Response"]["Program"] == prog]
                    if not prog_records:
                        continue
                    rel_report = str(Path("reports") / f"{course}_Optical_{prog}.xlsx")
                    try:
                        _write_program_report([r["_Response"] for r in prog_records], run_dir / rel_report)
                        for r in prog_records:
                            r["Status"] = "Reported"
                            r["Report"] = rel_report
                        print(f"{course} ({prog}, {len(prog_records)} optical scans) -> {rel_report}")
                    except Exception as exc:
                        for r in prog_records:
                            r["Status"] = "ExtractionFailed"
                            r["Detail"] = f"{r['Detail']} | {exc}"
                        print(f"ERROR {course} ({prog}): {exc}")
            else:
                rel_report = str(Path("reports") / f"{course}_Optical.xlsx")
                try:
                    _write_program_report([r["_Response"] for r in course_records], run_dir / rel_report)
                    for r in course_records:
                        r["Status"] = "Reported"
                        r["Report"] = rel_report
                    print(f"{course} ({len(course_records)} optical scans) -> {rel_report}")
                except Exception as exc:
                    for r in course_records:
                        r["Status"] = "ExtractionFailed"
                        r["Detail"] = f"{r['Detail']} | {exc}"
                    print(f"ERROR {course}: {exc}")

        _write_manifest(records, run_dir / "manifest.csv")
        counts = {
            "Reported": sum(1 for r in records if r["Status"] == "Reported"),
            "Review": sum(1 for r in records if r["Status"] == "Review"),
            "ExtractionFailed": sum(1 for r in records if r["Status"] == "ExtractionFailed"),
        }
        overall = "Complete" if counts["Review"] + counts["ExtractionFailed"] == 0 else "Needs review"
        _write_status(status_file, overall, term, debug_mode, counts=counts)
        elapsed = time.perf_counter() - t0
        print(
            f"{counts['Reported']} scans reported, {counts['Review']} for review, "
            f"{counts['ExtractionFailed']} failed extraction ({elapsed:.2f}s)."
        )
        return run_dir
    except Exception as exc:
        _write_status(status_file, "Failed", term, debug_mode, message=str(exc))
        raise

