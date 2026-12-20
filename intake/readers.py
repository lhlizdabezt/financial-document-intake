"""Read local inputs while retaining the source page and word positions."""

import csv
import io
import re
import shutil
import subprocess
from bisect import bisect_left
from collections import defaultdict
from dataclasses import dataclass
from functools import cached_property
from itertools import accumulate
from pathlib import Path
from statistics import median

import pymupdf
from openpyxl import load_workbook
from PIL import Image, ImageFilter, ImageMath, ImageOps

from .extract import normalized_header, transaction_columns

IMAGES = {".jpg", ".jpeg", ".png", ".tif", ".tiff", ".bmp"}
TABLES = {".csv", ".xlsx"}
SUPPORTED = IMAGES | TABLES | {".pdf", ".xml"}


class DocumentReadError(ValueError):
    """Reader error whose message contains no document contents."""


@dataclass(frozen=True)
class Word:
    value: str
    x0: float
    y0: float
    x1: float
    y1: float
    confidence: float | None = None
    ocr_line: tuple[int, int, int] | None = None

    @property
    def middle_y(self):
        return (self.y0 + self.y1) / 2


@dataclass(frozen=True)
class Line:
    text: str
    words: tuple[Word, ...]


@dataclass(frozen=True)
class Page:
    number: int
    method: str
    lines: tuple[Line, ...]
    ocr_lines: tuple[Line, ...] = ()
    pdf_check_reason: str | None = None
    deskew_degrees_ccw: float = 0.0
    lighting_corrected: bool = False

    def median_confidence(self):
        scores = [word.confidence for line in self.lines for word in line.words
                  if word.confidence is not None]
        return round(median(scores), 1) if scores else None


def correct_lighting(grayscale):
    """Return an OCR-sized copy with lighting corrected, or None for a normal scan."""
    if min(grayscale.size) < 100:
        return None
    if max(grayscale.size) > 3200:
        grayscale = grayscale.copy()
        grayscale.thumbnail((3200, 3200), reducing_gap=2)
    sample = grayscale.copy()
    sample.thumbnail((600, 600), Image.Resampling.BOX)
    background = sample.filter(ImageFilter.BoxBlur(8))
    # Compare the fifth and 95th percentiles. Small marks should not trigger
    # correction. Avoid amplifying noise on mostly dark or underexposed pages.
    counts = list(accumulate(background.histogram()))
    low, high = (bisect_left(counts, counts[-1] * fraction) for fraction in (0.05, 0.95))
    if low < 35 or high < 150 or high - low < 64:
        return None

    background = background.resize(grayscale.size, Image.Resampling.BILINEAR)
    result = Image.new("L", grayscale.size)
    # Scale by local paper brightness and increase contrast around white.
    # Process strips to bound the memory used by 32-bit intermediates.
    for top in range(0, grayscale.height, 256):
        area = (0, top, grayscale.width, min(top + 256, grayscale.height))
        strip = ImageMath.lambda_eval(
            lambda p: p["page"] * 383 / (p["paper"] + 1) - 128,
            page=grayscale.crop(area), paper=background.crop(area),
        )
        result.paste(strip.convert("L"), area)
    return result


def deskew_angle(grayscale):
    """Estimate a small counterclockwise correction on a reduced copy of the page."""
    sample = grayscale.copy()
    sample.thumbnail((900, 900), Image.Resampling.LANCZOS)
    width, height = sample.size
    if min(width, height) < 100:
        return 0.0
    # Ignore scanner shadows along the edges. Use white ink on a black background
    # so the per-row mean estimates the proportion of ink on that row.
    x, y = width // 30, height // 30
    ink = sample.crop((x, y, width - x, height - y)).point([255] * 175 + [0] * 81)
    coverage = ink.histogram()[255] / (ink.width * ink.height)
    if not 0.001 <= coverage <= 0.32:
        return 0.0

    def score(tenths):
        # Lines of type have sharper changes in ink density between adjacent
        # rows when horizontal. Account for the changing canvas width.
        frame = ink.rotate(tenths / 10, expand=True, fillcolor=0) if tenths else ink
        rows = frame.resize((1, frame.height), Image.Resampling.BOX).tobytes()
        return sum((a - b) ** 2 for a, b in zip(rows, rows[1:])) * frame.width ** 2

    coarse = {angle: score(angle) for angle in range(-55, 56, 5)}
    peak = max(coarse, key=coarse.get)
    fine = {angle: score(angle) for angle in range(peak - 4, peak + 5)}
    best = max(fine, key=fine.get)
    # Skip flat peaks, nearly level pages and estimates beyond the search range.
    if (not 4 <= abs(best) <= 50 or fine[best] <= 1.15 * coarse[0]
            or fine[best] <= 1.5 * sum(coarse.values()) / len(coarse)):
        return 0.0
    return best / 10


@dataclass(frozen=True)
class OCR:
    language: str | None
    tessdata: Path | None
    force_pdf: bool
    timeout: int

    rotation: str = "auto"
    segmentation: str = "11"
    retry_pdf_image: bool = False
    deskew: bool = True
    lighting: bool = True

    @cached_property
    def settings(self):
        executable = shutil.which("tesseract")
        if not executable:
            raise DocumentReadError("Tesseract 5 is required to read image pages.")
        tessdata_options = ["--tessdata-dir", str(self.tessdata)] if self.tessdata else []
        completed = subprocess.run([executable, *tessdata_options, "--list-langs"],
                                   capture_output=True, timeout=self.timeout)
        if completed.returncode:
            raise DocumentReadError("Tesseract could not list trained data. Check the model directory.")
        languages = {line.strip() for line in completed.stdout.decode("utf-8", errors="replace").splitlines()[1:]}
        if self.language:
            requested = self.language.split("+")
        else:
            requested = [language for language in ("vie", "eng") if language in languages]
        if not requested:
            raise DocumentReadError("Tesseract needs Vietnamese or English trained data for automatic selection.")
        if missing := sorted(set(requested) - languages):
            raise DocumentReadError("Tesseract language data unavailable: " + ", ".join(missing))
        return executable, tessdata_options, "+".join(requested), "osd" in languages

    @staticmethod
    def encode_image(image):
        stream = io.BytesIO()
        image.save(stream, format="PNG", dpi=(300, 300))
        return stream.getvalue()

    def detect_rotation(self, executable, data, tessdata_options):
        completed = subprocess.run([executable, "stdin", "stdout", "--psm", "0", "--dpi", "300",
                                   "-l", "osd", *tessdata_options], input=data,
                                   capture_output=True, timeout=self.timeout)
        result = completed.stdout.decode("utf-8", errors="replace")
        degrees = re.search(r"^Rotate:\s*(90|180|270)\s*$", result, re.M)
        confidence = re.search(r"^Orientation confidence:\s*(\d+(?:\.\d+)?)\s*$", result, re.M)
        if completed.returncode == 0 and degrees and confidence and float(confidence[1]) >= 5:
            return int(degrees[1])
        return 0

    def run(self, image):
        """Return the words and deskew angle for callers that do not need lighting metadata."""
        return self.run_with_metadata(image)[:2]

    def run_with_metadata(self, image):
        executable, tessdata_options, language, has_osd = self.settings
        grayscale = ImageOps.grayscale(ImageOps.exif_transpose(image))
        corrected = correct_lighting(grayscale) if self.lighting else None
        normalized = ImageOps.autocontrast(corrected if corrected is not None else grayscale)
        normalized.thumbnail((3200, 3200), reducing_gap=2)
        image_bytes = self.encode_image(normalized)
        if self.rotation == "auto":
            rotation = self.detect_rotation(executable, image_bytes, tessdata_options) if has_osd else 0
        else:
            rotation = int(self.rotation)

        def recognize_at(angle):
            page = normalized.rotate(-angle, expand=True) if angle else normalized
            correction = deskew_angle(page) if self.deskew else 0.0
            if correction:
                page = page.rotate(correction, Image.Resampling.BICUBIC, expand=True, fillcolor=255)
            data = image_bytes if page is normalized else self.encode_image(page)
            return self.recognize(executable, data, tessdata_options, language), correction

        words, correction = recognize_at(rotation)
        scores = [word.confidence for word in words]
        if self.rotation == "auto" and (len(scores) < 10 or median(scores) < 65):
            for angle in (0, 90, 270, 180):
                if angle == rotation:
                    continue
                alternative, angle_correction = recognize_at(angle)
                quality = sum(word.confidence >= 75 for word in words)
                alternative_quality = sum(word.confidence >= 75 for word in alternative)
                if alternative_quality > 1.25 * quality + 3:
                    words, correction = alternative, angle_correction
        return words, correction, corrected is not None

    def recognize(self, executable, image_bytes, tessdata_options, language):
        command = [executable, "stdin", "stdout", "--oem", "1", "--psm", self.segmentation, "--dpi", "300",
                   "-l", language, *tessdata_options, "-c", "tessedit_create_tsv=1"]
        completed = subprocess.run(command, input=image_bytes, capture_output=True,
                                   timeout=self.timeout)
        stderr = completed.stderr.decode("utf-8", errors="replace")
        if completed.returncode or "Failed loading language" in stderr:
            raise DocumentReadError(
                "Tesseract could not read this page. Check the installed language models."
            )
        rows = csv.DictReader(io.StringIO(completed.stdout.decode("utf-8")), delimiter="\t")
        if rows.fieldnames is None or "level" not in rows.fieldnames:
            raise DocumentReadError("Tesseract did not return tabular OCR data.")
        words = []
        for row in rows:
            if row.get("level") != "5" or not (value := (row.get("text") or "").strip()):
                continue
            left, top, width, height = (int(row[key]) for key in ("left", "top", "width", "height"))
            line_id = tuple(int(row[key]) for key in ("block_num", "par_num", "line_num"))
            words.append(Word(value, left, top, left + width, top + height, float(row["conf"]), line_id))
        return words


def group_lines(words):
    if not words:
        return ()
    tolerance = max(1, 0.38 * median(word.y1 - word.y0 for word in words))
    groups = []
    for word in sorted(words, key=lambda item: (item.middle_y, item.x0)):
        if not groups or word.middle_y - groups[-1][0].middle_y > tolerance:
            groups.append([])
        groups[-1].append(word)
    result = []
    for group in groups:
        ordered = tuple(sorted(group, key=lambda word: word.x0))
        result.append(Line(" ".join(word.value for word in ordered), ordered))
    return tuple(result)


def read_ocr_page(number, image, ocr):
    words, correction, lighting_corrected = ocr.run_with_metadata(image)
    regions = defaultdict(list)
    for word in words:
        regions[word.ocr_line].append(word)
    # Geometric rows preserve bank columns. Tesseract's own lines keep titles
    # and field labels apart when unrelated blocks share the same baseline.
    native = tuple(Line(" ".join(word.value for word in region), tuple(region)) for region in
                   sorted(regions.values(), key=lambda group: (group[0].y0, group[0].x0)))
    return Page(number, "tesseract-lstm", group_lines(words), native,
                deskew_degrees_ccw=correction, lighting_corrected=lighting_corrected)


def image_area(boxes):
    """Area of a union of page-clipped image rectangles, counting overlaps once."""
    # Between consecutive x coordinates the covered y intervals do not change.
    edges = sorted({x for x0, _, x1, _ in boxes for x in (x0, x1)})
    area = 0.0
    for left, right in zip(edges, edges[1:]):
        intervals = sorted((y0, y1) for x0, y0, x1, y1 in boxes if x0 <= left < x1)
        end = -float("inf")
        for top, bottom in intervals:
            area += (right - left) * max(0, bottom - max(top, end))
            end = max(end, bottom)
    return area


def pdf_check_reason(page):
    """Decide when searchable text needs an independent reading of the rendered page."""
    bounds = page.rect * page.derotation_matrix
    threshold = bounds.get_area() / 2
    boxes = set()
    fills = set()
    fill_reason = None
    hidden = covered = False
    # Walk backward through paint order. A background drawn before its text
    # cannot obscure it. Bound both sets on pages with thousands of elements.
    for kind, coordinates in reversed(page.get_bboxlog()):
        if kind in {"fill-text", "stroke-text"}:
            left, top, right, bottom = coordinates
            if boxes and not covered:
                covered = any(left < x1 and right > x0 and top < y1 and bottom > y0
                              for x0, y0, x1, y1 in boxes)
            if fills and not fill_reason:
                # Skip thin rules and slight contact with padded text bounds.
                # Require a 2 pt horizontal overlap and half the text height.
                if len(fills) > 256:
                    fill_reason = "many filled shapes over page content"
                elif any(min(right, x1) - max(left, x0) >= 2
                         and min(bottom, y1) - max(top, y0) >= (bottom - top) / 2
                         for x0, y0, x1, y1 in fills):
                    fill_reason = "filled shape over text"
            continue
        if kind not in {"fill-image", "fill-path", "ignore-text"}:
            continue
        clipped = pymupdf.Rect(coordinates) & bounds
        if clipped.is_empty:
            continue
        if kind == "ignore-text":
            hidden = True
        elif kind == "fill-path":
            if not fill_reason and len(fills) <= 256 and clipped.width >= 2 and clipped.height >= 2:
                fills.add(tuple(clipped))
        elif clipped.get_area() >= threshold:
            return "large image"
        else:
            boxes.add(tuple(clipped))
            # Bound the sweep on unusually fragmented pages. Check the page
            # conservatively instead of skipping OCR or estimating coverage.
            if len(boxes) > 256:
                return "many image regions"
    if hidden:
        return "nonprinting text"
    if len(boxes) > 1 and image_area(boxes) >= threshold:
        return "combined image area"
    if covered:
        return "image over text"
    return fill_reason


def read_pages(path, ocr):
    if path.suffix.casefold() in IMAGES:
        with Image.open(path) as image:
            pages = []
            for index in range(getattr(image, "n_frames", 1)):
                image.seek(index)
                pages.append(read_ocr_page(index + 1, image, ocr))
            return tuple(pages)

    pages = []
    with pymupdf.open(path) as document:
        if document.needs_pass:
            raise DocumentReadError("Password-protected PDF requires an unlocked local copy.")
        for index, page in enumerate(document, 1):
            words = [Word(value, left, top, right, bottom)
                     for left, top, right, bottom, value, *_ in page.get_text("words")]
            enough_text = sum(len(word.value) for word in words) >= 30
            reason = pdf_check_reason(page) if enough_text and not ocr.force_pdf else None
            if ocr.force_pdf or not enough_text or (ocr.retry_pdf_image and reason):
                pixmap = page.get_pixmap(dpi=300, colorspace=pymupdf.csGRAY)
                image = Image.frombytes("L", (pixmap.width, pixmap.height), pixmap.samples)
                pages.append(read_ocr_page(index, image, ocr))
            else:
                pages.append(Page(index, "pdf-text", group_lines(words), pdf_check_reason=reason))
    return tuple(pages)


def statement_delimiter(preview):
    # Statement metadata often uses two cells while transactions use six.
    # Guessing from a constant column count also mistakes decimal commas for
    # separators in some semicolon-delimited exports.
    choices = []
    for separator in ",;\t":
        rows = csv.reader(io.StringIO(preview), delimiter=separator)
        if any(transaction_columns(normalized_header(row)) for row in rows):
            choices.append(separator)
    if len(choices) > 1:
        raise DocumentReadError("Conflicting delimiters in statement headers")
    if choices:
        return choices[0]
    try:
        return csv.Sniffer().sniff(preview, delimiters=",;\t").delimiter
    except csv.Error:
        return ","


def read_tables(path):
    if path.suffix.casefold() == ".csv":
        with path.open(encoding="utf-8-sig", newline="") as stream:
            preview = stream.read(32768)
            stream.seek(0)
            yield "CSV", list(csv.reader(stream, delimiter=statement_delimiter(preview)))
        return

    workbook = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    try:
        for sheet in workbook.worksheets:
            yield sheet.title, list(sheet.iter_rows(values_only=True))
    finally:
        workbook.close()
