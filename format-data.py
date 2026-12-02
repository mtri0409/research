#!/usr/bin/env python3
"""Convert local research PDFs to Markdown and source-traceable figures."""

from __future__ import annotations

import argparse
from collections import Counter, defaultdict
from contextlib import contextmanager
from contextvars import ContextVar
from dataclasses import dataclass
from difflib import SequenceMatcher
from functools import lru_cache
import hashlib
import html
import json
import logging
from pathlib import Path
import re
from statistics import median
import tempfile
import unicodedata
from xml.etree import ElementTree
from openpyxl import load_workbook
from spellchecker import SpellChecker

import pymupdf
import pymupdf4llm
from compare_baseline import write_snapshot
# Select the pinned, rule-based extractor even if optional layout software is installed.
from pymupdf4llm.helpers import pymupdf_rag

ROOT = Path(__file__).resolve().parent
SCHEMA_VERSION = 18
LOG = logging.getLogger("format-data")
ERROR_CODES = {
    "page_count_mismatch", "invalid_image_links", "table_structure_mismatch",
    "table_count_mismatch", "image_count_mismatch", "image_missing", "source_raster_missing",
    "numerical_mismatch", "scientific_symbol_mismatch", "statistical_comparison_mismatch",
    "text_missing", "heading_hierarchy_invalid", "table_source_mismatch", "image_render_failed",
}


def issue_severity(code):
    return "ERROR" if code in ERROR_CODES else "WARNING"


IMAGE_LINE = re.compile(r"^!\[([^\]]*)\]\((.+)\)$")
FIGURE_LINK = re.compile(r"images/figure_\d{3,}\.png")
CAPTION = re.compile(r"^\s*(?:fig(?:ure)?(?:\.\s*|\s+)|hình\s+)[A-Z]?\d+[a-z]?(?=\s|[:.\-–]|$)", re.I)
TABLE_CAPTION = re.compile(r"^\s*(?:table|bảng)\s+[A-Z]?\d+[a-z]?(?=\s|[:.\-–]|$)", re.I)


def is_caption(line, pattern):
    match = pattern.match(line.text)
    if not match:
        return False
    suffix = line.text[match.end():].lstrip()
    if pattern is TABLE_CAPTION and re.fullmatch(r"(?:cont\.?|continued\.?)", suffix, re.I):
        return True
    return not (suffix and suffix[0].islower() and not (
        line.spans and line.spans[0]["flags"] & 16
        and len(line.spans[0]["text"].strip()) <= len(match[0].strip()) + 2
    ))


DOI = re.compile(r"10\.\d{4,9}/[-._;()/:A-Z0-9+]+", re.I)
DOI_LABEL = re.compile(r"(?:\bdoi\s*:\s*|https?://(?:dx\.)?doi\.org/)", re.I)
PAPER_COLUMNS = {
    "title": "Tiêu đề",
    "doi": "DOI",
    "authors": "Tác giả",
    "year": "Năm",
    "journal": "Tạp chí",
    "keywords": "Từ khoá",
    "pdf_file": "Tên file PDF",
}


@dataclass(frozen=True)
class Tuning:
    """Geometry in multiples of the document body font, plus dimensionless ratios."""

    body_font: float = 10.0
    # Distances between captions, objects and continued text.
    caption_gap_em: float = 4.8
    caption_above_penalty_em: float = 0.8
    caption_overlap_em: float = 0.2
    caption_wrap_gap_em: float = 0.8
    # Tolerances for open grids and locally aligned PDF spans.
    caption_grid_gap_em: float = 6.0
    numeric_grid_gap_em: float = 9.0
    grid_indent_em: float = 1.8
    row_cluster_em: float = 0.25
    numeric_column_em: float = 0.4
    continuation_column_em: float = 0.3
    row_gap_em: float = 3.0
    numeric_row_gap_em: float = 3.2
    continuation_gap_em: float = 1.2
    same_baseline_em: float = 0.2
    table_note_gap_em: float = 2.4
    table_caption_wrap_em: float = 3.6
    native_bbox_em: float = 0.005
    # Relative tests do not depend on the PDF page size.
    horizontal_cosine: float = 0.9
    script_offset_ratio: float = 0.14
    script_size_ratio: float = 0.92
    paragraph_line_ratio: float = 1.55
    figure_text_coverage: float = 0.8
    vector_min_width_em: float = 4.8
    vector_min_height_em: float = 3.6

    def points(self, em):
        return self.body_font * em


ACTIVE_TUNING = ContextVar("pdf_tuning", default=Tuning())


@contextmanager
def tuned_document(document):
    if document.needs_pass or not document.page_count:
        raise ValueError("PDF is encrypted or has no pages")
    profile = HeadingProfile(document)
    size = profile.body[0] or 10.0
    token = ACTIVE_TUNING.set(Tuning(body_font=min(16.0, max(7.0, size))))
    try:
        yield profile
    finally:
        ACTIVE_TUNING.reset(token)


@dataclass
class Figure:
    path: Path
    page: int
    bbox: pymupdf.Rect
    full_page: bool = False
    caption: str | None = None


class RecordedPixmap:
    """Associate the extractor's saved crop with the exact PDF region it rendered."""

    def __init__(self, pixmap, crops, page, rect):
        self.pixmap = pixmap
        self.crops = crops
        self.page = page
        self.rect = rect

    def save(self, filename):
        self.pixmap.save(filename)
        path = Path(filename)
        self.crops[path.name] = Figure(
            path, self.page, self.rect, path.stem.endswith("-full")
        )

    def __getattr__(self, name):
        return getattr(self.pixmap, name)


class SourceDocument(pymupdf.Document):
    def __init__(self, path):
        super().__init__(str(path))
        self.crops: dict[str, Figure] = {}

    def __getitem__(self, index):
        page = super().__getitem__(index)
        get_pixmap = page.get_pixmap
        crops = self.crops

        def record_crop(*args, **kwargs):
            pixmap = get_pixmap(*args, **kwargs)
            clip = kwargs.get("clip")
            if clip is None or kwargs.get("dpi") is None:
                return pixmap
            return RecordedPixmap(pixmap, crops, page.number + 1, page.rect & clip)

        page.get_pixmap = record_crop
        return page


class HeadingProfile:
    def __init__(self, document):
        self.fonts = pymupdf_rag.IdentifyHeaders(document)
        self.bookmarks = {
            (page, text_key(title)): min(level, 6)
            for level, title, page in document.get_toc()
            if page > 0 and title
        }
        self.title = text_key((document.metadata or {}).get("title") or "")
        outline_has_title = any(
            level == 1 and page == 1
            and (key == self.title or (len(self.title) >= 8 and key.startswith(self.title)))
            for (page, key), level in self.bookmarks.items()
        )
        self.outline_offset = int(bool(self.bookmarks) and not outline_has_title)

        self.authors = {
            text_key(name) for name in re.split(r"[;,]", (document.metadata or {}).get("author") or "")
            if name.strip()
        }
        styles = Counter()
        for page in document:
            for item in source_lines(page):
                if item.direction[0] > ACTIVE_TUNING.get().horizontal_cosine:
                    for span in item.spans:
                        styles[heading_style(span)] += len(span["text"].strip())
        self.body = styles.most_common(1)[0][0] if styles else (0, 0, "")
        self.candidates = defaultdict(list)
        self.content_issues = []
        self.in_contributions = False

    def get_header_id(self, span, page=None):
        key = text_key(span["text"])
        if page is not None and key:
            if page.number == 0 and key == self.title:
                return "# "
            level = self.bookmarks.get((page.number + 1, key))
            if level:
                return "#" * level + " "
        prefix = self.fonts.get_header_id(span, page)
        return "#" * min(prefix.count("#"), 6) + " " if prefix else ""


@dataclass
class TextLine:
    text: str
    bbox: pymupdf.Rect
    block: int
    direction: tuple[float, float] = (1, 0)
    spans: tuple = ()
    soft_wrap: bool = False


@dataclass
class Block:
    start: int
    end: int
    bbox: pymupdf.Rect
    markdown: str
    figure: Figure | None = None
    table_shape: tuple[int, int] | None = None
    text_rotation: int = 0
    grid: list | None = None
    spans: dict | None = None
    table_caption: str | None = None
    header_rows: int = 1


def text_key(value: str) -> str:
    value = re.sub(r"</?(?:sup|sub)>", "", value)
    return "".join(char.casefold() for char in unicodedata.normalize("NFKC", value) if char.isalnum())


def scientific_text(line):
    spans = [span for span in line["spans"] if span["text"].strip()]
    if not spans:
        return ""
    dx, dy = line["dir"]
    base = max(spans, key=lambda span: span["size"])
    tuning = ACTIVE_TUNING.get()
    parts = []
    for span in sorted(line["spans"], key=lambda span: dx * span["origin"][0] + dy * span["origin"][1]):
        value = span["text"].replace("\u00ad", "")
        x, y = span["origin"]
        bx, by = base["origin"]
        offset = (y - by) * dx - (x - bx) * dy
        if value.strip() and (span["flags"] & 1 or span["size"] < base["size"] * tuning.script_size_ratio):
            content = value.strip()
            leading = value[:len(value) - len(value.lstrip())]
            trailing = value[len(value.rstrip()):]
            if span["flags"] & 1 or offset < -base["size"] * tuning.script_offset_ratio:
                value = f"{leading}<sup>{content}</sup>{trailing}"
            elif offset > base["size"] * tuning.script_offset_ratio:
                value = f"{leading}<sub>{content}</sub>{trailing}"
        parts.append(value)
    return "".join(parts).strip()


def source_lines(page) -> list[TextLine]:
    result = []
    for index, block in enumerate(page.get_text("rawdict", flags=pymupdf.TEXTFLAGS_TEXT)["blocks"]):
        for line in block.get("lines", []):
            for span in line["spans"]:
                span["text"] = "".join(char["c"] for char in span["chars"])
            text = scientific_text(line)
            if text:
                result.append(TextLine(text, pymupdf.Rect(line["bbox"]), index,
                                       tuple(line["dir"]), tuple(line["spans"]),
                                       "".join(span["text"] for span in line["spans"]).rstrip().endswith("\u00ad")))
    return result


MATH_OPERATOR = re.compile(r"[=<>≤≥≠±×÷∕∑∫√−^]|(?<=\s)[+*/-](?=\s)")
SCRIPT_TAG = re.compile(r"</?(?:sup|sub)>")


def equation_key(text):
    literal = SCRIPT_TAG.sub("", text)
    return "".join(sorted(re.sub(r"[\s*_\\]", "", unicodedata.normalize("NFKC", literal))))


def equation_source(source, lines, reserved, tables):
    """Reassemble PDF fragments around one equation baseline using the extracted line as evidence."""
    fragments = []
    segment = 0
    for index, line in enumerate(lines):
        if index in reserved or IMAGE_LINE.fullmatch(line.strip()):
            segment += 1
        elif line.strip():
            key = equation_key(validation_text(line))
            if key:
                fragments.append((index, segment, key))
    positions = {id(item): index for index, item in enumerate(source)}
    candidates = [item for item in source if item.direction == (1, 0) and item.spans
                  and not covered(item.bbox, tables, 0.6)]
    candidates.sort(key=lambda item: item.bbox.x0)
    replacements = {}
    consumed = set()
    for base in candidates:
        if id(base) in consumed or not MATH_OPERATOR.search(base.text):
            continue
        span = max(base.spans, key=lambda part: part["size"])
        y, size = span["origin"][1], span["size"]
        neighbors = []
        for item in candidates:
            if id(item) in consumed:
                continue
            part = max(item.spans, key=lambda value: value["size"])
            shift = abs(part["origin"][1] - y)
            tall_delimiter = re.fullmatch(r"[()[\]{}]+", item.text) and item.bbox.y0 <= y <= item.bbox.y1
            if (shift <= size * 0.13 or tall_delimiter
                    or (part["size"] < size * 0.92 and shift <= size * 0.75)):
                neighbors.append(item)
        group = []
        for item in neighbors:
            if group and item.bbox.x0 - max(part.bbox.x1 for part in group) > size * 1.6:
                if any(part is base for part in group):
                    break
                group = []
            group.append(item)
        if len(group) < 2 or not any(item is base for item in group):
            continue
        spans = [part for item in group for part in item.spans]
        spans.sort(key=lambda part: part["origin"][0])
        spaced = []
        for part in spans:
            if spaced and part["origin"][0] - spaced[-1]["bbox"][2] > size * 0.25:
                previous = spaced[-1]
                spaced[-1] = {**previous, "text": previous["text"] + " "}
            spaced.append(part)
        value = scientific_text({"spans": spaced, "dir": base.direction})
        value = re.sub(r"(?<=[(\[{])\s+|\s+(?=[)\]}])", "", value)
        key = equation_key(value)
        matches = []
        for start, (index, segment, fragment) in enumerate(fragments):
            if len(fragment) > len(key) or not lines[index].strip():
                continue
            parts = ""
            for end, section, fragment in fragments[start:start + len(group) + 1]:
                if section != segment or not lines[end].strip():
                    break
                parts += fragment
                if len(parts) >= len(key):
                    if "".join(sorted(parts)) == key:
                        matches.append((index, end))
                    break
        if len(matches) != 1:
            continue
        start, end = matches[0]
        if start != end:
            lines[start] = value + "\n"
            lines[start + 1:end + 1] = [""] * (end - start)
        bbox = pymupdf.Rect(group[0].bbox)
        for item in group[1:]:
            bbox |= item.bbox
        first = min(group, key=lambda item: positions[id(item)])
        replacements[id(first)] = TextLine(value, bbox, first.block, base.direction, tuple(spaced))
        consumed.update(map(id, group))
    return [replacements.get(id(item), item) for item in source if id(item) in replacements or id(item) not in consumed]


def x_overlap(left, right) -> float:
    return max(0, min(left.x1, right.x1) - max(left.x0, right.x0))


def find_caption(figure, lines, figures, tables) -> str | None:
    if figure.full_page:
        return None
    rect = figure.bbox
    tuning = ACTIVE_TUNING.get()
    tolerance = tuning.points(tuning.caption_overlap_em)
    maximum_gap = tuning.points(tuning.caption_gap_em)
    candidates = []
    for index, line in enumerate(lines):
        if not is_caption(line, CAPTION) or line.direction[0] < ACTIVE_TUNING.get().horizontal_cosine or not x_overlap(rect, line.bbox):
            continue
        below = line.bbox.y0 >= rect.y1 - tolerance
        gap = line.bbox.y0 - rect.y1 if below else rect.y0 - line.bbox.y1
        if not -tolerance <= gap <= maximum_gap:
            continue
        # Associate a caption only with the closest crop directly above it.
        intervening = [other.bbox for other in figures if other is not figure and not other.full_page]
        intervening.extend(tables)
        if any(
            (rect.y1 < other.y1 <= line.bbox.y0 + 2 if below
             else line.bbox.y1 - 2 <= other.y0 < rect.y0) and x_overlap(other, line.bbox)
            for other in intervening
        ):
            continue
        overlap = x_overlap(rect, line.bbox) / min(rect.width, line.bbox.width)
        score = (abs(gap) + (tuning.points(tuning.caption_above_penalty_em) if not below else 0), -overlap, abs(rect.x0 - line.bbox.x0))
        competitors = []
        for other in figures:
            if other is figure or other.full_page or not x_overlap(other.bbox, line.bbox):
                continue
            bounds = other.bbox
            other_below = line.bbox.y0 >= bounds.y1 - tolerance
            other_gap = line.bbox.y0 - bounds.y1 if other_below else bounds.y0 - line.bbox.y1
            if -tolerance <= other_gap <= maximum_gap:
                other_overlap = x_overlap(bounds, line.bbox) / min(bounds.width, line.bbox.width)
                competitors.append((abs(other_gap) + (tuning.points(tuning.caption_above_penalty_em) if not other_below else 0),
                                    -other_overlap, abs(bounds.x0 - line.bbox.x0)))
        if not competitors or score < min(competitors):
            candidates.append((score, index))
    if not candidates:
        return None
    _, index = min(candidates)
    first = lines[index]
    caption = [first.text]
    previous = first
    for line in lines[index + 1:]:
        if (
            line.block != first.block
            or CAPTION.match(line.text)
            or TABLE_CAPTION.match(line.text)
            or not x_overlap(first.bbox, line.bbox)
            or not previous.bbox.y0 < line.bbox.y0 <= previous.bbox.y1 + tuning.points(tuning.caption_wrap_gap_em)
        ):
            break
        caption.append(line.text)
        previous = line
    return "\n".join(caption)


def table_runs(lines: list[str]):
    start = None
    for index, line in enumerate([*lines, ""]):
        if line.lstrip().startswith("|"):
            if start is None:
                start = index
        elif start is not None:
            yield start, index
            start = None


def tokens(text: str) -> Counter:
    return Counter(re.findall(r"[^\W_]+", text.casefold()))


def markdown_table(rows, spans=None, header_rows=1, force_html=False):
    if spans or header_rows > 1 or force_html:
        spans = spans or {}
        table = ["<table>"]
        for index, row in enumerate(rows):
            tag = "th" if index < header_rows else "td"
            cells = []
            for column, value in enumerate(row):
                if value is None:
                    continue
                height, width = spans.get((index, column), (1, 1))
                attrs = (f' rowspan="{height}"' if height > 1 else "") + (f' colspan="{width}"' if width > 1 else "")
                escaped = html.escape(value).replace("\n", "<br/>")
                escaped = re.sub(r"&lt;(/?(?:sup|sub))&gt;", r"<\1>", escaped)
                cells.append(f"<{tag}{attrs}>{escaped}</{tag}>")
            table.append("<tr>" + "".join(cells) + "</tr>")
        return "\n".join([*table, "</table>"])

    def cell(value):
        return re.sub(r"(?<=\S)\s*\n\s*(?=\S)", "<br>", value.strip()).replace("|", r"\|")

    def row(values):
        return "|" + "|".join(cell(value) for value in values) + "|"

    return "\n".join([row(rows[0]), row(["---"] * len(rows[0])), *(row(values) for values in rows[1:])])


def projected_rows(lines, direction, tolerance=None):
    tuning = ACTIVE_TUNING.get()
    if tolerance is None:
        tolerance = tuning.points(tuning.row_cluster_em)
    dx, dy = direction
    matrix = pymupdf.Matrix(dx, -dy, dy, dx, 0, 0)
    cells = sorted(((line.bbox * matrix, line) for line in lines),
                   key=lambda cell: (cell[0].y0, cell[0].x0))
    rows = []
    for rect, line in cells:
        if not rows or rect.y0 - rows[-1][0][0].y0 > tolerance:
            rows.append([])
        rows[-1].append((rect, line))
    return [sorted(row, key=lambda item: item[0].x0) for row in rows]


def numeric_table(rows, caption, label, matrix):
    """Use repeated data columns to recover joined and multi-line headers."""
    tuning = ACTIVE_TUNING.get()
    for index, row in enumerate(rows[:-1]):
        if row[0][0].y0 - label.y1 > tuning.points(tuning.numeric_grid_gap_em) or any(
            TABLE_CAPTION.match(line.text) or CAPTION.match(line.text) for _, line in row
        ):
            return None
        if len(row) < 2 or abs(row[0][0].x0 - label.x0) > tuning.points(tuning.grid_indent_em):
            continue
        columns = [rect.x0 for rect, _ in row]
        if sum(bool(re.search(r"\d", line.text)) for _, line in row[1:]) < len(row) - 1:
            continue
        following = rows[index + 1]
        if len(following) != len(columns) or any(
            abs(rect.x0 - column) > tuning.points(tuning.numeric_column_em) for (rect, _), column in zip(following, columns)
        ):
            continue
        header_rows = [
            row for row in rows[:index] if row[0][0].y0 - label.y1 >= 2
            and rows[index][0][0].y0 - row[0][0].y0 < 65
            and not all(line.block == caption.block for _, line in row)
        ]
        if not header_rows:
            continue
        header = [""] * len(columns)
        consumed = []
        for row in header_rows:
            for rect, line in row:
                pieces = defaultdict(list)
                column = 0
                new_word = True
                for span in line.spans:
                    chars = defaultdict(list)
                    for char in span["chars"]:
                        value = char["c"]
                        if new_word and not value.isspace():
                            x = (pymupdf.Point(char["origin"]) * matrix).x
                            column = max((i for i, left in enumerate(columns) if x + 2 >= left), default=0)
                        chars[column].append(value)
                        new_word = value.isspace()
                    for column, value in chars.items():
                        pieces[column].append({**span, "text": "".join(value)})
                for column, spans in pieces.items():
                    value = scientific_text({"spans": spans, "dir": line.direction})
                    header[column] = "\n".join(filter(None, (header[column], value)))
                consumed.append(line)
        if sum(bool(value) for value in header) < 2:
            continue
        grid = [header]
        last_y = rows[index][0][0].y0
        for row in rows[index:]:
            if len(row) != len(columns) or row[0][0].y0 - last_y > tuning.points(tuning.numeric_row_gap_em) or any(
                abs(rect.x0 - column) > tuning.points(tuning.numeric_column_em) for (rect, _), column in zip(row, columns)
            ):
                break
            grid.append([line.text for _, line in row])
            consumed.extend(line for _, line in row)
            last_y = row[0][0].y0
        return grid, consumed
    return None


def ruled_text_table(rows, label, rules, matrix):
    """Recover open grids when ruling lines separate the header and body."""
    if not rows or not rules:
        return None
    height = median(rect.height for row in rows[:8] for rect, _ in row)
    projected = [rect * matrix for rect in rules]
    top_rules = sorted(
        (rect for rect in projected if rect.height <= height * 0.15
         and rect.width >= label.width * 0.85 and rect.x0 <= label.x0 + height
         and label.y1 - height * 0.25 <= rect.y0 <= label.y1 + height * 2),
        key=lambda rect: rect.y0,
    )
    for top in top_rules:
        borders = []
        for y in sorted(rect.y0 for rect in projected if rect.height <= height * 0.15
                        and abs(rect.x0 - top.x0) < height and abs(rect.x1 - top.x1) < height
                        and rect.y0 > top.y0 + height):
            if not borders or y - borders[-1] > height * 0.25:
                borders.append(y)
        if len(borders) < 2:
            continue
        divider, bottom = borders[:2]
        inside = [[(rect, line) for rect, line in row
                   if top.x0 - height <= rect.x0 and rect.x1 <= top.x1 + height]
                  for row in rows if top.y0 < row[0][0].y0 < bottom]
        inside = [row for row in inside if row]
        header = [row for row in inside if row[0][0].y0 < divider]
        body = [row for row in inside if row[0][0].y0 >= divider]
        if not header or len(body) < 2 or any(
            CAPTION.match(line.text) or TABLE_CAPTION.match(line.text)
            for row in inside for _, line in row
        ):
            continue
        sparse = len({len(row) for row in body}) > 1
        offset_header = header[0][0][0].x0 - body[0][0][0].x0 > height
        if not (sparse or offset_header or len(header) > 1):
            continue
        result = open_table_grid(header, body, projected, top, divider, matrix, height)
        if result:
            grid, spans, header_count = result
            return grid, spans, header_count, [line for row in inside for _, line in row]
    return None


def open_table_grid(header, body, rules, top, divider, matrix, height):
    def center(rect):
        return (rect.x0 + rect.x1) / 2

    if len(header) == 1 and header[0][0][0].x0 - body[0][0][0].x0 > height:
        anchors = [body[0][0][0], *(rect for rect, _ in header[0])]
    else:
        width = max(map(len, body))
        samples = [[rect for rect, _ in row] for row in body if len(row) == width]
        anchors = [pymupdf.Rect(*(median(rect[edge] for rect in cells) for edge in range(4)))
                   for cells in zip(*samples)]
    if len(anchors) < 2:
        return None
    centers = [center(rect) for rect in anchors]
    edges = [(left.x1 + right.x0) / 2 if left.x1 <= right.x0 else (a + b) / 2
             for left, right, a, b in zip(anchors, anchors[1:], centers, centers[1:])]

    def column(x):
        return sum(x >= edge for edge in edges)

    def cell_pieces(rect, line):
        col = column(center(rect))
        if column(rect.x0) == column(rect.x1) or SCRIPT_TAG.search(line.text):
            return {col: line.text}
        words = defaultdict(list)
        chars = [char for span in line.spans for char in span["chars"]]
        for match in re.finditer(r"\S+", "".join(char["c"] for char in chars)):
            word = chars[match.start():match.end()]
            bounds = pymupdf.Rect(word[0]["bbox"]) | pymupdf.Rect(word[-1]["bbox"])
            words[column(center(bounds * matrix))].append(match[0])
        if len(words) > 1:
            return {i: " ".join(pieces) for i, pieces in words.items()}
        return {col: line.text}

    main = [index for index, row in enumerate(body)
            if abs(row[0][0].x0 - body[0][0][0].x0) <= height * 0.4
            and len(row) >= 2 and column(center(row[0][0])) == 0]
    if not main or main[0] or len(main) < 2:
        return None
    # A continuation may repeat the first column (e.g. a wrapped row label).
    dense = [index for index in main if len(body[index]) >= len(anchors) * 0.8]
    has_continuations = len(dense) >= 2 and any(
        right - left > 1 for left, right in zip(dense, dense[1:])
    )
    if has_continuations:
        main = dense
    cadence = median(body[b][0][0].y0 - body[a][0][0].y0 for a, b in zip(main, main[1:]))
    main = set(main)
    grid = []
    for index, row in enumerate(body):
        cells = [(col, value) for rect, line in row for col, value in cell_pieces(rect, line).items()]
        if len({col for col, _ in cells}) != len(cells):
            return None
        if index in main:
            grid.append([""] * len(anchors))
        elif (not has_continuations or not grid
              or row[0][0].y0 - body[index - 1][0][0].y0 >= cadence * 0.75):
            return None
        for col, value in cells:
            grid[-1][col] = "\n".join(filter(None, (grid[-1][col], value)))

    labels = [[""] * len(anchors)]
    spans = {}
    groups = [
        [i for i, x in enumerate(centers) if rect.x0 <= x <= rect.x1]
        for rect in rules if rect.height <= height * 0.15
        and top.y0 < rect.y0 < divider and rect.width < top.width * 0.9
    ]
    groups = sorted({tuple(group) for group in groups if len(group) > 1})
    if any(left[-1] >= right[0] for left, right in zip(groups, groups[1:])):
        return None
    if groups and len(header) > 1:
        labels.append([""] * len(anchors))
    for index, row in enumerate(header):
        level = int(bool(groups) and index > 0)
        for rect, line in row:
            col = column(center(rect))
            group = next((group for group in groups if col in group), []) if index == 0 else []
            if group:
                col = group[0]
                if not labels[0][col]:
                    spans[0, col] = (1, len(group))
                    for covered_col in group[1:]:
                        labels[0][covered_col] = None
            pieces = {col: line.text} if group else cell_pieces(rect, line)
            for i, value in pieces.items():
                if labels[level][i] is None:
                    return None
                labels[level][i] = "\n".join(filter(None, (labels[level][i], value)))
    if len(labels) > 1:
        for col, value in enumerate(labels[0]):
            if value and (0, col) not in spans and not labels[1][col]:
                spans[0, col] = (2, 1)
                labels[1][col] = None
    return [*labels, *grid], spans, len(labels)


def caption_tables(source, native_tables, rules=()):
    """Recover tables with stable column alignment below a source caption."""
    tuning = ACTIVE_TUNING.get()
    for caption in source:
        if not is_caption(caption, TABLE_CAPTION):
            continue
        dx, dy = caption.direction
        if abs(dx) < ACTIVE_TUNING.get().horizontal_cosine and abs(dy) < ACTIVE_TUNING.get().horizontal_cosine:
            continue
        if abs(dy) < 0.1 and any(
            x_overlap(rect, caption.bbox) and 0 <= rect.y0 - caption.bbox.y1 < tuning.points(tuning.caption_grid_gap_em)
            for rect in native_tables
        ):
            continue
        matrix = pymupdf.Matrix(dx, -dy, dy, dx, 0, 0)
        label = caption.bbox * matrix
        right_bound = min(
            (rect.x0 for other in source if other is not caption and other.direction == caption.direction
             and is_caption(other, TABLE_CAPTION) and (rect := other.bbox * matrix).x0 >= label.x1
             and abs(rect.y0 - label.y0) <= max(rect.height, label.height) * 0.3),
            default=float("inf"),
        )
        candidates = [
            line for line in source
            if line.direction == caption.direction and line is not caption
            and (line.bbox * matrix).y0 >= label.y0 + 2.5
            and (line.bbox * matrix).x0 >= label.x0 - 10
            and (line.bbox * matrix).x1 <= right_bound
        ]
        rows = projected_rows(candidates, caption.direction)
        numeric = numeric_table(rows, caption, label, matrix)
        if numeric:
            grid, consumed = numeric
            bbox = pymupdf.Rect()
            for line in consumed:
                bbox |= line.bbox
            yield caption, bbox, grid, consumed, {}, 1
            continue
        adaptive_rows = projected_rows(
            [line for line in source if line.direction == caption.direction
             and (line.bbox * matrix).y0 > label.y0 + label.height * 0.5
             and (line.bbox * matrix).x1 <= right_bound],
            caption.direction, label.height * 0.35,
        ) if rules else rows
        ruled = ruled_text_table(adaptive_rows, label, rules, matrix)
        if ruled:
            grid, spans, header_count, consumed = ruled
            bbox = pymupdf.Rect()
            for line in consumed:
                bbox |= line.bbox
            yield caption, bbox, grid, consumed, spans, header_count
            continue
        for index, row in enumerate(rows):
            if row[0][0].y0 - label.y1 > tuning.points(tuning.caption_grid_gap_em) or any(TABLE_CAPTION.match(line.text) for _, line in row):
                break
            if len(row) >= 2 and abs(row[0][0].x0 - label.x0) <= tuning.points(tuning.grid_indent_em):
                break
        else:
            continue
        if len(row) < 2 or row[0][0].y0 - label.y1 > tuning.points(tuning.caption_grid_gap_em) or abs(row[0][0].x0 - label.x0) > tuning.points(tuning.grid_indent_em):
            continue
        columns = [rect.x0 for rect, _ in row]
        grid = [[line.text for _, line in row]]
        consumed = [line for _, line in row]
        previous_y = row[0][0].y0
        for row in rows[index + 1:]:
            if row[0][0].y0 - previous_y > tuning.points(tuning.row_gap_em) or any(
                TABLE_CAPTION.match(line.text) or CAPTION.match(line.text) for _, line in row
            ):
                break
            assignments = []
            for rect, line in row:
                col = max((i for i, x in enumerate(columns) if x <= rect.x0 + tuning.points(tuning.continuation_column_em)), default=-1)
                if col >= 0:
                    assignments.append((col, rect, line))
            unique = {col for col, _, _ in assignments}
            if len(assignments) == len(row) and len(unique) == len(row) and 0 in unique and len(unique) >= 2:
                values = [""] * len(columns)
                grid.append(values)
            elif (
                len(assignments) == len(row) and 0 not in unique
                and row[0][0].y0 - previous_y <= tuning.points(tuning.continuation_gap_em)
                and all(abs(rect.x0 - columns[col]) <= tuning.points(tuning.continuation_column_em) for col, rect, _ in assignments)
            ):
                values = grid[-1]
            else:
                break
            for col, _, line in assignments:
                values[col] = "\n".join(filter(None, (values[col], line.text)))
                consumed.append(line)
            previous_y = row[0][0].y0
        if len(grid) < 2:
            continue
        bbox = pymupdf.Rect()
        for line in consumed:
            bbox |= line.bbox
        yield caption, bbox, grid, consumed, {}, 1


def table_recovery_candidates(source, native_tables, rules):
    """Keep a reference-scale candidate when adaptive grouping finds none."""
    adaptive = list(caption_tables(source, native_tables, rules))
    yield from adaptive
    if ACTIVE_TUNING.get() == Tuning():
        return
    seen = {id(candidate[0]) for candidate in adaptive}
    token = ACTIVE_TUNING.set(Tuning())
    try:
        reference = list(caption_tables(source, native_tables, rules))
    finally:
        ACTIVE_TUNING.reset(token)
    yield from (candidate for candidate in reference if id(candidate[0]) not in seen)


def line_vocabulary(source):
    return {
        word.casefold().replace("‐", "-").replace("‑", "-")
        for item in source for word in re.findall(r"[^\W\d_]+(?:[-‐‑][^\W\d_]+)*", item.text)
    }


@lru_cache(maxsize=1)
def english_lexicon():
    return SpellChecker(language="en").word_frequency


def listed_english_word(word):
    lexicon = english_lexicon()
    if word in lexicon:
        return True
    # Check British -ise/-isation against the equivalent dictionary spelling.
    alternate = re.sub(r"is(e[ds]?|ing|ations?)$", r"iz\1", word)
    return alternate != word and alternate in lexicon


def wrapped_words(source, vocabulary):
    for previous, current in zip(source, source[1:]):
        if previous.block != current.block or previous.direction != current.direction:
            continue
        dx, dy = previous.direction
        matrix = pymupdf.Matrix(dx, -dy, dy, dx, 0, 0)
        upper, lower = previous.bbox * matrix, current.bbox * matrix
        height = max(upper.height, lower.height)
        if not (0 < lower.y0 - upper.y0 <= ACTIVE_TUNING.get().paragraph_line_ratio * height
                and abs(lower.x0 - upper.x0) <= 1.5 * height):
            continue
        left = re.search(r"([^\W\d_]+)([-‐‑]?)$", previous.text)
        right = re.match(r"([^\W\d_]+)", current.text)
        if not left or not right or not (left[2] or previous.soft_wrap):
            continue
        joined = left[1] + right[1]
        first, second = left[1].casefold(), right[1].casefold()
        compound = first + "-" + second
        remove_hyphen = previous.soft_wrap or (
            left[2] != "‑" and compound not in vocabulary
            and (joined.casefold() in vocabulary or (
                listed_english_word(joined.casefold())
                and not (listed_english_word(first) and listed_english_word(second))
            ))
        )
        yield previous, current, left[1], right[1], joined if remove_hyphen else left[0] + right[1]


def restore_emphasis_boundary(line, left, right):
    for marker, tag in (("__", "strong"), ("_", "em")):
        mark = re.escape(marker)
        line = re.sub(rf"(?<!\w){mark}([^_\n]*{re.escape(left)}[-‐‑]?){mark}(?={re.escape(right)}\b)",
                      rf"<{tag}>\1</{tag}>", line)
        line = re.sub(rf"(?<={re.escape(left)}){mark}({re.escape(right)}[^_\n]*){mark}(?!\w)",
                      rf"<{tag}>\1</{tag}>", line)
    return line


def repair_text(lines, source, reserved, vocabulary):
    by_key = defaultdict(list)
    equations = defaultdict(list)
    for item in source:
        by_key[text_key(item.text)].append(item)
        if SCRIPT_TAG.search(item.text) or MATH_OPERATOR.search(item.text):
            equations[equation_key(item.text)].append(item)
    visual = run_in_source_lines(source)
    matched = {}
    for index, line in enumerate(lines):
        if index in reserved or IMAGE_LINE.fullmatch(line.strip()):
            continue
        plain = validation_text(line)
        key = text_key(plain)
        options = by_key.get(key) or visual.get(key) or equations.get(equation_key(plain), [])
        if len(options) != 1:
            continue
        item = options[0]
        matched[index] = item
        if ((SCRIPT_TAG.search(item.text) or MATH_OPERATOR.search(item.text)
             or re.search(r"[⁰¹²³⁴⁵⁶⁷⁸⁹₀-₉]", item.text)) and item.text != plain.strip()):
            prefix = re.match(r"^(?:#{1,6} |\s*[-+*] |\s*\d+[.)] )", line)
            if SCRIPT_TAG.search(item.text) or not re.search(r"!?\[[^\]]+\]\(", line):
                rendered = re.sub(r"(?<=[\w)\]])([*_])(?=[\w(\[])", r"\\\1", item.text)
                lines[index] = (prefix[0] if prefix else "") + rendered + "\n"
    matched_indexes = {id(item): index for index, item in matched.items()}
    for previous, current, left, right, replacement in wrapped_words(source, vocabulary):
        first, second = matched_indexes.get(id(previous)), matched_indexes.get(id(current))
        pattern = (rf"(?<![^\W_]){re.escape(left)}[-‐‑]?"
                   rf"(?P<close>\*{{1,3}}|_{{1,3}})?\s*"
                   rf"(?P<open>\*{{1,3}}|_{{1,3}})?{re.escape(right)}(?![^\W_])")

        def join(match):
            close, opening = match["close"] or "", match["open"] or ""
            if close == opening:
                return replacement
            return replacement[:-len(right)] + close + opening + right

        if first is not None and second is not None and second > first and all(
            not line.strip() for line in lines[first + 1:second]
        ):
            merged, changed = re.subn(pattern, join, lines[first] + lines[second], count=1)
            if changed:
                lines[first], lines[second] = restore_emphasis_boundary(merged, left, right), ""
            continue
        # PyMuPDF4LLM can join wrapped lines and remove a hard hyphen.
        key = text_key(previous.text + current.text)
        if not key:
            continue
        for index, line in enumerate(lines):
            if index not in reserved and key in text_key(validation_text(line)):
                lines[index] = restore_emphasis_boundary(re.sub(pattern, join, line, count=1), left, right)
                break
    return matched


INLINE_HEADING = re.compile(r"^\s*\*\*([^*\n]+?)\*\*[ \t]+(\S[^\n]*)\s*$")
STRUCTURAL_LINE = re.compile(r"^\s*(?:#{1,6}\s|[|>]|[-+*]\s|\d+[.)]\s|!\[|<|\x60{3})")



def split_inline_heading(line, item, first_in_block, in_contributions=False):
    if not first_in_block or not item.spans or heading_excluded(item.text):
        return line
    spans = [span for span in item.spans if span["text"].strip()]
    if not spans:
        return line
    style = heading_style(spans[0])
    boundary = next((i for i, span in enumerate(spans) if heading_style(span) != style), len(spans))
    if not style[1] or not 0 < boundary < len(spans):
        return line
    match = INLINE_HEADING.fullmatch(line)
    prefix = "".join(span["text"] for span in spans[:boundary]).strip()
    # Use the PDF style boundary even when the extractor did not emit bold markup.
    if match and text_key(match[1]) == text_key(prefix):
        label, paragraph = match.groups()
    else:
        words = list(re.finditer(r"\S+", line))
        end = next((word.end() for word in words if text_key(validation_text(line[:word.end()])) == text_key(prefix)), 0)
        if not end or not line[end:].strip():
            return line
        label, paragraph = line[:end].strip(), line[end:].lstrip()
    plain = heading_text(label)
    number = section_path(plain)
    contrast = style[0] >= 1.08 * heading_style(spans[boundary])[0]
    if (heading_excluded(plain) or len(plain) > 150 or (in_contributions and CONTRIBUTION_ROLE.fullmatch(plain))
            or not (number or SECTION_HEADING.fullmatch(plain.rstrip(".")) or (contrast and plain.endswith(".")))):
        return line
    level = min(6, len(number) + 1) if number else 2
    return f"{'#' * level} {label}\n\n{paragraph.rstrip()}\n"


def run_in_source_lines(source):
    """Join only adjacent text fragments that share the same visual baseline."""
    candidates = defaultdict(list)
    for left, right in zip(source, source[1:]):
        if (
            left.block == right.block and left.direction == right.direction == (1, 0)
            and abs(left.bbox.y0 - right.bbox.y0) <= ACTIVE_TUNING.get().points(ACTIVE_TUNING.get().same_baseline_em)
            and 0 <= right.bbox.x0 - left.bbox.x1 <= max(ACTIVE_TUNING.get().points(ACTIVE_TUNING.get().grid_indent_em), left.bbox.height * 2)
            and left.spans and right.spans
            and all(span["flags"] & 16 or span.get("char_flags", 0) & 8 for span in left.spans)
        ):
            combined = TextLine(left.text + " " + right.text, left.bbox | right.bbox, left.block,
                                left.direction, left.spans + right.spans)
            candidates[text_key(combined.text)].append(combined)
    return candidates


def reconstruct_paragraphs(lines, matched, source, blocks, profile=None, page=1, tables=(), figures=()):
    reserved = {index for block in blocks for index in range(block.start, block.end)}
    boundaries = {block.start for block in blocks}
    first = {}
    for item in source:
        first.setdefault(item.block, item)
    candidates = run_in_source_lines(source)
    matched = matched.copy()
    for index, line in enumerate(lines):
        if index in reserved or index in matched or not line.strip():
            continue
        options = candidates.get(text_key(validation_text(line)), [])
        if len(options) == 1:
            matched[index] = options[0]
    non_heading = [*tables, *figures]
    contributions = detect_headings(lines, source, reserved, profile, page, non_heading, matched)
    active = None
    previous = None
    joined = headings = 0
    for index, item in sorted(matched.items()):
        if index in reserved or not lines[index].strip():
            continue
        line = lines[index]
        block_start = first[item.block]
        rendered = line
        if not covered(item.bbox, non_heading, 0.75):
            rendered = split_inline_heading(line, item, abs(item.bbox.y0 - block_start.bbox.y0) <= 2,
                                            index in contributions)
        if rendered != line:
            headings += 1
            title = heading_text(rendered.splitlines()[0])
            if profile:
                profile.candidates[page].append(classify_heading(title, item, profile, page))
                audit_heading_content(profile, page, title, line, rendered)
        lines[index] = rendered
        follows = (
            previous is not None and item.block == previous.block
            and item.direction[0] > ACTIVE_TUNING.get().horizontal_cosine and previous.direction[0] > ACTIVE_TUNING.get().horizontal_cosine
            and 0 < item.bbox.y0 - previous.bbox.y0 <= ACTIVE_TUNING.get().paragraph_line_ratio * max(item.bbox.height, previous.bbox.height)
            and abs(item.bbox.x0 - previous.bbox.x0) <= max(14, previous.bbox.height * 1.5)
            and not (previous.text.endswith((".", "!", "?"))
                     and item.bbox.x0 - previous.bbox.x0 > previous.bbox.height * 0.5)
        )
        if (follows and active is not None and rendered == line
                and not STRUCTURAL_LINE.match(line) and not (CAPTION.match(item.text) or TABLE_CAPTION.match(item.text))
                and all(not lines[i].strip() and i not in boundaries and i not in reserved
                        for i in range(active + 1, index))
                and index not in boundaries):
            lines[active] = lines[active].rstrip() + " " + line.strip() + "\n"
            lines[index] = ""
            joined += 1
        else:
            active = index if (rendered != line or not STRUCTURAL_LINE.match(line)) and not (
                CAPTION.match(item.text) or TABLE_CAPTION.match(item.text)) else None
        previous = item
    return {"inline_headings": headings, "joined_paragraph_lines": joined}


def table_blocks(lines, rects, source, warn):
    """Identify table regions using literal cell text and PDF bounding boxes."""
    blocks = []
    runs = list(table_runs(lines))
    available = set(range(len(rects)))
    for start, end in runs:
        markdown = "".join(lines[start:end])
        cells = tokens(markdown)
        scores = sorted(
            (
                sum((cells & tokens(" ".join(
                    line.text for line in source if rects[index].intersects(line.bbox)
                ))).values()),
                index,
            )
            for index in available
        )
        if not scores:
            continue
        score, index = scores[-1]
        if len(scores) > 1 and (not score or scores[-2][0] == score):
            warn("table_position_uncertain", "Could not uniquely locate a Markdown table.")
            continue
        available.remove(index)
        parsed = parsed_tables(markdown)
        grid, spans = parsed[0] if len(parsed) == 1 and parsed[0][0] else (None, None)
        if grid:
            grid = [[value.replace(r"\|", "|") if value is not None else None for value in row] for row in grid]
        blocks.append(Block(start, end, rects[index], markdown, grid=grid, spans=spans))
    if available or len(runs) != len(rects):
        warn("table_extraction_uncertain", "Some table regions could not be matched to a Markdown table.")
    return blocks


def cell_texts(source, boxes):
    """Assign whole source words to one cell, then rebuild the original spans."""
    output = defaultdict(list)
    for item in source:
        if item.direction[0] < ACTIVE_TUNING.get().horizontal_cosine or not any(item.bbox.intersects(rect) for rect in boxes.values()):
            continue
        words = []
        word = []
        for span_index, span in enumerate(item.spans):
            for char in span["chars"]:
                if char["c"].isspace() and word:
                    words.append(word)
                    word = []
                if not char["c"].isspace():
                    word.append((span_index, char))
        if word:
            words.append(word)
        by_cell = defaultdict(list)
        for word in words:
            bounds = pymupdf.Rect()
            for _, char in word:
                bounds |= pymupdf.Rect(char["bbox"])
            baseline = word[0][1]["origin"][1]
            candidates = [
                (x_overlap(bounds, rect), -abs(bounds.x0 - rect.x0), cell)
                for cell, rect in boxes.items()
                if rect.y0 <= baseline < rect.y1 and x_overlap(bounds, rect)
            ]
            if candidates:
                by_cell[max(candidates)[2]].append(word)
        for cell, words in by_cell.items():
            spans = []
            last_span = None
            for word in words:
                if spans:
                    spans[-1]["text"] += " "
                for span_index, char in word:
                    if span_index != last_span:
                        spans.append({**item.spans[span_index], "text": "", "origin": char["origin"]})
                        last_span = span_index
                    spans[-1]["text"] += char["c"]
            output[cell].append(scientific_text({"spans": spans, "dir": item.direction}))
    return {cell: "\n".join(lines) for cell, lines in output.items()}


def external_header(table, source, x_edges):
    bounds = pymupdf.Rect(table.header.bbox)
    labels = [
        item for item in source if item.direction == (1, 0)
        and covered(item.bbox, [bounds + (-0.5, -1, 0.5, 1)], 0.8)
    ]
    columns = len(x_edges) - 1
    boxes = {i: pymupdf.Rect(left, bounds.y0, right, bounds.y1)
             for i, (left, right) in enumerate(zip(x_edges, x_edges[1:]))}
    if len(labels) == 1:
        label = labels[0]
        left = max((i for i in range(columns) if x_edges[i] <= label.bbox.x0 + 1), default=0)
        crossed = []
        for edge in x_edges[left + 1:-1]:
            neighboring_chars = [
                char for span in label.spans for char in span["chars"]
                if abs(char["origin"][0] - edge) <= max(4, span["size"] * 0.55)
            ]
            spans_edge = any(
                not char["c"].isspace() and char["bbox"][0] < edge < char["bbox"][2]
                for char in neighboring_chars
            )
            if spans_edge or (any(char["origin"][0] <= edge for char in neighboring_chars)
                              and any(char["origin"][0] > edge for char in neighboring_chars)):
                crossed.append(edge)
        if crossed:
            width = x_edges.index(crossed[-1]) - left + 1
            row = [""] * columns
            row[left:left + width] = [label.text, *([None] * (width - 1))]
            return row, {(0, left): (1, width)}
    values = cell_texts(labels, boxes)
    return [values.get(i, "") for i in range(columns)], {}


def restore_table_cells(page, blocks, source, warn):
    if not blocks:
        return
    for table in page.find_tables(strategy="lines_strict"):
        bbox = pymupdf.Rect(table.bbox) | pymupdf.Rect(table.header.bbox)
        matched = next((block for block in blocks if all(
            abs(actual - expected) <= ACTIVE_TUNING.get().points(ACTIVE_TUNING.get().native_bbox_em) for actual, expected in zip(block.bbox, bbox)
        )), None)
        if matched is None:
            continue
        rows = []
        spans = {}
        x_edges = sorted({round(edge, 2) for row in table.rows for cell in row.cells if cell
                           for edge in (cell[0], cell[2])})
        y_edges = sorted({round(edge, 2) for row in table.rows for cell in row.cells if cell
                           for edge in (cell[1], cell[3])})
        if len(x_edges) != table.col_count + 1 or len(y_edges) != table.row_count + 1:
            warn("table_grid_uncertain", "Cell boundaries could not be mapped to a unique table grid.", bbox)
            continue
        external_label = next((value for value in table.header.names if value), "")
        if table.header.external and TABLE_CAPTION.match(external_label):
            matched.table_caption = external_label
        offset = int(table.header.external and matched.table_caption is None)
        if offset:
            header, spans = external_header(table, source, x_edges)
            if not any(header):
                warn("table_grid_uncertain", "External header text could not be aligned to its source region.", bbox)
                continue
            rows.append(header)
        rows.extend([[""] * table.col_count for _ in range(table.row_count)])
        cells = {tuple(cell) for row in table.rows for cell in row.cells if cell}
        text_by_cell = cell_texts(source, {cell: pymupdf.Rect(cell) for cell in cells})
        for cell in sorted(cells, key=lambda rect: (rect[1], rect[0])):
            x0, y0, x1, y1 = (round(edge, 2) for edge in cell)
            column, row = x_edges.index(x0), y_edges.index(y0) + offset
            width, height = x_edges.index(x1) - column, y_edges.index(y1) - (row - offset)
            rows[row][column] = text_by_cell.get(cell, "")
            if width > 1 or height > 1:
                spans[row, column] = (height, width)
                for y in range(row, row + height):
                    for x in range(column, column + width):
                        if (y, x) != (row, column):
                            rows[y][x] = None
        matched.grid, matched.spans = rows, spans
        matched.markdown = markdown_table(rows, spans)
        if matched.table_caption:
            matched.markdown = matched.table_caption + "\n\n" + matched.markdown


def remove_table_echoes(lines, source, in_table, reserved, emitted=(), captions=()):
    outside = {text_key(item.text) for item in source if id(item) not in in_table}
    inside = [item for item in source if id(item) in in_table]
    keys = {text_key(item.text) for item in inside}
    for direction in {item.direction for item in inside}:
        rows = projected_rows([item for item in inside if item.direction == direction], direction)
        keys.update(text_key(" ".join(item.text for _, item in row)) for row in rows)
    keys.update(text_key(text) for text in emitted)
    caption_keys = {text_key(text) for text in captions} - outside
    keys.update(caption_keys)
    keys -= outside
    keys.discard("")
    for index, line in enumerate(lines):
        if index in reserved:
            continue
        key = text_key(validation_text(line))
        if key in keys or (len(key) > 24 and key not in outside and any(
            abs(len(key) - len(caption)) <= len(caption) * 0.06
            and SequenceMatcher(None, key, caption, autojunk=False).ratio() >= 0.97
            for caption in caption_keys
        )):
            lines[index] = ""


def remove_repeated_table_captions(lines, source, tables, reserved):
    tuning = ACTIVE_TUNING.get()
    captions = Counter(
        text_key(item.text) for item in source
        if is_caption(item, TABLE_CAPTION) and any(
            x_overlap(item.bbox, rect)
            and min(abs(item.bbox.y0 - rect.y1), abs(rect.y0 - item.bbox.y1)) <= tuning.points(tuning.caption_gap_em)
            for rect in tables
        )
    )
    seen = Counter()
    for index, line in enumerate(lines):
        if index in reserved:
            continue
        key = text_key(validation_text(line))
        if key in captions:
            seen[key] += 1
            if seen[key] > captions[key]:
                lines[index] = ""


def remove_reflowed_table_text(lines, source, caption, bbox, consumed, reserved):
    """Remove a reflowed table only when bounded by identifiable source lines."""
    dx, dy = caption.direction
    matrix = pymupdf.Matrix(dx, -dy, dy, dx, 0, 0)
    bounds = bbox * matrix
    consumed_ids = set(map(id, consumed))
    following = sorted(
        ((rect.y0, item) for item in source if id(item) not in consumed_ids
         and item.direction == caption.direction
         and x_overlap(bounds, rect := item.bbox * matrix) and rect.y0 >= bounds.y1),
        key=lambda pair: pair[0],
    )
    if not following:
        return
    keys = [text_key(validation_text(line)) for line in lines]
    left, right = text_key(caption.text), text_key(following[0][1].text)
    if not left or not right or keys.count(left) != 1 or keys.count(right) != 1:
        return
    start, end = keys.index(left) + 1, keys.index(right)
    if start >= end or any(i in reserved or IMAGE_LINE.fullmatch(lines[i].strip()) for i in range(start, end)):
        return
    source_text = " ".join(item.text for item in consumed)
    output_text = validation_text("".join(lines[start:end]))
    literal_symbols = ".,±=<>≤≥×÷%/"
    source_symbols = Counter(char for char in validation_text(source_text) if char in literal_symbols)
    output_symbols = Counter(char for char in output_text if char in literal_symbols)
    if source_symbols == output_symbols and Counter("".join(keys[start:end])) == Counter(text_key(source_text)):
        lines[start:end] = [""] * (end - start)


def position_blocks(lines, blocks, anchors, warn):
    """Merge crop and table regions with the extractor's text reading order."""
    if not blocks:
        return "".join(lines)
    insertions = defaultdict(list)
    removed = {index for block in blocks for index in range(block.start, block.end)}
    for block in blocks:
        caption_anchor = None
        if block.figure and block.figure.caption:
            key = text_key(block.figure.caption.splitlines()[0])
            caption_anchor = next((
                end if rect.y1 <= block.bbox.y0 + 2 else index
                for index, end, rect in anchors if text_key(lines[index]) == key
            ), None)
        if caption_anchor is not None:
            position = caption_anchor
        elif block.figure and block.figure.full_page:
            position = block.start
        else:
            nearby = [
                (index, end, rect)
                for index, end, rect in anchors
                if x_overlap(block.bbox, rect)
                and (rect.y1 <= block.bbox.y0 + 2 or rect.y0 >= block.bbox.y1 - 2)
            ]
            previous = max(
                (item for item in nearby if item[2].y1 <= block.bbox.y0 + 2),
                key=lambda item: item[2].y1,
                default=None,
            )
            following = min(
                (item for item in nearby if item[2].y0 >= block.bbox.y1 - 2),
                key=lambda item: item[2].y0,
                default=None,
            )
            if previous and following and previous[1] <= following[0]:
                position = previous[1]
            elif previous and not following:
                position = previous[1]
            elif following and not previous:
                position = following[0]
            else:
                position = block.start
                if block.figure:
                    # Seek a paragraph boundary even when a crop has no source text anchor.
                    for end in range(position, len(lines)):
                        if not lines[end].strip() and end not in removed:
                            position = end
                            break
                    else:
                        position = len(lines)
                if anchors:
                    warn("reading_order_uncertain", "Used the extractor order for an ambiguous region.", block.bbox)
        if block.figure:
            for start, end, _ in anchors:
                if start < position < end:
                    position = end
                    break
            previous = next((lines[i].rstrip() for i in range(position - 1, -1, -1)
                             if i not in removed and lines[i].strip()), "")
            following = next((i for i in range(position, len(lines))
                              if i not in removed and lines[i].strip()), None)
            if (previous and not previous.endswith((".", "!", "?", ":", ";")) and following is not None
                    and re.match(r"^\s*[a-z,;)\]]", lines[following])):
                position = next((end for start, end, _ in anchors if start <= following < end), following + 1)
                while position < len(lines) and position not in removed and lines[position].strip():
                    position += 1
        insertions[position].append(block)
    output = []
    for index, line in enumerate([*lines, ""]):
        for block in sorted(insertions.get(index, []), key=lambda item: (item.bbox.y0, item.bbox.x0)):
            output.append(f"\n\n{block.markdown.strip()}\n\n")
        if index not in removed:
            output.append(line)
    return "".join(output)


def covered(rect, regions, minimum=0.9):
    return not rect.is_empty and any(abs(rect & region) >= abs(rect) * minimum for region in regions)


def in_margin(rect, page):
    return rect.y1 <= page.y0 + page.height * 0.1 or rect.y0 >= page.y1 - page.height * 0.1


def decorative(rect, page):
    margin_graphic = (
        in_margin(rect, page) and rect.width <= page.width * 0.18
        and rect.height <= page.height * 0.06
    )
    sidebar_graphic = (
        (rect.x1 <= page.x0 + page.width * 0.16 or rect.x0 >= page.x1 - page.width * 0.16)
        and rect.width <= page.width * 0.095 and rect.height <= page.height * 0.075
    )
    return margin_graphic or sidebar_graphic


def figure_is_decoration(rect, page, source, tables, repeated):
    inline = any(
        rect.height <= item.bbox.height and rect.width <= 1.4 * item.bbox.height
        and item.bbox.y0 <= rect.y0 + 2 and rect.y1 <= item.bbox.y1 + 2
        and item.bbox.x0 - rect.width <= rect.x0 <= item.bbox.x1 + rect.width
        for item in source if item.direction[0] > ACTIVE_TUNING.get().horizontal_cosine
    )
    if not (inline or decorative(rect, page.rect) or covered(rect, repeated, 0.8)
            or covered(rect, tables)):
        return False
    candidate = Figure(Path(), page.number + 1, rect)
    return find_caption(candidate, source, [candidate], tables) is None


def repeated_rasters(document):
    occurrences = defaultdict(list)
    for page in document:
        for image in page.get_image_info(hashes=True):
            rect = pymupdf.Rect(image["bbox"]) & page.rect
            if not rect.is_empty and in_margin(rect, page.rect) and abs(rect) <= 0.06 * abs(page.rect):
                occurrences[image["digest"]].append((page.number, rect))
    matches = defaultdict(list)
    for items in occurrences.values():
        if len({page for page, _ in items}) >= 2:
            for page, rect in items:
                matches[page].append(rect)
    return matches


def margin_key(text):
    return re.sub(r"\d+", "", text_key(text))


def marginal_text(item, page, recurring):
    return in_margin(item.bbox, page) and (
        bool(re.fullmatch(r"\s*(?:page\s+)?\d+(?:\s*(?:/|of|\s)\s*\d+)?\s*", item.text, re.I))
        or margin_key(item.text) in recurring
    )


def remove_margin_lines(lines, excluded, source):
    keys = {text_key(item.text) for item in excluded}
    # The extractor can join the running title and page number on one line.
    for index in range(len(excluded)):
        for end in range(index + 2, min(len(excluded), index + 3) + 1):
            keys.add(text_key(" ".join(item.text for item in excluded[index:end])))
            keys.add(text_key(" ".join(item.text for item in reversed(excluded[index:end]))))
    keys -= {text_key(item.text) for item in source}
    keys.discard("")
    return ["" if text_key(validation_text(line)) in keys else line for line in lines]


SECTION_HEADING = re.compile(
    r"^(?:abstract|introduction|background|(?:materials and )?methods|methodology|results|discussion|"
    r"results and discussion|conclusions?|references|bibliography|supporting information|appendix(?:\s+\w+)?|"
    r"acknowledg(?:e)?ments?|author contributions|limitations)$", re.I
)
SECTION_NUMBER = re.compile(r"^(\d+(?:\.\d+)*)(?:\.\s+|\s+(?=[^\W\d_]))\S")
CONTRIBUTION_ROLE = re.compile(
    r"^(?:conceptualization|data curation|formal analysis|funding acquisition|investigation|methodology|"
    r"project administration|resources|software|supervision|validation|visualization|"
    r"writing\s*[-–—]\s*(?:original draft|review\s*(?:&|and)\s*editing))[.:]?$", re.I
)
ATX_HEADING = re.compile(r"^\s{0,3}(#{1,6})[ 	]+(.+?)\s*$")
PAGE_MARKER = re.compile(r"^<!-- page: (\d+) -->$")
BACK_MATTER = re.compile(
    r"^(?:references|bibliography|acknowledg(?:e)?ments?|author contributions?|conflicts? of interest|"
    r"competing interests|funding|data availability(?: statement)?|supplementary materials?|"
    r"supporting information|appendix(?:\s+\w+)?|declarations)[.:]?$", re.I
)


def heading_text(line):
    heading = ATX_HEADING.fullmatch(line)
    value = heading[2] if heading else line
    plain = validation_text(value).strip()
    return validation_text(plain).strip()


def section_path(title):
    match = SECTION_NUMBER.match(title)
    if not match:
        return ()
    suffix = title[match.end(1):]
    if "." not in match[1] and not suffix.startswith(".") and not suffix.lstrip()[0].isupper():
        return ()
    number = tuple(map(int, match[1].split(".")))
    while len(number) > 1 and number[-1] == 0:
        number = number[:-1]
    return number


def heading_style(span):
    font = re.sub(r"^[A-Z]{6}\+", "", span.get("font", "")).casefold()
    bold = bool(span["flags"] & 16 or span.get("char_flags", 0) & 8 or "bold" in font)
    weight = 1 if "semibold" in font or "demibold" in font else 2 if bold else 0
    family = re.sub(r"(?:semi|demi)?bold|regular|italic|oblique|(?<=[-])it$|[ -]", "", font)
    return round(span["size"], 1), weight, family


def heading_excluded(title):
    return bool(
        not title or title.startswith(("(", "[")) or not any(char.isalpha() for char in title)
        or CAPTION.match(title) or TABLE_CAPTION.match(title)
        or DOI.search(title) or URL.search(title) or MATH_OPERATOR.search(title)
        or title.endswith(":") or re.match(r"^\s*\[\d+(?:[?,-]\d+)*\]", title)
    )


@dataclass
class HeadingCandidate:
    title: str
    level: int | None
    style: tuple
    indent: int


def classify_heading(title, item, profile, page, indent=0):
    number = section_path(title)
    style = heading_style(next(span for span in item.spans if span["text"].strip()))
    if number:
        level = min(6, len(number) + 1)
    else:
        level = profile.bookmarks.get((page, text_key(title))) if profile else None
        if level is not None:
            level = min(6, max(2, level + profile.outline_offset))
        elif SECTION_HEADING.fullmatch(title.rstrip(".")):
            level = 2
    return HeadingCandidate(title, level, style, indent)


def audit_heading_content(profile, page, title, before, after):
    def content_key(value):
        return "".join(char for char in validation_text(validation_text(value)) if not char.isspace())

    if content_key(before) != content_key(after):
        marker = ATX_HEADING.fullmatch(after.splitlines()[0])
        level = len(marker[1]) if marker else None
        profile.content_issues.append(heading_issue("heading_text_changed", title, page, level, level))


def split_merged_heading_line(value, source, key, profile, page):
    """Recover extractor lines that combined independent PDF text blocks."""
    options = []
    for start, first in enumerate(source):
        first_key = text_key(first.text)
        if not first_key or first_key == key or not key.startswith(first_key):
            continue
        group = [first]
        combined = first_key
        for item in source[start + 1:start + 4]:
            if (item.direction != (1, 0) or item.block == group[-1].block
                    or item.bbox.y0 <= group[-1].bbox.y0 + 2):
                break
            combined += text_key(item.text)
            if not key.startswith(combined):
                break
            group.append(item)
            if combined == key:
                if any(section_path(part.text) or SECTION_HEADING.fullmatch(part.text)
                       or CAPTION.match(part.text) or TABLE_CAPTION.match(part.text)
                       or (profile and (page, text_key(part.text)) in profile.bookmarks)
                       for part in group):
                    options.append(group)
                break
    if len(options) != 1:
        return []
    pieces = []
    start = 0
    for item in options[0][:-1]:
        boundary = next((start + word.end() for word in re.finditer(r"\S+", value[start:])
                         if text_key(heading_text(value[start:start + word.end()])) == text_key(item.text)), None)
        if boundary is None:
            return []
        pieces.append(value[start:boundary].strip() + "\n")
        start = boundary
    return pieces + [value[start:].strip() + "\n"]


def detect_headings(lines, source, reserved, profile=None, page=1, tables=(), matched=None, allow_join=True):
    """Detect candidates from PDF lines and keep extractor headings only when supported."""
    by_key = defaultdict(list)
    styles = Counter()
    matches = matched or {}
    for item in source:
        if item.direction[0] < ACTIVE_TUNING.get().horizontal_cosine or not item.spans:
            continue
        by_key[text_key(item.text)].append(item)
        for span in item.spans:
            styles[heading_style(span)] += len(span["text"].strip())
    body_style = profile.body if profile else (styles.most_common(1)[0][0] if styles else (0, 0, ""))
    prior = {}
    tail = {}
    positions = {}
    opening = next((i for i, item in enumerate(source)
                    if re.fullmatch(r"(?:(?:\d+(?:\.\d+)*\.? )?introduction|abstract)", item.text.strip(), re.I)),
                   0) if page == 1 else 0
    last_by_block = {}
    for index, item in enumerate(source):
        positions[id(item)] = index
        if item.block in last_by_block:
            previous = last_by_block[item.block]
            prior[id(item)] = previous
            tail[id(previous)] = item
        last_by_block[item.block] = item
    index = 0
    previous_heading = None
    contribution_lines = set()
    while index < len(lines):
        line = lines[index]
        index += 1
        if profile and profile.in_contributions:
            contribution_lines.add(index - 1)
        if index - 1 in reserved or not line.strip() or line.lstrip().startswith(("|", "<", "![", "```")):
            continue
        marker = ATX_HEADING.fullmatch(line)
        value = marker[2] if marker else line.strip()
        plain = heading_text(value)
        options = by_key.get(text_key(plain), [])
        if (previous_heading and len(options) == 1 and previous_heading[1] == text_key(plain)
                and all(not intervening.strip() for intervening in lines[previous_heading[0] + 1:index - 1])):
            lines[index - 1] = ""
            continue
        item = matches.get(index - 1) or (options[0] if len(options) == 1 else None)
        if marker:
            lines[index - 1] = value + "\n"
        if not item and marker and allow_join:
            pieces = split_merged_heading_line(value, source, text_key(plain), profile, page)
            if pieces:
                detect_headings(pieces, source, set(), profile, page, tables, allow_join=False)
                rendered = "\n".join(pieces)
                if profile:
                    audit_heading_content(profile, page, plain, line, rendered)
                lines[index - 1] = rendered
                continue
        if (not item or not item.spans or heading_excluded(plain)
                or item.direction[0] < ACTIVE_TUNING.get().horizontal_cosine or covered(item.bbox, tables, 0.75)):
            continue
        key = text_key(plain)
        metadata_title = profile and key == profile.title
        bookmark = profile.bookmarks.get((page, key)) if profile else None
        if not bookmark:
            if len(plain.split()) > 15 or positions.get(id(item), opening) < opening:
                if not section_path(plain) or len(plain.split()) > 15:
                    continue
        if metadata_title:
            continue
        if profile and key.rstrip("0123456789") in profile.authors:
            continue
        spans = [span for span in item.spans if span["text"].strip()]
        if not spans:
            continue
        style = heading_style(spans[0])
        uniform = all(heading_style(span)[:2] == style[:2] for span in spans)
        numbered = section_path(plain)
        known = SECTION_HEADING.fullmatch(plain.rstrip("."))
        neighbors = [other for other in (prior.get(id(item)), tail.get(id(item))) if other]
        same_style = lambda other: bool(other.spans and heading_style(other.spans[0])[:2] == style[:2])
        isolated = not any(
            x_overlap(item.bbox, other.bbox) and abs(item.bbox.y0 - other.bbox.y0) < 1.4 * item.bbox.height
            for other in neighbors
        )
        contrasting = style[0] >= body_style[0] * 1.08 or style[1] > body_style[1] or (
            style[2] != body_style[2] and style[1] and style[0] >= body_style[0]
        )
        styled = uniform and contrasting
        position = positions.get(id(item), 0)
        in_column = [
            other for other in source[max(0, position - 8):position + 9]
            if other is not item and other.direction == item.direction
            and x_overlap(item.bbox, other.bbox)
        ]
        gap = max(
            min((item.bbox.y0 - other.bbox.y1 for other in in_column
                 if other.bbox.y0 < item.bbox.y0 - 2), default=item.bbox.height),
            min((other.bbox.y0 - item.bbox.y1 for other in in_column
                 if other.bbox.y0 > item.bbox.y0 + 2), default=item.bbox.height),
        )
        if profile and profile.in_contributions and CONTRIBUTION_ROLE.fullmatch(plain) and not bookmark:
            continue
        explicit_style = uniform and style[1] and isolated and gap >= item.bbox.height * 0.20
        if not (bookmark or ((numbered or known) and (styled or explicit_style)) or (
                styled and isolated and not plain.endswith((".", "!", "?", ","))
                and style[0] >= body_style[0] * 0.97 and gap >= item.bbox.height * 0.20
                and (marker or style[0] >= body_style[0] * 1.08
                     or (style[1] and len(plain.split()) <= 12)))):
            continue

        start = index - 1
        parts = [value]
        # Wrapped titles occupy consecutive visual lines in the same PDF block.
        continuation = tail.get(id(item))
        while continuation and same_style(continuation) and continuation.direction == item.direction:
            end = index
            while end < len(lines) and not lines[end].strip() and end not in reserved:
                end += 1
            if (end >= len(lines) or end in reserved or not lines[end].strip()
                    or text_key(heading_text(lines[end])) != text_key(continuation.text)
                    or heading_excluded(continuation.text) or section_path(continuation.text)
                    or SECTION_HEADING.fullmatch(continuation.text)
                    or not 0 < continuation.bbox.y0 - item.bbox.y0 < 1.5 * item.bbox.height
                    or abs(continuation.bbox.x0 - item.bbox.x0) > item.bbox.height):
                break
            parts.append(ATX_HEADING.fullmatch(lines[end])[2] if ATX_HEADING.fullmatch(lines[end]) else lines[end].strip())
            index = end + 1
            item = continuation
            continuation = tail.get(id(item))
        label = " ".join(re.sub(r"^\*\*([^*]+)\*\*$", r"\1", part) for part in parts)
        title = heading_text(label)
        if profile and text_key(title) == profile.title:
            continue
        if len(title.split()) > 15 and not bookmark and not (profile and (page, text_key(title)) in profile.bookmarks):
            index = start + 1
            continue
        if not profile and not item.spans:
            continue
        # Estimate indentation relative to nearby lines in the same column.
        position = positions.get(id(item), 0)
        nearby = [other.bbox.x0 for other in source[max(0, position - 6):position + 7]
                  if other.direction == item.direction and abs(other.bbox.x0 - item.bbox.x0) < 35
                  and abs(other.bbox.y0 - item.bbox.y0) < 100]
        indent = round((item.bbox.x0 - min(nearby, default=item.bbox.x0)) / max(1, style[0]))
        candidate = classify_heading(title, item, profile, page, indent)
        level = candidate.level or 2
        if marker and marker[1] == "#" and page == 1 and profile and not profile.title and not numbered:
            if style[0] >= 1.4 * body_style[0] and item.bbox.y0 < 250:
                level = 1
                profile.title = text_key(title)
        rendered = f"{'#' * level} {label}\n"
        if profile:
            if candidate.level == 2 or bookmark:
                profile.in_contributions = text_key(title) in {"authorcontributions", "authorcontribution"}
            profile.candidates[page].append(candidate)
            audit_heading_content(profile, page, title, "".join(lines[start:index]), rendered)
        lines[start:index] = [rendered] + [""] * (index - start - 1)
        previous_heading = start, text_key(title)
    return contribution_lines


def heading_issue(kind, heading, page, current, expected):
    return {"type": kind, "heading": heading, "page": page,
            "current_level": current, "expected_level": expected}


def normalize_document_headings(bodies, title, profile):
    title_key = text_key(title or "")
    style_votes = defaultdict(Counter)
    for candidates in profile.candidates.values():
        for candidate in candidates:
            if candidate.level is not None:
                style_votes[candidate.style][candidate.level] += 1
    explicit = {style: votes.most_common(1)[0][0] for style, votes in style_votes.items()}
    unknown = {
        (candidate.style, candidate.indent)
        for candidates in profile.candidates.values() for candidate in candidates
        if candidate.level is None and candidate.style not in explicit
        and text_key(candidate.title) != title_key
    }
    ranks = sorted({(style[0], style[1], -indent) for style, indent in unknown}, reverse=True)
    inferred = {(style, indent): min(6, 2 + ranks.index((style[0], style[1], -indent)))
                for style, indent in unknown}
    removed = 0
    result = []
    expected = defaultdict(list)
    numbered_level = None
    previous_level = 1
    for page, body in enumerate(bodies, 1):
        lines = body.splitlines(keepends=True)
        by_key = defaultdict(list)
        for candidate in profile.candidates[page]:
            key = text_key(candidate.title)
            if key == title_key:
                continue
            level = candidate.level or explicit.get(candidate.style) or inferred[candidate.style, candidate.indent]
            by_key[key].append((candidate.title, level))
        for index, line in enumerate(lines):
            if not title_key or not line.strip() or (page > 1 and not ATX_HEADING.fullmatch(line)):
                continue
            combined = ""
            for end in range(index, min(index + 10, len(lines))):
                item = lines[end].strip()
                if item.startswith(("|", "<", "![", ">")):
                    break
                combined += text_key(heading_text(item))
                if combined == title_key:
                    lines[index:end + 1] = [""] * (end - index + 1)
                    removed += 1
                    break
                if not title_key.startswith(combined):
                    break
        for index, line in enumerate(lines):
            heading = ATX_HEADING.fullmatch(line)
            if not heading:
                continue
            plain = heading_text(line)
            options = by_key.get(text_key(plain), [])
            if options:
                label, level = options.pop(0)
                number = section_path(plain)
                if number:
                    level = min(6, len(number) + 1)
                    numbered_level = level
                elif BACK_MATTER.fullmatch(plain):
                    level = 2
                    numbered_level = None
                else:
                    if numbered_level is not None:
                        level = min(6, numbered_level + 1)
                    level = min(level, previous_level + 1)
                expected[page].append((label, level))
                lines[index] = f"{'#' * level} {heading[2]}\n"
                previous_level = level
        expected[page].extend(candidate for candidates in by_key.values() for candidate in candidates)
        result.append("".join(lines).strip())
    return result, removed, expected


def recover_outline_headings(bodies, outline, profile, overprinted=()):
    """Promote already-present text when PDF bookmarks establish its role."""
    result = bodies[:]
    for page, label, level in outline:
        lines = result[page - 1].splitlines()
        key = text_key(label)
        if any(ATX_HEADING.fullmatch(line) and text_key(heading_text(line)) == key for line in lines):
            continue
        matches = []
        in_table = in_pre = False
        for index, line in enumerate(lines):
            if line == "<pre>" or line == "</pre>":
                in_pre = line == "<pre>"
                continue
            if line == "<table>" or line == "</table>":
                in_table = line == "<table>"
                continue
            if in_table or line.lstrip().startswith(("|", "![", "<!--")):
                continue
            marker = ATX_HEADING.fullmatch(line)
            value = marker[2] if marker else line
            if text_key(heading_text(value)).startswith(key):
                end = next((word.end() for word in re.finditer(r"\S+", value)
                            if text_key(heading_text(value[:word.end()])) == key), None)
                if end is not None:
                    matches.append((index, "", value[:end], value[end:].lstrip(), in_pre, marker))
                    continue
            if marker or re.search(r"[*_\[\]]", value):
                continue
            words = list(re.finditer(r"\S+", value))
            for start, word in enumerate(words):
                if not key.startswith(text_key(word[0])):
                    continue
                for end in range(start, min(len(words), start + len(label.split()) + 4)):
                    match = value[word.start():words[end].end()]
                    observed = text_key(heading_text(match))
                    if observed == key:
                        matches.append((index, value[:word.start()].rstrip(), match,
                                        value[words[end].end():].lstrip(), in_pre, None))
                        break
                    if not key.startswith(observed):
                        break
        standalone = [match for match in matches if not match[1] and not match[3]]
        if standalone:
            matches = standalone
        if (len(matches) > 1 and (page, key) in overprinted
                and all(not line.strip() for left, right in zip(matches, matches[1:])
                        for line in lines[left[0] + 1:right[0]])):
            # The PDF contains directly overlaid copies of this label. Preserve
            # their text occurrences, but give the visual heading a single role.
            matches = matches[:1]
        if len(matches) != 1:
            continue
        index, before, prefix, suffix, in_pre, marker = matches[0]
        # Use the extracted heading text rather than replacing it with the
        # bookmark, which may omit punctuation or have different letter case.
        heading = heading_text(prefix)
        if in_pre:
            lines[index:index + 1] = [before, "</pre>", "", f"{'#' * level} {heading}", "", "<pre>", suffix]
        else:
            lines[index:index + 1] = [before, "", f"{'#' * level} {prefix}", "", suffix]
        old_key = text_key(heading_text(marker[2])) if marker else ""
        profile.candidates[page] = [candidate for candidate in profile.candidates[page]
                                    if text_key(candidate.title) not in {key, old_key}]
        profile.candidates[page].append(HeadingCandidate(heading, level, (), 0))
        result[page - 1] = "\n".join(lines)
    return result


def heading_validation(markdown, title=None, expected=None, content_issues=(), source_numbers=None, outline=()):
    issues = list(content_issues)
    tree = []
    active = []
    seen = set()
    seen_paths = set()
    page = 1
    fenced = False
    table = False
    frontmatter = markdown.startswith("---\n")
    for index, line in enumerate(markdown.splitlines()):
        if frontmatter:
            if index and line == "---":
                frontmatter = False
            continue
        if marker := PAGE_MARKER.fullmatch(line):
            page = int(marker[1])
        if line.strip().startswith(("```", "~~~")):
            fenced = not fenced
        if "<table>" in line:
            table = True
        if "</table>" in line:
            table = False
        match = ATX_HEADING.fullmatch(line) if not fenced and not table else None
        if not match:
            continue
        level = len(match[1])
        heading = heading_text(line)
        number = section_path(heading) if level > 1 else ()
        options = expected.get(page, ()) if expected is not None else ()
        targets = [target for label, target in options if text_key(label) == text_key(heading)]
        target = min(6, len(number) + 1) if number else (
            1 if title and text_key(heading) == text_key(title) else (targets[0] if targets else None)
        )
        def issue(kind, wanted=target):
            issues.append(heading_issue(kind, heading, page, level, wanted))

        if level == 1 and title and text_key(heading) != text_key(title):
            issue("unexpected_h1", 1)
        if not tree and level != 1:
            issue("title_not_first", 1)
        parent_absent = bool(len(number) > 1 and source_numbers is not None and number[:-1] not in source_numbers)
        if tree and level > tree[-1]["level"] + 1 and not parent_absent:
            issue("level_skip", tree[-1]["level"] + 1)
        if target is not None and level != target:
            issue("wrong_level")
        if CAPTION.match(heading) or TABLE_CAPTION.match(heading):
            issue("caption_heading", None)
        elif level > 1 and heading_excluded(heading):
            issue("excluded_heading", None)
        elif expected is not None and level > 1 and not targets:
            issue("unsupported_heading", None)
        while active and active[-1]["level"] >= level:
            active.pop()
        numbered_parent = next((entry for entry in reversed(active) if entry["number"]), None)
        if len(number) > 1 and (not numbered_parent or numbered_parent["number"] != number[:-1]):
            if parent_absent:
                issue("numbered_parent_absent_in_pdf")
                issues[-1]["severity"] = "INFO"
            elif numbered_parent:
                issue("wrong_numbered_parent")
            else:
                issue("numbered_parent_not_rendered")
            issues[-1]["expected_parent_number"] = ".".join(map(str, number[:-1]))
            issues[-1]["actual_parent"] = numbered_parent["heading"] if numbered_parent else None
        identity = (tuple(text_key(parent["heading"]) for parent in active), text_key(heading))
        if identity in seen:
            issue("duplicate_heading")
        elif number and number in seen_paths:
            source_labels = source_numbers.get(number, ()) if isinstance(source_numbers, dict) else ()
            if len(source_labels) > 1 and text_key(heading) in source_labels:
                issue("duplicate_number_in_pdf")
                issues[-1]["severity"] = "INFO"
            else:
                issue("duplicate_heading")
        seen.add(identity)
        if number:
            seen_paths.add(number)
        entry = {"heading": heading, "level": level, "expected_level": target, "page": page,
                 "number": number, "parent": active[-1]["heading"] if active else None}
        active.append(entry)
        tree.append(entry)
    titles = [entry for entry in tree if entry["level"] == 1]
    if len(titles) != 1:
        for entry in titles[1:] or [{"heading": title, "page": 1, "level": None}]:
            issues.append(heading_issue("title_count", entry["heading"], entry["page"], entry["level"], 1))
    if expected is not None and source_numbers is None:
        remaining = Counter((entry["page"], text_key(entry["heading"])) for entry in tree)
        for page, candidates in expected.items():
            for label, level in candidates:
                key = page, text_key(label)
                if remaining[key]:
                    remaining[key] -= 1
                else:
                    issues.append(heading_issue("heading_missing", label, page, None, level))
    observed = {(entry["page"], text_key(entry["heading"])): entry["level"] for entry in tree}
    for page, label, level in outline:
        key = page, text_key(label)
        if key not in observed:
            issues.append(heading_issue("pdf_bookmark_missing", label, page, None, level))
    valid = not any(issue.get("severity", "ERROR") != "INFO" for issue in issues)
    return {"heading_count": len(tree), "title_count": len(titles), "valid": valid,
            "status": "PASS" if valid else "FAIL", "tree": tree, "issues": issues}


def recurring_margins(document):
    counts = Counter()
    for page in document:
        counts.update({
            margin_key(item.text) for item in source_lines(page)
            if in_margin(item.bbox, page.rect) and len(margin_key(item.text)) >= 4
            and not (CAPTION.match(item.text) or TABLE_CAPTION.match(item.text))
        })
    return {key for key, count in counts.items() if count >= max(2, document.page_count // 4)}


TABLE_NOTE = re.compile(r"^(?:notes?\b|means\b|values\b|[*†‡])", re.I)


def table_annotations(caption, bbox, source):
    tuning = ACTIVE_TUNING.get()
    dx, dy = caption.direction
    matrix = pymupdf.Matrix(dx, -dy, dy, dx, 0, 0)
    label = caption.bbox * matrix
    bounds = bbox * matrix
    captions = [caption]
    notes = []
    for rect, item in sorted(
        ((item.bbox * matrix, item) for item in source if item.direction == caption.direction),
        key=lambda pair: pair[0].y0,
    ):
        if abs(rect.x0 - label.x0) > tuning.points(tuning.continuation_gap_em):
            continue
        cluster = tuning.points(tuning.row_cluster_em)
        if label.y0 + cluster < rect.y0 < bounds.y0 - cluster and rect.y0 - label.y0 < tuning.points(tuning.table_caption_wrap_em):
            if not (TABLE_CAPTION.match(item.text) or CAPTION.match(item.text)):
                captions.append(item)
        if (-tuning.points(tuning.caption_overlap_em) <= rect.y0 - bounds.y1
                <= tuning.points(tuning.table_note_gap_em) and TABLE_NOTE.match(item.text)):
            notes.append(item)
    return captions, notes


def validation_text(text):
    text = re.sub(r"</?pre(?:\s+[^<>]*)?>", " ", text, flags=re.I)
    text = re.sub(r"</?(?:table|thead|tbody|tr|th|td)(?:\s+[^<>]*)?>|<br\s*/?>", " ", text, flags=re.I)
    text = re.sub(r"(?<=\w)[ \t\u00a0\u2009]*(?=<(?:sup|sub)>\w)", "", text)
    text = re.sub(r"</?(?:sup|sub)>", "", text)
    text = re.sub(r"</?(?:em|strong)>", "", text)
    text = re.sub(r"!?\[([^\]\n]*)\]\((?:[^()\n]|\([^()\n]*\))*\)", r"\1", text)
    text = re.sub(r"(?m)^\s{0,3}#{1,6}\s+", "", text)
    text = re.sub(r"(?<!\w)([*_]{1,3})(\S(?:[^\n]*?\S)?)\1(?!\w)", r"\2", text)
    text = re.sub(r"<((?:https?://|mailto:)[^<>\s]+)>", r"\1", text)
    text = re.sub(r"(?m)^\s*\|[- :|]+\|\s*$", "", text)
    text = html.unescape(text).replace("\u00ad", "")
    text = re.sub(r"\\([*_])", r"\1", text)
    return unicodedata.normalize("NFKC", text)


NUMBERS = re.compile(r"(?<![\w.])[+−-]?\d+(?:[.,]\d+)*(?:[eE][+−-]?\d+)?(?!\w|[.,]\d)")
SCIENTIFIC = re.compile(r"[<>≤≥≠±×÷∑∫√∞−%]")
COMPARISON = re.compile(r"\b([pP])\s*(<=|>=|[<>=≤≥≠])\s*(\d+(?:[.,]\d+)?)")


def validation_source(source, vocabulary):
    parts = {id(item): item.text for item in source}
    for previous, current, left, right, replacement in wrapped_words(source, vocabulary):
        parts[id(previous)] = re.sub(rf"{re.escape(left)}[-‐‑]?$", lambda _: replacement, parts[id(previous)])
        parts[id(current)] = parts[id(current)][len(right):]
    return validation_text("\n".join(parts.values()))


def character_ledger(text):
    """Count content independently of token boundaries or layout whitespace."""
    text = unicodedata.normalize("NFKC", text).casefold()
    symbols = set(SCIENTIFIC.findall(text))
    return Counter(char for char in text if char.isalnum() or char in symbols)


def block_reading_order(source, actual):
    words = re.findall(r"[^\W_]+", actual.casefold())
    locations = defaultdict(list)
    for index, word in enumerate(words):
        locations[word].append(index)
    by_block = defaultdict(list)
    for item in source:
        if item.direction[0] > ACTIVE_TUNING.get().horizontal_cosine:
            by_block[item.block].append(item.text)
    anchors = []
    for block, lines in by_block.items():
        expected = re.findall(r"[^\W_]+", validation_text(" ".join(lines)).casefold())
        if len(expected) < 5:
            continue
        matches = [i for i in locations[expected[0]] if words[i:i + 5] == expected[:5]]
        if len(matches) != 1:
            continue
        index = matches[0]
        window = words[index:index + len(expected)]
        ratio = SequenceMatcher(None, expected, window).ratio()
        if ratio >= 0.8:
            anchors.append((block, index, round(ratio, 3)))
    return [{"previous_block": a[0], "block": b[0], "match_ratio": b[2]}
            for a, b in zip(anchors, anchors[1:]) if a[1] > b[1]]


def parsed_tables(body):
    tables = []
    body = re.sub(r"<pre(?:\s+[^<>]*)?>.*?</pre>", "", body, flags=re.I | re.S)
    lines = body.splitlines()
    for start, end in table_runs(lines):
        rows = [re.split(r"(?<!\\)\|", line.strip()[1:-1]) for line in lines[start:end]]
        if len(rows) < 2 or not all(re.fullmatch(r"\s*:?-+:?\s*", cell) for cell in rows[1]):
            tables.append(([], {}))
            continue
        tables.append(([rows[0], *rows[2:]], {}))
    for markup in re.findall(r"(?s)<table>.*?</table>", body):
        grid = []
        spans = {}
        try:
            rows = ElementTree.fromstring(markup).findall("tr")
            occupied = set()
            for y, row in enumerate(rows):
                cells = {}
                x = 0
                for element in row:
                    while (y, x) in occupied:
                        x += 1
                    height, width = int(element.get("rowspan", 1)), int(element.get("colspan", 1))
                    if height < 1 or width < 1 or y + height > len(rows):
                        raise ValueError("invalid cell span")
                    region = {(i, j) for i in range(y, y + height) for j in range(x, x + width)}
                    if region & occupied:
                        raise ValueError("overlapping cell spans")
                    occupied.update(region - {(y, x)})
                    cells[x] = "".join(element.itertext()) if not list(element) else (
                        (element.text or "") + "".join(ElementTree.tostring(child, encoding="unicode") for child in element)
                    )
                    if height > 1 or width > 1:
                        spans[y, x] = (height, width)
                    x += width
                columns = [x for i, x in occupied if i == y] + list(cells)
                grid.append([cells.get(x) for x in range(max(columns, default=-1) + 1)])
        except (ValueError, ElementTree.ParseError):
            grid, spans = [], {}
        tables.append((grid, spans))
    return tables


def table_signature(rows, spans):
    return tuple(tuple(None if value is None else " ".join(validation_text(value).replace(r"\|", "|").split())
                       for value in row) for row in rows), tuple(sorted(spans.items()))


URL = re.compile(r"(?:https?://|www\.)[^\s<>]+", re.I)


def reconcile_word_boundaries(single, split, split_text):
    """Match a missing word only to adjacent fragments present on the other side."""
    words = re.findall(r"[^\W_]+", split_text.casefold())
    matches = []
    for size in (2, 3):
        for start in range(len(words) - size + 1):
            parts = words[start:start + size]
            joined = "".join(parts)
            if not joined.isalpha() or not single[joined]:
                continue
            counts = Counter(parts)
            if counts <= split:
                single[joined] -= 1
                split.subtract(counts)
                matches.append({"word": joined, "fragments": parts})
    return matches


def validation_page(page, source, excluded, body_text, body, tables, native_count, blocks, figures, filtered, warn, vocabulary,
                    embedded=(), fallback_tables=()):
    actual = validation_text(body_text)
    embedded_ids = {id(item) for item in embedded}
    prose = [item for item in source if id(item) not in embedded_ids]
    expected = validation_text("\n".join(item.text for item in prose))
    url_difference = Counter(URL.findall(expected)) != Counter(URL.findall(actual))
    if url_difference:
        warn("url_format_difference", "Visible URL formatting differs between PDF and Markdown.", severity="INFO")
    expected, actual = URL.sub(" ", expected), URL.sub(" ", actual)
    expected_numbers = Counter(NUMBERS.findall(expected))
    actual_numbers = Counter(NUMBERS.findall(actual))
    missing_words = tokens(expected) - tokens(actual)
    extra_words = tokens(actual) - tokens(expected)
    formatting = reconcile_word_boundaries(missing_words, extra_words, actual)
    formatting.extend(reconcile_word_boundaries(extra_words, missing_words, expected))
    missing_words, extra_words = +missing_words, +extra_words
    if formatting:
        warn("word_boundary_format_difference", "Identical letters were split or joined across word boundaries.",
             severity="INFO")
    expected_chars, actual_chars = character_ledger(expected), character_ledger(actual)
    missing_chars, extra_chars = expected_chars - actual_chars, actual_chars - expected_chars
    missing_numbers = expected_numbers - actual_numbers
    extra_numbers = actual_numbers - expected_numbers
    missing_symbols = Counter(SCIENTIFIC.findall(expected)) - Counter(SCIENTIFIC.findall(actual))
    extra_symbols = Counter(SCIENTIFIC.findall(actual)) - Counter(SCIENTIFIC.findall(expected))
    if missing_chars:
        warn("text_missing", "Source characters are missing from Markdown and figure metadata.")
    if extra_chars:
        warn("text_extra", "Markdown contains extra source characters or repetitions.")
    if (missing_words or extra_words) and not missing_chars and not extra_chars:
        warn("character_format_difference", "Token boundaries differ while the character ledger matches.", severity="INFO")
    order = block_reading_order(prose, actual)
    if order:
        warn("reading_order_mismatch", "High-confidence PDF block anchors occur in a different order in Markdown.")
    if missing_numbers or extra_numbers:
        warn("numerical_mismatch", "Source and Markdown numeric values or occurrence counts differ.")
    if missing_symbols or extra_symbols:
        warn("scientific_symbol_mismatch", "Source and Markdown scientific symbols differ.")
    missing_comparisons = Counter(COMPARISON.findall(expected)) - Counter(COMPARISON.findall(actual))
    extra_comparisons = Counter(COMPARISON.findall(actual)) - Counter(COMPARISON.findall(expected))
    if missing_comparisons or extra_comparisons:
        warn("statistical_comparison_mismatch", "A statistical comparison changed or is missing.")
    parsed = parsed_tables(body)
    table_count = len(parsed)
    if table_count != len(tables):
        warn("table_count_mismatch", "Source table regions and Markdown table count differ.")
    signatures = Counter(table_signature(rows, spans) for rows, spans in parsed)
    table_checks = []
    for block in blocks:
        if block.grid is None:
            continue
        signature = table_signature(block.grid, block.spans or {})
        valid = bool(signatures[signature])
        if valid:
            signatures[signature] -= 1
        else:
            warn("table_structure_mismatch", "Table cells, row or column boundaries differ from the source grid.", block.bbox)
        source_cells = [item.text for item in source if covered(item.bbox, [block.bbox], 0.85)
                        and not TABLE_CAPTION.match(item.text)]
        grid_text = " ".join(value for row in block.grid for value in row if value is not None)
        pdf_cells = tokens(validation_text(" ".join(source_cells)))
        rendered_cells = tokens(validation_text(grid_text))
        source_valid = pdf_cells == rendered_cells
        if not source_valid:
            warn("table_source_mismatch", "Recovered cells do not account for all PDF tokens inside the table region.", block.bbox)
        table_checks.append({"bbox": list(block.bbox), "rows": len(block.grid),
                             "columns": len(block.grid[0]), "merged_cells": len(block.spans or {}),
                             "structure_valid": valid, "source_valid": source_valid,
                             "missing_source_tokens": dict(pdf_cells - rendered_cells),
                             "extra_source_tokens": dict(rendered_cells - pdf_cells)})
    for bbox in fallback_tables:
        table_checks.append({"bbox": list(bbox), "structure_valid": False, "source_valid": False,
                             "preservation": "crop_and_literal"})
    links = len({line for line in body.splitlines() if IMAGE_LINE.fullmatch(line.strip())})
    if links != len({figure.path for figure in figures}):
        warn("image_count_mismatch", "Extracted figure count and Markdown image link count differ.")
    raster_rects = [pymupdf.Rect(item["bbox"]) & page.rect for item in page.get_image_info()]
    expected_rasters = [rect for rect in raster_rects if not rect.is_empty and not covered(rect, filtered, 0.8)]
    missing_rasters = [rect for rect in expected_rasters if not covered(rect, [item.bbox for item in figures])]
    if missing_rasters:
        warn("source_raster_missing", "Some non-decorative source raster images have no covering figure.")
    return {
        "page": page.number + 1,
        "source_tokens": sum(tokens(expected).values()),
        "markdown_tokens": sum(tokens(actual).values()),
        "missing_tokens": dict(missing_words),
        "extra_tokens": dict(extra_words),
        "formatting_differences": formatting,
        "missing_characters": dict(missing_chars),
        "extra_characters": dict(extra_chars),
        "embedded_figure_characters": sum(character_ledger(validation_text(
            "\n".join(item.text for item in embedded))).values()),
        "reading_order_differences": order,
        "missing_numbers": dict(missing_numbers),
        "extra_numbers": dict(extra_numbers),
        "missing_scientific_symbols": dict(missing_symbols),
        "extra_scientific_symbols": dict(extra_symbols),
        "missing_statistical_comparisons": {" ".join(key): count for key, count in missing_comparisons.items()},
        "extra_statistical_comparisons": {" ".join(key): count for key, count in extra_comparisons.items()},
        "source_table_regions": len(tables),
        "native_tables": native_count,
        "recovered_tables": [
            {
                "bbox": list(block.bbox),
                "rows_including_header": block.table_shape[0],
                "columns": block.table_shape[1],
                "text_rotation_degrees": block.text_rotation,
            }
            for block in blocks if block.table_shape is not None
        ],
        "markdown_tables": table_count,
        "table_checks": table_checks,
        "source_raster_occurrences": len(raster_rects),
        "expected_raster_occurrences": len(expected_rasters),
        "uncovered_raster_bboxes": [list(rect) for rect in missing_rasters],
        "extracted_figures": len({figure.path for figure in figures}),
        "markdown_image_links": links,
        "excluded_margin_lines": [item.text for item in excluded],
        "excluded_decorative_regions": [list(rect) for rect in filtered],
    }


LEDGER_ERRORS = (
    "missing_characters", "missing_numbers", "extra_numbers",
    "missing_scientific_symbols", "extra_scientific_symbols",
    "missing_statistical_comparisons", "extra_statistical_comparisons",
)


def preservation_score(report):
    return tuple(sum(report[key].values()) for key in (*LEDGER_ERRORS, "extra_characters"))


def literal_markup(items):
    value = "\n".join(html.escape(item.text, quote=False) for item in items)
    value = re.sub(r"&lt;(/?(?:sup|sub))&gt;", r"<\1>", value)
    return "<pre>\n" + value + "\n</pre>"


def literal_page(source, embedded, structured, blocks, failed, crop_links):
    """Render PDF lines in source order, inserting only independently verified grids."""
    headings = defaultdict(list)
    for line in structured.splitlines():
        if ATX_HEADING.fullmatch(line):
            headings[text_key(heading_text(line))].append(line)
    resources = [(block.bbox, block.markdown if block.figure else
                  markdown_table(block.grid, block.spans, block.header_rows), block.figure is not None) for block in blocks
                 if block.figure or id(block) not in failed]
    resources.extend((bbox, link, True) for bbox, link in crop_links)
    emitted = set()
    fragments = []
    pending = []
    embedded_ids = set(map(id, embedded))

    def flush():
        if pending:
            fragments.append(literal_markup(pending))
            pending.clear()

    consumed_heading_lines = set()
    for index, item in enumerate(source):
        if index in consumed_heading_lines:
            continue
        matches = [i for i, (bbox, _, _) in enumerate(resources) if covered(item.bbox, [bbox], 0.85)]
        for i in matches:
            if i not in emitted:
                flush()
                fragments.append(resources[i][1])
                emitted.add(i)
        if id(item) in embedded_ids or (not TABLE_CAPTION.match(item.text)
                                       and any(not resources[i][2] for i in matches)):
            continue
        key = text_key(item.text)
        following = index + 1
        while not headings[key] and following < min(index + 4, len(source)):
            next_item = source[following]
            if (next_item.block != item.block or id(next_item) in embedded_ids
                    or any(not is_figure and covered(next_item.bbox, [bbox], 0.85)
                           for bbox, _, is_figure in resources)):
                break
            key += text_key(next_item.text)
            following += 1
        if headings[key]:
            flush()
            fragments.append(headings[key].pop(0))
            consumed_heading_lines.update(range(index + 1, following))
        else:
            pending.append(item)
    flush()
    fragments.extend(value for i, (_, value, _) in enumerate(resources) if i not in emitted)
    return "\n\n".join(fragments)


def page_markdown(page, chunk, crops, destination, figures, warnings, document_id, dpi, recurring, repeated, vocabulary, heading_profile=None):
    def warn(code, message, bbox=None, *, severity=None):
        record = {"page": page.number + 1, "code": code, "message": message,
                  "severity": severity or issue_severity(code)}
        if bbox is not None:
            record["bbox"] = list(bbox)
        warnings.append(record)

    tuning = ACTIVE_TUNING.get()
    raw_source = source_lines(page)
    excluded = [item for item in raw_source if marginal_text(item, page.rect, recurring)]
    source = [item for item in raw_source if item not in excluded]
    ledger_source = source[:]
    if excluded:
        warn("page_margins_removed", "Excluded running text and page numbers from both comparisons.", severity="INFO")
    text = chunk["text"]
    lines = text.splitlines(keepends=True)
    lines = remove_margin_lines(lines, excluded, source)
    tables = [pymupdf.Rect(table["bbox"]) for table in chunk.get("tables", [])]
    blocks = table_blocks(lines, tables, source, warn)
    restore_table_cells(page, blocks, source, warn)
    native_count = len(blocks)
    reserved = {i for block in blocks for i in range(block.start, block.end)}
    native_captions = {text_key(block.table_caption) for block in blocks if block.table_caption}
    native_text = [(block.bbox, text_key(validation_text(block.markdown))) for block in blocks]
    native_items = {
        id(item) for item in source
        if text_key(item.text) in native_captions or (
            not TABLE_CAPTION.match(item.text)
            and any(text_key(item.text) in key and covered(item.bbox, [bbox], 0.85)
                    for bbox, key in native_text)
        )
    }
    remove_table_echoes(lines, source, native_items, reserved)
    remove_repeated_table_captions(lines, source, [block.bbox for block in blocks], reserved)
    source = equation_source(source, lines, reserved, tables)
    matched = repair_text(lines, source, reserved, vocabulary)
    recovered = set()
    recovered_cells = set()
    emitted_rows = []
    recovered_captions = []
    rules = []
    if any(TABLE_CAPTION.match(item.text) for item in source):
        for drawing in page.get_drawings():
            rules.append(drawing["rect"])
            rules.extend(pymupdf.Rect(item[1], item[2]).normalize()
                         for item in drawing["items"] if item[0] == "l")
    for caption, bbox, grid, consumed, spans, header_count in table_recovery_candidates(source, tables[:], rules):
        cell_ids = {id(item) for item in consumed}
        if cell_ids & recovered_cells or covered(bbox, tables, 0.65):
            continue
        recovered_cells.update(cell_ids)
        tables.append(bbox)
        rotated = abs(caption.direction[1]) > ACTIVE_TUNING.get().horizontal_cosine
        captions, notes = table_annotations(caption, bbox, source)
        if header_count > 1:
            remove_reflowed_table_text(lines, source, captions[-1], bbox, consumed, reserved)
        current_table = {id(line) for line in [*captions, *consumed, *notes]}
        recovered.update(current_table)
        caption_index = next((i for i, item in matched.items() if item is caption), None)
        if caption_index is None:
            prefix = text_key(caption.text)
            caption_index = next((
                i for i, line in enumerate(lines)
                if i not in reserved and text_key(line).startswith(prefix)
            ), None)
        for i, item in matched.items():
            if id(item) in current_table:
                lines[i] = ""
        emitted_rows.extend(" ".join(filter(None, values)) for values in grid if any(values))
        recovered_captions.extend(item.text for item in captions)
        recovered_captions.append(" ".join(item.text for item in captions))
        table = "\n".join(item.text for item in captions) + "\n\n" + markdown_table(grid, spans, header_count)
        if notes:
            table += "\n\n" + "\n".join(item.text for item in notes)
        start = len(lines) if rotated or caption_index is None else caption_index + 1
        rotation = (90 if caption.direction[1] < 0 else 270) if rotated else 0
        blocks.append(Block(start, start, bbox, table, table_shape=(len(grid), len(grid[0])),
                            text_rotation=rotation, grid=grid, spans=spans, header_rows=header_count))
    remove_table_echoes(lines, source, recovered, reserved, emitted_rows, recovered_captions)
    rotated_missing = [
        item for item in source
        if item.direction[0] < ACTIVE_TUNING.get().horizontal_cosine and id(item) not in recovered
        and not any(text_key(line) == text_key(item.text) for line in lines)
    ]
    if rotated_missing:
        fallback = "\n".join(item.text for item in rotated_missing)
        lines.append("\n\n" + fallback + "\n")
        recovered.update(id(item) for item in rotated_missing)
        if any(not TABLE_NOTE.match(item.text) for item in rotated_missing):
            warn("rotated_text_order_uncertain", "Recovered rotated text as literal lines; inspect its reading order.")
    page_figures = []
    filtered = []
    for index, line in enumerate(lines):
        match = IMAGE_LINE.fullmatch(line.strip())
        if not match:
            continue
        crop = crops.get(Path(match[2]).name)
        if crop is None or crop.page != page.number + 1 or not crop.path.is_file():
            warn("image_missing", "The extractor emitted an image without a saved source crop.")
            lines[index] = ""
            continue
        if figure_is_decoration(crop.bbox, page, source, tables, repeated):
            lines[index] = ""
            filtered.append(crop.bbox)
            continue
        page_figures.append(crop)
        blocks.append(Block(index, index + 1, crop.bbox, "", crop))

    regions = [figure.bbox for figure in page_figures]
    for item in page.get_image_info():
        rect = pymupdf.Rect(item["bbox"]) & page.rect
        if rect.is_empty or covered(rect, regions) or covered(rect, filtered, 0.8):
            continue
        if figure_is_decoration(rect, page, source, tables, repeated):
            filtered.append(rect)
            continue
        path = destination.parent / f"fallback-{page.number}-{len(page_figures)}.png"
        try:
            page.get_pixmap(clip=rect, dpi=dpi).save(path)
        except (ValueError, RuntimeError, OSError) as exc:
            warn("image_render_failed", str(exc), rect)
            continue
        crop = Figure(path, page.number + 1, rect, abs(rect) >= 0.9 * abs(page.rect))
        page_figures.append(crop)
        blocks.append(Block(len(lines), len(lines), rect, "", crop))
        regions.append(rect)

    for rect in page.cluster_drawings():
        rect = rect & page.rect
        if rect.width < tuning.points(tuning.vector_min_width_em) or rect.height < tuning.points(tuning.vector_min_height_em) or covered(rect, [*regions, *tables, *filtered], 0.75):
            continue
        path = destination.parent / f"vector-{page.number}-{len(page_figures)}.png"
        try:
            page.get_pixmap(clip=rect, dpi=dpi).save(path)
        except (ValueError, RuntimeError, OSError) as exc:
            warn("image_render_failed", str(exc), rect)
            continue
        crop = Figure(path, page.number + 1, rect)
        page_figures.append(crop)
        blocks.append(Block(len(lines), len(lines), rect, "", crop))
        regions.append(rect)
        warn("vector_region_preserved", "Unclassified vector region saved as a crop.", rect, severity="INFO")

    used_paths = {}
    captions = []
    embedded = []
    assigned = set()
    document_crops = set()
    for block in sorted(
        (item for item in blocks if item.figure),
        key=lambda item: (item.bbox.y0, item.bbox.x0),
    ):
        crop = block.figure
        relative = used_paths.get(crop.path)
        if relative is None:
            name = f"figure_{len(figures) + 1:03d}"
            relative = f"images/{name}.png"
            caption = find_caption(crop, source, page_figures, tables)
            crop.caption = caption
            if caption:
                captions.append((caption, crop.bbox))
            data = crop.path.read_bytes()
            (destination.parent / relative).write_bytes(data)
            used_paths[crop.path] = relative
            owned = [
                item for item in ledger_source if id(item) not in assigned
                and covered(item.bbox, [crop.bbox], tuning.figure_text_coverage)
                and not covered(item.bbox, tables, 0.8)
                and not CAPTION.match(item.text) and not TABLE_CAPTION.match(item.text)
            ]
            prose_lines = [item for item in owned if len(item.text.split()) >= 12
                           and item.bbox.width >= crop.bbox.width * 0.45]
            if len(prose_lines) >= 4:
                # An extractor crop can cover a scanned article region with
                # a usable text layer. Keep its prose available as page text.
                document_crops.add(crop.path)
                owned = []
            embedded.extend(owned)
            assigned.update(map(id, owned))
            figures.append({
                "figure_id": f"{document_id}_{name}",
                "page": crop.page,
                "bbox": list(crop.bbox),
                "caption": caption,
                "image_path": relative,
                "sha256": hashlib.sha256(data).hexdigest(),
                "full_page": crop.full_page,
                "embedded_text": [{"text": item.text, "bbox": list(item.bbox)} for item in owned],
                "text_retained_in_markdown": crop.path in document_crops,
            })
        block.markdown = f"![]({relative})"

    occupied = {index for block in blocks for index in range(block.start, block.end)}
    # Move uniquely aligned occurrences. Ambiguous reflow is left visible and
    # remains subject to the ledger instead of deleting whole mixed lines.
    owned_keys = Counter(text_key(item.text) for item in embedded)
    prose_keys = {text_key(item.text) for item in ledger_source if id(item) not in assigned}
    for index, line in enumerate(lines):
        if index in occupied:
            continue
        key = text_key(validation_text(line))
        if key and owned_keys[key] and key not in prose_keys:
            owned_keys[key] -= 1
            lines[index] = ""
    if embedded:
        warn("figure_text_in_image", f"{len(embedded)} embedded text lines are stored with figures.", severity="INFO")
    anchors = []
    last_item = None
    for index, item in matched.items():
        if index in occupied or not lines[index].strip() or item.direction[0] < ACTIVE_TUNING.get().horizontal_cosine:
            continue
        if anchors and last_item.block == item.block and all(
            not line.strip() or IMAGE_LINE.fullmatch(line.strip()) for line in lines[anchors[-1][1]:index]
        ) and not (
            CAPTION.match(item.text) or TABLE_CAPTION.match(item.text)
        ):
            start, _, rect = anchors[-1]
            anchors[-1] = (start, index + 1, rect | item.bbox)
        else:
            anchors.append((index, index + 1, item.bbox))
        last_item = item
    if not source:
        warn("no_pdf_text", "No embedded text found on this page.")
    elif not anchors and (page_figures or native_count):
        warn("reading_order_uncertain", "No unique text anchors for positioning figures and tables.")
    for line in source:
        if is_caption(line, TABLE_CAPTION) and id(line) not in recovered and not any(
            x_overlap(line.bbox, rect)
            and (min(abs(rect.y0 - line.bbox.y1), abs(line.bbox.y0 - rect.y1)) <= tuning.points(tuning.caption_gap_em))
            for rect in tables
        ):
            warn("table_not_detected", "A possible table caption had no nearby structured table.", line.bbox)
    if any(re.search(r"[∑∫√∏≠≤≥�]|\bcid:\d+", line.text) for line in source):
        warn("glyph_or_equation", "Check extracted glyphs and mathematical layout against the PDF.")
    reconstruction = reconstruct_paragraphs(
        lines, matched, source, blocks, heading_profile, page.number + 1, tables,
        [crop.bbox for crop in page_figures if not crop.full_page and crop.path not in document_crops],
    )
    body = position_blocks(lines, blocks, anchors, warn)
    body_text = re.sub(r"(?m)^!\[\]\(images/figure_\d+\.png\)$", "", body)
    body_key = text_key(body_text)
    for caption, bbox in captions:
        if text_key(caption) not in body_key:
            warn("figure_caption_in_metadata", "The source caption is recorded in metadata; check its Markdown extraction.", bbox)
    if filtered:
        warn("decorative_figures_removed", "Filtered small margin graphics and repeated margin images.", severity="INFO")
    validation_start = len(warnings)
    report = validation_page(page, ledger_source, excluded, body_text, body, tables, native_count,
                             blocks, page_figures, filtered, warn, vocabulary, embedded)
    initial = preservation_score(report)
    checks = {tuple(check["bbox"]): check for check in report["table_checks"]}
    failed = {id(block) for block in blocks if block.figure is None and (
        block.grid is None or not all(checks.get(tuple(block.bbox), {}).get(key)
                                      for key in ("structure_valid", "source_valid"))
    )}
    if any(initial) or failed or not ledger_source:
        fallback_blocks = blocks[:]
        # An HTML representation can preserve spans even when a pipe table
        # round trip failed. Only a source-verified grid is eligible for retry.
        for index, block in enumerate(blocks):
            check = checks.get(tuple(block.bbox), {})
            if id(block) in failed and check.get("source_valid") and block.grid is not None:
                replacement = markdown_table(block.grid, block.spans, block.header_rows, force_html=True)
                if parsed_tables(replacement) and table_signature(*parsed_tables(replacement)[0]) == table_signature(
                    block.grid, block.spans or {}
                ):
                    failed.remove(id(block))
                    fallback_blocks[index] = Block(
                        block.start, block.end, block.bbox, replacement,
                        table_shape=block.table_shape, text_rotation=block.text_rotation,
                        grid=block.grid, spans=block.spans, header_rows=block.header_rows,
                    )
        failed_rects = [block.bbox for block in blocks if id(block) in failed]
        recovered_assets = []

        def fallback_asset(rect, reason):
            name = f"figure_{len(figures) + len(recovered_assets) + 1:03d}"
            relative = f"images/{name}.png"
            try:
                data = page.get_pixmap(clip=rect, dpi=dpi).tobytes("png")
            except (ValueError, RuntimeError, OSError) as exc:
                warn("image_render_failed", str(exc), rect)
                return None
            record = {"figure_id": f"{document_id}_{name}", "page": page.number + 1,
                      "bbox": list(rect), "caption": None, "image_path": relative,
                      "sha256": hashlib.sha256(data).hexdigest(), "embedded_text": [],
                      "full_page": reason == "page_fallback", "reason": reason}
            recovered_assets.append((record, data))
            return rect, f"![]({relative})"

        table_links = [link for rect in failed_rects if (link := fallback_asset(rect, "table_fallback"))]
        candidate = literal_page(ledger_source, embedded, body, fallback_blocks, failed, table_links)
        preliminary = len(warnings)
        figure_proxies = [Figure(Path(asset["image_path"]), page.number + 1, pymupdf.Rect(asset["bbox"]))
                          for asset, _ in recovered_assets]
        text = "\n".join(line for line in candidate.splitlines() if not IMAGE_LINE.fullmatch(line.strip()))
        verified_blocks = [block for block in fallback_blocks if id(block) not in failed]
        fallback_report = validation_page(page, ledger_source, excluded, text, candidate, tables, native_count,
                                          verified_blocks, [*page_figures, *figure_proxies], filtered, warn,
                                          vocabulary, embedded, failed_rects)
        alternative = preservation_score(fallback_report)
        if all(new <= old for new, old in zip(alternative, initial)) and (
            alternative != initial or failed or not ledger_source
        ):
            warnings[validation_start:preliminary] = []
            body, report = candidate, fallback_report
            report["preservation"] = {"mode": "literal", "structured_ledger": dict(zip(
                (*LEDGER_ERRORS, "extra_characters"), initial))}
            warn("literal_page_fallback", "Source-order literal text was used to preserve data.", severity="WARNING")
            if failed_rects:
                warn("table_fallback", "Unverified table grids were replaced by literal text and available crops.",
                     severity="ERROR")
        else:
            del warnings[preliminary:]
            recovered_assets.clear()
        if (any(preservation_score(report)[:-1]) or not ledger_source) and not any(
            figure.full_page for figure in page_figures
        ):
            image = fallback_asset(page.rect, "page_fallback")
            if image:
                body += "\n\n" + image[1]
                report["extracted_figures"] += 1
                report["markdown_image_links"] += 1
                report.setdefault("preservation", {})["page_image"] = True
                report["preservation"]["literal_source"] = [item.text for item in ledger_source]
                warn("page_image_fallback", "Full-page image and literal PDF text retained for verification.")
        for asset, data in recovered_assets:
            (destination.parent / asset["image_path"]).write_bytes(data)
            figures.append(asset)
    report["reconstruction"] = reconstruction
    return body.strip(), report


def valid_output(folder: Path, document_id: str, metadata: dict) -> bool:
    try:
        images = metadata["figures"]
        paths = {figure["image_path"] for figure in images}
        if len(paths) != len(images):
            return False
        images_dir = folder.resolve() / "images"
        for figure in images:
            path = figure["image_path"]
            if not FIGURE_LINK.fullmatch(path):
                return False
            image = folder / path
            if image.resolve().parent != images_dir:
                return False
            data = image.read_bytes()
            if not data.startswith(b"\x89PNG\r\n\x1a\n") or hashlib.sha256(data).hexdigest() != figure["sha256"]:
                return False
        markdown_bytes = (folder / f"{document_id}.md").read_bytes()
        if hashlib.sha256(markdown_bytes).hexdigest() != metadata["markdown_sha256"]:
            return False
        markdown = markdown_bytes.decode("utf-8")
        links = {
            match[2]
            for line in markdown.splitlines()
            if (match := IMAGE_LINE.fullmatch(line.strip()))
        }
        return links == paths
    except (OSError, ValueError, KeyError, TypeError):
        return False


def document_id_for(pdf: Path) -> str:
    stem = re.sub(r"[^a-z0-9]+", "_", pdf.stem.casefold()).strip("_")[:64]
    suffix = hashlib.sha256(pdf.name.encode("utf-8")).hexdigest()[:12]
    return f"document_{stem}_{suffix}" if stem else f"document_{suffix}"


def fingerprint(pdf: Path, dpi: int) -> dict:
    digest = hashlib.sha256()
    with pdf.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return {
        "sha256": digest.hexdigest(),
        "dpi": dpi,
        "pymupdf": pymupdf.VersionBind,
        "pymupdf4llm": pymupdf4llm.__version__,
    }


def document_fields(document, bodies, warnings):
    metadata = document.metadata or {}
    title = (metadata.get("title") or "").strip()
    if not title:
        first = re.search(r"(?m)^#\s+(.+)$", bodies[0]) if bodies else None
        title = first[1] if first else layout_title(document[0])
    if not title:
        warnings.append({"code": "title_unavailable", "message": "No title metadata or first-page level-one heading was found."})
    metadata_text = " ".join(str(metadata.get(key) or "") for key in ("subject", "keywords"))
    doi = DOI.search(metadata_text)
    if doi:
        return title, doi[0].rstrip(".,;")
    if bodies:
        for line in bodies[0].splitlines():
            label = DOI_LABEL.search(line)
            if label and (doi := DOI.match(line, label.end())):
                return title, doi[0].rstrip(".,;")
    return title, None


def layout_title(page):
    items = sorted(source_lines(page), key=lambda item: (item.bbox.y0, item.bbox.x0))
    body_size = ACTIVE_TUNING.get().body_font
    candidates = []
    for index, item in enumerate(items):
        style = heading_style(item.spans[0])
        if (not 0.07 * page.rect.height < item.bbox.y0 < 0.3 * page.rect.height
                or heading_excluded(item.text) or len(item.text.split()) < 4
                or SECTION_HEADING.fullmatch(item.text)
                or not (style[0] >= 1.22 * body_size or style[1] and style[0] >= body_size)):
            continue
        group = [item]
        for other in items[index + 1:index + 4]:
            if (not 0 < other.bbox.y0 - group[-1].bbox.y0 <= 1.55 * item.bbox.height
                    or heading_style(other.spans[0])[0] != style[0]
                    or not x_overlap(item.bbox, other.bbox)):
                break
            if not (other.text.startswith("(") or heading_style(other.spans[0])[1] == style[1]):
                break
            group.append(other)
        title = " ".join(part.text for part in group)
        candidates.append((style[0], len(group), -item.bbox.y0, title))
    return max(candidates)[-1] if candidates else None


def load_papers(path):
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        rows = workbook["Papers"].values
        header = next(rows, ())
        indexes = {field: header.index(column) for field, column in PAPER_COLUMNS.items()}
        papers = {}
        for row in rows:
            paper = {
                field: str(row[index]).strip() if row[index] is not None else None
                for field, index in indexes.items()
            }
            if not paper["pdf_file"]:
                continue
            year = paper["year"]
            if year and re.fullmatch(r"\d{4}(?:\.0+)?", year):
                paper["year"] = int(year[:4])
            key = paper["pdf_file"].casefold()
            if key in papers and papers[key] != paper:
                raise ValueError(f"Conflicting workbook rows for {paper['pdf_file']}")
            papers[key] = paper
        return papers
    finally:
        workbook.close()


def paper_markdown(body, metadata, paper):
    pdf_fields = metadata.setdefault("pdf_fields", {key: metadata.get(key) for key in ("title", "doi", "keywords")})
    fields = {key: paper.get(key) or pdf_fields.get(key) for key in PAPER_COLUMNS}
    fields["pdf_file"] = metadata["source_pdf"]
    metadata.update(fields)
    metadata["workbook_row"] = paper
    yaml = "\n".join(f"{key}: {json.dumps(value, ensure_ascii=False)}" for key, value in fields.items())
    title = " ".join((fields["title"] or "").split())
    first_content = body.removeprefix("<!-- page: 1 -->").lstrip().split("\n", 1)[0]
    heading = f"# {title}"
    prefix = f"---\n{yaml}\n---\n\n"
    if title and not (first_content.startswith("# ") and text_key(first_content) == text_key(title)):
        prefix += f"{heading}\n\n"
    return prefix + body


def write_metadata(path, metadata):
    path.write_text(json.dumps(metadata, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")


def passed_report(path, metadata):
    try:
        report = json.loads(path.read_text(encoding="utf-8"))
        return (
            report["status"] == "completed"
            and report["document_id"] == metadata["document_id"]
            and report["pdf_page_count"] == metadata["page_count"]
            and report["page_count_valid"] is True
            and report["image_links_valid"] is True
            and all(item["severity"] == "INFO" for item in report["warnings"])
            and report["heading_hierarchy"]["valid"] is True
        )
    except (OSError, ValueError, KeyError, TypeError):
        return False


def verify_paper(document, paper, warnings):
    evidence = [item.text for item in source_lines(document.load_page(0))]
    embedded = document.metadata or {}
    evidence.extend(value for key, value in embedded.items() if value and key in {
        "title", "author", "subject", "keywords",
    })
    normalized = text_key(" ".join(evidence))
    def surname_words(value):
        folded = "".join(char for char in unicodedata.normalize("NFKD", value.casefold())
                         if not unicodedata.combining(char))
        return re.findall(r"[^\W\d_]+", folded)

    surname_evidence = set(surname_words(" ".join(evidence)))
    verified = {}
    for field, value in paper.items():
        if field == "pdf_file" or value is None:
            continue
        parts = re.split(r"\s*;\s*", str(value)) if field == "authors" else [str(value)]
        if field == "year":
            matches = bool(re.search(rf"(?<![\w./-]){re.escape(str(value))}(?![\w./-])", " ".join(evidence)))
        elif field == "doi":
            matches = any(
                match.rstrip(".,;").casefold() == str(value).casefold()
                for text in evidence for match in DOI.findall(text)
            )
        elif field == "authors":
            surnames = [surname_words(part.split(",", 1)[0] if "," in part else part) for part in parts]
            matches = all(words and words[-1] in surname_evidence for words in surnames)
        else:
            matches = all(text_key(part) and text_key(part) in normalized for part in parts)
        if matches:
            verified[field] = value
        else:
            warnings.append({
                "code": "metadata_unverified",
                "field": field,
                "severity": "WARNING" if field in {"title", "doi"} else "INFO",
                "message": "Workbook value could not be corroborated by the first PDF page or embedded bibliographic metadata.",
            })
    return verified


def pdf_keywords(page):
    for block in page.get_text("blocks"):
        match = re.fullmatch(r"\s*(?:keywords|từ khóa)\s*[:.]?\s+(.+)", " ".join(block[4].split()), re.I)
        if match:
            return re.sub(r"\s*[·•;]\s*", ", ", match[1])
    return None


def convert(pdf, destination, document_id, source, dpi, paper):
    figures = []
    warnings = []
    (destination.parent / "images").mkdir()
    crop_dir = destination.parent.parent / "crops"
    crop_dir.mkdir()
    with SourceDocument(pdf) as document, tuned_document(document) as heading_profile:
        if document.needs_pass or not document.page_count:
            raise ValueError("PDF is encrypted or has no pages")
        chunks = pymupdf_rag.to_markdown(
            document,
            hdr_info=heading_profile,
            write_images=True,
            image_path=str(crop_dir),
            image_size_limit=0,
            filename="source.pdf",
            dpi=dpi,
            table_strategy="lines_strict",
            page_chunks=True,
            show_progress=False,
        )
        if len(chunks) != document.page_count:
            raise ValueError("Extractor output does not match the PDF page count")
        margins = recurring_margins(document)
        repeated = repeated_rasters(document)
        vocabulary = set().union(*(line_vocabulary(source_lines(page)) for page in document))
        pages = [
            page_markdown(document.load_page(index), chunk, document.crops, destination,
                          figures, warnings, document_id, dpi, margins, repeated[index], vocabulary, heading_profile)
            for index, chunk in enumerate(chunks)
        ]
        bodies = [body for body, _ in pages]
        verified = verify_paper(document, paper, warnings)
        title, doi = document_fields(document, bodies, warnings)
        raw_layout = [source_lines(page) for page in document]
        raw_pages = [[item.text for item in items] for items in raw_layout]
        source_numbers = defaultdict(set)
        for lines in raw_pages:
            for line in lines:
                path = section_path(line)
                if path:
                    source_numbers[path].add(text_key(line))
        outline = []
        title_key = text_key(verified.get("title") or title or "")
        for level, label, page in document.get_toc():
            key = text_key(label)
            if not 1 <= page <= len(raw_pages) or heading_excluded(label) or key == title_key:
                continue
            numbered = [line for line in raw_pages[page - 1] if section_path(line)
                        and text_key(line[SECTION_NUMBER.match(line).end(1):]) == key]
            if len(set(numbered)) == 1:
                label = numbered[0]
                outline.append((page, label, min(6, len(section_path(label)) + 1)))
            elif any(text_key(line) == key for line in raw_pages[page - 1]):
                outline.append((page, label, min(6, max(2, level + heading_profile.outline_offset))))
        overprinted = set()
        for page, label, _ in outline:
            key = text_key(label)
            copies = [item.bbox for item in raw_layout[page - 1] if text_key(item.text) == key]
            if len(copies) > 1 and all(covered(rect, [copies[0]], 0.95) for rect in copies[1:]):
                overprinted.add((page, key))
        declared = {section_path(heading_text(line)) for body in bodies for line in body.splitlines()
                    if ATX_HEADING.fullmatch(line)}
        missing_parents = {number[:-1] for number in declared if len(number) > 1} - declared
        for number in sorted(missing_parents):
            matches = [(page, item.text) for page, items in enumerate(raw_layout, 1) for item in items
                       if section_path(item.text) == number and len(item.text.split()) <= 15
                       and not heading_excluded(item.text)
                       and all(heading_style(span)[1] for span in item.spans if span["text"].strip())]
            if len(matches) == 1:
                page, label = matches[0]
                if not any(p == page and text_key(text) == text_key(label) for p, text, _ in outline):
                    outline.append((page, label, min(6, len(number) + 1)))
        metadata = {
            "schema_version": SCHEMA_VERSION,
            "status": "needs_review",
            "document_id": document_id,
            "source_pdf": pdf.name,
            "source": source,
            "page_count": document.page_count,
            "title": title,
            "doi": doi,
            "keywords": pdf_keywords(document.load_page(0)),
            "bbox_coordinates": "points from top-left of the rotation-normalized PDF page",
            "figures": figures,
            "warnings": warnings,
        }
    heading_title = verified.get("title") or title
    bodies = recover_outline_headings(bodies, outline, heading_profile, overprinted)
    bodies, removed_titles, expected_headings = normalize_document_headings(bodies, heading_title, heading_profile)
    if removed_titles:
        warnings.append({"code": "duplicate_title_removed", "severity": "INFO",
                         "message": "The document title is represented by one H1.", "occurrences": removed_titles})
    body = (
        "\n\n".join(f"<!-- page: {index} -->\n\n{body}".rstrip()
                    for index, body in enumerate(bodies, start=1)) + "\n"
    )
    markdown = paper_markdown(body, metadata, verified)
    metadata["workbook_row"] = paper
    destination.write_text(markdown, encoding="utf-8")
    metadata["markdown_sha256"] = hashlib.sha256(destination.read_bytes()).hexdigest()
    image_links_valid = valid_output(destination.parent, document_id, metadata)
    marker_pages = [int(value) for value in re.findall(r"(?m)^<!-- page: (\d+) -->$", markdown)]
    page_count_valid = marker_pages == list(range(1, metadata["page_count"] + 1))
    if not image_links_valid:
        warnings.append({"code": "invalid_image_links", "message": "Markdown and saved assets do not match."})
    if not page_count_valid:
        warnings.append({"code": "page_count_mismatch", "message": "Markdown page markers do not match PDF pages."})
    headings = heading_validation(markdown, heading_title, expected_headings, heading_profile.content_issues,
                                  source_numbers, outline)
    if not headings["valid"]:
        warnings.append({"code": "heading_hierarchy_invalid", "message": "Markdown must have one H1 and a consistent heading hierarchy."})
    for issue in warnings:
        issue.setdefault("severity", issue_severity(issue["code"]))
    issue_counts = Counter(issue["severity"] for issue in warnings)
    metadata["status"] = "needs_review" if issue_counts["WARNING"] or issue_counts["ERROR"] else "completed"
    report = {
        "schema_version": SCHEMA_VERSION,
        "status": metadata["status"],
        "document_id": document_id,
        "pdf_page_count": metadata["page_count"],
        "markdown_page_count": len(marker_pages),
        "page_count_valid": page_count_valid,
        "image_links_valid": image_links_valid,
        "heading_hierarchy": headings,
        "issue_counts": {severity: issue_counts[severity] for severity in ("INFO", "WARNING", "ERROR")},
        "pages": [report for _, report in pages],
        "warnings": warnings,
    }
    if fingerprint(pdf, dpi) != source:
        raise ValueError("Source PDF changed during conversion")
    write_metadata(destination.parent / "metadata.json", metadata)
    write_metadata(destination.parent / "validation_report.json", report)
    return metadata


def process_pdf(pdf, out_dir, dpi, force, paper):
    document_id = document_id_for(pdf)
    target = out_dir / document_id
    source = fingerprint(pdf, dpi)
    if target.exists():
        try:
            previous = json.loads((target / "metadata.json").read_text(encoding="utf-8"))
        except (OSError, ValueError):
            previous = {}
        if not isinstance(previous, dict) or previous.get("source_pdf") != pdf.name:
            raise ValueError(f"Output directory is not owned by this PDF: {target}")
        if (
            not force
            and previous.get("schema_version") == SCHEMA_VERSION
            and previous.get("status") == "completed"
            and previous.get("source") == source
            and previous.get("workbook_row") == paper
            and passed_report(target / "validation_report.json", previous)
            and valid_output(target, document_id, previous)
        ):
            LOG.info("SKIP %s", pdf.name)
            return
    with tempfile.TemporaryDirectory(prefix=".pdf-", dir=out_dir) as temp:
        staging = Path(temp) / document_id
        staging.mkdir()
        metadata = convert(pdf, staging / f"{document_id}.md", document_id, source, dpi, paper)
        backup = Path(temp) / "previous"
        if target.exists():
            target.rename(backup)
        try:
            staging.rename(target)
        except OSError:
            if backup.exists():
                backup.rename(target)
            raise
    LOG.info("%s %s | pages=%d figures=%d warnings=%d", metadata["status"].upper(), pdf.name,
             metadata["page_count"], len(metadata["figures"]), len(metadata["warnings"]))


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input-dir", type=Path, default=ROOT / "raw_data")
    parser.add_argument("--out-dir", type=Path, default=ROOT / "output")
    parser.add_argument("--xlsx", type=Path, help="Metadata workbook (default: papers.xlsx in the input directory)")
    parser.add_argument("--dpi", type=int, default=150)
    parser.add_argument("--only", default="", help="Case-insensitive PDF filename filter")
    parser.add_argument("--limit", type=int, default=0)
    parser.add_argument("--force", action="store_true")
    parser.add_argument("--log-level", choices=("DEBUG", "INFO", "WARNING", "ERROR"), default="INFO")
    args = parser.parse_args(argv)
    if not args.input_dir.is_dir():
        parser.error("--input-dir must be an existing directory")
    if args.dpi < 1 or args.limit < 0:
        parser.error("--dpi must be positive and --limit must be non-negative")
    out_dir = args.out_dir.resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    formatter = logging.Formatter("%(asctime)s | %(levelname)s | %(message)s")
    console = logging.StreamHandler()
    log_file = logging.FileHandler(out_dir / "format_data.log", encoding="utf-8")
    LOG.setLevel(args.log_level)
    for handler in (console, log_file):
        handler.setFormatter(formatter)
        LOG.addHandler(handler)
    try:
        workbook = args.xlsx or args.input_dir / "papers.xlsx"
        papers = load_papers(workbook) if args.xlsx or workbook.is_file() else {}
        pdfs = sorted(
            path for path in args.input_dir.iterdir()
            if path.is_file() and path.suffix.casefold() == ".pdf"
            and args.only.casefold() in path.name.casefold() and not path.name.startswith("~$")
        )
        if args.limit:
            pdfs = pdfs[:args.limit]
        if not pdfs:
            LOG.warning("No matching PDFs in %s", args.input_dir)
        failures = 0
        for pdf in pdfs:
            try:
                process_pdf(pdf, out_dir, args.dpi, args.force, papers.get(pdf.name.casefold(), {}))
            except Exception:
                failures += 1
                LOG.exception("FAILED %s", pdf.name)
        write_snapshot(out_dir)
        return int(failures > 0)
    finally:
        for handler in (console, log_file):
            LOG.removeHandler(handler)
            handler.close()


if __name__ == "__main__":
    raise SystemExit(main())
