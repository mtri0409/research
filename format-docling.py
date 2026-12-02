"""Phase 1 PDF conversion, independent integrity audit and structural chunks."""

import argparse
from collections import Counter, defaultdict
import hashlib
from importlib.metadata import PackageNotFoundError, version
import json
import logging
import os
from pathlib import Path
import re
import sys
from tempfile import NamedTemporaryFile
import time
import unicodedata

WORKSPACE = Path(__file__).resolve().parent
LOCAL_DEPS = WORKSPACE / ".docling-deps"
if (LOCAL_DEPS / "docling").is_dir():
    sys.path.insert(0, str(LOCAL_DEPS))
LOCAL_CUDA = WORKSPACE / ".docling-cuda"
if (LOCAL_CUDA / "torch" / "lib" / "torch_cuda.dll").is_file() and (LOCAL_CUDA / "torchvision").is_dir():
    sys.path.insert(0, str(LOCAL_CUDA))

import pymupdf
from openpyxl import load_workbook


LOG = logging.getLogger("docling-phase1")
COLUMNS = dict(title="Tiêu đề", doi="DOI", authors="Tác giả", year="Năm",
               journal="Tạp chí", keywords="Từ khoá", pdf_file="Tên file PDF")
DOI = re.compile(r"10\.\d{4,9}/[^\s<>]+", re.I)
NUMBER = re.compile(r"(?<!\d)[+−-]?\d+(?:[.,]\d+)*(?:[eE][+−-]?\d+)?")
TOKEN = re.compile(r"[^\W_]+|[^\w\s]|_", re.UNICODE)
LABELS = ("title", "section_header")
FURNITURE_LABELS = {"page_header", "page_footer", "page_number"}
SMALL_PICTURE_MAX_SIDE_PT = 48
FILES = ("raw_document.json", "document.json", "metadata.json",
         "structural_chunks.json", "validation_report.json")


def json_write(path, data):
    with NamedTemporaryFile("w", encoding="utf-8", dir=path.parent,
                            delete=False) as stream:
        temporary = Path(stream.name)
    try:
        temporary.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
        temporary.replace(path)
    finally:
        temporary.unlink(missing_ok=True)


def sha(path):
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def document_id(pdf):
    stem = re.sub(r"[^a-z0-9]+", "_", pdf.stem.casefold()).strip("_")[:64]
    suffix = hashlib.sha256(pdf.name.encode()).hexdigest()[:12]
    return f"document_{stem}_{suffix}" if stem else f"document_{suffix}"


def read_papers(path):
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        rows = book["Papers"].values
        header = next(rows)
        columns = {key: header.index(label) for key, label in COLUMNS.items()}
        return [(number, {key: str(row[index]).strip() if row[index] is not None else None
                          for key, index in columns.items()})
                for number, row in enumerate(rows, 2)]
    finally:
        book.close()


def normalize(value):
    # NFC preserves scientific distinctions such as superscripts and subscripts.
    value = unicodedata.normalize("NFC", value).replace("\u00ad", "")
    return value.translate(str.maketrans({"ﬁ": "fi", "ﬂ": "fl", "ﬀ": "ff",
                                         "ﬃ": "ffi", "ﬄ": "ffl"}))


def key(value):
    return " ".join(normalize(value).casefold().split())


def doi(value):
    match = DOI.search(value or "")
    return match.group().rstrip(".,;").casefold() if match else None


def metadata_for(pdf, source, papers, workbook):
    embedded = source.metadata or {}
    filename_doi = pdf.stem.casefold()
    match = re.search(r"\bdoi\s*:\s*(10\.\S+)|https?://doi\.org/(10\.\S+)",
                      source[0].get_text(), re.I)
    source_doi = doi(next(filter(None, match.groups()))) if match else None
    matches = []
    for line, row in papers:
        row_doi = doi(row["doi"])
        if ((row["pdf_file"] or "").casefold() == pdf.name.casefold()
                or row_doi and (row_doi == source_doi or row_doi.replace("/", "_") == filename_doi)):
            matches.append((line, row))
    fields = {}
    provenance = {}
    issues = []
    if len(matches) == 1:
        line, row = matches[0]
        if (source_doi and doi(row["doi"]) not in (None, source_doi)
                and doi(row["doi"]).replace("/", "_") != filename_doi):
            issues.append(("WARNING", "metadata_doi_conflict", {"workbook_row": line}))
        else:
            for field, value in row.items():
                if value and field != "pdf_file":
                    fields[field] = " ".join(value.split())
                    provenance[field] = {"file": str(workbook), "sheet": "Papers",
                                         "row": line, "column": COLUMNS[field]}
    elif len(matches) > 1:
        issues.append(("WARNING", "metadata_ambiguous", {"rows": [n for n, _ in matches]}))
    fields["doi"] = doi(fields.get("doi"))
    if not fields["doi"] and source_doi:
        fields["doi"] = source_doi
        provenance["doi"] = {"file": pdf.name, "evidence": "first-page DOI label"}
    if re.fullmatch(r"\d{4}(?:\.0+)?", fields.get("year", "")):
        fields["year"] = int(fields["year"][:4])
    for field, pdf_field in (("title", "title"), ("authors", "author"), ("keywords", "keywords")):
        if field not in fields and embedded.get(pdf_field, "").strip():
            fields[field] = " ".join(embedded[pdf_field].split())
            provenance[field] = {"file": pdf.name, "field": pdf_field}
    return {"source_pdf": pdf.name, **dict.fromkeys(COLUMNS.keys() - {"pdf_file"}),
            **fields, "field_sources": provenance}, issues


def issue(report, severity, code, **details):
    report["issues"].append(dict(severity=severity, code=code, **details))


def normalize_headings(doc, title, outline):
    from docling_core.types.doc import DocItemLabel, TitleItem

    # Use corroborated title text and exact, unique PDF bookmarks for depth.
    headings = [(item, level) for item, level in doc.iterate_items()
                if item.label in LABELS]
    bookmarks = defaultdict(list)
    for level, value, page in outline:
        bookmarks[key(value), page].append(level)
    accepted = [item for item, _ in headings if title and key(item.text) == key(title)]
    native_levels = [item.level for item, _ in headings if item.label == "section_header"
                     and not (len(accepted) == 1 and item is accepted[0])]
    offset = 1 if native_levels and min(native_levels) == 1 else 0
    title_keys = {key(item.text) for item, _ in headings if item.label == "title"}
    if len(accepted) == 1:
        title_keys.add(key(accepted[0].text))
    outline_offset = 0 if outline and outline[0][0] == 1 and key(outline[0][1]) in title_keys else 1
    for item, _ in headings:
        if item.label != "section_header":
            continue
        if len(accepted) == 1 and item is accepted[0]:
            payload = item.model_dump(exclude={"level", "label"})
            doc.texts[int(item.self_ref.rsplit("/", 1)[-1])] = TitleItem(
                label=DocItemLabel.TITLE, **payload)
            continue
        levels = {depth for prov in item.prov
                  for values in [bookmarks[key(item.text), prov.page_no]]
                  if len(values) == 1 for depth in values}
        if len(levels) == 1:
            item.level = min(max(2, next(iter(levels)) + outline_offset), 6)
        else:
            item.level = min(item.level + offset, 6)


def tokens(text):
    return TOKEN.findall(normalize(text))


def number_tokens(text):
    return NUMBER.findall(numeric_comparison_text(text))


def numeric_comparison_text(text):
    # DOI links in the PDF text layer can carry zero-width break opportunities.
    text = re.sub(r"https?://\u200b*doi\.\u200b*org/[\s\u200b]*10\.[^\s]+",
                  lambda match: re.sub(r"[\s\u200b]", "", match.group()), text, flags=re.I)
    return normalize(text).replace("\u2212", "-")


def comparable_science(text):
    # Signed numbers are compared independently. Retain standalone operators here.
    return science(re.sub(r"(?<!\d)\u2212(?=\d)", "-", text))


def science(text):
    return [char for char in normalize(text)
            if unicodedata.category(char) == "Sm" or "\u0370" <= char <= "\u03ff"
            or char in "±°µ·%‰†‡" or unicodedata.decomposition(char).startswith(("<super>", "<sub>"))]


def ledger(expected, actual, tokenize):
    reference, candidate = Counter(tokenize(expected)), Counter(tokenize(actual))
    missing, extra = reference - candidate, candidate - reference
    return {"source": reference.total(), "matched": (reference & candidate).total(),
            "missing": dict(missing), "extra": dict(extra)}


def numeric_context(text):
    text = " ".join(numeric_comparison_text(text).split())
    return Counter((match.group(), text[max(0, match.start() - 12):match.start()],
                    text[match.end():match.end() + 12]) for match in NUMBER.finditer(text))


def rect(box, page):
    top = box.to_top_left_origin(page_height=page.rect.height)
    return pymupdf.Rect(top.l, top.t, top.r, top.b)


def source_text(item):
    if item.label == "table":
        return " ".join(cell.text for cell in item.data.table_cells)
    return getattr(item, "text", "") or getattr(item, "orig", "")


def table_signature(item):
    return item.data.model_dump(mode="json")


def table_header_context(item):
    """Map data cells to native header cell offsets in table_cells."""
    cells = item.data.table_cells
    headers = [(i, cell) for i, cell in enumerate(cells)
               if cell.text.strip() and (cell.column_header or cell.row_header or cell.row_section)]
    return {
        str(i): {
            "column_headers": [index for index, h in headers if h.column_header
                               and h.end_row_offset_idx <= cell.start_row_offset_idx
                               and h.start_col_offset_idx < cell.end_col_offset_idx
                               and cell.start_col_offset_idx < h.end_col_offset_idx],
            "row_headers": [index for index, h in headers if h.row_header
                            and h.end_col_offset_idx <= cell.start_col_offset_idx
                            and h.start_row_offset_idx < cell.end_row_offset_idx
                            and cell.start_row_offset_idx < h.end_row_offset_idx],
            "row_sections": [index for index, h in headers if h.row_section
                             and h.start_row_offset_idx <= cell.start_row_offset_idx
                             < h.end_row_offset_idx],
        }
        for i, cell in enumerate(cells)
        if cell.text.strip() and not (cell.column_header or cell.row_header or cell.row_section)
    }


def normalize_caption_links(doc, report):
    # Docling can place a panel caption under its figure without adding the
    # corresponding entry to the figure's caption references.
    for item in (*doc.pictures, *doc.tables):
        linked = {ref.cref for ref in item.captions}
        for ref in item.children:
            child = ref.resolve(doc)
            if (child.label == "caption" and child.parent is not None
                    and child.parent.cref == item.self_ref and ref.cref not in linked):
                item.captions.append(ref)
                linked.add(ref.cref)
                issue(report, "INFO", "caption_link_recovered_from_parent",
                      ref=item.self_ref, caption=ref.cref)


def document_items(doc):
    from docling_core.types.doc import ContentLayer

    seen = set()
    for root in (doc.body, doc.furniture):
        for item, _ in doc.iterate_items(root=root, traverse_pictures=True,
                                         included_content_layers=set(ContentLayer)):
            if item.self_ref not in seen:
                seen.add(item.self_ref)
                yield item
    for item in (*doc.texts, *doc.tables, *doc.pictures):
        if item.self_ref not in seen:
            yield item


def structure_audit(doc, source, report):
    regions = defaultdict(list)
    table_items = defaultdict(list)
    references = set()
    heading_refs = defaultdict(list)
    labels = Counter()
    for index, item in enumerate(document_items(doc)):
        references.add(item.self_ref)
        label = item.label.value
        labels[label] += 1
        content = source_text(item)
        if (content or label in ("picture", "table")) and not item.prov:
            issue(report, "ERROR", "missing_provenance", ref=item.self_ref)
        if label == "formula" and not item.text:
            issue(report, "WARNING", "formula_not_decoded", ref=item.self_ref,
                  source_text_available=bool(item.orig))
        for prov in item.prov:
            if not 1 <= prov.page_no <= len(source):
                issue(report, "ERROR", "invalid_page", ref=item.self_ref, page=prov.page_no)
                continue
            page = source[prov.page_no - 1]
            box = rect(prov.bbox, page)
            if box.is_empty or not page.rect.intersects(box):
                issue(report, "ERROR", "invalid_bbox", ref=item.self_ref, page=prov.page_no)
                continue
            if label in LABELS:
                heading_refs[key(item.text), prov.page_no].append(
                    1 if label == "title" else item.level)
            if label == "table":
                table_items[prov.page_no].append((box, item))
            if content:
                start, end = prov.charspan
                value = content if label == "table" or len(item.prov) == 1 and end == start else content[start:end]
                regions[prov.page_no].append((index, item.self_ref, box, value))
        if label == "table":
            occupied = set()
            cells = item.data.table_cells
            missing_headers = [int(i) for i, context in table_header_context(item).items()
                               if not context["column_headers"]]
            if missing_headers:
                issue(report, "WARNING", "table_column_context_unverified",
                      ref=item.self_ref, cell_indexes=missing_headers)
            for cell in cells:
                r0, r1 = cell.start_row_offset_idx, cell.end_row_offset_idx
                c0, c1 = cell.start_col_offset_idx, cell.end_col_offset_idx
                grid = {(r, c) for r in range(max(0, r0), min(r1, item.data.num_rows))
                        for c in range(max(0, c0), min(c1, item.data.num_cols))}
                if (not 0 <= r0 < r1 <= item.data.num_rows or
                        not 0 <= c0 < c1 <= item.data.num_cols or
                        r1 - r0 != cell.row_span or c1 - c0 != cell.col_span or occupied & grid):
                    issue(report, "ERROR", "invalid_table_grid", ref=item.self_ref,
                          cell=[r0, r1, c0, c1])
                occupied.update(grid)
        if label in ("table", "picture"):
            for reference in item.captions:
                caption = reference.resolve(doc)
                if caption.label != "caption" or not caption.prov:
                    issue(report, "ERROR", "invalid_caption_reference", ref=item.self_ref,
                          caption=caption.self_ref)
    outline = source.get_toc()
    for level, title, page in outline:
        # A title bookmark may be the sole root containing all section bookmarks.
        candidates = heading_refs[key(title), page]
        if candidates != [bookmark_level(outline, heading_refs, level, title, page)]:
            issue(report, "WARNING", "bookmark_heading_mismatch", page=page,
                  text=title, levels=candidates)
    if not outline or len(outline) < labels["section_header"]:
        issue(report, "WARNING", "heading_evidence_incomplete", bookmarks=len(outline))
    report["heading_benchmark"] = heading_score(outline, heading_refs)
    report["counts"] = dict(labels)
    return regions, table_items, references


def bookmark_level(outline, headings, level, title, page):
    root_level, root_title, root_page = outline[0]
    title_root = root_level == 1 and headings.get((key(root_title), root_page)) == [1]
    if title_root and (level, title, page) == tuple(outline[0]):
        return 1
    return min(max(2, level + (not title_root)), 6)


def heading_score(outline, headings):
    return {"matched": sum(headings[key(title), page] == [bookmark_level(outline, headings, level, title, page)]
                           for level, title, page in outline), "samples": len(outline)}


def audit_pages(doc, source, report):
    regions, tables, refs = structure_audit(doc, source, report)
    if set(doc.pages) != set(range(1, len(source) + 1)):
        issue(report, "ERROR", "page_inventory_mismatch")
    for number, page in enumerate(source, 1):
        # Default PDF block order is producer order. Compare only vertical,
        # horizontally overlapping blocks for independent order evidence.
        textpage = page.get_textpage()
        source_blocks = [(pymupdf.Rect(*block[:4]), block[4])
                         for block in textpage.extractBLOCKS() if block[6] == 0]
        assigned = defaultdict(list)
        # Audit separated column runs, preserving Docling order when a page
        # has spanning blocks or insufficient geometric evidence.
        column_run = []
        def check_columns():
            left = [box for side, box in column_run if side == "left"]
            right = [box for side, box in column_run if side == "right"]
            if (len(left) >= 2 and len(right) >= 2
                    and min(max(b.y1 for b in left), max(b.y1 for b in right))
                    > max(min(b.y0 for b in left), min(b.y0 for b in right))
                    and sum(a[0] != b[0] for a, b in zip(column_run, column_run[1:])) > 1):
                issue(report, "WARNING", "column_reading_order_unverified", page=number)
        for index, ref, box, value in regions[number]:
            middle = page.rect.x0 + page.rect.width / 2
            if box.x1 <= middle:
                column_run.append(("left", box))
            elif box.x0 >= middle:
                column_run.append(("right", box))
            else:
                check_columns()
                column_run.clear()
            # PDF extraction by region allows split/merged layout blocks.
            expected = page.get_textbox(box + (-1, -1, 1, 1), textpage=textpage)
            scientific = ledger(expected, value, comparable_science)
            numeric = ledger(expected, value, number_tokens)
            lexical = ledger(expected, value, tokens)
            if lexical["missing"] and lexical["extra"] and numeric["matched"] + lexical["matched"]:
                issue(report, "WARNING", "region_text_disagreement", page=number, ref=ref,
                      bbox=list(box), text=lexical)
            if numeric["missing"] or numeric["extra"] or scientific["missing"] or scientific["extra"]:
                issue(report, "WARNING", "region_scientific_disagreement", page=number, ref=ref,
                      bbox=list(box), numbers=numeric, symbols=scientific)
            elif numeric["source"] and lexical["source"] == lexical["matched"] and not lexical["extra"]:
                contexts = numeric_context(expected) - numeric_context(value)
                if contexts:
                    issue(report, "WARNING", "numeric_context_disagreement", page=number, ref=ref,
                          bbox=list(box), contexts=[{"number": n, "before": left, "after": right,
                                                    "count": count}
                                                   for (n, left, right), count in contexts.items()])
            for block_index, (block_box, _) in enumerate(source_blocks):
                if (box & block_box).get_area() >= 0.5 * block_box.get_area():
                    assigned[block_index].append(index)
        check_columns()
        for first, (box, _) in enumerate(source_blocks):
            if not assigned[first]:
                continue
            for second, (other, _) in enumerate(source_blocks):
                overlap = min(box.x1, other.x1) - max(box.x0, other.x0)
                if (assigned[second] and box.y1 <= other.y0 and
                        overlap > 0.5 * min(box.width, other.width)
                        and min(assigned[first]) > max(assigned[second])):
                    issue(report, "WARNING", "vertical_order_disagreement",
                          page=number, source_blocks=[first, second])
        expected = "\n".join(value for _, value in source_blocks)
        actual = "\n".join(value for _, _, _, value in regions[number])
        page_report = {"page": number, "text": ledger(expected, actual, tokens),
                       "numbers": ledger(expected, actual, number_tokens),
                       "symbols": ledger(expected, actual, comparable_science),
                       "literal_numbers": ledger(expected, actual, NUMBER.findall),
                       "literal_symbols": ledger(expected, actual, science)}
        if expected != actual and " ".join(normalize(expected).split()) == " ".join(normalize(actual).split()):
            issue(report, "INFO", "page_whitespace_or_glyph_difference", page=number)
        for field, severity in (("text", "ERROR"), ("numbers", "CRITICAL"), ("symbols", "CRITICAL")):
            counts = page_report[field]
            if counts["missing"] or counts["extra"]:
                issue(report, severity, f"page_{field}_disagreement", page=number)
            elif field != "text" and counts != page_report[f"literal_{field}"]:
                issue(report, "INFO", f"page_{field}_format_difference", page=number)
        if not expected.strip():
            issue(report, "WARNING", "no_pdf_text_layer", page=number)
        compare_tables(page, number, tables[number], report)
        report["pages"].append(page_report)
    return refs


def compare_tables(page, number, tables, report):
    samples = report["table_benchmark"]
    matched = set()
    for native in page.find_tables().tables:
        samples["pdf_candidates"] += 1
        box = pymupdf.Rect(native.bbox)
        candidates = [(i, item) for i, (other, item) in enumerate(tables)
                      if (box & other).get_area() >= 0.5 * (box | other).get_area()]
        if len(candidates) != 1 or candidates[0][0] in matched:
            issue(report, "WARNING", "pdf_table_candidate_unmatched", page=number, bbox=list(box))
            continue
        index, item = candidates[0]
        matched.add(index)
        samples["matched_regions"] += 1
        samples["matched_shapes"] += (item.data.num_rows == native.row_count
                                      and item.data.num_cols == native.col_count)
        grid = [[None] * item.data.num_cols for _ in range(item.data.num_rows)]
        for cell in item.data.table_cells:
            row, column = cell.start_row_offset_idx, cell.start_col_offset_idx
            if 0 <= row < len(grid) and 0 <= column < item.data.num_cols:
                grid[row][column] = key(cell.text)
        pdf_grid = [[key(text) if text is not None else None for text in row]
                    for row in native.extract()]
        header_ok = (not native.header.external and all(
            cell.column_header == (cell.start_row_offset_idx == 0)
            for cell in item.data.table_cells))
        if grid == pdf_grid and header_ok:
            samples["matched_grids"] += 1
        else:
            issue(report, "WARNING", "table_grid_disagreement", page=number, ref=item.self_ref,
                  pdf_grid=pdf_grid, docling_grid=grid, header_agrees=header_ok)
    for index, (_, item) in enumerate(tables):
        if index not in matched:
            issue(report, "WARNING", "table_grid_unverified", page=number, ref=item.self_ref)


def build_chunks(doc, doc_id, report, expected_refs, encoder):
    from docling_core.transforms.chunker.hierarchical_chunker import HierarchicalChunker

    chunker = HierarchicalChunker()
    emitted = Counter()
    chunks = []
    paths = {}
    headings = []
    items = []
    layout_exclusions = {}
    for item in document_items(doc):
        items.append(item)
        if item.label in FURNITURE_LABELS:
            layout_exclusions[item.self_ref] = item.label.value
            continue
        if item.label in LABELS:
            level = 1 if item.label == "title" else item.level
            headings = [(depth, text) for depth, text in headings if depth < level]
            if level > 2 and (not headings or headings[-1][0] != level - 1):
                issue(report, "WARNING", "heading_parent_unverified", ref=item.self_ref, level=level)
            numbering = re.match(r"^\s*(\d+(?:\.\d+)+)\.?\s+", item.text)
            if numbering and headings and headings[-1][0] > 1:
                parent = re.match(r"^\s*(\d+(?:\.\d+)*)\.?\s+", headings[-1][1].text)
                if parent and parent[1] != numbering[1].rsplit(".", 1)[0]:
                    issue(report, "WARNING", "heading_numbering_disagreement",
                          ref=item.self_ref, parent_ref=headings[-1][1].self_ref)
            headings.append((level, item))
            layout_exclusions[item.self_ref] = "section_context"
        paths[item.self_ref] = [heading for _, heading in headings]

    def emit(text, blocks, path):
        linked = {}
        primary = [item.self_ref for item in blocks]
        for item in blocks:
            linked[item.self_ref] = item
            for ref in getattr(item, "captions", []):
                caption = ref.resolve(doc)
                linked[caption.self_ref] = caption
        provenance = [dict(document_ref=ref, **prov.model_dump(mode="json"))
                      for ref, item in linked.items() for prov in item.prov]
        types = list(dict.fromkeys(item.label.value for item in blocks))
        chunks.append({
            "chunk_id": f"{doc_id}:{len(chunks) + 1:05}", "document_id": doc_id,
            "section_path": [source_text(heading) for heading in path],
            "section_heading_refs": [heading.self_ref for heading in path],
            "content_type": types[0] if len(types) == 1 else "mixed",
            "text": text, "source_block_refs": list(linked), "primary_block_refs": primary,
            "source_text": {ref: source_text(item) for ref, item in linked.items()
                            if hasattr(item, "text")},
            "source_pages": sorted({prov["page_no"] for prov in provenance}),
            "provenance": provenance,
            "tables": {item.self_ref: table_signature(item) for item in blocks if item.label == "table"},
            "table_header_context": {item.self_ref: table_header_context(item)
                                     for item in blocks if item.label == "table"},
            "captions": {ref: item.text for ref, item in linked.items() if item.label == "caption"},
            "caption_refs_by_block": {
                item.self_ref: [ref.cref for ref in item.captions]
                for item in blocks if getattr(item, "captions", [])
            },
            "image_block_refs": [item.self_ref for item in blocks if item.label == "picture"],
            "token_count": len(encoder.encode_ordinary(text)),
        })
        emitted.update(primary)


    serializer = chunker.serializer_provider.get_serializer(doc)
    labels = serializer.params.labels - FURNITURE_LABELS
    for chunk in chunker.chunk(dl_doc=doc, labels=labels):
        if chunk.meta.doc_items:
            blocks = [item for item in chunk.meta.doc_items if item.self_ref not in layout_exclusions]
            if not blocks:
                continue
            if len(blocks) != len(chunk.meta.doc_items):
                issue(report, "WARNING", "chunk_mixed_with_excluded_blocks",
                      refs=[item.self_ref for item in chunk.meta.doc_items])
                continue
            if any(paths[item.self_ref] != paths[blocks[0].self_ref] for item in blocks[1:]):
                issue(report, "WARNING", "chunk_crosses_sections",
                      refs=[item.self_ref for item in blocks])
                continue
            text = chunk.text
            marker = "<!-- formula-not-decoded -->"
            formulas = [item for item in chunk.meta.doc_items if item.label == "formula" and not item.text]
            if formulas and text.count(marker) == len(formulas):
                parts = text.split(marker)
                text = parts[0] + "".join(
                    (item.orig or marker) + tail for item, tail in zip(formulas, parts[1:])
                )
            elif formulas:
                originals = [item.orig for item in formulas if item.orig and item.orig not in text]
                if originals:
                    text = "\n".join([text, *originals])
                issue(report, "WARNING", "formula_chunk_placement_unverified",
                      refs=[item.self_ref for item in formulas])
            emit(text, blocks, paths[blocks[0].self_ref])
            # Tables and figures carry structured payloads and independent caption links.
            plain = [item.text for item in chunk.meta.doc_items
                     if hasattr(item, "text") and item.label != "formula"]
            expected = Counter(tokens(" ".join(plain)))
            absent = expected - Counter(tokens(text))
            if absent:
                issue(report, "WARNING", "chunk_serialization_disagreement",
                      refs=[item.self_ref for item in chunk.meta.doc_items], missing=dict(absent))
    required_refs = expected_refs - layout_exclusions.keys()
    omitted = required_refs - emitted.keys()
    caption_refs = {ref.cref for item in items for ref in getattr(item, "captions", [])}
    for item in items:
        if item.self_ref in omitted:
            if item.self_ref in caption_refs and any(
                item.self_ref in chunk["captions"] for chunk in chunks
            ):
                continue
            text = source_text(item)
            emit(text, [item], paths[item.self_ref])
    order = {item.self_ref: i for i, item in enumerate(items)}
    chunks.sort(key=lambda chunk: order.get(chunk["primary_block_refs"][0], len(order)))
    for i, chunk in enumerate(chunks, 1):
        chunk["chunk_id"] = f"{doc_id}:{i:05}"
        located = {prov["document_ref"] for prov in chunk["provenance"]}
        if set(chunk["source_block_refs"]) - located:
            issue(report, "WARNING", "chunk_provenance_incomplete", chunk_id=chunk["chunk_id"])
    duplicates = sorted(ref for ref, count in emitted.items() if count > 1)
    covered = {ref for chunk in chunks for ref in chunk["source_block_refs"]}
    uncovered = sorted(required_refs - covered)
    if duplicates or uncovered:
        issue(report, "ERROR", "chunk_coverage_disagreement", duplicates=duplicates, missing=uncovered)
    report["chunk_coverage"] = {"source_blocks": len(expected_refs),
                                "required_blocks": len(required_refs),
                                "covered": len(required_refs & covered),
                                "excluded": layout_exclusions,
                                "fallback": sorted(omitted & emitted.keys()),
                                "duplicates": duplicates, "missing": uncovered}
    return chunks
def small_pictures(doc):
    return [
        picture for picture in doc.pictures
        if picture.prov and not (
            picture.captions or picture.children or picture.footnotes or picture.references
        ) and all(
            0 < p.bbox.width <= SMALL_PICTURE_MAX_SIDE_PT
            and 0 < p.bbox.height <= SMALL_PICTURE_MAX_SIDE_PT
            for p in picture.prov
        )
    ]


def audit_assets(doc, source, folder, report, filtered_provenance=()):
    pictures = defaultdict(list)
    for picture in doc.pictures:
        uri = str(picture.image.uri) if picture.image else ""
        path = folder / uri
        if not uri or not path.is_file():
            issue(report, "ERROR", "picture_asset_missing", ref=picture.self_ref, uri=uri)
        for prov in picture.prov:
            if 1 <= prov.page_no <= len(source):
                pictures[prov.page_no].append(rect(prov.bbox, source[prov.page_no - 1]))
    for prov in filtered_provenance:
        if 1 <= prov.page_no <= len(source):
            pictures[prov.page_no].append(rect(prov.bbox, source[prov.page_no - 1]))
    for number, page in enumerate(source, 1):
        for image in page.get_image_info():
            box = pymupdf.Rect(image["bbox"])
            if box.is_empty:
                continue
            if not any((box & other).get_area() >= 0.8 * box.get_area()
                       for other in pictures[number]):
                issue(report, "WARNING", "pdf_raster_not_linked", page=number, bbox=list(box))
    linked_captions = {ref.cref for item in (*doc.pictures, *doc.tables) for ref in item.captions}
    for item in doc.texts:
        if item.label == "caption" and item.self_ref not in linked_captions:
            issue(report, "WARNING", "caption_owner_unverified", ref=item.self_ref)
    for picture in doc.pictures:
        for ref in picture.captions:
            caption = ref.resolve(doc)
            if not any(abs(p.page_no - c.page_no) <= 1 for p in picture.prov for c in caption.prov):
                issue(report, "WARNING", "caption_location_unverified", ref=picture.self_ref,
                      caption=caption.self_ref)


def converter_for(device, threads, artifacts):
    from docling.datamodel.accelerator_options import AcceleratorOptions
    from docling.datamodel.base_models import InputFormat
    from docling.datamodel.pipeline_options import PdfPipelineOptions, TableFormerMode
    from docling.document_converter import DocumentConverter, PdfFormatOption

    options = PdfPipelineOptions(
        do_ocr=False, do_table_structure=True, generate_picture_images=True,
        generate_page_images=False, artifacts_path=artifacts,
        accelerator_options=AcceleratorOptions(num_threads=threads, device=device),
    )
    options.table_structure_options.do_cell_matching = True
    options.table_structure_options.mode = TableFormerMode.ACCURATE
    if device == "cuda":
        options.layout_batch_size = 1
        options.table_batch_size = 1
    return DocumentConverter(allowed_formats=[InputFormat.PDF],
                             format_options={InputFormat.PDF: PdfFormatOption(pipeline_options=options)})


def totals(pages, field):
    return {"source": sum(page[field]["source"] for page in pages),
            "matched": sum(page[field]["matched"] for page in pages)}


def recall(counts):
    return counts["matched"] / counts["source"] if counts["source"] else None


def baseline_metrics(folder, pdf, source_hash):
    import html

    doc_id = document_id(pdf)
    base = folder / doc_id
    markdown = base / f"{doc_id}.md"
    metadata = base / "metadata.json"
    report = base / "validation_report.json"
    if not all(path.is_file() for path in (markdown, metadata, report)):
        return None
    stored = json.loads(metadata.read_text(encoding="utf-8"))
    if stored.get("source", {}).get("sha256") != source_hash:
        return None
    legacy_report = json.loads(report.read_text(encoding="utf-8"))
    raw = markdown.read_text(encoding="utf-8")
    raw = re.sub(r"^---\r?\n.*?\r?\n---\r?\n", "", raw, count=1, flags=re.S)
    raw = re.sub(r"!\[[^\]]*\]\([^)]*\)", "", raw)
    raw = re.sub(r"\[([^\]]*)\]\([^)]*\)", r"\1", raw)
    raw = re.sub(r"</?(?:table|tr|t[dh]|thead|tbody|sup|sub|br)\b[^>]*>|<!--[\s\S]*?-->", "\n", raw, flags=re.I)
    raw = re.sub(r"(?m)^\s*#{1,6}\s+|^\s*\|?\s*:?-{3,}[-: |]*$", "", raw)
    raw = re.sub(r"(?<!\w)(\*{1,3}|_{1,3})(?=\S)(.+?)(?<=\S)\1(?!\w)", r"\2", raw)
    raw = re.sub(r"(?m)^ *\|.*?\| *$", lambda match: match[0].replace("|", " "), raw)
    headings = defaultdict(list)
    for entry in legacy_report.get("heading_hierarchy", {}).get("tree", []):
        headings[key(entry["heading"]), entry["page"]].append(entry["level"])
    table_evidence = dict(pdf_candidates=0, matched_regions=0, matched_shapes=0)
    baseline_pages = {page["page"]: page for page in legacy_report.get("pages", [])}
    with pymupdf.open(pdf) as source:
        expected = "\n".join(page.get_text() for page in source)
        heading_evidence = heading_score(source.get_toc(), headings)
        for number, page in enumerate(source, 1):
            checks = [check for check in baseline_pages.get(number, {}).get("table_checks", [])
                      if check.get("bbox") and check.get("structure_valid")]
            matched = set()
            for native in page.find_tables().tables:
                table_evidence["pdf_candidates"] += 1
                box = pymupdf.Rect(native.bbox)
                candidates = []
                for i, check in enumerate(checks):
                    observed = pymupdf.Rect(check["bbox"])
                    if (box & observed).get_area() >= 0.5 * (box | observed).get_area():
                        candidates.append(i)
                if len(candidates) == 1 and candidates[0] not in matched:
                    index = candidates[0]
                    matched.add(index)
                    table_evidence["matched_regions"] += 1
                    table_evidence["matched_shapes"] += (checks[index].get("rows") == native.row_count
                                                         and checks[index].get("columns") == native.col_count)
    return {"headings_against_bookmarks": heading_evidence, "tables_against_pdf_detector": table_evidence,
            "captions": sum(bool(figure.get("caption")) for figure in stored.get("figures", [])),
            "text": ledger(expected, html.unescape(raw), tokens),
            "numbers": ledger(expected, html.unescape(raw), number_tokens),
            "status": legacy_report.get("status"), "issue_counts": legacy_report.get("issue_counts"),
            "tables": sum(p.get("markdown_tables", 0) for p in legacy_report.get("pages", [])),
            "figures": len(re.findall(r"!\[[^\]]*\]\(", markdown.read_text(encoding="utf-8")))}


def benchmark_pair(folder, pdf, fingerprint, target):
    baseline = baseline_metrics(folder, pdf, fingerprint["pdf"])
    if not (target / "document.json").is_file():
        return {"baseline": baseline, "docling": None}
    data = json.loads((target / "validation_report.json").read_text(encoding="utf-8"))
    return {"baseline": baseline, "docling": data["benchmark"],
            "headings_against_bookmarks": data["heading_benchmark"],
            "tables_against_pdf_detector": data["table_benchmark"],
            "counts": data["counts"], "chunk_coverage": data["chunk_coverage"],
            "issue_counts": dict(Counter(item["severity"] for item in data["issues"]))}


def run_document(pdf, target, doc_id, args, papers, fingerprint, get_document, encoder, memory):
    from docling_core.types.doc import DoclingDocument, ImageRefMode

    report = {"document_id": doc_id, "issues": [], "pages": [],
              "table_benchmark": dict(pdf_candidates=0, matched_regions=0, matched_shapes=0, matched_grids=0)}
    started = time.perf_counter()
    torch = memory["torch"]
    # Clear the completion marker before replacing any dependent artifacts.
    (target / "validation_report.json").unlink(missing_ok=True)
    doc, device, conversion_status = get_document(pdf)
    if conversion_status not in ("success", "partial_success"):
        raise RuntimeError(f"Docling conversion returned {conversion_status}")
    if conversion_status != "success":
        issue(report, "ERROR", "partial_docling_conversion", status=conversion_status)
    assets = target / "assets"
    assets.mkdir(exist_ok=True)
    raw = target / "raw_document.json"
    filtered = small_pictures(doc)
    filtered_refs = {picture.self_ref for picture in filtered}
    filtered_provenance = [prov for picture in filtered for prov in picture.prov]
    report["picture_filter"] = {
        "max_side_pt": SMALL_PICTURE_MAX_SIDE_PT,
        "removed": [
            {"raw_ref": picture.self_ref,
             "provenance": [prov.model_dump(mode="json") for prov in picture.prov]}
            for picture in filtered
        ],
    }
    # Keep the original nodes in the raw JSON for traceability without writing their crops.
    for picture in filtered:
        picture.image = None
    doc.save_as_json(raw, image_mode=ImageRefMode.REFERENCED,
                     artifacts_dir=Path("assets"), ensure_ascii=False)
    doc = DoclingDocument.load_from_json(raw)
    if filtered_refs:
        doc.delete_items(node_items=[p for p in doc.pictures if p.self_ref in filtered_refs])
    with pymupdf.open(pdf) as source:
        metadata, metadata_issues = metadata_for(pdf, source, papers, args.papers)
        for severity, code, details in metadata_issues:
            issue(report, severity, code, **details)
        normalize_headings(doc, metadata.get("title"), source.get_toc())
        normalize_caption_links(doc, report)
        json_write(target / "document.json", doc.export_to_dict())
        audit_assets(doc, source, target, report, filtered_provenance)
        refs = audit_pages(doc, source, report)
        expected = "\n".join(page.get_text() for page in source)
        actual = "\n".join(
            source_text(item)
            for item in document_items(doc)
        )
        report["benchmark"] = {"text": ledger(expected, actual, tokens),
                               "numbers": ledger(expected, actual, number_tokens)}
    chunks = build_chunks(doc, doc_id, report, refs, encoder)
    status = "NEEDS_REVIEW" if any(item["severity"] != "INFO" for item in report["issues"]) else "VERIFIED"
    for chunk in chunks:
        chunk["validation_status"] = status
    json_write(target / "metadata.json", {**metadata, "document_id": doc_id,
                                          "pdf_sha256": fingerprint["pdf"]})
    json_write(target / "structural_chunks.json", chunks)
    info = memory["process"].memory_info()
    report.update(status=status, fingerprint=fingerprint, device=device,
                  asset_files={path.relative_to(target).as_posix(): path.stat().st_size
                               for picture in doc.pictures if picture.image
                               for path in [target / str(picture.image.uri)] if path.is_file()},
                  seconds=round(time.perf_counter() - started, 3),
                  chunk_count=len(chunks),
                  recall={field: recall(totals(report["pages"], field)) for field in ("text", "numbers", "symbols")},
                  ram_process_peak_bytes=getattr(info, "peak_wset", None),
                  vram_pytorch_peak_reserved_bytes=torch.cuda.max_memory_reserved() if device == "cuda" else None)
    json_write(target / "validation_report.json", report)
    return report


def parse_args():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, default=Path("raw_data"))
    parser.add_argument("--papers", type=Path)
    parser.add_argument("--output", type=Path, default=Path("output/docling-phase1"))
    parser.add_argument("--baseline", type=Path, default=Path("output"))
    parser.add_argument("--device", choices=("auto", "cpu", "cuda"), default="auto")
    parser.add_argument("--threads", type=int, default=4)
    local_models = WORKSPACE / ".docling-artifacts"
    default_models = local_models if (
        (local_models / "docling-project--docling-layout-heron" / "model.safetensors").is_file()
        and (local_models / "docling-project--docling-models" / "model_artifacts"
             / "tableformer" / "accurate" / "tableformer_accurate.safetensors").is_file()
    ) else None
    parser.add_argument("--artifacts", type=Path, default=default_models,
                        help="Local Docling model directory (defaults to workspace models when available)")
    parser.add_argument("--limit", type=int)
    parser.add_argument("--force", action="store_true")
    args = parser.parse_args()
    args.papers = args.papers or args.input / "papers.xlsx"
    if args.threads < 1 or (args.limit is not None and args.limit < 1):
        parser.error("--threads and --limit must be positive")
    if args.output.resolve() == args.baseline.resolve():
        parser.error("--output must be separate from --baseline")
    return args


def main():
    args = parse_args()
    pdfs = sorted(path for path in args.input.iterdir() if path.suffix.casefold() == ".pdf")[:args.limit]
    if not pdfs:
        raise SystemExit(f"No PDFs in {args.input}")
    try:
        versions = {package: version(package) for package in (
            "docling", "docling-core", "PyMuPDF", "tiktoken", "torch", "psutil")}
    except PackageNotFoundError as error:
        raise SystemExit(f"Missing dependency {error.name}. Run: py -m pip install -r requirements.txt") from None
    args.output.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s",
                        handlers=[logging.StreamHandler(),
                                  logging.FileHandler(args.output / "processing.log", encoding="utf-8")])
    logging.getLogger("httpx").setLevel(logging.WARNING)
    os.environ.setdefault("TIKTOKEN_CACHE_DIR", str(WORKSPACE / ".docling-artifacts" / ".tokenizer"))
    import psutil
    import tiktoken
    import torch

    LOG.info("Versions %s", versions)
    papers = read_papers(args.papers)
    workbook_hash = sha(args.papers)
    encoder = tiktoken.get_encoding("cl100k_base")
    memory = {"process": psutil.Process(), "torch": torch}
    config = dict(versions=versions, code=sha(Path(__file__)), device=args.device,
                  threads=args.threads, artifacts=str(args.artifacts.resolve()) if args.artifacts else None,
                  tokenizer=encoder.name, ocr=False, table_mode="accurate", cell_matching=True)
    summaries = {}
    comparisons = {}
    current_device = "cuda" if args.device != "cpu" and torch.cuda.is_available() else "cpu"
    LOG.info("Initial device %s, using %s threads", current_device, args.threads)
    if args.device == "cuda" and current_device != "cuda":
        LOG.warning("CUDA unavailable in this PyTorch build or environment. Using CPU.")
    converter = None

    def get_document(pdf):
        nonlocal converter, current_device
        if converter is None:
            converter = converter_for(current_device, args.threads, args.artifacts)
        try:
            if current_device == "cuda":
                torch.cuda.reset_peak_memory_stats()
            result = converter.convert(pdf)
        except Exception:
            if current_device != "cuda":
                raise
            LOG.warning("Retrying on CPU after CUDA conversion failure", exc_info=True)
            converter = None
            current_device = "cpu"
        else:
            if result.status.value == "success" or current_device != "cuda":
                return result.document, current_device, result.status.value
            LOG.warning("Retrying on CPU after CUDA returned %s", result.status)
            del result
            converter = None
            current_device = "cpu"
        torch.cuda.empty_cache()
        converter = converter_for(current_device, args.threads, args.artifacts)
        result = converter.convert(pdf)
        return result.document, current_device, result.status.value

    for index, pdf in enumerate(pdfs, 1):
        doc_id = document_id(pdf)
        target = args.output / doc_id
        if (target / f"{doc_id}.md").exists():
            raise SystemExit(f"Refusing to overwrite baseline directory {target}")
        target.mkdir(exist_ok=True)
        fingerprint = dict(config=config, pdf=sha(pdf), workbook=workbook_hash)
        report_path = target / "validation_report.json"
        report = None
        if not args.force and all((target / name).is_file() for name in FILES):
            try:
                previous = json.loads(report_path.read_text(encoding="utf-8"))
                if (previous.get("fingerprint") == fingerprint and previous["status"] != "FAILED"
                        and (target / "assets").is_dir()
                        and all((target / name).is_file() and (target / name).stat().st_size == size
                                for name, size in previous["asset_files"].items())):
                    report = previous
            except (ValueError, KeyError, OSError):
                LOG.warning("Invalid resume marker for %s", pdf.name)
        LOG.info("[%d/%d] %s%s", index, len(pdfs), pdf.name, " (resumed)" if report else "")
        if report is None:
            try:
                report = run_document(pdf, target, doc_id, args, papers, fingerprint,
                                      get_document, encoder, memory)
            except Exception as error:
                LOG.exception("Failed to process %s", pdf.name)
                report = dict(document_id=doc_id, fingerprint=fingerprint, status="FAILED",
                              issues=[dict(severity="ERROR", code="processing_failed", detail=str(error))])
                json_write(report_path, report)
        summaries[doc_id] = {key: report[key] for key in
                             ("status", "recall", "seconds", "device", "chunk_count",
                              "ram_process_peak_bytes", "vram_pytorch_peak_reserved_bytes") if key in report}
        summaries[doc_id].update(source_pdf=pdf.name,
                                 issue_counts=dict(Counter(item["severity"] for item in report["issues"])))
        LOG.info("%s %s in %s seconds, issues %s", pdf.name, report["status"],
                 report.get("seconds"), summaries[doc_id]["issue_counts"])
        try:
            if report["status"] != "FAILED":
                comparisons[doc_id] = benchmark_pair(args.baseline, pdf, fingerprint, target)
            else:
                comparisons[doc_id] = {"baseline": baseline_metrics(args.baseline, pdf, fingerprint["pdf"]),
                                       "docling": None}
        except Exception:
            LOG.exception("Benchmark comparison failed for %s", pdf.name)
        counts = Counter(entry["status"] for entry in summaries.values())
        json_write(args.output / "processing_report.json", {
            "requested": len(pdfs), "processed": len(summaries), "successful": len(summaries) - counts["FAILED"],
            "statuses": {status: counts[status] for status in ("VERIFIED", "NEEDS_REVIEW", "FAILED")},
            "configuration": config, "documents": summaries,
            "issue_counts": {severity: sum(entry["issue_counts"].get(severity, 0)
                                            for entry in summaries.values())
                             for severity in ("CRITICAL", "ERROR", "WARNING", "INFO")},
            "elapsed_document_seconds": round(sum(entry.get("seconds", 0)
                                                  for entry in summaries.values()), 3),
        })
        paired = [entry for entry in comparisons.values() if entry["baseline"] and entry["docling"]]
        aggregate = {method: {field: recall(totals([entry[method] for entry in paired], field))
                              for field in ("text", "numbers")} for method in ("baseline", "docling")}
        json_write(args.output / "benchmark_report.json", {
            "paired_documents": len(paired), "document_token_recall": aggregate, "documents": comparisons,
            "chunk_tokenizer": encoder.name,
            "all_available_baseline_recall": {
                field: recall(totals([entry["baseline"] for entry in comparisons.values()
                                      if entry["baseline"]], field))
                for field in ("text", "numbers")
            },
            "limitations": [
                "Paired document recall uses PDF text-layer token multiplicities. Page and regional Docling checks are in the validation reports.",
                "PDF bookmarks and PyMuPDF table detections are proxies. Heading and table accuracy against human-verified samples is unavailable.",
                "RAM is process-lifetime peak working set on Windows. VRAM is peak PyTorch reserved memory.",
            ],
        })
    return int(any(report["status"] == "FAILED" for report in summaries.values()))


if __name__ == "__main__":
    raise SystemExit(main())
