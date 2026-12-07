"""Convert research PDFs into structural JSON for AtlasKV."""

import argparse
from collections import Counter
from contextlib import contextmanager
import hashlib
import json
import logging
import os
from pathlib import Path
import re
import sys
from tempfile import NamedTemporaryFile, TemporaryDirectory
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


LOG = logging.getLogger("atlaskv-pdf")
COLUMNS = dict(title="Tiêu đề", doi="DOI", authors="Tác giả", year="Năm",
               journal="Tạp chí", keywords="Từ khoá", pdf_file="Tên file PDF")
DOI = re.compile(r"10\.\d{4,9}/[^\s<>]+", re.I)
FURNITURE = {"page_header", "page_footer", "page_number"}
LINE_HYPHEN = re.compile(r"(?<=[^\W\d_])-\r?\n[ \t]*(?=[^\W\d_])")
EQUATION_NUMBER = re.compile(r"\(\s*(?:eq(?:uation)?\.?\s*)?\d+[a-z]?\s*\)", re.I)
CHUNK_SCHEMA = 3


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


def doi(value):
    match = DOI.search(value or "")
    return match.group().rstrip(".,;").casefold() if match else None


def metadata_for(pdf, source, papers, workbook):
    embedded = source.metadata or {}
    first_page = source[0].get_text()
    match = re.search(r"\bdoi\s*:\s*(?:https?://(?:dx\.)?doi\.org/)?(10\.\S+)",
                      first_page, re.I)
    source_doi = doi(match[1]) if match else None
    if not source_doi:
        page_dois = {doi(value) for value in re.findall(
            r"^\s*https?://(?:dx\.)?doi\.org/(10\.\S+)\s*$", first_page, re.I | re.M
        )}
        if len(page_dois) == 1:
            source_doi = page_dois.pop()
    named = [(line, row) for line, row in papers
             if (row["pdf_file"] or "").casefold() == pdf.name.casefold()
             or (doi(row["doi"]) or "").replace("/", "_") == pdf.stem.casefold()]
    by_doi = [(line, row) for line, row in papers if source_doi and doi(row["doi"]) == source_doi]
    fields = {}
    provenance = {}
    issues = []
    conflicts = [line for line, row in named if source_doi and doi(row["doi"]) not in (None, source_doi)]
    if conflicts:
        issues.append(("WARNING", "metadata_doi_conflict", {"workbook_rows": conflicts, "pdf_doi": source_doi}))
    matches = [entry for entry in named if entry in by_doi] or by_doi or [
        (line, row) for line, row in named if line not in conflicts
    ]
    if len(matches) == 1:
        line, row = matches[0]
        for field, value in row.items():
            if value and field != "pdf_file":
                fields[field] = " ".join(value.split())
                provenance[field] = {"file": str(workbook), "sheet": "Papers",
                                     "row": line, "column": COLUMNS[field]}
    elif len(matches) > 1:
        issues.append(("WARNING", "metadata_ambiguous", {"rows": [n for n, _ in matches]}))
    fields["doi"] = doi(fields.get("doi"))
    if not fields["doi"]:
        provenance.pop("doi", None)
    if not fields["doi"] and source_doi:
        fields["doi"] = source_doi
        provenance["doi"] = {"file": pdf.name, "evidence": "first-page DOI label"}
    for field, pdf_field in (("title", "title"), ("authors", "author"), ("keywords", "keywords")):
        value = " ".join((embedded.get(pdf_field) or "").split())
        if field in fields or not value:
            continue
        if field == "authors":
            front_matter = " ".join(" ".join(page.get_text().split())
                                    for page in source.pages(0, min(2, len(source)))).casefold()
            if value.casefold() not in front_matter or value.casefold() in {
                (embedded.get(key) or "").strip().casefold() for key in ("creator", "producer")
            }:
                continue
        fields[field] = value
        provenance[field] = {"file": pdf.name, "field": pdf_field}
    for field, pattern in (
        ("journal", r"^(?:journal|to appear in)\s*:[ \t\r\n]*([^\r\n]+)"),
        ("keywords", r"^keywords?\s*:[ \t]*([^\r\n]+)"),
        ("year", r"^(?:publication date|published|posted date|year)[ \t]*:?[ \t]+[^\r\n]*?\b((?:19|20)\d{2})\b"),
    ):
        if field not in fields and (match := re.search(pattern, first_page, re.I | re.M)):
            fields[field] = match[1].strip()
            provenance[field] = {"file": pdf.name, "evidence": f"first-page {field} label"}
    if re.fullmatch(r"\d{4}(?:\.0+)?", fields.get("year", "")):
        fields["year"] = int(fields["year"][:4])
    return {"source_pdf": pdf.name, **dict.fromkeys(COLUMNS.keys() - {"pdf_file"}),
            **fields, "field_sources": provenance}, issues


def clean_text(text):
    return LINE_HYPHEN.sub("", text or "").strip()


def linked_captions(item, doc):
    refs = {ref.cref: ref for ref in (*item.captions, *item.children)}
    return [caption for ref in refs.values() if (caption := ref.resolve(doc)).label == "caption"
            and clean_text(caption.text)]


def continuation_columns(previous, current, doc):
    if (len(previous.prov) != 1 or len(current.prov) != 1
            or not previous.data.num_rows or not current.data.num_rows):
        return None
    first, second = previous.prov[0], current.prov[0]
    if second.page_no != first.page_no + 1:
        return None
    first_height = doc.pages[first.page_no].size.height
    second_height = doc.pages[second.page_no].size.height
    left = first.bbox.to_top_left_origin(first_height)
    right = second.bbox.to_top_left_origin(second_height)
    if (left.b < .80 * first_height or right.t > .25 * second_height
            or max(abs(left.l - right.l), abs(left.r - right.r)) > 12):
        return None
    repeated = 0
    previous_grid = previous.data.grid
    for header in current.data.grid:
        if not any(cell.column_header for cell in header):
            break
        if (repeated >= len(previous_grid)
                or [cell.text.strip() for cell in header] !=
                [cell.text.strip() for cell in previous_grid[repeated]]):
            return None
        repeated += 1
    if repeated == current.data.num_rows:
        return None
    tail = previous.data.num_rows - 1
    # A continuation may fold empty label columns into the same span as the preceding row.
    columns = [cell for index, cell in enumerate(previous_grid[tail])
               if cell.start_col_offset_idx == index]
    if len(columns) != current.data.num_cols:
        return None
    offsets = [cell.start_col_offset_idx for cell in columns] + [previous.data.num_cols]
    for cell in current.data.table_cells:
        if cell.start_row_offset_idx < repeated:
            if cell.end_row_offset_idx > repeated:
                return None
            continue
        start, end = cell.start_col_offset_idx, cell.end_col_offset_idx
        if not cell.text.strip():
            continue
        prior = columns[start].bbox
        if not prior or not cell.bbox or end != start + 1:
            return None
        center = (cell.bbox.l + cell.bbox.r) / 2
        if not prior.l - 12 <= center <= prior.r + 12:
            return None
    return offsets, repeated


def formula_pdf_lines(item, doc, source):
    if len(item.prov) != 1:
        return []
    prov = item.prov[0]
    page = source[prov.page_no - 1]
    size = doc.pages[prov.page_no].size
    box = prov.bbox.to_top_left_origin(size.height)
    scale = pymupdf.Matrix(page.rect.width / size.width, page.rect.height / size.height)
    clip = pymupdf.Rect(box.l - 1, box.t - 1, box.r + 1, box.b + 1) * scale * page.derotation_matrix
    return [line.strip() for line in page.get_text(clip=clip).splitlines() if line.strip()]


def linear_formula_symbols(text):
    text = re.sub(r"\s*\(\s*\d+[a-z]?\s*\)\s*$", "", text, flags=re.I)
    text = re.sub(r"\\(?:left|right|text|mathrm|operatorname|quad|qquad)\b", "", text)
    text = text.replace(r"\cdot", "*").replace(r"\times", "*")
    text = unicodedata.normalize("NFKC", text).translate(str.maketrans("−∕⁄⋅×", "-//**"))
    text = "".join(unicodedata.name(char, "").rsplit(" ", 1)[-1].lower()
                   if "GREEK" in unicodedata.name(char, "") else char for char in text)
    return re.sub(r"[^\w=+*/%\-]|_", "", text)


def build_chunks(doc, doc_id, encoder, pdf_source):
    items = [item for item, _ in doc.iterate_items()]
    captions = {item.self_ref: linked_captions(item, doc)
                for item in items if item.label in {"picture", "table"}}
    attached = {caption.self_ref for group in captions.values() for caption in group}
    tables = {}
    formula_tables = {}
    previous = None
    for item in items:
        if item.label in {"title", "section_header"}:
            previous = None
        if item.label != "table":
            continue
        group = captions[item.self_ref]
        cells = item.data.table_cells
        # Display equations can be segmented into cells around a fraction bar.
        if (not group and not any(cell.column_header for cell in cells)
                and any("=" in cell.text and any("\U0001d400" <= ch <= "\U0001d7ff" for ch in cell.text)
                        for cell in cells)):
            fragments = [cell.text.strip() for cell in cells]
            for source in item.prov:
                height = doc.pages[source.page_no].size.height
                box = source.bbox.to_top_left_origin(height)
                for candidate in items:
                    raw = getattr(candidate, "text", "").strip()
                    if candidate.label != "text" or not (
                        EQUATION_NUMBER.fullmatch(raw) or raw
                        and "\U0001d400" <= raw[0] <= "\U0001d7ff"
                    ):
                        continue
                    for prov in candidate.prov:
                        if prov.page_no != source.page_no:
                            continue
                        region = prov.bbox.to_top_left_origin(height)
                        if (box.l <= region.l and region.r <= box.r
                                and min(box.b, region.b) - max(box.t, region.t) > (region.b - region.t) / 2):
                            fragments.append(raw)
                            attached.add(candidate.self_ref)
                            break
            formula_tables[item.self_ref] = sorted({t for t in fragments if EQUATION_NUMBER.fullmatch(t)})
            previous = None
            continue
        if previous and not group and (continuation := continuation_columns(previous, item, doc)):
            merged = tables[previous.self_ref]
            offsets, repeated = continuation
            row = merged.data.num_rows - repeated
            merged.data.table_cells.extend(cell.model_copy(update={
                "start_row_offset_idx": cell.start_row_offset_idx + row,
                "end_row_offset_idx": cell.end_row_offset_idx + row,
                "start_col_offset_idx": offsets[cell.start_col_offset_idx],
                "end_col_offset_idx": offsets[cell.end_col_offset_idx],
                "col_span": offsets[cell.end_col_offset_idx] - offsets[cell.start_col_offset_idx],
            }) for cell in cells if cell.start_row_offset_idx >= repeated)
            merged.data.num_rows += item.data.num_rows - repeated
            merged.prov.extend(item.prov)
            merged.footnotes.extend(item.footnotes)
            tables[item.self_ref] = merged
            attached.add(item.self_ref)
            previous = item
        else:
            table = item.model_copy(update={
                "data": item.data.model_copy(update={"table_cells": list(cells)}),
                "prov": list(item.prov), "footnotes": list(item.footnotes),
                "captions": [caption.get_ref() for caption in group],
            })
            tables[item.self_ref] = table
            previous = item if group and any(cell.column_header for cell in cells) else None
    headings = []
    chunks = []

    for item in items:
        label = item.label
        if label in {"title", "section_header"}:
            level = 0 if label == "title" else item.level
            heading = clean_text(item.text)
            while headings and headings[-1][0] >= level:
                headings.pop()
            headings.append((level, heading))
            continue
        if label in FURNITURE or item.self_ref in attached:
            continue

        context = captions.get(item.self_ref, [])
        source_items = [item, *context]
        if label == "picture":
            content_type = "caption"
            text = "\n\n".join(clean_text(caption.text) for caption in context)
        elif label == "table" and item.self_ref in tables:
            content_type = "table"
            table = tables[item.self_ref]
            notes = [ref.resolve(doc) for ref in table.footnotes]
            source_items = [table, *context, *notes]
            text = clean_text(table.export_to_markdown(doc=doc))
        elif label == "formula" or item.self_ref in formula_tables:
            content_type = "formula"
            numbers = formula_tables.get(item.self_ref, [])
            latex = ""
            literal = ""
            if label == "formula":
                raw = unicodedata.normalize("NFKC", item.orig.strip())
                latex = item.text.strip()
                numbers = [match.group() for match in EQUATION_NUMBER.finditer(raw)
                           if match.start() == 0 or match.end() == len(raw)]
                raw_body = EQUATION_NUMBER.sub("", raw)
                latex_body = EQUATION_NUMBER.sub("", re.sub(r"(?<=\d)\s+(?=\d)", "", latex))
                if (not latex or latex == item.orig or "=" not in latex
                        or raw and "=" not in raw
                        or raw and re.findall(r"\d", raw_body) != re.findall(r"\d", latex_body)
                        or raw.count("%") > latex.count(r"\%")
                        or "#" in raw and r"\neq" in latex):
                    latex = ""
                lines = formula_pdf_lines(item, doc, pdf_source)
                numbers = list(dict.fromkeys(numbers + [line for line in lines if EQUATION_NUMBER.fullmatch(line)]))
                lines = [line for line in lines if not EQUATION_NUMBER.fullmatch(line)]
                pdf_text = " ".join(lines)
                pdf_symbols = linear_formula_symbols(pdf_text)
                latex_symbols = linear_formula_symbols(latex)
                # Preserve a complete linear equation directly from the PDF text layer.
                if (len(lines) == 1 and re.fullmatch(r"[^=]+=[^=]+", pdf_text)
                        and not re.search(r"[\ufffd\x00-\x1f]|\b\w+\s+\w+\s+\w+\s+\w+\b", pdf_text)
                        and not re.search(r"\\(?:frac|sqrt|sum|prod|int)\b", latex)
                        and pdf_symbols != latex_symbols):
                    literal = " ".join([pdf_text, *(number for number in numbers if not pdf_text.endswith(number))])
                elif latex:
                    # A recurring variable suffix survives separate numerator/denominator lines.
                    identifiers = Counter(re.findall(r"\b[A-Z]([a-z]{4,})\b", pdf_text))
                    compact_latex = re.sub(r"\s+", "", latex)
                    if (any(count > 1 and name not in compact_latex for name, count in identifiers.items())
                            or r"\frac" not in latex and pdf_symbols.count("/") > latex_symbols.count("/")):
                        latex = ""
            pages = ", ".join(str(p) for p in sorted({p.page_no for p in item.prov})) or "unknown"
            equation = f" {' '.join(numbers)}" if numbers else ""
            if literal:
                text = literal
            elif latex:
                text = f"$$\n{latex}\n$$"
            else:
                text = f"[Formula{equation} could not be reliably extracted; PDF page {pages}]"
        else:
            content_type = "caption" if label == "caption" else "text"
            text = clean_text(getattr(item, "text", ""))
        if not text:
            continue

        section_path = [heading for _, heading in headings if heading]
        if section_path:
            text = " > ".join(section_path) + "\n\n" + text
        chunks.append({
            "chunk_id": f"{doc_id}:{len(chunks) + 1:05}",
            "document_id": doc_id,
            "section_path": section_path,
            "content_type": content_type,
            "text": text,
            "source_pages": sorted({p.page_no for source in source_items for p in source.prov}),
            "token_count": len(encoder.encode_ordinary(text)),
        })
    return chunks


def converter_for(device, threads, artifacts):
    from docling.datamodel.accelerator_options import AcceleratorOptions
    from docling.datamodel.base_models import InputFormat
    from docling.datamodel.pipeline_options import CodeFormulaVlmOptions, PdfPipelineOptions, TableFormerMode
    from docling.datamodel.vlm_engine_options import TransformersVlmEngineOptions
    from docling.document_converter import DocumentConverter, PdfFormatOption

    options = PdfPipelineOptions(
        do_ocr=False, do_table_structure=True, generate_picture_images=False,
        do_picture_description=False,
        do_formula_enrichment=True, enable_remote_services=False,
        code_formula_options=CodeFormulaVlmOptions.from_preset(
            "codeformulav2", engine_options=TransformersVlmEngineOptions(compile_model=False)
        ),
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


def parse_args():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, default=Path("raw_data"))
    parser.add_argument("--papers", type=Path, help="Optional metadata workbook")
    parser.add_argument("--output", type=Path, default=Path("output/docling"))
    parser.add_argument("--device", choices=("auto", "cpu", "cuda"), default="auto")
    parser.add_argument("--threads", type=int, default=4)
    local_models = WORKSPACE / ".docling-artifacts"
    parser.add_argument("--artifacts", type=Path, default=local_models if local_models.is_dir() else None)
    parser.add_argument("--limit", type=int)
    parser.add_argument("--force", action="store_true")
    args = parser.parse_args()
    if args.threads < 1 or (args.limit is not None and args.limit < 1):
        parser.error("--threads and --limit must be positive")
    return args


def sideways_pages(pdf):
    turns = {}
    with pymupdf.open(pdf) as source:
        for page in source:
            counts = Counter()
            matrix = page.rotation_matrix
            for block in page.get_text("dict", flags=pymupdf.TEXTFLAGS_TEXT)["blocks"]:
                for line in block.get("lines", []):
                    x, y = line["dir"]
                    dx, dy = x * matrix.a + y * matrix.c, x * matrix.b + y * matrix.d
                    turn = (90 if dy < 0 else 270) if abs(dx) < 0.1 and abs(dy) > 0.9 else 0
                    counts[turn] += sum(len(span["text"].strip()) for span in line["spans"])
            if counts:
                turn, characters = counts.most_common(1)[0]
                # Leave mixed-orientation and sparse pages alone.
                if turn and characters >= 100 and characters / counts.total() >= 0.85:
                    turns[page.number + 1] = turn
    return turns


@contextmanager
def normalized_pdf(pdf, turns):
    if not turns:
        yield pdf
        return
    with TemporaryDirectory(prefix="atlaskv-pdf-") as directory:
        temporary = Path(directory) / pdf.name
        with pymupdf.open(pdf) as source:
            for number, turn in turns.items():
                page = source[number - 1]
                page.set_rotation((page.rotation + turn) % 360)
                page.remove_rotation()
            source.save(temporary)
        yield temporary


def is_complete(target, pdf_hash, workbook_hash, turns):
    try:
        metadata = json.loads((target / "metadata.json").read_text(encoding="utf-8"))
        return (metadata.get("chunk_schema") == CHUNK_SCHEMA
                and metadata.get("pdf_sha256") == pdf_hash
                and metadata.get("papers_sha256") == workbook_hash
                and metadata.get("normalized_pages", []) == sorted(turns)
                and metadata.get("chunks_sha256") == sha(target / "structural_chunks.json"))
    except (OSError, ValueError):
        return False


def write_article(pdf, input_pdf, target, doc, encoder, papers, workbook, pdf_hash, workbook_hash, turns):
    with pymupdf.open(pdf) as source:
        metadata, warnings = metadata_for(pdf, source, papers, workbook)
    with pymupdf.open(input_pdf) as source:
        chunks = build_chunks(doc, target.name, encoder, source)
    for _, code, detail in warnings:
        LOG.warning("%s: %s %s", pdf.name, code, detail)

    target.mkdir(parents=True, exist_ok=True)
    chunks_path = target / "structural_chunks.json"
    json_write(chunks_path, chunks)
    json_write(target / "metadata.json", {
        **metadata, "document_id": target.name, "pdf_sha256": pdf_hash,
        "papers_sha256": workbook_hash, "chunk_schema": CHUNK_SCHEMA,
        "normalized_pages": sorted(turns),
        "chunks_sha256": sha(chunks_path),
    })
    return len(chunks)


def main():
    args = parse_args()
    pdfs = sorted(path for path in args.input.iterdir()
                  if path.is_file() and path.suffix.casefold() == ".pdf")[:args.limit]
    if not pdfs:
        raise SystemExit(f"No PDFs in {args.input}")
    logging.basicConfig(level=logging.INFO, format="%(levelname)s %(message)s")
    logging.getLogger("httpx").setLevel(logging.WARNING)
    os.environ.setdefault("TIKTOKEN_CACHE_DIR", str(WORKSPACE / ".docling-artifacts" / ".tokenizer"))
    import tiktoken

    workbook = args.papers or args.input / "papers.xlsx"
    if args.papers is None and not workbook.is_file():
        workbook = WORKSPACE / "raw_data" / "papers.xlsx"
    papers = read_papers(workbook) if workbook.is_file() else []
    workbook_hash = sha(workbook) if workbook.is_file() else None
    encoder = tiktoken.get_encoding("cl100k_base")
    converter = None
    device = args.device
    failures = 0
    for pdf in pdfs:
        target = args.output / document_id(pdf)
        try:
            pdf_hash = sha(pdf)
            turns = sideways_pages(pdf)
            if not args.force and is_complete(target, pdf_hash, workbook_hash, turns):
                LOG.info("%s (skipped)", pdf.name)
                continue
            if converter is None:
                import torch

                if args.device == "auto":
                    device = "cuda" if torch.cuda.is_available() else "cpu"
                elif device == "cuda" and not torch.cuda.is_available():
                    raise SystemExit("CUDA unavailable in the local PyTorch environment.")
                converter = converter_for(device, args.threads, args.artifacts)
            if turns:
                LOG.info("%s: normalizing sideways pages %s", pdf.name, sorted(turns))
            with normalized_pdf(pdf, turns) as input_pdf:
                try:
                    result = converter.convert(input_pdf, raises_on_error=False)
                except Exception:
                    if args.device != "auto" or device != "cuda":
                        raise
                    LOG.warning("CUDA conversion failed for %s; retrying on CPU", pdf.name)
                    device = "cpu"
                    converter = converter_for(device, args.threads, args.artifacts)
                    result = converter.convert(input_pdf, raises_on_error=False)
                if result.status.value != "success" and args.device == "auto" and device == "cuda":
                    LOG.warning("CUDA conversion returned %s for %s; retrying on CPU", result.status.value, pdf.name)
                    device = "cpu"
                    converter = converter_for(device, args.threads, args.artifacts)
                    result = converter.convert(input_pdf, raises_on_error=False)
                if result.status.value not in {"success", "partial_success"}:
                    raise RuntimeError(f"Docling conversion returned {result.status.value}: {result.errors}")
                if result.status.value == "partial_success":
                    LOG.warning("Partial conversion for %s: %s", pdf.name, result.errors)
                count = write_article(pdf, input_pdf, target, result.document, encoder,
                                      papers, workbook, pdf_hash, workbook_hash, turns)
            LOG.info("%s: %d chunks (%s)", pdf.name, count, device)
        except Exception:
            LOG.exception("Failed to convert %s", pdf.name)
            failures += 1
    return int(bool(failures))


if __name__ == "__main__":
    raise SystemExit(main())
