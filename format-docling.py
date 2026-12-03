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
EXCLUDED_SECTIONS = {
    "references", "bibliography", "acknowledgments", "acknowledgements",
    "acknowledgment", "acknowledgement", "funding", "conflicts of interest",
}
LINE_HYPHEN = re.compile(r"(?<=[^\W\d_])-\r?\n[ \t]*(?=[^\W\d_])")
CHUNK_SCHEMA = 1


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
        if field not in fields and (embedded.get(pdf_field) or "").strip():
            fields[field] = " ".join(embedded[pdf_field].split())
            provenance[field] = {"file": pdf.name, "field": pdf_field}
    return {"source_pdf": pdf.name, **dict.fromkeys(COLUMNS.keys() - {"pdf_file"}),
            **fields, "field_sources": provenance}, issues


def clean_text(text):
    return LINE_HYPHEN.sub("", text or "").strip()


def linked_captions(item, doc):
    refs = {ref.cref: ref for ref in (*item.captions, *item.children)}
    return [caption for ref in refs.values() if (caption := ref.resolve(doc)).label == "caption"
            and clean_text(caption.text)]


def build_chunks(doc, doc_id, encoder):
    items = [item for item, _ in doc.iterate_items()]
    captions = {item.self_ref: linked_captions(item, doc)
                for item in items if item.label in {"picture", "table"}}
    attached = {caption.self_ref for group in captions.values() for caption in group}
    headings = []
    chunks = []

    for item in items:
        label = item.label
        if label in {"title", "section_header"}:
            level = 0 if label == "title" else item.level
            heading = clean_text(item.text)
            key = re.sub(r"^\d+(?:\.\d+)*[.)]?\s+", "", heading)
            key = " ".join(key.strip(" .:").casefold().split())
            while headings and headings[-1][0] >= level:
                headings.pop()
            headings.append((level, heading, key in EXCLUDED_SECTIONS))
            continue
        if label in FURNITURE or item.self_ref in attached or any(skip for _, _, skip in headings):
            continue

        context = captions.get(item.self_ref, [])
        source_items = [item, *context]
        if label == "picture":
            content_type = "caption"
            text = "\n\n".join(clean_text(caption.text) for caption in context)
        elif label == "table":
            content_type = "table"
            # Include captions recovered from children in the native Markdown serializer.
            item.captions = [caption.get_ref() for caption in context]
            text = clean_text(item.export_to_markdown(doc=doc))
        elif label == "formula":
            content_type = "formula"
            latex = item.text.strip()
            text = f"$$\n{latex}\n$$" if latex else clean_text(item.orig)
        else:
            content_type = "caption" if label == "caption" else "text"
            text = clean_text(getattr(item, "text", ""))
        if not text:
            continue

        section_path = [heading for _, heading, _ in headings if heading]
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


def write_article(pdf, target, doc, encoder, papers, workbook, pdf_hash, workbook_hash, turns):
    with pymupdf.open(pdf) as source:
        metadata, warnings = metadata_for(pdf, source, papers, workbook)
    for _, code, detail in warnings:
        LOG.warning("%s: %s %s", pdf.name, code, detail)

    target.mkdir(parents=True, exist_ok=True)
    chunks_path = target / "structural_chunks.json"
    chunks = build_chunks(doc, target.name, encoder)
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
            count = write_article(pdf, target, result.document, encoder, papers, workbook, pdf_hash, workbook_hash, turns)
            LOG.info("%s: %d chunks (%s)", pdf.name, count, device)
        except Exception:
            LOG.exception("Failed to convert %s", pdf.name)
            failures += 1
    return int(bool(failures))


if __name__ == "__main__":
    raise SystemExit(main())
