import argparse
import json
import logging
from pathlib import Path

from docling.datamodel.accelerator_options import AcceleratorOptions
from docling.datamodel.base_models import InputFormat
from docling.datamodel.pipeline_options import (
    PdfPipelineOptions,
    TableFormerMode,
)
from docling.document_converter import (
    DocumentConverter,
    PdfFormatOption,
)
from docling_core.types.doc import ImageRefMode
from docling_core.transforms.chunker.hierarchical_chunker import (
    HierarchicalChunker,
)


def create_converter(device):
    options = PdfPipelineOptions(
        do_ocr=False,
        do_table_structure=True,
        generate_picture_images=True,
        generate_page_images=False,
        images_scale=2.0,
        accelerator_options=AcceleratorOptions(
            num_threads=4,
            device=device,
        ),
    )

    options.table_structure_options.do_cell_matching = True
    options.table_structure_options.mode = TableFormerMode.ACCURATE

    return DocumentConverter(
        allowed_formats=[InputFormat.PDF],
        format_options={
            InputFormat.PDF: PdfFormatOption(
                pipeline_options=options
            )
        },
    )


def process_pdf(pdf, output, converter, chunker):
    # 1. Convert PDF
    result = converter.convert(pdf)

    if result.status.value != "success":
        raise RuntimeError(
            f"Conversion status: {result.status.value}"
        )

    doc = result.document

    # 2. Create output directory
    target = (output / pdf.stem).resolve()
    assets = target / "assets"
    assets.mkdir(parents=True, exist_ok=True)

    # 3. Export native Docling JSON
    doc.save_as_json(
        target / "document.json",
        image_mode=ImageRefMode.REFERENCED,
        artifacts_dir=assets,
        ensure_ascii=False,
    )

    # 4. Native structural chunking
    chunks = []

    for index, chunk in enumerate(
        chunker.chunk(dl_doc=doc), 1
    ):
        items = chunk.meta.doc_items

        chunks.append({
            "chunk_id": f"{pdf.stem}:{index:05d}",
            "document_id": pdf.stem,
            "text": chunk.text,
            "headings": chunk.meta.headings or [],
            "captions": chunk.meta.captions or [],
            "source_block_refs": [
                item.self_ref for item in items
            ],
            "source_pages": sorted({
                p.page_no
                for item in items
                for p in item.prov
            }),
            "content_types": list(dict.fromkeys(
                item.label.value for item in items
            )),
        })

    # 5. Export structural chunks
    (target / "structural_chunks.json").write_text(
        json.dumps(chunks, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )

    return len(chunks)


def main():
    parser = argparse.ArgumentParser()

    parser.add_argument(
        "--input",
        type=Path,
        default=Path("raw_data"),
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=Path("output/phase1"),
    )
    parser.add_argument(
        "--device",
        choices=["auto", "cpu", "cuda"],
        default="auto",
    )
    parser.add_argument("--limit", type=int)

    args = parser.parse_args()

    logging.basicConfig(
        level=logging.INFO,
        format="%(levelname)s | %(message)s",
    )

    if not args.input.is_dir():
        parser.error("Input directory not found")

    if args.limit is not None and args.limit < 1:
        parser.error("--limit must be positive")

    pdfs = sorted(
        p for p in args.input.iterdir()
        if p.is_file() and p.suffix.lower() == ".pdf"
    )[:args.limit]

    if not pdfs:
        parser.error("No PDF files found")

    converter = create_converter(args.device)
    chunker = HierarchicalChunker()
    failed = 0

    for index, pdf in enumerate(pdfs, 1):
        logging.info(
            "[%d/%d] %s", index, len(pdfs), pdf.name
        )

        try:
            count = process_pdf(
                pdf, args.output, converter, chunker
            )
            logging.info(
                "OK | %d structural chunks", count
            )

        except Exception:
            failed += 1
            logging.exception("FAILED | %s", pdf.name)

    logging.info(
        "Completed: %d/%d PDFs",
        len(pdfs) - failed,
        len(pdfs),
    )

    return int(failed > 0)


if __name__ == "__main__":
    raise SystemExit(main())