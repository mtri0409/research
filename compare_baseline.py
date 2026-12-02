"""Write or compare per-document PDF conversion measurements."""

import argparse
from collections import Counter
import csv
import json
from pathlib import Path
from tempfile import NamedTemporaryFile


LEDGERS = (
    "missing_characters", "extra_characters", "missing_numbers", "extra_numbers",
    "missing_scientific_symbols", "extra_scientific_symbols",
    "missing_statistical_comparisons", "extra_statistical_comparisons",
)


def snapshot(directory):
    documents = {}
    for path in sorted(directory.glob("*/validation_report.json")):
        report = json.loads(path.read_text(encoding="utf-8"))
        metadata = json.loads(path.with_name("metadata.json").read_text(encoding="utf-8"))
        pages = report["pages"]
        metrics = {key: sum(sum(page[key].values()) for page in pages) for key in LEDGERS
                   if pages and all(key in page for page in pages)}
        errors = Counter(warning["code"] for warning in report["warnings"] if warning["severity"] == "ERROR")
        metrics.update(
            heading_errors=sum(issue.get("severity", "ERROR") == "ERROR"
                               for issue in report["heading_hierarchy"].get("issues", [])),
            image_errors=sum(errors[key] for key in ("invalid_image_links", "image_count_mismatch", "image_missing",
                                                      "image_render_failed", "source_raster_missing")),
            # A crop accounts for the source region but carries no verified
            # cells. The next metric still penalizes losing a verified grid.
            table_errors=sum(
                abs(page["source_table_regions"] - page["markdown_tables"] -
                    sum(check.get("preservation") == "crop_and_literal" for check in page["table_checks"]))
                + sum(not (check["structure_valid"] and check.get("source_valid", True))
                      for check in page["table_checks"] if check.get("preservation") != "crop_and_literal")
                for page in pages
            ),
            table_regions_without_verified_output=sum(
                max(0, page["source_table_regions"] - sum(
                    check["structure_valid"] and check.get("source_valid", True) for check in page["table_checks"]
                )) for page in pages
            ),
        )
        documents[report["document_id"]] = {
            "filename": metadata["source_pdf"], "sha256": metadata["source"]["sha256"],
            "metrics": metrics,
            "pages": report["pdf_page_count"], "table_regions": sum(p["source_table_regions"] for p in pages),
            "structured_tables": sum(p["markdown_tables"] for p in pages),
            "verified_tables": sum(check["structure_valid"] and check.get("source_valid", True)
                                   for page in pages for check in page["table_checks"]),
            "literal_pages": sum(p.get("preservation", {}).get("mode") == "literal" for p in pages),
            "issue_counts": report["issue_counts"],
            "error_codes": dict(errors),
            "status": report["status"],
        }
    return {"documents": documents}


def write_snapshot(directory):
    data = snapshot(directory)
    path = directory / "baseline.json"
    with NamedTemporaryFile(dir=directory, prefix=".baseline-", suffix=".tmp", encoding="utf-8",
                            mode="w", delete=False) as stream:
        temporary = Path(stream.name)
        json.dump(data, stream, ensure_ascii=False, indent=2)
        stream.write("\n")
    try:
        temporary.replace(path)
    finally:
        temporary.unlink(missing_ok=True)
    return data


def compare(before, after):
    rows = []
    for document_id in sorted(before.keys() | after.keys()):
        old, new = before.get(document_id), after.get(document_id)
        if old is None or new is None:
            entry = new or old
            rows.append({"file": entry["filename"], "result": "added" if old is None else "worse",
                         "changes": {} if old is None else {"document_missing": 1}})
            continue
        if old["sha256"] != new["sha256"]:
            rows.append({"file": new["filename"], "result": "worse", "changes": {"source_changed": 1}})
            continue
        changes = {key: new["metrics"][key] - value for key, value in old["metrics"].items()
                   if key in new["metrics"] and new["metrics"][key] != value}
        changes.update({f"missing_metric:{key}": 1 for key in old["metrics"].keys() - new["metrics"].keys()})
        if new["table_regions"] < old["table_regions"]:
            changes["lost_table_regions"] = old["table_regions"] - new["table_regions"]
        if new["pages"] < old["pages"]:
            changes["lost_pages"] = old["pages"] - new["pages"]
        result = "worse" if any(value > 0 for value in changes.values()) else "better" if changes else "same"
        rows.append({"file": new["filename"], "result": result, "changes": changes})
    return rows


def load(path):
    return snapshot(path) if path.is_dir() else json.loads(path.read_text(encoding="utf-8"))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("before", type=Path)
    parser.add_argument("after", type=Path, nargs="?")
    parser.add_argument("--report", type=Path)
    parser.add_argument("--csv", type=Path)
    args = parser.parse_args()
    if args.after is None:
        write_snapshot(args.before)
        return 0
    before, after = load(args.before)["documents"], load(args.after)["documents"]
    rows = compare(before, after)
    if not rows:
        parser.error("No documents in either snapshot")
    if args.report:
        args.report.write_text(json.dumps(rows, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    if args.csv:
        fields = ("status", "table_regions", "structured_tables", "verified_tables", "literal_pages")
        metrics = sorted({key for document in (*before.values(), *after.values()) for key in document["metrics"]})
        old_by_file = {d["filename"]: d for d in before.values()}
        new_by_file = {d["filename"]: d for d in after.values()}
        with args.csv.open("w", encoding="utf-8-sig", newline="") as stream:
            writer = csv.writer(stream)
            writer.writerow(["file", "result", *(f"{key}_{version}" for key in (*fields, *metrics)
                                                  for version in ("before", "after"))])
            for row in rows:
                entries = [index.get(row["file"], {}) for index in (old_by_file, new_by_file)]
                flat = [{**entry, **entry.get("metrics", {})} for entry in entries]
                writer.writerow([row["file"], row["result"], *(entry.get(key) for key in (*fields, *metrics)
                                                              for entry in flat)])
    for row in rows:
        changes = ", ".join(f"{key}={value:+}" for key, value in row["changes"].items())
        print(f"{row['result']:6} {row['file']} {changes}")
    print(dict(Counter(row["result"] for row in rows)))
    return int(any(row["result"] == "worse" for row in rows))


if __name__ == "__main__":
    raise SystemExit(main())
