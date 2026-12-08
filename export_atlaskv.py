"""Export Phase 3 knowledge graphs as AtlasKV rows and provenance maps."""

import argparse
import json
from pathlib import Path
import re
import sys

from knowledge_extraction import ADMIN_TEXT, METADATA_LABELS, write_json


def export_graph(graph):
    if graph["schema_version"] != 1:
        raise ValueError("Unsupported knowledge graph schema")
    document = graph.get("doi") or graph["document_id"]
    sources = {item["id"]: item for item in graph["sources"]}
    edges = {}
    for edge in graph["edges"]:
        edges.setdefault(edge["subject_id"], []).append(edge)
    rows, mapping = [], []
    shared_values = {}
    acronyms = {node["properties"].get("subject", "") for node in graph["nodes"]}
    acronyms = {name for name in acronyms if re.fullmatch(r"[A-Z]{2,}", name)}
    for node in graph["nodes"]:
        props = node["properties"]
        if not props.get("exportable"):
            continue
        name, relation = props["subject"], props["relation"]
        source_ids = props["source_ids"]
        statement = props["statement"]
        if (statement and ADMIN_TEXT.match(statement.strip())) or all(
            (source["heading_path"] and source["heading_path"][-1].strip().casefold() in METADATA_LABELS)
            or ADMIN_TEXT.match(source["text"].strip())
            for source in (sources[key] for key in source_ids)
        ):
            continue
        if statement and name in acronyms:
            mentioned = acronyms.intersection(re.findall(r"\b[A-Z]{2,}\b", statement))
            if mentioned and name not in mentioned:
                continue
        page = sources[source_ids[0]]["pages"]
        scope = f"in study {document}"
        context = props["table_context"]
        if context and page:
            scope += f", PDF page {', '.join(map(str, page))}"
        bindings = []
        for binding in props["bindings"]:
            text = binding["reported_value"]
            if binding["unit"] and text == binding["value"]:
                text += f" {binding['unit']}"
            if binding["group"] and binding["group"] != name:
                text = f"{binding['group']}: {text}"
            bindings.append(text)
        title = f"{relation} of {name} {scope}"
        groups = list(dict.fromkeys(item["group"] for item in props["bindings"] if item["group"]))
        if node["type"] == "assertion" and groups:
            title += f" ({' versus '.join(groups)})"
        description = statement
        if bindings:
            values = "; ".join(bindings)
            description = (f"{description} Reported values: {values}." if description
                           else f"{title}: {values}.")
        if props["conditions"]:
            description = f"{description} Conditions: {'; '.join(props['conditions'])}."
        if context:
            description = f"{description} Source table: {context}"
        related = edges.get(node["id"], [])
        location = next((source_id for source_id in source_ids
                         if statement and statement in sources[source_id]["text"]), None)
        shared = (name.casefold(), description, location)
        # One exact claim can name several jointly reported outcomes.
        if location is not None and shared in shared_values:
            index, relations = shared_values[shared]
            if not set(re.findall(r"\b\w{4,}\b", relation.casefold())).intersection(
                re.findall(r"\b\w{4,}\b", statement.casefold())
            ):
                continue
            if relation not in relations:
                relations.append(relation)
            rows[index]["description_type"] = "; ".join(relations)
            rows[index]["key_string"] = f"{rows[index]['description_type']} of {name} {scope}"
            item = mapping[index]
            item["node_ids"].append(node["id"])
            item["edge_ids"] = list(dict.fromkeys([*item["edge_ids"], *(e["id"] for e in related)]))
            item["sources"] = list({s["id"]: s for s in [*item["sources"],
                                                        *(sources[key] for key in source_ids)]}.values())
            continue
        if location is not None:
            shared_values[shared] = len(rows), [relation]
        rows.append({"name": f"{name} {scope}", "description_type": relation,
                     "key_string": title, "description": description})
        mapping.append({"row": len(rows) - 1, "node_id": node["id"], "node_ids": [node["id"]],
                        "edge_ids": [item["id"] for item in related],
                        "sources": [sources[key] for key in source_ids]})
    return rows, {"document_id": graph["document_id"], "coverage": graph["coverage"], "rows": mapping}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("graph", type=Path, nargs="?",
                        help="Export one graph (default: all graphs in output/docling)")
    parser.add_argument("--output", type=Path, help="Output path for a single graph")
    args = parser.parse_args()
    if args.output is not None and args.graph is None:
        parser.error("--output requires a single graph path")
    docling = Path(__file__).resolve().parent / "output" / "docling"
    graphs = [args.graph] if args.graph is not None else sorted(
        path for path in docling.glob("document_*/knowledge_graph.json") if path.is_file()
    )
    if not graphs:
        parser.error(f"No knowledge_graph.json files found in {docling}")

    failed = 0
    for graph in graphs:
        output = args.output or graph.with_name("atlaskv_qkv.json")
        mapping = output.with_name(output.stem + ".mapping.json")
        if graph.resolve() in (output.resolve(), mapping.resolve()):
            parser.error("Output cannot replace the input graph")
        try:
            rows, provenance = export_graph(json.loads(graph.read_bytes()))
            write_json(output, rows)
            write_json(mapping, provenance)
        except (OSError, ValueError, KeyError, TypeError, IndexError) as error:
            failed += 1
            print(f"{graph}: {error}", file=sys.stderr)
            continue
        print(f"{len(rows)} rows written to {output}; provenance in {mapping}")
    if failed:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
