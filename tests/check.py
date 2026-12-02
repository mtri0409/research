import json, collections, pathlib
KINDS = ["missing_tokens", "extra_tokens", "missing_numbers", "extra_numbers",
         "missing_scientific_symbols", "extra_scientific_symbols"]
top = {k: collections.Counter() for k in KINDS}
pages = {k: collections.Counter() for k in KINDS}
docs = {k: collections.Counter() for k in KINDS}

for p in pathlib.Path("output").glob("*/validation_report.json"):
    r = json.loads(p.read_text(encoding="utf-8"))
    for pg in r["pages"]:
        group = ("figure" if pg["extracted_figures"]
                 else "table" if pg["source_table_regions"] else "plain")
        for k in KINDS:
            if pg[k]:
                top[k].update(pg[k])
                pages[k][group] += 1
                docs[k][p.parent.name[:40]] += sum(pg[k].values())
    for i in r["heading_hierarchy"]["issues"]:
        if i["type"] in ("wrong_numbered_parent", "level_skip"):
            print("H", p.parent.name[:40], "p", i["page"], i["type"], i["heading"][:50],
                  "| cần cha:", i.get("expected_parent_number"), "| cha thực:", i.get("actual_parent"))

for k in KINDS:
    print("\n==", k, dict(pages[k]))
    print(" top:", top[k].most_common(15))
    print(" docs:", docs[k].most_common(5))