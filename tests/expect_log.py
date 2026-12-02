import json, collections, pathlib
heads, warns = collections.Counter(), collections.Counter()
for p in pathlib.Path("output").glob("*/validation_report.json"):
    r = json.loads(p.read_text(encoding="utf-8"))
    for i in r["heading_hierarchy"]["issues"]:
        heads[i["type"]] += 1
    for w in r["warnings"]:
        warns[(w["severity"], w["code"])] += 1
print(heads.most_common()); print(warns.most_common())