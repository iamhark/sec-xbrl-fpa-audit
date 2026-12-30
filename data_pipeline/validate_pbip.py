"""Validates all JSON/TMDL files and verifies every PBIR visual reference exists in TMDL."""
import json
import re
from pathlib import Path

root = Path(__file__).resolve().parents[1] / "powerbi"
tmdl_items = {}
for tf in (root / "SEC_FPA_Margin_Audit.SemanticModel" / "definition" / "tables").glob("*.tmdl"):
    txt = tf.read_text(encoding="utf-8")
    tname = re.search(r"^table\s+(.+)$", txt, re.M).group(1).strip().strip("'")
    cols = {m.group(1).strip().strip("'") for m in re.finditer(r"^\tcolumn\s+(.+)$", txt, re.M)}
    meas = {m.group(1).strip().strip("'") for m in re.finditer(r"^\tmeasure\s+(.+?)\s*=", txt, re.M)}
    tmdl_items[tname] = {"cols": cols, "meas": meas}

json_count = 0
vis_count = 0
bad_refs = []
for jf in root.rglob("*.json"):
    data = json.loads(jf.read_text(encoding="utf-8"))
    json_count += 1
    if jf.name == "visual.json":
        vis_count += 1
        qs = data.get("visual", {}).get("query", {}).get("queryState", {})
        for bucket in qs.values():
            for proj in bucket.get("projections", []):
                fld = proj.get("field", {})
                if "Column" in fld:
                    e = fld["Column"]["Expression"]["SourceRef"]["Entity"]
                    p = fld["Column"]["Property"]
                    if e not in tmdl_items or p not in tmdl_items[e]["cols"]:
                        bad_refs.append((jf.parent.name, "Column", f"{e}.{p}"))
                if "Measure" in fld:
                    e = fld["Measure"]["Expression"]["SourceRef"]["Entity"]
                    p = fld["Measure"]["Property"]
                    if e not in tmdl_items or p not in tmdl_items[e]["meas"]:
                        bad_refs.append((jf.parent.name, "Measure", f"{e}.{p}"))

json.loads((root / "SEC_FPA_Margin_Audit.pbip").read_text(encoding="utf-8"))
json.loads((root / "SEC_FPA_Margin_Audit.SemanticModel" / "definition.pbism").read_text(encoding="utf-8"))
json.loads((root / "SEC_FPA_Margin_Audit.Report" / "definition.pbir").read_text(encoding="utf-8"))
print(f"[VALIDATION PASS] Tables={len(tmdl_items)} | JSON files={json_count} | PBIR visuals={vis_count} | Bad refs={len(bad_refs)}")
assert len(bad_refs) == 0, f"Broken PBIR refs: {bad_refs}"
