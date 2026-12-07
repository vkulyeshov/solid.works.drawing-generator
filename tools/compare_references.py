"""Compare native dimension values with inspected human drawings by designation.

This is a coverage report, not a manufacturing-approval or layout-compliance test.
The generator does not consume this report or the reference drawings.
"""
import argparse
import json
import math
import re
from pathlib import Path


def load(path):
    return json.loads(path.read_text(encoding="utf-8-sig"))


def code(name):
    match = re.match(r"\d{2}\.\d{2}-\d{2}\.\d{3}", name)
    return match.group(0) if match else Path(name).stem


def reference_dimensions(reference):
    dimensions = []
    for sheet in reference.get("sheets", []):
        for view in sheet["views"]:
            for dimension in view.get("dimensions", []):
                if "value" not in dimension:
                    continue
                text = " ".join(dimension.get("text", []))
                kind = dimension["type"]
                if kind == 3:
                    value, category = math.degrees(dimension["value"]), "angle"
                else:
                    value = dimension["value"] * 1000
                    category = "thread" if re.search(r"\b[MМ]\s*\d", text) else "diameter" if "MOD-DIAM" in text or kind in (6, 15) else "radius" if kind == 5 else "chamfer" if re.search(r"[xх×].*45|фаск", text, re.I) else "length"
                printed = re.search(r"(?<![\d.])\d+(?:[.,]\d+)?", text)
                printed_value = float(printed.group().replace(",", ".")) if printed else None
                dimensions.append({"value": value, "category": category, "text": text,
                                   "printedNominal": printed_value,
                                   "possibleTextOverride": printed_value is not None and abs(printed_value-value)>0.02})
    return dimensions


def generated_dimensions(result):
    dimensions = []
    for measurement in result.get("Measurements", []):
        role = measurement["role"]
        category = "thread" if role == "thread" else "angle" if measurement.get("unit") == "deg" else "diameter" if role.endswith("-diameter") or role in ("bore", "pitch-circle", "mounting-bore") else "radius" if role.endswith("-radius") else "chamfer" if role == "chamfer" else "length"
        dimensions.append({"value": measurement.get("valueDegrees", 0) if category == "angle" else measurement["valueMm"], "category": category, "role": role})
    return dimensions


def compare(references_path, state_path, output):
    jobs = {code(name): job for name, job in load(state_path)["Jobs"].items()}
    report = []
    for reference in load(references_path):
        job = jobs.get(code(reference["file"]))
        expected = reference_dimensions(reference)
        actual = generated_dimensions((job or {}).get("Result") or {})
        missing, matched = [], []
        available = list(actual)
        for dimension in expected:
            found = next((item for item in available if item["category"] == dimension["category"] and abs(item["value"] - dimension["value"]) <= 0.02), None)
            if found:
                available.remove(found)
                matched.append(dimension)
            else:
                missing.append(dimension)
        report.append({"designation": code(reference["file"]), "reference": reference["file"], "status": (job or {}).get("Status", "ABSENT"), "paper": ((job or {}).get("Result") or {}).get("Paper"), "matched": matched, "missing": missing, "additional": available})
    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    for row in report:
        print(row["designation"], row["status"], "matched=" + str(len(row["matched"])), "unmatched=" + str(len(row["missing"])))


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("references", type=Path)
    parser.add_argument("state", type=Path)
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    compare(args.references, args.state, args.output)
