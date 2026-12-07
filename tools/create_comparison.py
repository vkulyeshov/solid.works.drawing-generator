"""Create an offline side-by-side drawing review from native inspection results."""
import argparse
import html
import json
import os
import re
import sys
from pathlib import Path
from urllib.parse import quote

sys.dont_write_bytecode = True
from compare_references import code, generated_dimensions, load, reference_dimensions
import pypdfium2 as pdfium


def escaped(value):
    return html.escape(str(value or ""))


def href(path, output):
    return quote(os.path.relpath(Path(path).resolve(), output).replace("\\", "/"), safe="/:")


def render_pages(pdf_path, target):
    if not pdf_path or not Path(pdf_path).is_file():
        return []
    target.mkdir(parents=True, exist_ok=True)
    pages = []
    with pdfium.PdfDocument(pdf_path) as document:
        for index, page in enumerate(document):
            destination = target / (str(index + 1) + ".png")
            page.render(scale=1.5).to_pil().save(destination)
            pages.append(destination)
    return pages


def figure(pdf_path, target, output, caption):
    pages = render_pages(pdf_path, target)
    if not pages:
        return '<div class="empty">No drawing available</div>'
    return '<div><h4>' + caption + '</h4>' + ''.join(
        '<a href="' + href(page, output) + '"><img loading="lazy" src="' + href(page, output) + '" alt="' + caption + '"></a>'
        for page in pages) + '</div>'


def build(references, outputs, destination, notes_path=None, diagnostics=None):
    destination.mkdir(parents=True, exist_ok=True)
    reference_rows = [row for row in load(references) if not row["file"].startswith("~$")]
    notes = load(notes_path) if notes_path and notes_path.exists() else {}
    jobs, audits, fingerprints = {}, {}, set()
    diagnostic_jobs, diagnostic_audits = {}, {}
    if diagnostics and diagnostics.exists():
        for path in diagnostics.rglob("generation-state.json"):
            for name, job in load(path)["Jobs"].items():
                if job.get("Status") in ("DONE", "FAILED"):
                    diagnostic_jobs[name] = job
        for path in diagnostics.rglob("native-audit.json"):
            diagnostic_audits.update({row["model"]: row for row in load(path)})
    for output in outputs:
        state = load(output / "generation-state.json")
        for name, job in state["Jobs"].items():
            if name in jobs:
                raise ValueError("Duplicate job across output folders: " + name)
            jobs[name] = {**job, "outputDirectory": str(output.resolve())}
            fingerprint = (job.get("Result") or {}).get("GeneratorFingerprint")
            if fingerprint:
                fingerprints.add(fingerprint)
        audit = output / "native-audit.json"
        if audit.exists():
            audits.update({row["model"]: row for row in load(audit)})

    numbered = {name: job for name, job in jobs.items() if re.match(r"\d", name)}
    used, rows = set(), []
    for reference in reference_rows + [None]:
        if reference is None:
            candidates = [(name, job, None) for name, job in numbered.items() if name not in used]
        else:
            matching = [(name, job, reference) for name, job in numbered.items() if code(name) == code(reference["file"])]
            if len(matching) > 1:
                expected_assembly = any(str(view.get("model", "")).lower().endswith(".sldasm") for sheet in reference.get("sheets", []) for view in sheet["views"])
                matching = [item for item in matching if item[0].lower().endswith(".sldasm") == expected_assembly]
            if len(matching) > 1:
                raise ValueError("Ambiguous reference designation: " + reference["file"])
            candidates = matching or [(reference["file"], {}, reference)]

        for name, job, source in candidates:
            used.add(name)
            result = job.get("Result") or {}
            diagnostic_job = diagnostic_jobs.get(name) or {}
            diagnostic_result = diagnostic_job.get("Result") or {}
            diagnostic_audit = diagnostic_audits.get(name) or {}
            measurement_result = result or diagnostic_result
            expected = reference_dimensions(source) if source else []
            remaining = generated_dimensions(measurement_result)
            matched, missing = [], []
            for dimension in expected:
                found = next((actual for actual in remaining if actual["category"] == dimension["category"] and abs(actual["value"] - dimension["value"]) <= 0.02), None)
                if found is None:
                    missing.append(dimension)
                else:
                    matched.append({"reference": dimension, "generated": found})
                    remaining.remove(found)
            audit = audits.get(name) or {}
            source_sizes = [str(round(sheet["width"] * 1000)) + " x " + str(round(sheet["height"] * 1000)) + " mm" for sheet in (source or {}).get("sheets", [])]
            pdf = audit.get("reviewPdf") or result.get("Pdf")
            diagnostic = diagnostic_result.get("Pdf")
            if not pdf and not diagnostic and diagnostics:
                diagnostic = next((str(path) for path in diagnostics.rglob("*.pdf") if code(path.name) == code(name)), None)
            rows.append({"designation": code(name), "model": name, "set": name[:2], "status": job.get("Status", "ABSENT"),
                         "paper": result.get("Paper"), "family": result.get("Family"), "elapsedSeconds": job.get("ElapsedSeconds", 0),
                         "reference": source["file"] if source else None, "referencePdf": source.get("pdf") if source else None,
                         "referenceSheetSizes": source_sizes,
                         "drawing": result.get("Drawing"), "generatedPdf": pdf, "diagnosticPdf": diagnostic,
                         "diagnosticStatus": diagnostic_job.get("Status", "NOT_RUN"),
                         "diagnosticPaper": diagnostic_result.get("Paper"),
                         "diagnosticDrawing": diagnostic_result.get("Drawing"),
                         "diagnosticAudit": diagnostic_audit.get("status", "NOT_RUN"),
                         "diagnosticElapsedSeconds": diagnostic_job.get("ElapsedSeconds"),
                         "diagnosticError": diagnostic_job.get("Error"),
                         "measurementSource": "automatic" if result else "fixed-A1-diagnostic" if diagnostic_result else "none",
                         "nativeAudit": audit.get("status", "NOT_RUN"), "auditErrors": audit.get("errors", []),
                         "error": job.get("Error"), "warnings": result.get("Warnings", []), "views": result.get("Views"),
                         "matched": matched, "missing": missing, "additional": remaining,
                         "standardProducts": result.get("StandardProducts", []), "reviewNotes": notes.get(code(name), [])})

    rows.sort(key=lambda row: row["model"])
    report = {"generatorFingerprints": sorted(fingerprints), "references": len(reference_rows), "numberedJobs": len(numbered),
              "skipped": [name for name, job in jobs.items() if job.get("Status") == "SKIPPED"], "drawings": rows}
    (destination / "comparison.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    cards = []
    for index, row in enumerate(rows):
        key = str(index + 1)
        links = ' '.join('<a href="' + href(row[field], destination) + '">' + label + '</a>' for field, label in (("drawing", "Native drawing"), ("generatedPdf", "Review PDF"), ("referencePdf", "Human PDF"), ("diagnosticDrawing", "A1 diagnostic native drawing")) if row[field])
        differences = ''.join('<tr><td>' + escaped(item["category"]) + '</td><td>' + escaped(round(item["value"], 4)) + '</td><td>' + escaped(item["text"]) + '</td></tr>' for item in row["missing"])
        messages = row["reviewNotes"] + row["warnings"] + row["auditErrors"]
        if row["diagnosticStatus"] != "NOT_RUN":
            messages.append("Separate forced-A1 diagnostic: " + row["diagnosticStatus"] + "; reopening audit: " + row["diagnosticAudit"] + ". The automatic run status above is unchanged.")
        if row["measurementSource"] == "fixed-A1-diagnostic":
            messages.append("Numeric comparison below uses the successful forced-A1 diagnostic, not the failed automatic run.")
        if row["error"]:
            messages.append(row["error"])
        if not row["reference"]:
            messages.append("No human drawing was supplied for this model.")
        original = figure(row["referencePdf"], destination / "assets" / key / "human", destination, "Human reference")
        caption = "Generated drawing" if row["generatedPdf"] else "Separate forced-A1 diagnostic" if row["diagnosticDrawing"] else "Rejected diagnostic - no completed drawing"
        generated = figure(row["generatedPdf"] or row["diagnosticPdf"], destination / "assets" / key / "generated", destination, caption)
        cards.append('<article data-search="' + escaped(row["model"].lower()) + '"><h2>' + escaped(row["model"]) + '</h2><p><b>Generation: ' + escaped(row["status"]) + '</b> | Native audit: ' + escaped(row["nativeAudit"]) + ' | Paper: ' + escaped(row["paper"]) + ' | Human sheets: ' + escaped(', '.join(row["referenceSheetSizes"])) + ' | Views: ' + escaped(row["views"]) + '</p><p>' + links + '</p><p>Numeric matches: ' + str(len(row["matched"])) + ' / ' + str(len(row["matched"]) + len(row["missing"])) + ' reference native measurements. Additional generated sizes: ' + str(len(row["additional"])) + '.</p><ul>' + ''.join('<li>' + escaped(message) + '</li>' for message in messages) + '</ul><div class="pair">' + original + generated + '</div><details><summary>Unmatched reference measurements (' + str(len(row["missing"])) + ')</summary><table><tr><th>Kind</th><th>Measured value (mm or degrees)</th><th>Reference text</th></tr>' + differences + '</table></details></article>')

    counts = []
    for group in ("14", "15"):
        selected = [row for row in rows if row["set"] == group]
        counts.append('<tr><td>' + group + '</td><td>' + str(len(selected)) + '</td><td>' + str(sum(row["status"] == "DONE" for row in selected)) + '</td><td>' + str(sum(row["status"] == "FAILED" for row in selected)) + '</td><td>' + str(sum(row["nativeAudit"] == "PASS" for row in selected)) + '</td><td>' + str(sum(row["diagnosticStatus"] == "DONE" for row in selected)) + '</td><td>' + str(sum(row["diagnosticAudit"] == "PASS" for row in selected)) + '</td></tr>')
    document = '''<!doctype html><html lang="en"><meta charset="utf-8"><title>Model 05 drawing comparison</title><style>
body{font:16px system-ui,sans-serif;margin:0;background:#edf0f4;color:#18222e}header,main{max-width:1900px;margin:auto;padding:24px}header{background:white}article{background:white;padding:24px;margin:24px 0;border-radius:10px;border:1px solid #d5dce3}h1{margin-top:0}h2{font-size:20px}p,li{line-height:1.5}a{color:#075ca8;margin-right:12px}.pair{display:grid;grid-template-columns:1fr 1fr;gap:16px;align-items:start}.pair img{width:100%;height:auto;border:1px solid #cbd2d9}table{border-collapse:collapse;margin:16px 0}td,th{border:1px solid #cbd2d9;padding:8px;text-align:left}.empty{padding:48px;background:#f5f6f8}input{font:inherit;padding:10px;width:min(650px,90%)}details{margin-top:16px}summary{cursor:pointer}li{white-space:pre-wrap}@media(max-width:900px){.pair{grid-template-columns:1fr}}
</style><header><h1>Model 05: generated drawings against human references</h1><p>Numeric matching compares measured value and dimension category within 0.02 mm or degrees. It does not establish an equivalent datum, fit, tolerance or complete manufacturing documentation. These counts cover native dimension objects, not all numerical notes or tables; one grouped generated callout may replace multiple reference labels. Printed text overrides are kept separate in the data report. Native audit results describe saved-file checks, not equivalence to the human drawing.</p><table><tr><th>Set</th><th>Numbered models</th><th>Auto generated</th><th>Auto failed</th><th>Auto audit passed</th><th>Separate A1 generated</th><th>A1 audit passed</th></tr>''' + ''.join(counts) + '''</table><p>Click an image for full resolution. Native files keep their model references in the output snapshot.</p><input id="search" placeholder="Filter by designation or model name"></header><main>''' + ''.join(cards) + '''</main><script>document.getElementById('search').addEventListener('input',function(){const query=this.value.toLowerCase();document.querySelectorAll('article').forEach(function(card){card.hidden=!card.dataset.search.includes(query)})})</script></html>'''
    (destination / "comparison.html").write_text(document, encoding="utf-8")
    print("Compared", len(rows), "numbered models with", len(reference_rows), "human drawings.")
    for row in rows:
        print(row["designation"], row["status"], "audit=" + row["nativeAudit"], "matches=" + str(len(row["matched"])), "unmatched=" + str(len(row["missing"])))


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--references", required=True, type=Path)
    parser.add_argument("--outputs", required=True, nargs="+", type=Path)
    parser.add_argument("--destination", required=True, type=Path)
    parser.add_argument("--notes", type=Path)
    parser.add_argument("--diagnostics", type=Path)
    args = parser.parse_args()
    build(args.references, args.outputs, args.destination, args.notes, args.diagnostics)
