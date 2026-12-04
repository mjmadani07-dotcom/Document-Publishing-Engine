"""Portable structural probes; not visual Word validation.

Default: exit nonzero if any of the four publication gates fails.
--observe-baseline: explicitly tolerate the documented baseline failures only.
Never treat observation mode as publication approval.
"""
import argparse
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import zipfile
import xml.etree.ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
NS = {
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
}

def convert(name, outdir):
    output = outdir / (name + ".docx")
    command = [
        sys.executable, str(ROOT / "converter.py"),
        str(ROOT / "tests" / "fixtures" / (name + ".md")),
        "--config", str(ROOT / "document_config.json"),
        "--profile", "technical", "--strict-math",
        "--no-word-postprocess", "--no-repair-corrupted-latex-escapes",
        "--no-math-cache", "--output", str(output),
    ]
    run = subprocess.run(command, cwd=ROOT, capture_output=True,
                         encoding="utf-8", errors="replace", timeout=120)
    return run, output

def xml(path):
    with zipfile.ZipFile(path) as archive:
        return ET.fromstring(archive.read("word/document.xml"))

def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--observe-baseline", action="store_true")
    args = parser.parse_args()
    checks = {}
    with tempfile.TemporaryDirectory(prefix="dpe-tests-") as tmp:
        outdir = Path(tmp)
        run, path = convert("math", outdir)
        if run.returncode or not path.is_file():
            raise RuntimeError("math conversion did not produce DOCX: " + run.stderr)
        root = xml(path)
        equations = ["".join(n.text or "" for n in eq.findall(".//m:t", NS))
                     for eq in root.findall(".//m:oMath", NS)]
        checks["math-count-and-comparison"] = (
            len(equations) == 5 and any("Feed" in e and "Effluent" in e and ">" in e for e in equations),
            repr(equations))
        checks["math-thin-space"] = (
            any("12,345" in e and "kg/h" in e and "12,345," not in e for e in equations),
            repr(equations))
        run, path = convert("graph", outdir)
        if run.returncode or not path.is_file():
            raise RuntimeError("graph conversion did not produce DOCX: " + run.stderr)
        report = json.loads(path.with_suffix(".diagram-report.json").read_text(encoding="utf-8"))
        d = report["diagrams"][0]
        checks["graph-branch-merge"] = (
            d.get("integrity") == "PASS" and d.get("nodes_rendered") == 6 and
            d.get("edges_rendered") == 6 and d.get("labels_rendered") == 2 and
            d.get("mode") != "explicit_matrix",
            "mode=" + str(d.get("mode")))
        run, path = convert("leakage", outdir)
        if run.returncode == 0 and not path.is_file():
            raise RuntimeError("successful leakage conversion did not produce DOCX")
        body = " ".join(n.text or "" for n in xml(path).findall(".//w:t", NS)) if path.is_file() else ""
        checks["leakage-publication-gate"] = (
            run.returncode != 0 and not path.is_file(),
            "exit=" + str(run.returncode) + "; output=" + str(path.is_file()) +
            "; internal wording=" + str("دستورالعمل تولید" in body) +
            "; placeholder=" + str("[عنوان واحد را وارد کنید]" in body))
    failures = 0
    for name, (ok, detail) in checks.items():
        failures += not ok
        status = "PASS" if ok else ("KNOWN BASELINE FAILURE" if args.observe_baseline else "FAIL")
        print(status + " " + name + ": " + detail)
    print(f"{len(checks)-failures}/{len(checks)} publication probes passed; {failures} failed.")
    if args.observe_baseline:
        print("Observation only: verify changed results, do not approve publication.")
        return 0
    return int(bool(failures))

if __name__ == "__main__":
    raise SystemExit(main())
