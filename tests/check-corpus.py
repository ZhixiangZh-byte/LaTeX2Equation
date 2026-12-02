"""Audit saved Office equations for basic tokens and structures without opening Office.

Only formula identifiers and failure categories are printed. Python standard library only.
"""
import argparse
from collections import Counter
import json
from pathlib import Path
import re
import subprocess
import unicodedata
import xml.etree.ElementTree as ET
from zipfile import ZipFile

OMML = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
MATHML = "{http://www.w3.org/1998/Math/MathML}"
WORD = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
PPT = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
FALLBACK = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback"


def letters_and_digits(text):
    normalized = unicodedata.normalize("NFKC", text)
    return Counter(character for character in normalized if character.isalnum())


def equations_in_word(path):
    with ZipFile(path) as package:
        root = ET.fromstring(package.read("word/document.xml"))
    equations = {}
    ident = None
    for paragraph in root.iter(WORD + "p"):
        text = "".join(token.text or "" for token in paragraph.iter(WORD + "t"))
        match = re.search(r"BEGIN_(document-\d+-formula-\d+)_", text)
        if match:
            ident = match.group(1)
            equations[ident] = []
        if ident:
            equations[ident].extend(paragraph.iter(OMML + "oMath"))
    return equations


def equations_in_powerpoint(path):
    equations = {}
    with ZipFile(path) as package:
        for part in package.namelist():
            if not re.fullmatch(r"ppt/slides/slide\d+\.xml", part):
                continue
            root = ET.fromstring(package.read(part))
            for fallback in root.iter(FALLBACK):
                fallback.clear()
            for shape in root.iter(PPT + "sp"):
                properties = shape.find("./" + PPT + "nvSpPr/" + PPT + "cNvPr")
                if properties is not None:
                    equations[properties.attrib["name"]] = list(shape.iter(OMML + "oMath"))
    return equations


def check(input_math, saved):
    if len(saved) != 1:
        return ["native-object-count"]
    expected = ET.fromstring(input_math)
    actual = saved[0]
    want_text = letters_and_digits("".join(
        node.text or "" for node in expected.iter()
        if node.tag in {MATHML + "mi", MATHML + "mn", MATHML + "mtext"}
    ))
    got_text = letters_and_digits("".join(node.text or "" for node in actual.iter(OMML + "t")))
    reasons = []
    if want_text - got_text:
        reasons.append("missing-alphanumeric-tokens")
    for label, names, omml_names in (
        ("fraction", ("mfrac",), ("f",)),
        ("radical", ("msqrt", "mroot"), ("rad",)),
        ("matrix", ("mtable",), ("m", "eqArr")),
    ):
        before = sum(1 for node in expected.iter() if node.tag in {MATHML + name for name in names})
        after = sum(1 for node in actual.iter() if node.tag in {OMML + name for name in omml_names})
        if before != after:
            reasons.append(label + "-count-changed")
    return reasons


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("corpus", type=Path)
    parser.add_argument("roundtrip", type=Path)
    arguments = parser.parse_args()
    cases = json.loads(arguments.corpus.read_text(encoding="utf-8-sig"))
    renderer = Path(__file__).resolve().parents[1] / "dist/renderer.cjs"
    script = (
        "const data=require('node:fs').readFileSync(0,'utf8');"
        "const {render}=require(process.argv[1]);"
        "process.stdout.write(JSON.stringify(JSON.parse(data).map(render)));"
    )
    rendered = subprocess.run(
        ["node", "-e", script, str(renderer)], input=json.dumps(cases),
        text=True, encoding="utf-8", capture_output=True, check=True,
    )
    outputs = json.loads(rendered.stdout)
    report = {}
    for host, read, file_name in (
        ("word", equations_in_word, "scratch.docx"),
        ("powerpoint", equations_in_powerpoint, "scratch.pptx"),
    ):
        equations = read(arguments.roundtrip / file_name)
        failures = []
        for case, result in zip(cases, outputs, strict=True):
            reasons = check(result["mathml"], equations.get(case["id"], [])) if "mathml" in result else ["parser"]
            if reasons:
                failures.append({"id": case["id"], "reasons": reasons})
        report[host] = {"total": len(cases), "passed": len(cases) - len(failures), "review": failures}
    print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
