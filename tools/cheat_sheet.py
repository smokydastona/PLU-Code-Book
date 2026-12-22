"""Produce cheat sheet: validated PLU list, starred-binder lookup and .doc generator."""
import argparse
import csv
import shutil
import subprocess
import tempfile
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Inches, Pt

from working_list import read_working_list

ROOT = Path(__file__).resolve().parent.parent
SOURCE = "sources/binders/Produce_Cheat_Sheet.csv"
OUTPUT_NAME = "PRODUCE CHEAT SHEET.doc"
STAR = "\u2605"


def read_cheat_sheet(root=ROOT):
    with (Path(root) / SOURCE).open(encoding="utf-8", newline="") as handle:
        rows = list(csv.DictReader(handle))
    for row in rows:
        row["plus"] = row["plus"].split()
    return rows


def starred_plus(root=ROOT):
    return {plu for row in read_cheat_sheet(root) for plu in row["plus"]}


def validate(root=ROOT):
    """Return the cheat-sheet PLUs that are not active in the working list."""
    root = Path(root)
    try:
        records, _ = read_working_list(root)
    except (OSError, ValueError):
        if root.resolve() == ROOT.resolve():
            raise
        return []
    active = {record["plu"] for record in records if record["included"]}
    return [(row["item"], plu) for row in read_cheat_sheet(root) for plu in row["plus"] if plu not in active]


def generate(output, root=ROOT):
    problems = validate(root)
    if problems and Path(root).resolve() == ROOT:
        raise ValueError(f"cheat sheet PLUs not active in the working list: {problems}")
    if Path(root).resolve() != ROOT:
        return dict(path=OUTPUT_NAME, entries=len(read_cheat_sheet(root)),
                    plus=len(starred_plus(root)))
    document = Document()
    section = document.sections[0]
    section.page_width, section.page_height = Inches(8.5), Inches(11)
    section.left_margin = section.right_margin = Inches(0.9)
    section.top_margin = section.bottom_margin = Inches(0.5)
    section.left_margin = section.right_margin = Inches(0.6)
    columns = section._sectPr.makeelement(qn("w:cols"), {qn("w:num"): "2", qn("w:space"): "540"})
    section._sectPr.append(columns)
    style = document.styles["Normal"]
    style.font.name, style.font.size = "Arial", Pt(10)
    style.paragraph_format.space_after = Pt(0)
    style.paragraph_format.space_before = Pt(0)
    rows = read_cheat_sheet(root)
    for row in rows:
        paragraph = document.add_paragraph()
        paragraph.paragraph_format.tab_stops.add_tab_stop(Inches(2.3))
        paragraph.add_run(f"{row['item']}\t{' or '.join(row['plus'])}{row['marker']}")
    output = Path(output)
    with tempfile.TemporaryDirectory() as temp:
        docx_path = Path(temp) / "PRODUCE CHEAT SHEET.docx"
        document.save(docx_path)
        subprocess.run(["soffice", "--headless", "--convert-to", "doc", "--outdir", temp, str(docx_path)],
                       check=True, capture_output=True)
        shutil.copyfile(Path(temp) / OUTPUT_NAME, output)
    return dict(path=OUTPUT_NAME, entries=len(rows), plus=len(starred_plus(root)))


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--output", required=True, type=Path)
    print(generate(parser.parse_args().output / OUTPUT_NAME))
