"""Minimal reproducer for BUG_REPORT.md Bug A.

Generates an xlsx with openpyxl containing pure non-ASCII, pure ASCII, and
mixed ASCII+non-ASCII cells (openpyxl emits them as inline strings with
XML numeric character references), then dumps the worksheet XML so we can
see exactly what bytes openpyxl wrote.
"""
from __future__ import annotations

import pathlib
import sys
import zipfile

import openpyxl

OUT = pathlib.Path(__file__).parent / "bug_a_repro.xlsx"


def build() -> pathlib.Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "中文"                 # pure non-ASCII
    ws["A2"] = "hello"                # pure ASCII
    ws["A3"] = "甘油丙三醇"           # pure non-ASCII
    ws["A4"] = "Glycerol 甘油"        # mixed
    wb.save(OUT)
    return OUT


def dump_xml(path: pathlib.Path) -> None:
    print(f"\n=== {path} ===")
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        print("entries:", names)
        if "xl/sharedStrings.xml" in names:
            print("\n--- xl/sharedStrings.xml ---")
            print(z.read("xl/sharedStrings.xml").decode("utf-8"))
        for n in names:
            if n.startswith("xl/worksheets/sheet") and n.endswith(".xml"):
                print(f"\n--- {n} ---")
                print(z.read(n).decode("utf-8"))


if __name__ == "__main__":
    p = build()
    print(f"wrote {p}")
    dump_xml(p)
