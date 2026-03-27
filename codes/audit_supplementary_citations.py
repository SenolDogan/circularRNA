#!/usr/bin/env python3
"""
Audit supplementary Methods/Tables/Figures consistency between manuscript and Supplementary folder files.

Usage:
  python audit_supplementary_citations.py \
    --doc "/path/to/manuscript.docx" \
    --supp-dir "/path/to/Supplementary"
"""

from __future__ import annotations

import argparse
import re
from pathlib import Path

from docx import Document
from openpyxl import load_workbook


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--doc", required=True, help="Path to manuscript .docx")
    parser.add_argument("--supp-dir", required=True, help="Path to Supplementary directory")
    args = parser.parse_args()

    supp_dir = Path(args.supp_dir)
    doc = Document(args.doc)
    paras = [p.text.strip() for p in doc.paragraphs]

    man_methods = sorted(
        {
            int(m.group(1))
            for t in paras
            for m in [re.match(r"^Supplementary\s+Method\s+(\d+)\b", t, re.I)]
            if m
        }
    )
    man_tables = sorted(
        {
            int(m.group(1))
            for t in paras
            for m in [re.match(r"^Supplementary\s+Table\s+(\d+)\b", t, re.I)]
            if m
        }
    )
    man_figs = sorted(
        {
            int(m.group(1))
            for t in paras
            for m in [re.match(r"^Supplementary\s+Figure\s+S(\d+)\b", t, re.I)]
            if m
        }
    )

    methods_doc = supp_dir / "Supplementary Methods.docx"
    figs_doc = supp_dir / "Supplementary Figures.docx"
    tables_xlsx = supp_dir / "Supplementary Tables.xlsx"

    file_methods = []
    if methods_doc.exists():
        d = Document(str(methods_doc))
        file_methods = sorted(
            {
                int(m.group(1))
                for t in [p.text.strip() for p in d.paragraphs]
                for m in [re.match(r"^Supplementary\s+Method\s+(\d+)\b", t, re.I)]
                if m
            }
        )

    file_figs = []
    if figs_doc.exists():
        d = Document(str(figs_doc))
        file_figs = sorted(
            {
                int(m.group(1))
                for t in [p.text.strip() for p in d.paragraphs]
                for m in [re.match(r"^Supplementary\s+Figure\s+S(\d+)\b", t, re.I)]
                if m
            }
        )

    file_tables = []
    if tables_xlsx.exists():
        wb = load_workbook(str(tables_xlsx), read_only=True, data_only=True)
        nums = set()
        for s in wb.sheetnames:
            m = re.match(r"^Supp(\d+)$", s, re.I)
            if m:
                nums.add(int(m.group(1)))
        file_tables = sorted(nums)

    print("MANUSCRIPT:")
    print(f"  Methods: {man_methods}")
    print(f"  Tables:  {man_tables}")
    print(f"  Figures: {man_figs}")

    print("\nSUPPLEMENTARY FILES:")
    print(f"  Methods doc: {file_methods}")
    print(f"  Tables xlsx: {file_tables}")
    print(f"  Figures doc: {file_figs}")

    def mismatch(name: str, a: list[int], b: list[int]) -> None:
        a_set, b_set = set(a), set(b)
        only_a = sorted(a_set - b_set)
        only_b = sorted(b_set - a_set)
        print(f"\n{name} comparison:")
        print(f"  In manuscript only: {only_a}")
        print(f"  In supplementary file only: {only_b}")
        print(f"  Exact match: {not only_a and not only_b}")

    mismatch("Methods", man_methods, file_methods)
    mismatch("Tables", man_tables, file_tables)
    mismatch("Figures", man_figs, file_figs)


if __name__ == "__main__":
    main()
