#!/usr/bin/env python3
"""
Update main Table 1-4 captions in manuscript.

Usage:
  python update_main_table_captions.py --doc "/path/to/manuscript.docx" [--apply]

Without --apply, this script prints a preview only.
"""

from __future__ import annotations

import argparse
import re
from docx import Document


NEW_CAPTIONS = {
    1: "Table 1. Top hub circRNAs identified by network analysis, ranked by a composite hub score. For each circRNA, the parent gene and key centrality metrics are reported (degree, betweenness centrality, and eigenvector centrality).",
    2: "Table 2. Significant circRNA-miRNA associations in the ceRNA correlation network. For each pair, the correlation coefficient (r), nominal p-value, and multiple-testing adjusted q-value (FDR; Benjamini-Hochberg) are shown; significance thresholds were FDR < 0.05 and |r| > 0.3.",
    3: "Table 3. Random Forest subtype classification performance across cross-validation schemes. Mean classification accuracy (%) and standard deviation are reported for leave-one-out, 5-fold, and 10-fold cross-validation.",
    4: "Table 4. Integrated prioritization of candidate circRNA biomarkers. Candidates are ranked by an overall priority score integrating evidence across analyses (hubness, ceRNA associations, and subtype-classification relevance); the parent gene, assigned category, and priority score are reported.",
}


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--doc", required=True, help="Path to manuscript .docx")
    parser.add_argument("--apply", action="store_true", help="Write changes to file")
    args = parser.parse_args()

    doc = Document(args.doc)
    cap_re = re.compile(r"^Table\s+(\d+)\b", re.I)
    updates = []

    for p in doc.paragraphs:
        t = p.text.strip()
        m = cap_re.match(t)
        if not m:
            continue
        n = int(m.group(1))
        if n in NEW_CAPTIONS:
            updates.append((n, t, NEW_CAPTIONS[n]))
            if args.apply:
                p.text = NEW_CAPTIONS[n]

    print(f"Detected Table 1-4 caption candidates: {len(updates)}")
    for n, old, new in sorted(updates, key=lambda x: x[0]):
        print(f"\n[Table {n}] OLD: {old}\n[Table {n}] NEW: {new}")

    if args.apply:
        doc.save(args.doc)
        print("\nApplied and saved.")
    else:
        print("\nPreview only. Re-run with --apply to write.")


if __name__ == "__main__":
    main()
