#!/usr/bin/env python3
"""
Update main Figure 1-5 captions to journal style:
- caption starts with bold "Fig." and bold number
- no punctuation after number
- no punctuation at end

Usage:
  python update_main_figure_captions.py --doc "/path/to/manuscript.docx" [--apply]
"""

from __future__ import annotations

import argparse
import re
from docx import Document


CAPTIONS = {
    1: "circRNA-mRNA regulatory network in 98 GBM samples. Edges indicate significant Spearman associations (FDR < 0.05, |r| >= 0.3); node size reflects connectivity, and circ_PTN shows the highest combined centrality and degree",
    2: "circRNA-miRNA ceRNA candidate network in GBM. Edges represent significant circRNA-miRNA correlations (FDR < 0.05, |r| > 0.3); edge thickness scales with correlation magnitude, highlighting circ_RNF220-miR-107 as the strongest association (Table 2)",
    3: "Heatmap of top circRNA biomarker expression across 98 GBM samples. Values are z-score normalized, with warmer colors indicating higher relative expression and cooler colors indicating lower expression",
    4: "Biomarker signature score distribution in GBM samples shown by box and violin plots. The signature summarizes the selected top circRNA biomarkers; central tendency and distribution spread are shown for high- and low-signature groups",
    5: "Integrated circRNA-mRNA-protein-miRNA circos map of significant multi-omics associations in GBM. Tracks represent molecule classes, links represent significant correlations, and highlighted hub-centered connections summarize the tripartite regulatory architecture",
}


def replace_with_bold_prefix(paragraph, fig_num: int, body: str, apply: bool) -> None:
    if not apply:
        paragraph.text = f"Fig. {fig_num} {body}"
        return

    for r in list(paragraph.runs):
        r._element.getparent().remove(r._element)

    r1 = paragraph.add_run("Fig.")
    r1.bold = True
    paragraph.add_run(" ")
    r2 = paragraph.add_run(str(fig_num))
    r2.bold = True
    paragraph.add_run(" ")
    paragraph.add_run(body)


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--doc", required=True, help="Path to manuscript .docx")
    parser.add_argument("--apply", action="store_true", help="Write changes to file")
    args = parser.parse_args()

    doc = Document(args.doc)
    cap_re = re.compile(r"^(Fig\.?|Figure)\s*(\d+)\b", re.I)

    updated = []
    for p in doc.paragraphs:
        t = p.text.strip()
        m = cap_re.match(t)
        if not m:
            continue
        n = int(m.group(2))
        if n in CAPTIONS:
            replace_with_bold_prefix(p, n, CAPTIONS[n], apply=args.apply)
            updated.append(n)

    print(f"Updated figure captions: {sorted(set(updated))}")
    if args.apply:
        doc.save(args.doc)
        print("Applied and saved.")
    else:
        print("Preview modified in-memory text only. Re-run with --apply to write.")


if __name__ == "__main__":
    main()
