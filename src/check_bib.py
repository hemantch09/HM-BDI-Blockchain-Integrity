"""Verify exact 1-to-1 match between \\cite{...} keys in ieee_paper.tex and references.bib."""
import os, re, sys

paper_dir = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "paper"))
tex = open(os.path.join(paper_dir, "ieee_paper.tex"), encoding="utf-8").read()
bib = open(os.path.join(paper_dir, "references.bib"), encoding="utf-8").read()

cited = set()
for m in re.finditer(r"\\cite\{([^}]+)\}", tex):
    for k in m.group(1).split(","):
        cited.add(k.strip())

defined = set(re.findall(r"@\w+\{([^,]+),", bib))

missing = sorted(cited - defined)
uncited = sorted(defined - cited)
print(f"Defined refs: {len(defined)} | Cited keys: {len(cited)}")
if missing:
    print("MISSING from .bib:", missing)
if uncited:
    print("UNCITED in .tex:", uncited)
if not missing and not uncited:
    print("PERFECT 1-TO-1 MATCH: Every citation resolves and every reference is cited!")
    sys.exit(0)
sys.exit(1)
