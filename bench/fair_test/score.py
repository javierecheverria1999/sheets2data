"""Score the fixed checks, the tables and the reviews by Claude against answers.json.

    PYTHONPATH=src python bench/fair_test/score.py            the current code (these files are no longer unseen)
    PYTHONPATH=src python bench/fair_test/score.py --list     every planted mistake, and who found it

A finding counts if it names the cell of the planted mistake. See RULES.md, written before the answers were opened.
"""
import json
import sys
from pathlib import Path

from openpyxl.utils import get_column_letter, range_boundaries

from sheets2data.structure import build
from sheets2data.tools import Workspace

HERE = Path(__file__).parent


def spread(file, sheet, refs):
    out = set()
    for ref in refs:
        ref = str(ref).replace("$", "")
        if "!" in ref:
            sheet, ref = ref.rsplit("!", 1)
        try:
            c1, r1, c2, r2 = range_boundaries(ref)
        except (ValueError, TypeError):
            continue
        out |= {(file, sheet.strip("'"), f"{get_column_letter(c)}{r}") for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)}
    return out


def split(cell):
    file, _, rest = cell.partition(" › ")
    sheet, _, ref = rest.rpartition("!")
    return spread(file, sheet, ref.split(","))


def main():
    total = {"planted": 0, "checks found": 0, "check findings": 0, "on nothing planted": 0, "claude found": 0, "claude entries": 0}
    figures = lost = 0
    for name, company in json.loads((HERE / "answers.json").read_text("utf-8"))["companies"].items():
        findings = [set().union(*map(split, f.cells)) for f in Workspace(HERE / name).findings]
        review = [spread(m["file"], m["sheet"], [m["cell"], *m.get("also", [])])
                  for m in json.loads((HERE / "claude" / f"{name}.json").read_text("utf-8"))["mistakes"]]
        planted, touched = set(), set()
        for m in company["mistakes"]:
            cells = {(m["file"], m["sheet"], c) for c in [m["cell"], *(x["cell"] for x in m["cells"])]}
            planted |= cells
            touched |= {(x["file"], x["sheet"], x["cell"]) for x in m["affected"]}
            by_checks, by_claude = any(cells & f for f in findings), any(cells & f for f in review)
            total["planted"] += 1
            total["checks found"] += by_checks
            total["claude found"] += by_claude
            if "--list" in sys.argv:
                print(f"{m['id']}  checks: {'found ' if by_checks else 'missed'}  Claude: {'found ' if by_claude else 'missed'}  {m['what']}")
        total["check findings"] += len(findings)
        total["on nothing planted"] += sum(not f & (planted | touched) for f in findings)
        total["claude entries"] += len(review)
        proof = build(HERE / name).summary()["proof"]
        figures += proof["figures_on_sheets"]
        lost += proof["lost"] + proof["counted_twice"] + proof["changed"]
    for k, v in total.items():
        print(f"{k}: {v}")
    print(f"figures: {figures:,}, lost, repeated or changed: {lost}")


if __name__ == "__main__":
    main()
