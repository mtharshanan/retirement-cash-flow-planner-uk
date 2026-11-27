"""Read a filled-in questionnaire (.docx) into a compact list of answers.

Usage:
    python read_questionnaire.py FILLED.docx

Prints one line per question: ID (the number shown on the form), question, and each person's answer.
Only ticked boxes and filled-in value lines are shown; blank answers show "(blank)".
Ends with the required questions left blank, and the conditional ones ("if still working",
"for anyone who has one") left blank for everyone. A conditional question blank for only one
person in a couple is not flagged.
A scanned or photographed paper form cannot be read by this script: read the images
directly and follow the same IDs (see references/questionnaire-mapping.md).
"""
import re
import sys

from docx import Document
from docx.oxml.ns import qn

MARK = re.compile(r"\[\[(\w+)=([^\]|]*)(?:\|([^\]]*))?\]\]")
W14 = "http://schemas.microsoft.com/office/word/2010/wordml"


def is_hidden(r):
    rPr = r.find(qn("w:rPr"))
    return rPr is not None and rPr.find(qn("w:vanish")) is not None


def para_text(p):
    """Visible text of a paragraph, with check box state as ☒ / ☐."""
    parts = []
    for el in p.iter():
        if el.tag == qn("w:sdt"):
            chk = el.find(f".//{{{W14}}}checked")
            if chk is not None:
                ticked = chk.get(f"{{{W14}}}val") in ("1", "true")
                parts.append("☒" if ticked else "☐")
                el.set("_done", "1")
        elif el.tag == qn("w:t"):
            anc = el.getparent()
            while anc is not None and anc.tag != qn("w:sdt") and anc is not p:
                anc = anc.getparent()
            if anc is not None and anc.tag == qn("w:sdt"):
                continue                      # check box glyph handled above
            r = el.getparent()
            if r.tag == qn("w:r") and is_hidden(r):
                continue
            parts.append(el.text or "")
    return "".join(parts).strip()


def cell_answer(tc):
    lines = []
    for p in tc.iter(qn("w:p")):
        t = para_text(p)
        if not t:
            continue
        if t.startswith("☐"):
            continue                          # unticked option
        if t.startswith(("☒", "☑")):
            lines.append(t)                   # ticked option
            continue
        if "____" in t and not re.search(r"\d", t.replace("____", "")):
            continue                          # untouched value line
        lines.append(t)
    return " / ".join(lines) if lines else "(blank)"


def main():
    doc = Document(sys.argv[1])
    for p in doc.paragraphs:
        t = para_text(p._p)
        if t.startswith("Choices:"):
            print(t)
    missing, check = [], []
    for tbl in doc.tables:
        head = [c.text for c in tbl.rows[0].cells]
        couple = len(head) == 4
        for row in list(tbl.rows)[1:]:
            tcs = []
            for c in row.cells:
                if c._tc not in tcs:
                    tcs.append(c._tc)
            hid = "".join(t.text or "" for r in tcs[0].iter(qn("w:r")) if is_hidden(r) for t in r.iter(qn("w:t")))
            m = MARK.search(hid)
            if not m:
                continue
            num = m.group(2)  # the fixed ID, also shown in the "No." column
            qpars = [para_text(p) for p in tcs[1].iter(qn("w:p"))]
            question = qpars[0] if qpars else ""
            answers = [cell_answer(tc) for tc in tcs[2:]]
            if couple and len(answers) == 2:
                ans = f"P1: {answers[0]} | P2: {answers[1]}"
            elif couple:
                ans = f"Household: {answers[0]}"
            else:
                ans = answers[0]
            print(f"{num} {question[:90]}: {ans}")
            conditional = re.match(r"\*\s*(if|for)\b", question) is not None
            if question.startswith("*") and all(a == "(blank)" for a in answers):
                (check if conditional else missing).append(f"{num} ({question.lstrip('* ')[:50]})")
            elif question.startswith("*") and not conditional and couple and len(answers) == 2 \
                    and "(blank)" in answers:
                missing.append(f"{num} for one person ({question.lstrip('* ')[:40]})")
    print("REQUIRED BUT BLANK: " + ("; ".join(missing) if missing else "none"))
    print("CONDITIONAL, BLANK FOR EVERYONE (check whether it applies): " + ("; ".join(check) if check else "none"))


if __name__ == "__main__":
    main()
