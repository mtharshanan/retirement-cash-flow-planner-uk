"""Prepare a tailored questionnaire from the 6 decisions.

Usage:
    python prepare_questionnaire.py CHOICES OUT.docx [--chat]
    e.g. python prepare_questionnaire.py "1a,2b,3a,4c,5b,6a" Retirement-questionnaire.docx

--chat also prints the same questions as plain text, each followed by an empty
"Answer:" line, for a person who cannot open or fill in a Word file. Use it only
when the person asks for the questions in the chat.

Picks the single (2a) or couple (2b) template from ../assets, writes the choices at the
top and removes what does not apply. Question numbers are fixed IDs (A1, B2, C5 ...) and are
not renumbered.
  4a annuity      : keeps the Annuity section
  4b drawdown     : removes Annuity and the essential-spending question
  4c mix          : keeps the Annuity section
  4d not sure     : keeps the short Annuity section (C2, C5, C6, C9, C10)
  C2 (what the annuity should cover) appears only for 4c and 4d
  5b              : removes the final salary pension questions
The Order of spending section (D1 before, D2 after the State Pension) is on every form.
"""
import re
import sys
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

LABELS = {
    "1": {"a": "real plan", "b": "test plan"},
    "2": {"a": "one person", "b": "a couple"},
    "3": {"a": "tax in England, Wales or Northern Ireland", "b": "tax in Scotland"},
    "4": {"a": "annuity", "b": "drawdown", "c": "a mix of annuity and drawdown",
          "d": "not sure: compare annuity, drawdown and a mix"},
    "5": {"a": "final salary pension: yes (one or both)", "b": "final salary pension: no"},
    "6": {"a": "home passes to children or grandchildren", "b": "home does not pass to children or grandchildren"},
}
MARK = re.compile(r"\[\[(\w+)=([^\]|]*)(?:\|([^\]]*))?\]\]")


def parse_choices(text):
    out = {}
    for m in re.finditer(r"([1-6])\s*([a-dA-D])", text):
        out[m.group(1)] = m.group(2).lower()
    missing = [k for k in "123456" if k not in out]
    if missing:
        sys.exit(f"missing answers for question(s): {', '.join(missing)}")
    if out["4"] not in "abcd" or any(out[k] not in "ab" for k in "12356"):
        sys.exit("an answer is out of range")
    return out


def hidden_text(el):
    txt = []
    for r in el.iter(qn("w:r")):
        rPr = r.find(qn("w:rPr"))
        if rPr is not None and rPr.find(qn("w:vanish")) is not None:
            txt.extend(t.text or "" for t in r.iter(qn("w:t")))
    return "".join(txt)


def main():
    choices = parse_choices(sys.argv[1])
    out = Path(sys.argv[2])
    assets = Path(__file__).resolve().parent.parent / "assets"
    src = assets / ("questionnaire-couple.docx" if choices["2"] == "b" else "questionnaire-single.docx")
    doc = Document(src)
    body = doc.element.body

    remove_sec = {"C"} if choices["4"] == "b" else set()

    # 1. choices line
    for p in doc.paragraphs:
        if "[[choices]]" in hidden_text(p._p):
            for r in p.runs:
                if r._r.find(qn("w:rPr")) is None or r._r.find(qn("w:rPr")).find(qn("w:vanish")) is None:
                    r.text = ""
            run = p.add_run("Choices: " + "; ".join(LABELS[k][choices[k]] for k in "123456") + ".")
            run.italic = True
            break

    # 2. remove whole sections (heading, intro, table, spacer) up to the next section or the end
    children = list(body)
    current = None
    for el in children:
        ht = hidden_text(el) if el.tag in (qn("w:p"),) else ""
        m = MARK.search(ht)
        is_end = el.tag == qn("w:p") and "End of questionnaire" in "".join(t.text or "" for t in el.iter(qn("w:t")))
        if m and m.group(1) == "sec":
            current = m.group(2)
        elif is_end or el.tag == qn("w:sectPr"):
            current = None
        if current in remove_sec:
            body.remove(el)

    # 3. remove rows by flag (IDs stay as they are)
    n = 0
    for tbl in doc.tables:
        for row in list(tbl.rows)[1:]:
            ht = hidden_text(row.cells[0]._tc)
            m = MARK.search(ht)
            if not m:
                continue
            qid, flags = m.group(2), set((m.group(3) or "").split(","))
            drop = (("db" in flags and choices["5"] == "b")
                    or ("mix" in flags and choices["4"] == "a")
                    or ("ann" in flags and choices["4"] == "b")
                    or (qid.startswith("C") and choices["4"] == "d" and "short" not in flags))
            if drop:
                tbl._tbl.remove(row._tr)
                continue
            n += 1
    doc.save(out)
    print(f"prepared {out.name}: {'couple' if choices['2'] == 'b' else 'single'} form, {n} questions")
    if "--chat" in sys.argv:
        print_chat(doc, choices["2"] == "b")


def visible(el):
    out = []
    for r in el.iter(qn("w:r")):
        rPr = r.find(qn("w:rPr"))
        if rPr is not None and rPr.find(qn("w:vanish")) is not None:
            continue
        out.extend(t.text or "" for t in r.iter(qn("w:t")))
    return "".join(out).strip()


def print_chat(doc, couple):
    print("\n----- questions for the chat -----")
    print("Copy this message, write each answer after \"Answer:\", and send it back. "
          "Questions marked * are required; leave others blank to use the default. "
          "Question numbers are the same on every form, so they skip where a question does not apply.\n")
    body = doc.element.body
    for el in body:
        if el.tag == qn("w:p"):
            t = visible(el)
            if MARK.search(hidden_text(el) or "") and t and el.find(qn("w:pPr")) is not None:
                style = el.find(qn("w:pPr")).find(qn("w:pStyle"))
                if style is not None and style.get(qn("w:val")).startswith("Heading"):
                    print(f"\n{t.upper()}")
        elif el.tag == qn("w:tbl"):
            for tr in el.findall(qn("w:tr"))[1:]:
                tcs = tr.findall(qn("w:tc"))
                num = visible(tcs[0].find(qn("w:p")))
                qp = [visible(p) for p in tcs[1].findall(qn("w:p"))]
                q = qp[0]
                extra = f" ({qp[1]})" if len(qp) > 1 and qp[1] else ""
                opts = [visible(p) for p in tcs[2].findall(qn("w:p")) if visible(p)]
                fills = [o for o in opts if not o.startswith("\u2610")]
                choices = [o.lstrip("\u2610 ").strip() for o in opts if o.startswith("\u2610")]
                line = f"{num}. {q}{extra}"
                if fills:
                    line += " Fill in: " + "; ".join(fills) + "."
                if choices:
                    line += " Choose: " + " / ".join(choices) + "."
                print(line)
                household = len(tcs) == 3 and couple
                if couple and not household:
                    print("Answer (person 1):\nAnswer (person 2):")
                else:
                    print("Answer:")


if __name__ == "__main__":
    main()
