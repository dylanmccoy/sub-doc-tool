"""PROTOTYPE. Side by side, one row per source, with CC/QC sign-offs."""
import os, sys, re, copy
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, os.path.join(HERE, "..", "sub-doc-format-v2"))
from build import *
from docx.oxml import parse_xml
OUT = sys.argv[1] if len(sys.argv) > 1 else os.path.join(HERE, "out"); os.makedirs(OUT, exist_ok=True)
A, B, CC, D_ = "Person A", "Person B", "Person C", "Person D"
# sign-offs: (footnote, source) -> [(round, job, name, done)]
r1 = lambda cc, qc: [(1, "CC", cc, True), (1, "QC", qc, True)]
r2 = lambda cc, qc: [(2, "CC", cc, False), (2, "QC", qc, False)]
SIGN = {(1, 0): r1(A, B), (2, 0): r2("", ""), (3, 0): r1(A, B), (3, 1): r1(A, B), (4, 0): r1(A, B) + r2(CC, D_), (5, 0): r1(B, A), (5, 1): r1(B, A),
        (5, 2): r2(CC, D_), (6, 0): r1(B, A), (7, 0): r1(B, A) + r2(CC, D_), (None, 0): r1(B, A)}
W14 = "http://schemas.microsoft.com/office/word/2010/wordml"; WN = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_n = [5000]
def checkbox(p, on):
    _n[0] += 1
    p._p.append(parse_xml(f'<w:sdt xmlns:w="{WN}" xmlns:w14="{W14}"><w:sdtPr><w:id w:val="{_n[0]}"/><w14:checkbox><w14:checked w14:val="{int(on)}"/><w14:checkedState w14:val="2612" w14:font="MS Gothic"/><w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox></w:sdtPr>'
        f'<w:sdtContent><w:r><w:rPr><w:rFonts w:ascii="MS Gothic" w:eastAsia="MS Gothic" w:hAnsi="MS Gothic" w:hint="eastAsia"/><w:sz w:val="24"/></w:rPr><w:t>{"☒" if on else "☐"}</w:t></w:r></w:sdtContent></w:sdt>'))
def datebox(p, text, col):
    """Word date picker; typing a date also works."""
    _n[0] += 1; r = p.add_run(text or "date"); r.font.size = Pt(11); r.font.color.rgb = C(col if text else "A6A6A6")
    x = parse_xml(f'<w:sdt xmlns:w="{WN}"><w:sdtPr><w:id w:val="{_n[0]}"/><w:date><w:dateFormat w:val="MMM d"/><w:lid w:val="en-US"/><w:storeMappedDataAs w:val="dateTime"/><w:calendar w:val="gregorian"/></w:date></w:sdtPr><w:sdtContent/></w:sdt>')
    x[-1].append(r._r); p._p.append(x)
def signoffs(c, rows):
    t = c.add_table(rows=1, cols=5); t.style = "Table Grid"; t.autofit = False; W = (.7, .55, 1.7, .85, .65)
    for x, h in zip(t.rows[0].cells, ("Round", "Job", "Who", "Date", "Done")): rich(x.paragraphs[0], h, 9, "6B6B6B", True); shade_c(x, "F2F2F2")
    for rnd, job, who, done in rows:
        k = t.add_row().cells; new = rnd == 2; col = None if new else "6B6B6B"
        rich(k[0].paragraphs[0], str(rnd), 11, col); rich(k[1].paragraphs[0], job, 11, col, new or None); rich(k[2].paragraphs[0], who or "type a name", 11, col if who else "A6A6A6"); datebox(k[3].paragraphs[0], ("Oct 6" if job == "CC" else "Oct 9") if done else "", col or "222222"); checkbox(k[4].paragraphs[0], done)
        if new: [shade_c(x, "FFF8E5") for x in k]
    for r in t.rows:
        for x, w in zip(r.cells, W): x.width = Inches(w); sp(x.paragraphs[0], 2, 2)
def btl(c, text):
    """BTL line with 'note N' in supra cites linked to that entry."""
    p = sp(c.add_paragraph(), 3, 4); rich(p, "BTL  ", 9, "6B6B6B", True)
    m = re.search(r"note (\d+)", text)
    if m: rich(p, text[:m.start()]); link(p, m.group(0), f"FN_{m.group(1)}"); rich(p, text[m.end():])
    else: rich(p, text)
def heading(d, e):
    p = d.add_paragraph(style="Heading 2"); p.paragraph_format.page_break_before = True; shade_p(p, ST[e["st"]][1])
    p.add_run(num(e)); r = p.add_run("   " + e["st"]); r.font.color.rgb = C(ST[e["st"]][0])
    if e["why"]: r = p.add_run("   "); rich(p, e["why"], 11, "444444", False)
    p.add_run("      "); link(p, "Back to index", "INDEX", 10); mark(p, key(e))
def front(d):
    mark(d.add_heading(TITLE, 1), "INDEX"); d.add_paragraph("Sub doc, round 2. Click a footnote number to jump to it.")
    sp(d.add_heading("Needs attention this round", 2), 6, 4); todo = {}
    for (fn, k), rows in SIGN.items():
        for rnd, job, who, done in rows:
            if rnd == 2 and not done: todo.setdefault((who or "No one yet", job), []).append((fn, k))
    t = d.add_table(rows=1, cols=3); t.style = "Table Grid"; t.autofit = False
    for x, h in zip(t.rows[0].cells, ("Who", "Job", "Footnotes")): x.paragraphs[0].add_run(h).bold = True; shade_c(x, "E7E6E6")
    for (who, job), fs in sorted(todo.items(), key=lambda z: (z[0][0] != "No one yet", z[0])):
        c = t.add_row().cells; c[0].paragraphs[0].add_run(who).bold = who == "No one yet" or None; c[1].text = "CC (cite check)" if job == "CC" else "QC (quote check)"
        for i, (fn, k) in enumerate(fs):
            e = next(x for x in EN if x["n"] == fn); p = c[2].paragraphs[0]; p.add_run(",  " if i else ""); link(p, f"FN {fn}", key(e)); p.add_run(f" source {k+1}" if len(e["src"]) > 1 else ""); rich(p, f" ({e['st']})", None, ST[e["st"]][0])
    for r in t.rows:
        for x, w in zip(r.cells, (2, 2, 6)): x.width = Inches(w); sp(x.paragraphs[0], 2, 2)
    sp(d.add_heading("All footnotes", 2), 14, 4); t = d.add_table(rows=1, cols=7); t.style = "Table Grid"; t.autofit = False
    for x, h in zip(t.rows[0].cells, ("FN", "Was", "Label", "Claim (ATL)", "What changed", "CC", "QC")): x.paragraphs[0].add_run(h).bold = True; shade_c(x, "E7E6E6")
    for e in ALL:
        c = t.add_row().cells; link(c[0].paragraphs[0], str(e["n"] or f"old {e['old']}"), key(e)); c[1].text = str(e["old"] or "–"); rich(c[2].paragraphs[0], e["st"], None, ST[e["st"]][0], True); shade_c(c[2], ST[e["st"]][1]); c[3].text = e["atl"]; rich(c[4].paragraphs[0], e["why"])
        for j, job in ((5, "CC"), (6, "QC")): c[j].text = ", ".join(dict.fromkeys(w or "–" for k in range(len(e["src"])) for _, jb, w, _ in SIGN[e["n"], k] if jb == job))
    for r in t.rows:
        for x, w in zip(r.cells, (.7, .6, 1.2, 4.4, 2.8, 1.65, 1.65)): x.width = Inches(w); sp(x.paragraphs[0], 2, 2)
def build():
    d = doc(True, .5); s = d.sections[0]; s.page_width, s.page_height = Inches(14), Inches(10); front(d)
    for e in ALL:
        heading(d, e); n = len(e["src"]); t = d.add_table(rows=0, cols=2); t.style = "Table Grid"; t.autofit = False
        for k, src in enumerate(e["src"]):
            row = t.add_row(); row._tr.get_or_add_trPr().append(el("w:cantSplit")); l, r = row.cells; l.width, r.width = Inches(4.7), Inches(8.3)
            line(l, "ATL" if not k else f"FN {e['n']} ATL", e["atl"], 13)
            if not k:
                if e["was"]: line(l, "Was", e["was"], 11).runs[-1].font.strike = True
                btl(l, "; ".join(x["cite"] for x in e["src"]) + ".")
            p = sp(l.add_paragraph(), 10, 4); rich(p, f"Source {k+1} of {n}  ", 9, "6B6B6B", True); rich(p, src["cite"], 12, None, True)
            signoffs(l, SIGN[e["n"], k]); line(l, "Notes", src["note"]).paragraph_format.space_before = Pt(8); l._tc.remove(l.paragraphs[0]._p)
            pic(r, src, 7.3, False)
    d.save(os.path.join(OUT, "sub-doc-side-by-side.docx")); print("built")
build()
