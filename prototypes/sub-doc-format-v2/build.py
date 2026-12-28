"""PROTOTYPE. Six sub doc formats from the same made-up round 2."""
import io, os, random, re, textwrap
from PIL import Image, ImageDraw, ImageFont
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
import xlsxwriter
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "out"); os.makedirs(OUT, exist_ok=True)
TITLE = "Sidewalk Robots and the Law (made-up article)"
ST = {"Unchanged": ("595959", "F2F2F2"), "New": ("1E6B34", "E2F2E6"), "Changed": ("9A4A00", "FDEBD8"), "Minor": ("5B5B00", "F7F5D7"),
      "Renumbered": ("2F5597", "E3EBF7"), "Unsure": ("7B2C83", "F3E5F5"), "Deleted": ("A61C1C", "FBE4E4")}
def S(cite, head=None, quote=None, note=""): return dict(cite=cite, head=head, quote=quote, note=note)
def E(n, old, st, who, atl, src, why="", was=None): return dict(n=n, old=old, st=st, who=who, atl=atl, src=src, why=why, was=was)
EN = [
 E(1, 1, "Unchanged", "Person A", "Delivery robots now operate on public sidewalks in many cities.",
   [S("^Fictional Transit Inst.^, ^Robots on Sidewalks^ 4 (2021)", "ROBOTS ON SIDEWALKS · 4", "By the end of the survey period, delivery robots were operating on public sidewalks in 41 of the 60 cities that responded.", "41 of 60 cities")]),
 E(2, None, "New", "Unassigned", "Most of these programs began as short pilots.", [S("*See* Made-Up City, Ordinance 12-B § 3 (2020)")], "Added in draft 2"),
 E(3, 2, "Renumbered", "Person A", "Some courts treat the robots as vehicles,",
   [S("*See, e.g.*, *Example v. Sample*, 1 Fict. Rep. 23, 25 (2019)", "EXAMPLE v. SAMPLE · 25", "We hold that a wheeled delivery device is a \"vehicle\" within the meaning of the statute.", "Holding"),
    S("*Sample v. Specimen*, 2 Fict. Rep. 40, 44 (2020)", "SAMPLE v. SPECIMEN · 44", "Like the court below, we treat the device as a vehicle for purposes of liability.")], "Number only"),
 E(4, 3, "Changed", "Person A", "while most states classify them as pedestrians.",
   [S("*See* ^Fictional Transit Inst.^, *supra* note 1, at 9", "ROBOTS ON SIDEWALKS · 9", "Twelve states classify the devices as pedestrians for purposes of right-of-way rules.", "Source says twelve states")],
   "ATL: \"several\" is now \"most\"", "while several states classify them as pedestrians."),
 E(5, 4, "Changed", "Person B", "Cities have responded with permit systems.",
   [S("*Placeholder v. City of Nowhere*, 2 Fict. Rep. 110, 112 (2020)", "PLACEHOLDER v. NOWHERE · 112", "The city requires each operator to hold a permit before placing a device on any sidewalk."),
    S("Nowhere Code § 8", "NOWHERE CODE · § 8", "No person shall operate a delivery device without a permit issued under this chapter.", "Current through 2025"),
    S("*Test v. Mock*, 3 Fict. Rep. 7, 9 (2022)")], "BTL: *Test v. Mock* added"),
 E(6, 5, "Minor", "Person B", "Permit fees vary widely.", [S("Elsewhere Code § 21", "ELSEWHERE CODE · § 21", "Operators shall pay an annual fee of nine hundred dollars for each device.")], "BTL: formatting only"),
 E(7, 7, "Unsure", "Person B", "Insurance requirements have proved more contentious than fees.",
   [S("Pat Placeholder, *Insuring the Sidewalk*, 5 Fict. L. Rev. 201, 210 (2023)", "WHO PAYS? · 90", "Insurers have been slow to write policies for sidewalk devices.", "From old FN 7. Keep if it still applies, or delete.")],
   "Old FN 7 rewritten, or new?", "Insurers have been slow to respond to these programs."),
]
DEL = [E(None, 6, "Deleted", "Person B", "Fees are usually waived for nonprofits.", [S("Nowhere Code § 11", "NOWHERE CODE · § 11", "Fees are waived for any nonprofit operator.")], "Not in draft 2")]
ALL = EN + DEL
key = lambda e: f"FN_{e['n']}" if e["n"] else f"OLD_{e['old']}"
def num(e): return f"Old FN {e['old']}" if not e["n"] else f"FN {e['n']}" + (f" (was {e['old']})" if e["old"] and e["old"] != e["n"] else "")

BANK = """The committee heard testimony from operators, residents, and city engineers over two days.|Several witnesses described the devices as slow, quiet, and easy to step around.|Others reported that ramps and narrow walkways were often blocked during busy hours.|The record contains no evidence that the operator was warned before the first incident.|Each device weighs about eighty pounds when it is fully loaded.|The parties agree on these facts and dispute only their legal effect.|A rule that depends on speed alone would be difficult to apply.|The survey was sent to transportation departments in cities of every size.|Responses were collected by mail and checked against public records.|Where the answers were unclear, staff contacted the department by telephone.|The drafters appear to have had motorized carts in mind when they chose this language.|Nothing in the text suggests that the list was meant to be complete.|Local practice has changed several times since the first program began.|The remaining arguments were not raised below, and we do not reach them.""".split("|")
FT = lambda n, z: ImageFont.truetype(f"C:/Windows/Fonts/{n}", z)
def shot(s):
    """A made-up screenshot of nearly a full source page."""
    im = Image.new("RGB", (1000, 1150), "#FFFEFB"); d = ImageDraw.Draw(im); f = FT("cambria.ttc", 27)
    d.rectangle([0, 0, 999, 1149], outline="#888", width=2); d.text((80, 40), s["head"], font=FT("cambriab.ttf", 24), fill="#555")
    r = random.Random(s["head"]); b = BANK[:]; r.shuffle(b); paras = [b[:4], b[4:6] + [s["quote"]] + b[6:8], b[8:13]]; y = 105
    for p in paras:
        x = 120
        for sen in p:
            for w in sen.split():
                L = d.textlength(w + " ", font=f)
                if x + L > 925: x, y = 80, y + 41
                if y > 1085: break
                if sen == s["quote"]: d.rectangle([x - 1, y - 2, x + L, y + 34], fill="#FFE97A")
                d.text((x, y), w, font=f, fill="#111"); x += L
        y += 58
    o = io.BytesIO(); im.save(o, "PNG"); o.seek(0); return o

# ---- Word helpers
C = RGBColor.from_string
def rich(p, s, size=None, color=None, bold=None):
    for t in re.split(r"(\*[^*]+\*|\^[^^]+\^)", s):
        if not t: continue
        r = p.add_run(t.strip("*^")); r.italic = t[0] == "*" or None; r.font.small_caps = t[0] == "^" or None; r.bold = bold
        if size: r.font.size = Pt(size)
        if color: r.font.color.rgb = C(color)
    return p
def el(tag, **k):
    x = OxmlElement(tag)
    for a, v in k.items(): x.set(qn("w:" + a), str(v))
    return x
def shade_p(p, fill): p._p.get_or_add_pPr().append(el("w:shd", val="clear", color="auto", fill=fill))
def shade_c(c, fill): c._tc.get_or_add_tcPr().append(el("w:shd", val="clear", color="auto", fill=fill))
def link(p, text, anchor, size=None, color="0563C1", sup=False):
    h = el("w:hyperlink", anchor=anchor); r = p.add_run(text); r.font.underline = True; r.font.color.rgb = C(color); r.font.superscript = sup or None
    if size: r.font.size = Pt(size)
    h.append(r._r); p._p.append(h)
_id = [100]
def mark(p, name): _id[0] += 1; p._p.insert(1 if p._p.pPr is not None else 0, el("w:bookmarkStart", id=_id[0], name=name)); p._p.append(el("w:bookmarkEnd", id=_id[0]))
def sp(p, a=0, b=3): p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(a), Pt(b); return p
def line(c, lab, s, size=11):
    p = sp(c.add_paragraph(), 3, 2); rich(p, lab + "  ", 9, "6B6B6B", True); return rich(p, s, size)
def doc(land=False, m=.7):
    d = Document(); s = d.sections[0]; s.page_width, s.page_height = (Inches(11), Inches(8.5)) if land else (Inches(8.5), Inches(11))
    if land: s.orientation = WD_ORIENT.LANDSCAPE
    s.left_margin = s.right_margin = s.top_margin = s.bottom_margin = Inches(m)
    n = d.styles["Normal"]; n.font.name = "Calibri"; n.font.size = Pt(11); n.paragraph_format.space_after = Pt(3)
    for h, z in (("Heading 1", 18), ("Heading 2", 14), ("Heading 3", 11)):
        x = d.styles[h]; x.font.size = Pt(z); x.font.color.rgb = C("222222"); f = x.element.rPr.rFonts
        for a in list(f.attrib): del f.attrib[a]
        f.set(qn("w:ascii"), "Calibri"); f.set(qn("w:hAnsi"), "Calibri"); x.paragraph_format.space_before = Pt(0); x.paragraph_format.space_after = Pt(4)
    return d
def head(d, e, brk=True, back=True):
    p = d.add_paragraph(style="Heading 2"); p.paragraph_format.page_break_before = brk; shade_p(p, ST[e["st"]][1])
    p.add_run(num(e)); r = p.add_run("   " + e["st"]); r.font.color.rgb = C(ST[e["st"]][0]); r = p.add_run("   " + e["who"]); r.bold = False
    if back: p.add_run("      "); link(p, "Index", "INDEX", 9)
    mark(p, key(e)); return p
def index(d, items, title=TITLE, sub="Sub doc, round 2. Click a footnote number to jump to it."):
    h = d.add_heading(title, 1); mark(h, "INDEX"); d.add_paragraph(sub)
    for who in dict.fromkeys(e["who"] for e in items):
        p = sp(d.add_paragraph(), 0, 1); p.add_run(who + ": ").bold = True
        for i, e in enumerate(x for x in items if x["who"] == who):
            if i: p.add_run(", ")
            link(p, str(e["n"] or f"old {e['old']}"), key(e))
    sp(d.add_paragraph(), 0, 0); W = (.6, .5, 1.05, 1.0, 2.35, 1.6); t = d.add_table(rows=1, cols=6); t.style = "Table Grid"; t.autofit = False
    for c, x in zip(t.rows[0].cells, ("FN", "Was", "Label", "Person", "Claim (ATL)", "What changed")): c.paragraphs[0].add_run(x).bold = True; shade_c(c, "E7E6E6")
    for e in items:
        c = t.add_row().cells; link(c[0].paragraphs[0], str(e["n"] or "–"), key(e)); c[1].text = str(e["old"] or "–"); c[3].text = e["who"]
        c[4].text = textwrap.shorten(e["atl"], 48, placeholder="…"); rich(c[5].paragraphs[0], e["why"]); rich(c[2].paragraphs[0], e["st"], None, ST[e["st"]][0], True); shade_c(c[2], ST[e["st"]][1])
    for r in t.rows:
        for c, w in zip(r.cells, W):
            c.width = Inches(w); sp(c.paragraphs[0], 1, 1)
            for q in c.paragraphs[0].runs: q.font.size = Pt(9.5)
def claim(c, e):
    line(c, "ATL", e["atl"], 12)
    if e["was"]: line(c, "Was", e["was"], 10.5).runs[-1].font.strike = True
    line(c, "BTL", "; ".join(s["cite"] for s in e["src"]) + ".")
def pic(c, s, w, new=True):
    p = c.add_paragraph() if new else c.paragraphs[0]
    if s["head"]: p.add_run().add_picture(shot(s), width=Inches(w))
    else: rich(p, "No proof yet. Paste the screenshot here.", 11, "A61C1C")
    return sp(p, 2, 2)
def pages(d, items, brk_first=True):
    for i, e in enumerate(items):
        head(d, e, brk_first or i > 0); claim(d, e); n = len(e["src"])
        for k, s in enumerate(e["src"]):
            h = d.add_paragraph(style="Heading 3"); sp(h, 8, 2); rich(h, f"Source {k+1} of {n}: " + s["cite"]); prev = e["src"][k-1] if k else None
            if k and prev["head"]:
                h.paragraph_format.page_break_before = bool(s["head"]) or None
                if s["head"]: rich(sp(d.add_paragraph(), 0, 3), f"FN {e['n']} claim: " + e["atl"], 10.5, "6B6B6B")
            pic(d, s, 5.5); line(d, "Notes", s["note"])
def save(d, n): d.save(os.path.join(OUT, n))

def one(): d = doc(); index(d, ALL); pages(d, ALL); save(d, "1-word-pages.docx")
def two():
    d = doc(True, .55); index(d, ALL)
    for e in ALL:
        head(d, e); n = len(e["src"]); t = d.add_table(rows=0, cols=2); t.style = "Table Grid"; t.autofit = False
        for k, s in enumerate(e["src"]):
            row = t.add_row(); row._tr.get_or_add_trPr().append(el("w:cantSplit")); l, r = row.cells; l.width, r.width = Inches(4.0), Inches(5.9)
            if k == 0: claim(l, e)
            else: line(l, f"FN {e['n']} ATL", e["atl"], 12)
            line(l, f"Source {k+1} of {n}", s["cite"]); line(l, "Notes", s["note"]); l._tc.remove(l.paragraphs[0]._p); pic(r, s, 5.6, False)
    save(d, "2-word-side-by-side.docx")
def three():
    d = doc(); index(d, ALL, sub="Sub doc, round 2. The article, with sourcing under each paragraph.")
    for pi, grp in enumerate((EN[:2], EN[2:4], EN[4:7])):
        p = d.add_paragraph(); p.paragraph_format.page_break_before = True; shade_p(p, "EEF3FA"); sp(p, 0, 8); p.paragraph_format.line_spacing = 1.3
        rich(p, f"¶ {pi+1}   ", 9, "6B6B6B", True)
        for e in grp: rich(p, e["atl"], 13); link(p, str(e["n"]), key(e), 13, ST[e["st"]][0], True); p.add_run(" ")
        for e in grp:
            head(d, e, False).paragraph_format.space_before = Pt(8)
            if e["was"]: line(d, "Was", e["was"], 10.5).runs[-1].font.strike = True
            for s in e["src"]: line(d, "Source", s["cite"]); pic(d, s, 4.6); line(d, "Notes", s["note"])
    h = d.add_heading("Deleted footnotes", 1); h.paragraph_format.page_break_before = True; head(d, DEL[0], False); line(d, "ATL", DEL[0]["atl"]); pic(d, DEL[0]["src"][0], 4.6)
    save(d, "3-word-annotated-article.docx")
def four():
    d = doc(); d.add_heading(TITLE + ": sourcing", 1); d.add_paragraph("Open this from the Excel index."); mark(d.paragraphs[0], "INDEX"); pages(d, ALL); save(d, "4b-word-sourcing.docx")
    wb = xlsxwriter.Workbook(os.path.join(OUT, "4a-excel-index.xlsx")); ws = wb.add_worksheet("Index"); base = dict(font_name="Calibri", font_size=11, text_wrap=True, valign="top", border=1, border_color="#D9D9D9", align="left")
    F = lambda **k: wb.add_format({**base, **k}); H, N, L = F(bold=True, bg_color="#E7E6E6"), F(), F(font_color="#0563C1", underline=1); cl = lambda s: re.sub(r"[*^]", "", s)
    cols = [("FN", 7), ("Was", 6), ("Label", 13), ("Person", 13), ("Progress", 13), ("ATL", 42), ("BTL", 55), ("What changed", 30)]
    for i, (h, w) in enumerate(cols): ws.set_column(i, i, w); ws.write(0, i, h, H)
    prog = ["Done", "To do", "Done", "Question", "To do", "Done", "To do", ""]
    for r, e in enumerate(ALL, 1):
        ws.write_url(r, 0, f"external:4b-word-sourcing.docx#{key(e)}", L, str(e["n"] or f"old {e['old']}")); ws.write(r, 1, e["old"] or "–", N); ws.write(r, 2, e["st"], F(bold=True, font_color="#" + ST[e["st"]][0], bg_color="#" + ST[e["st"]][1]))
        for k, v in enumerate((e["who"], prog[r-1], e["atl"], "; ".join(cl(s["cite"]) for s in e["src"]) + ".", cl(e["why"])), 3): ws.write(r, k, v, N)
    ws.data_validation(1, 4, len(ALL), 4, {"validate": "list", "source": ["To do", "Done", "Question"]}); ws.freeze_panes(1, 1); ws.autofilter(0, 0, len(ALL), len(cols) - 1); ws.set_landscape(); ws.fit_to_pages(1, 0); wb.close()
def five():
    for who in ("Person A", "Person B", "Unassigned"):
        d = doc(); it = [e for e in ALL if e["who"] == who]; index(d, it, f"{who}: {TITLE}", f"Sub doc, round 2. Only {who.lower() if who == 'Unassigned' else who + chr(39) + 's'} footnotes."); pages(d, it); save(d, f"5-{who.lower().replace(' ', '-')}.docx")
def six():
    im = Image.new("RGB", (2000, 1500), "white"); d = ImageDraw.Draw(im); b, n = FT("calibrib.ttf", 30), FT("calibri.ttf", 28); cl = lambda s: re.sub(r"[*^]", "", s)
    d.rectangle([0, 0, 2000, 70], fill="#7719AA"); d.text((24, 16), "OneNote mockup (picture only)", font=b, fill="white"); d.rectangle([0, 70, 300, 1500], fill="#F3EEF7"); d.rectangle([300, 70, 680, 1500], fill="#FAFAFA")
    for i, (t, c) in enumerate((("Index", "#888"), ("Person A", "#2F5597"), ("Person B", "#9A4A00"), ("Unassigned", "#1E6B34"), ("Deleted", "#A61C1C"))):
        y = 100 + 70 * i; d.rectangle([20, y, 32, y + 46], fill=c); d.text((50, y + 6), t, font=b if t == "Person B" else n, fill="#222")
    for i, t in enumerate(("FN 5 (was 4)  Changed", "FN 6 (was 5)  Minor", "FN 7  Unsure")):
        y = 100 + 70 * i
        if not i: d.rectangle([310, y - 8, 670, y + 50], fill="#E4D5EE")
        d.text((330, y), t, font=n, fill="#222")
    e = EN[4]; d.text((720, 100), "FN 5 (was 4)   Changed   Person B", font=FT("calibrib.ttf", 40), fill="#222"); y = 170
    for a, t in (("ATL", e["atl"]), ("BTL", "; ".join(cl(s["cite"]) for s in e["src"]) + ".")):
        d.text((720, y), a, font=b, fill="#777")
        for w in textwrap.wrap(t, 78): d.text((800, y), w, font=n, fill="#111"); y += 38
        y += 10
    for i, s in enumerate(e["src"]):
        x = 720 + 420 * i; d.text((x, y + 10), f"Source {i+1}", font=b, fill="#777")
        if s["head"]: p = Image.open(shot(s)).resize((400, 460)); im.paste(p, (x, y + 55))
        else: d.rectangle([x, y + 55, x + 400, y + 515], outline="#A61C1C", width=2); d.text((x + 60, y + 260), "Paste proof here", font=n, fill="#A61C1C")
    d.text((720, y + 540), "Notes: Nowhere Code is current through 2025", font=n, fill="#222"); im.save(os.path.join(OUT, "6-onenote-mockup.png"))
if __name__ == "__main__":
    for f in (one, two, three, four, five, six): f()
    print(sorted(os.listdir(OUT)))
