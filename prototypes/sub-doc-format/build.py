"""PROTOTYPE. Builds four sub doc formats from data.py into out/."""
import difflib, io, os, re
from PIL import Image, ImageDraw, ImageFont
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
import xlsxwriter
from data import *

HERE = os.path.dirname(os.path.abspath(__file__)); OUT = os.path.join(HERE, "out"); os.makedirs(OUT, exist_ok=True)
# status -> (label, text colour, light fill)
ST = {"unchanged": ("Unchanged", "595959", "F2F2F2"), "new": ("New", "1E6B34", "E2F2E6"), "changed": ("Changed", "9A4A00", "FDEBD8"),
      "minor": ("Minor", "5B5B00", "F7F5D7"), "renumbered": ("Renumbered", "2F5597", "E3EBF7"), "unsure": ("Unsure", "7B2C83", "F3E5F5"),
      "deleted": ("Deleted", "A61C1C", "FBE4E4")}
def num(e):
    if e["n"] is None: return f"Old FN {e['old']}"
    if e["old"] is None: return f"FN {e['n']}"
    return f"FN {e['n']}" if e["old"] == e["n"] else f"FN {e['n']} (was {e['old']})"
def moved(e): return f"{e['old'] or '–'} → {e['n'] or '–'}"
def text_changed(e): return e["status"] in ("changed", "minor", "unsure")

# ---- rich text
def runs(s):
    out = []
    for part in re.split(r"(\*[^*]+\*|\^[^^]+\^)", s):
        if part: out.append((part.strip("*^"), "i" if part[0] == "*" else "s" if part[0] == "^" else ""))
    return out
def words(s): return [(w, st) for t, st in runs(s) for w in re.findall(r"\s+|\w+|[^\w\s]", t)]
def redline(old, new):
    a, b, blocks = words(old), words(new), []
    ops = difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes()
    for x, (op, i, j, k, l) in enumerate(ops):
        # a lone space between two changes belongs to the change, so rewrites read as phrases
        same = op == "equal" and not (0 < x < len(ops) - 1 and all(t.isspace() for t, _ in b[k:l]))
        if blocks and blocks[-1][0] == same: blocks[-1][2], blocks[-1][4] = j, l
        else: blocks.append([same, i, j, k, l])
    out = []
    for same, i, j, k, l in blocks:
        if same: out += [(t, s, "") for t, s in b[k:l]]
        else: out += [(t, s, "del") for t, s in a[i:j]] + ([(" ", "", "")] if i < j and k < l else []) + [(t, s, "ins") for t, s in b[k:l]]
    return out
def side(old, new, keep):
    a, b = words(old), words(new); src = b if keep == "ins" else a; out = []
    for op, i, j, k, l in difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes():
        out += [(t, s, "" if op == "equal" else keep) for t, s in (src[k:l] if keep == "ins" else src[i:j])]
    return out
def plain(s): return [(t, st, "") for t, st in runs(s)]

# ---- fake screenshots
def shot(head, lines, hl):
    f = lambda n, z: ImageFont.truetype(f"C:/Windows/Fonts/{n}", z)
    im = Image.new("RGB", (1000, 130 + 46 * len(lines)), "white"); d = ImageDraw.Draw(im)
    d.rectangle([0, 0, 999, im.height - 1], outline="#999999", width=2)
    d.text((40, 24), head, font=f("cambriab.ttf", 24), fill="#555555"); body = f("cambriai.ttf", 34) if False else f("calibri.ttf", 34)
    for i, t in enumerate(lines):
        y = 84 + 46 * i
        if hl[0] <= i < hl[1]: d.rectangle([36, y, 48 + d.textlength(t, font=body), y + 42], fill="#FFF19A")
        d.text((42, y), t, font=body, fill="black")
    b = io.BytesIO(); im.save(b, "PNG"); b.seek(0); return b

# ---- Word helpers
def shade(cell, fill):
    p = cell._tc.get_or_add_tcPr(); s = OxmlElement("w:shd")
    for k, v in (("val", "clear"), ("color", "auto"), ("fill", fill)): s.set(qn("w:" + k), v)
    p.append(s)
def put(p, rich, size=None):
    for t, st, ch in rich:
        r = p.add_run(t); r.italic = st == "i" or None; r.font.small_caps = st == "s" or None
        if size: r.font.size = Pt(size)
        if ch == "del": r.font.strike = True; r.font.color.rgb = RGBColor.from_string("A61C1C")
        if ch == "ins": r.font.underline = True; r.font.color.rgb = RGBColor.from_string("1E6B34")
    return p
def label(c, t, note=""):
    p = c.add_paragraph(); r = p.add_run(t); r.bold = True; r.font.size = Pt(9); r.font.color.rgb = RGBColor.from_string("595959")
    if note: q = p.add_run("  " + note); q.font.size = Pt(9); q.font.color.rgb = RGBColor.from_string("7F7F7F")
    p.paragraph_format.space_before = Pt(8); p.paragraph_format.space_after = Pt(1); p.paragraph_format.keep_with_next = True; return p
def heading(c, e, d, level="Heading 2"):
    lab, col, fill = ST[e["status"]]; p = c.add_paragraph(style=d.styles[level])
    p.add_run(num(e)); r = p.add_run(f"   {lab}"); r.font.color.rgb = RGBColor.from_string(col)
    r = p.add_run(f"   {e['who']}"); r.bold = False; r.font.color.rgb = RGBColor.from_string("595959"); return p
def sourcing(c, e, w):
    label(c, "Sourcing", "" if e["src"] else "paste screenshots and notes here")
    for s in e["src"]:
        p = c.add_paragraph(); p.add_run().add_picture(shot(*s), width=Inches(w)); p.paragraph_format.space_after = Pt(4)
    if e["notes"]: c.add_paragraph("Notes: " + e["notes"])
    if not e["src"]: c.add_paragraph(); c.add_paragraph()
def fields(c, e, mode):
    """mode: stacked (now, then previous) or redline (one marked copy)"""
    if e["status"] == "unsure":
        p = c.add_paragraph(UNSURE); p.runs[0].font.color.rgb = RGBColor.from_string("7B2C83")
    if e["full"]: label(c, "Full sentence"); put(c.add_paragraph(), plain(e["full"]))
    for k, name in (("atl", "ATL"), ("btl", "BTL")):
        diff = text_changed(e) and e["old_" + k] != e[k]
        label(c, name, "changes marked" if diff and mode == "redline" else "")
        put(c.add_paragraph(), redline(e["old_" + k], e[k]) if diff and mode == "redline" else side(e["old_" + k], e[k], "ins") if diff else plain(e[k]))
        if diff and mode == "stacked":
            label(c, f"Previous {name}", "round 1"); put(c.add_paragraph(), side(e["old_" + k], e[k], "del"))
def report(d, widths):
    d.add_heading(TITLE, 1); d.add_paragraph("Sub doc, round 2 (from draft 2). Compared with round 1.")
    t = d.add_table(rows=1, cols=4); t.style = "Table Grid"; t.autofit = False
    for c, h in zip(t.rows[0].cells, ("Footnote", "Status", "Person", "What changed")): c.text = ""; c.paragraphs[0].add_run(h).bold = True; shade(c, "E7E6E6")
    order = ["new", "unsure", "changed", "minor", "renumbered", "deleted"]
    for e in sorted((x for x in ENTRIES + DELETED if x["status"] != "unchanged"), key=lambda x: order.index(x["status"])):
        c = t.add_row().cells; c[0].text = moved(e); c[2].text = e["who"]; c[3].text = e["why"]; c[1].text = ""
        r = c[1].paragraphs[0].add_run(ST[e["status"]][0]); r.bold = True; r.font.color.rgb = RGBColor.from_string(ST[e["status"]][1]); shade(c[1], ST[e["status"]][2])
    for r in t.rows:
        for c, w in zip(r.cells, widths): c.width = Inches(w); c.paragraphs[0].paragraph_format.space_after = Pt(2)
    d.add_paragraph().add_run("1 footnote is unchanged and isn't listed.").italic = True
def base(land=False):
    d = Document(); s = d.sections[0]
    if land: s.orientation = WD_ORIENT.LANDSCAPE; s.page_width, s.page_height = Inches(11), Inches(8.5)
    else: s.page_width, s.page_height = Inches(8.5), Inches(11)
    s.left_margin = s.right_margin = Inches(.8); s.top_margin = s.bottom_margin = Inches(.7)
    st = d.styles["Normal"]; st.font.name = "Calibri"; st.font.size = Pt(11); st.paragraph_format.space_after = Pt(4)
    for h, z in (("Heading 1", 18), ("Heading 2", 14)):
        x = d.styles[h]; x.font.name = "Calibri"; x.font.size = Pt(z); x.font.color.rgb = RGBColor(0x22, 0x22, 0x22); x.element.rPr.rFonts.set(qn("w:asciiTheme"), "") if False else None
        rf = x.element.rPr.rFonts
        for a in list(rf.attrib): del rf.attrib[a]
        rf.set(qn("w:ascii"), "Calibri"); rf.set(qn("w:hAnsi"), "Calibri")
    return d

def word_a():
    d = base(); report(d, (.9, 1.1, 1.2, 3.7))
    for e in ENTRIES + DELETED:
        if e["status"] == "deleted": h = d.add_heading("Deleted footnotes", 1); h.paragraph_format.page_break_before = True; heading(d, e, d)
        else: heading(d, e, d).paragraph_format.page_break_before = True
        fields(d, e, "stacked"); sourcing(d, e, 5)
    d.save(os.path.join(OUT, "A-word-pages.docx"))
def word_b():
    d = base(True); report(d, (1.1, 1.3, 1.5, 5.5))
    for i, e in enumerate(ENTRIES + DELETED):
        if e["status"] == "deleted": d.add_heading("Deleted footnotes", 1)
        # start a new page by hand where Word would strand a heading above its box
        h = heading(d, e, d); h.paragraph_format.page_break_before = e["n"] in (1, 4, 7)
        t = d.add_table(rows=1, cols=2); t.style = "Table Grid"; t.autofit = False; l, r = t.rows[0].cells
        for c, w in ((l, 4.5), (r, 4.9)): c.width = Inches(w)
        fields(l, e, "stacked"); sourcing(r, e, 4.6)
        for c in (l, r): c._tc.remove(c.paragraphs[0]._p)
        cp = OxmlElement("w:cantSplit"); t.rows[0]._tr.get_or_add_trPr().append(cp)
    d.save(os.path.join(OUT, "B-word-side-by-side.docx"))
def word_c():
    d = base(); report(d, (.9, 1.1, 1.2, 3.7))
    for i, e in enumerate(ENTRIES + DELETED):
        if e["status"] == "deleted": d.add_heading("Deleted footnotes", 1)
        h = heading(d, e, d); h.paragraph_format.page_break_before = i == 0; h.paragraph_format.space_before = Pt(16)
        pp = h._p.get_or_add_pPr(); s = OxmlElement("w:shd")
        for k, v in (("val", "clear"), ("color", "auto"), ("fill", ST[e["status"]][2])): s.set(qn("w:" + k), v)
        pp.append(s); fields(d, e, "redline"); sourcing(d, e, 3.6)
    d.save(os.path.join(OUT, "C-word-redline.docx"))

def excel_d():
    wb = xlsxwriter.Workbook(os.path.join(OUT, "D-excel-rows.xlsx")); F = lambda **k: wb.add_format({"font_name": "Calibri", "font_size": 11, **k})
    cell = dict(text_wrap=True, valign="top", border=1, border_color="#D9D9D9"); C = F(align="left", **cell); H = F(bold=True, bg_color="#E7E6E6", **cell)
    fm = {(s, c): F(**({"italic": True} if s == "i" else {}), **({"font_color": "#A61C1C", "font_strikeout": True} if c == "del" else {"font_color": "#1E6B34", "underline": 1} if c == "ins" else {})) for s in ("", "i", "s") for c in ("", "ins", "del")}
    def rich(ws, r, c, rs):
        merged = []
        for t, s, ch in rs:
            t = t.upper() if s == "s" else t   # Excel has no small caps
            if merged and merged[-1][1:] == (s, ch): merged[-1] = (merged[-1][0] + t, s, ch)
            else: merged.append((t, s, ch))
        if len(merged) == 1 and merged[0][1:] == ("", ""): ws.write(r, c, merged[0][0], C)
        elif len(merged) == 1: merged.append((" ", "", ""))
        if len(merged) > 1: ws.write_rich_string(r, c, *[x for t, s, ch in merged for x in (fm[s, ch], t)], C)
    stf = {k: F(bold=True, font_color="#" + v[1], bg_color="#" + v[2], **cell) for k, v in ST.items()}
    rep, ws = wb.add_worksheet("Changes"), wb.add_worksheet("Entries")
    rep.set_column(0, 2, 14); rep.set_column(3, 3, 55); rep.write(0, 0, TITLE + ": round 2 compared with round 1", F(bold=True, font_size=14)); rep.write_row(2, 0, ("Footnote", "Status", "Person", "What changed"), H)
    for i, e in enumerate(x for x in ENTRIES + DELETED if x["status"] != "unchanged"):
        rep.write(3 + i, 0, moved(e), C); rep.write(3 + i, 1, ST[e["status"]][0], stf[e["status"]]); rep.write(3 + i, 2, e["who"], C); rep.write(3 + i, 3, e["why"], C)
    cols = [("FN", 6), ("Was", 6), ("Status", 13), ("Person", 12), ("ATL", 32), ("BTL", 36), ("Previous ATL", 28), ("Previous BTL", 30), ("Full sentence", 30), ("Sourcing 1", 44), ("Sourcing 2", 44), ("Notes", 28)]
    for i, (h, w) in enumerate(cols): ws.set_column(i, i, w); ws.write(0, i, h, H)
    for r, e in enumerate(ENTRIES + DELETED, 1):
        ws.set_row(r, 118); ws.write(r, 0, e["n"] or "–", C); ws.write(r, 1, e["old"] or "–", C); ws.write(r, 2, ST[e["status"]][0], stf[e["status"]]); ws.write(r, 3, e["who"], C)
        for k, a, b in (("atl", 4, 6), ("btl", 5, 7)):
            diff = text_changed(e) and e["old_" + k] != e[k]
            rich(ws, r, a, side(e["old_" + k], e[k], "ins") if diff else plain(e[k])); rich(ws, r, b, side(e["old_" + k], e[k], "del")) if diff else ws.write(r, b, "", C)
        rich(ws, r, 8, plain(e["full"])) if e["full"] else ws.write(r, 8, "", C)
        for k in (0, 1):   # floats over the cell: in-cell pictures came out as #VALUE! when Excel exported the file
            ws.write(r, 9 + k, "", C)
            if k < len(e["src"]): ws.insert_image(r, 9 + k, f"s{r}{k}.png", {"image_data": shot(*e["src"][k]), "x_scale": .29, "y_scale": .29, "x_offset": 6, "y_offset": 6, "object_position": 1})
        ws.write(r, 11, UNSURE if e["status"] == "unsure" else e["notes"], C)
    ws.freeze_panes(1, 4); ws.autofilter(0, 0, len(ENTRIES + DELETED), len(cols) - 1)
    for s in (rep, ws): s.set_landscape(); s.fit_to_pages(1, 0); s.set_paper(8)
    ws.activate(); wb.close()

for f in (word_a, word_b, word_c, excel_d): f(); print("built", f.__name__)
