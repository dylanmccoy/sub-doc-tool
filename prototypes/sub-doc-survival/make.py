"""PROTOTYPE. Runs sub-doc-format-v3 unchanged, then adds what the design needs to survive in Word:
the hidden record, a hidden marker in every source row, and comments with replies and resolved status."""
import contextlib, copy, importlib.util, io, json, os, re, sys, tempfile, zipfile
from xml.sax.saxutils import escape, quoteattr
from lxml import etree

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = sys.argv[1] if len(sys.argv) > 1 else os.path.join(HERE, "..", "..", "tests", "fixtures", "test-sub-doc.docx")
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W14 = "http://schemas.microsoft.com/office/word/2010/wordml"
W15 = "http://schemas.microsoft.com/office/word/2012/wordml"
CID = "http://schemas.microsoft.com/office/word/2016/wordml/cid"
CEX = "http://schemas.microsoft.com/office/word/2018/wordml/cex"
LOCK = sys.argv[2] if len(sys.argv) > 2 else "none"  # or sdtLocked or sdtContentLocked; both stop people adding, splitting or deleting rows
RECORD = "urn:sub-doc-tool:record"
q = lambda name, ns=W: f"{{{ns}}}{name}"


def build_v3():
    path = os.path.join(HERE, "..", "sub-doc-format-v3", "build.py")
    with tempfile.TemporaryDirectory() as out, contextlib.redirect_stdout(io.StringIO()):
        old, sys.argv = sys.argv, [path, out]
        spec = importlib.util.spec_from_file_location("v3", path); v3 = importlib.util.module_from_spec(spec); spec.loader.exec_module(v3)
        sys.argv = old
        with zipfile.ZipFile(os.path.join(out, "sub-doc-side-by-side.docx")) as z:
            return v3, {i.filename: z.read(i) for i in z.infolist()}


v3, files = build_v3()
# The declarations go in as text because lxml can't add a namespace to an existing root.
xml = files["word/document.xml"].decode("utf-8")
root_tag = re.search(r"<w:document [^>]*>", xml).group(0)
new_tag = root_tag if "xmlns:w15=" in root_tag else root_tag[:-1] + f' xmlns:w15="{W15}">'
ignorable = re.search(r'mc:Ignorable="([^"]*)"', new_tag).group(1)
new_tag = new_tag.replace(f'mc:Ignorable="{ignorable}"', f'mc:Ignorable="{" ".join(dict.fromkeys(ignorable.split() + ["w14", "w15"]))}"')
doc = etree.fromstring(xml.replace(root_tag, new_tag, 1).encode("utf-8"))
body = doc.find(q("body"))
text = lambda e: "".join(t.text or "" for t in e.iter(q("t")))


def el(xml_text):
    return etree.fromstring(f'<x xmlns:w="{W}" xmlns:w14="{W14}" xmlns:w15="{W15}">{xml_text}</x>')[0]


# ---- Permanent IDs. They come from the round 1 number, so they differ from today's number on purpose.
ids, spare = {}, 8
for e in v3.ALL:
    ids[v3.key(e)] = f"f{e['old'] or spare}"; spare += not e["old"]

# ---- Entries: heading followed by a table with one row per source
entries, now = {}, None
for node in body:
    if node.tag == q("p"):
        mark = node.find(q("bookmarkStart")); now = mark.get(q("name")) if mark is not None and mark.get(q("name")) in ids else None
        if now: entries[now] = {"heading": node}
    elif node.tag == q("tbl") and now: entries[now]["rows"] = node.findall(q("tr"))
assert list(entries) == list(ids)

# ---- Comments. (entry, field, words or None for the picture, resolved, article?, [(author, local date, UTC date, paragraphs)...])
shared = [("Person C", "2026-10-03T09:15:00Z", "2026-10-03T13:15:00Z", ["Do we want one source for both halves of this sentence?"]),
          ("Person D", "2026-10-03T11:40:00Z", "2026-10-03T15:40:00Z", ["Two is fine."])]
COMMENTS = [
    ("FN_1", "ATL", "many cities", False, True, [
        ("Person A", "2026-10-02T14:05:00Z", "2026-10-02T18:05:00Z", ["Do we have a number for this?"]),
        ("Person B", "2026-10-02T15:30:00Z", "2026-10-02T19:30:00Z", ["The survey says 41 of 60."]),
        ("Person A", "2026-10-04T08:00:00Z", "2026-10-04T12:00:00Z", ["Good. Leaving the text as it is."])]),
    ("FN_3", "ATL", "Some courts", False, True, shared),
    ("FN_3", "PICTURE", None, False, False, [("Person B", "2026-10-09T16:20:00Z", "2026-10-09T20:20:00Z", ["The page number is cut off in this screenshot."])]),
    ("FN_4", "ATL", "most states", False, True, shared),
    ("FN_4", "ATL", "pedestrians", True, True, [
        ("Person C", "2026-10-05T10:00:00Z", "2026-10-05T14:00:00Z", ["Is \u201cpedestrians\u201d the word the statutes use?"]),
        ("Person D", "2026-10-05T10:45:00Z", "2026-10-05T14:45:00Z", ["Yes, in all twelve."])]),
    ("FN_5", "BTL", "Test v. Mock, 3 Fict. Rep. 7", True, True, [("Person D", "2026-10-06T23:50:00Z", "2026-10-07T03:50:00Z", ["Added after the second read."])]),
    ("FN_7", "ATL", "more contentious than fees", False, True, [
        ("Zo\u00eb \u00d1and\u00fa-O\u2019Test", "2026-10-07T13:00:00Z", "2026-10-07T17:00:00Z", ["This reads as an opinion.", "Second paragraph: see \u00a7 21 & \u201cfees\u201d <again>."])]),
]


def anchor(entry, field, words):
    """Returns the first and last run holding the words, splitting runs so they hold nothing else."""
    row = entries[entry]["rows"][0]
    if field == "PICTURE":
        run = next(row.iter(q("drawing"))).getparent(); return run, run
    par = next(p for p in row.iter(q("p")) if text(p).startswith(field + "  "))
    start = text(par).index(words); end = start + len(words); at, hit = 0, []
    for run in list(par.iter(q("r"))):
        t = run.find(q("t"))
        if t is None: continue
        s = t.text; a, b = max(start - at, 0), min(end - at, len(s)); at += len(s)
        if a >= b: continue
        for piece, where in ((s[:a], "before"), (s[b:], "after")):
            if piece:
                extra = copy.deepcopy(run); extra.find(q("t")).text = piece; extra.find(q("t")).set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                run.addprevious(extra) if where == "before" else run.addnext(extra)
        t.text = s[a:b]; t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve"); hit.append(run)
    return hit[0], hit[-1]


comments, extended, cids, cex, saved = [], [], [], [], []
n = 0
for entry, field, words, done, article, thread in COMMENTS:
    first, last = anchor(entry, field, words); parent = None; tail = last
    for author, date, utc, paragraphs in thread:
        first.addprevious(el(f'<w:commentRangeStart w:id="{n}"/>'))
        for x in (el(f'<w:commentRangeEnd w:id="{n}"/>'), el(f'<w:r><w:commentReference w:id="{n}"/></w:r>')): tail.addnext(x); tail = x
        para = [f"{0x5A000000 + n * 16 + i:08X}" for i in range(len(paragraphs))]; durable = f"{0x2B000000 + n:08X}"
        ps = "".join(f'<w:p w14:paraId="{p}" w14:textId="77777777"><w:r><w:t xml:space="preserve">{escape(t)}</w:t></w:r></w:p>' for p, t in zip(para, paragraphs))
        comments.append(f'<w:comment w:id="{n}" w:author={quoteattr(author)} w:date="{date}" w:initials="{"".join(x[0] for x in author.split())}">{ps}</w:comment>')
        # Word ties replies and resolved status to a comment's last paragraph.
        extended.append(f'<w15:commentEx w15:paraId="{para[-1]}"' + (f' w15:paraIdParent="{parent}"' if parent else "") + f' w15:done="{int(done)}"/>')
        cids.append(f'<w16cid:commentId w16cid:paraId="{para[-1]}" w16cid:durableId="{durable}"/>')
        cex.append(f'<w16cex:commentExtensible w16cex:durableId="{durable}" w16cex:dateUtc="{utc}"/>')
        if article: saved.append(dict(footnote=ids[entry], durableId=durable, paraId=para[-1], author=author, date=date))
        parent = parent or para[-1]; n += 1

# ---- Source rows: two kinds of hidden marker, and name and date controls that know when they are blank
number = [9000]
def control(props, runs, blank=False):
    number[0] += 1
    s = el(f'<w:sdt><w:sdtPr>{props[0]}<w:id w:val="{number[0]}"/>{props[1]}{"<w:showingPlcHdr/>" if blank else ""}{props[2]}</w:sdtPr><w:sdtContent/></w:sdt>')
    runs[0].addprevious(s)
    for r in runs: s[-1].append(r)


skeleton = []
for e in v3.ALL:
    fid = ids[v3.key(e)]; sources = []
    for k, row in enumerate(entries[v3.key(e)]["rows"]):
        sid = f"{fid}.s{k + 1}"; cell = row.find(q("tc"))
        label = next(p for p in cell.findall(q("p")) if text(p).startswith("Source ")); run = label.find(q("r"))
        control((f'<w:tag w:val="sd:{sid}"/>', f'<w:lock w:val="{LOCK}"/>' if LOCK != "none" else "", '<w15:appearance w15:val="hidden"/><w:text/>'), [run])
        b = 7000 + len(skeleton) * 10 + k; label.find(q("sdt")).addprevious(el(f'<w:bookmarkStart w:id="{b}" w:name="_sd_{sid.replace(".", "_")}"/>')); label.append(el(f'<w:bookmarkEnd w:id="{b}"/>'))
        jobs = []
        for tr, (rnd, job, who, done) in zip(cell.find(q("tbl")).findall(q("tr"))[1:], v3.SIGN[e["n"], k]):
            name, date = tr.findall(q("tc"))[2:4]
            control(("", "", '<w15:appearance w15:val="hidden"/><w:text/>'), [name.find(q("p")).find(q("r"))], not who)
            sdt = next(date.iter(q("sdt")))
            if not done: sdt[0].find(q("id")).addnext(el("<w:showingPlcHdr/>"))
            elif job == "CC": sdt[0].find(q("date")).set(q("fullDate"), "2026-10-06T00:00:00Z")  # picked; the QC dates look typed
            jobs.append(dict(round=rnd, job=job, assigned=who or None))
        src = e["src"][k]; sources.append(dict(id=sid, citation=src["cite"], signOffs=jobs))
    skeleton.append(dict(id=fid, number=e["n"], previousNumber=e["old"], label=e["st"], atl=e["atl"], btl="; ".join(s["cite"] for s in e["src"]) + ".", sources=sources))
record = json.dumps(dict(format=1, toolVersion="prototype", round=2, settings=dict(fullSentence=False, customFields=[]), footnotes=skeleton, articleComments=saved), ensure_ascii=False, indent=1)

# ---- Package parts
files["word/document.xml"] = etree.tostring(doc, xml_declaration=True, encoding="UTF-8", standalone=True)
head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'; ns = f'xmlns:w="{W}" xmlns:w14="{W14}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14"'
TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml."; OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
people = "".join(f'<w15:person w15:author={quoteattr(a)}><w15:presenceInfo w15:providerId="None" w15:userId={quoteattr(a)}/></w15:person>' for a in dict.fromkeys(c[0] for t in COMMENTS for c in t[5]))
parts = [
    ("word/comments.xml", f'<w:comments {ns}>{"".join(comments)}</w:comments>', TYPE + "comments+xml", OFFICE + "comments"),
    ("word/commentsExtended.xml", f'<w15:commentsEx xmlns:w15="{W15}">{"".join(extended)}</w15:commentsEx>', TYPE + "commentsExtended+xml", "http://schemas.microsoft.com/office/2011/relationships/commentsExtended"),
    ("word/commentsIds.xml", f'<w16cid:commentsIds xmlns:w16cid="{CID}">{"".join(cids)}</w16cid:commentsIds>', TYPE + "commentsIds+xml", "http://schemas.microsoft.com/office/2016/09/relationships/commentsIds"),
    ("word/commentsExtensible.xml", f'<w16cex:commentsExtensible xmlns:w16cex="{CEX}">{"".join(cex)}</w16cex:commentsExtensible>', TYPE + "commentsExtensible+xml", "http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible"),
    ("word/people.xml", f'<w15:people xmlns:w15="{W15}">{people}</w15:people>', TYPE + "people+xml", "http://schemas.microsoft.com/office/2011/relationships/people"),
    ("customXml/item2.xml", f'<record xmlns="{RECORD}">{escape(record)}</record>', None, OFFICE + "customXml"),
    ("customXml/itemProps2.xml", f'<ds:datastoreItem ds:itemID="{{6F1B7C52-3D0A-4E5B-9C55-0A4D5E1F2B34}}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="{RECORD}"/></ds:schemaRefs></ds:datastoreItem>', "application/vnd.openxmlformats-officedocument.customXmlProperties+xml", None),
    ("customXml/_rels/item2.xml.rels", f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{OFFICE}customXmlProps" Target="itemProps2.xml"/></Relationships>', None, None),
]
types, rels = "", ""
for i, (name, content, ctype, rel) in enumerate(parts):
    files[name] = (head + content).encode("utf-8")
    if ctype: types += f'<Override PartName="/{name}" ContentType="{ctype}"/>'
    if rel: rels += f'<Relationship Id="rIdS{i}" Type="{rel}" Target="{name[5:] if name.startswith("word/") else "../" + name}"/>'
def patch(name, old, new):
    s = files[name].decode("utf-8"); assert s.count(old) == 1, (name, old); files[name] = s.replace(old, new).encode("utf-8")
patch("[Content_Types].xml", "</Types>", types + "</Types>"); patch("word/_rels/document.xml.rels", "</Relationships>", rels + "</Relationships>")
# A second copy of the record, as a Word document variable, in case SharePoint drops the first.
settings = files["word/settings.xml"].decode("utf-8")
settings = re.sub(r'(<w:compatSetting w:name="compatibilityMode"[^>]*w:val=")\d+', r"\g<1>15", settings); assert 'w:val="15"' in settings
assert settings.count("</w:compat>") == 1
line = quoteattr(json.dumps(json.loads(record), ensure_ascii=False, separators=(",", ":")), {'"': "&quot;"})
files["word/settings.xml"] = settings.replace("</w:compat>", f'</w:compat><w:docVars><w:docVar w:name="SubDocToolRecord" w:val={line}/></w:docVars>').encode("utf-8")

os.makedirs(os.path.dirname(os.path.abspath(OUT)), exist_ok=True)
with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as z:
    for name, data in files.items(): z.writestr(zipfile.ZipInfo(name, (2026, 1, 1, 0, 0, 0)), data, zipfile.ZIP_DEFLATED)
print(f"Built {os.path.normpath(OUT)}: {len(skeleton)} entries, {sum(len(f['sources']) for f in skeleton)} source rows, {n} comments and replies, {len(record)} character record")
