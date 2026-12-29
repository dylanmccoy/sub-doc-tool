"""PROTOTYPE. Compares an edited copy of the test sub doc with the original and says what survived.

    python check.py edited.docx [original.docx]

Needs only Python. Never changes either file. Tracked changes are read as if accepted."""
import hashlib, json, os, posixpath, re, sys, zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from datetime import datetime

HERE = os.path.dirname(os.path.abspath(__file__))
ORIGINAL = os.path.join(HERE, "..", "..", "tests", "fixtures", "test-sub-doc.docx")
W, W14, W15 = ("{%s}" % u for u in ("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "http://schemas.microsoft.com/office/word/2010/wordml", "http://schemas.microsoft.com/office/word/2012/wordml"))
CID, CEX = "{http://schemas.microsoft.com/office/word/2016/wordml/cid}", "{http://schemas.microsoft.com/office/word/2018/wordml/cex}"
R, A = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}", "{http://schemas.openxmlformats.org/drawingml/2006/main}"
MC, V = "{http://schemas.openxmlformats.org/markup-compatibility/2006}", "{urn:schemas-microsoft-com:vml}"
RECORD = "{urn:sub-doc-tool:record}record"
# Word swaps in its own prompt when a control is emptied and has none of its own.
PROMPTS = ("type a name", "pick a date", "Click or tap to enter a date.", "Click or tap here to enter text.", "Click here to enter a date.", "Click here to enter text.")
LABELS = r"(FN \d+ )?ATL  |Was  |BTL  |Source \d+ of \d+  |No proof yet"
REMOVED = {W + "del", W + "moveFrom", MC + "Fallback"}
clean = lambda s: re.sub(r"\s+", " ", s).strip()


def walk(e, stop=()):
    """Every element in reading order, without tracked deletions. Doesn't go inside the tags in stop."""
    for c in e:
        if c.tag in REMOVED or (c.tag == W + "tr" and c.find(f"{W}trPr/{W}del") is not None): continue
        yield c
        if c.tag not in stop: yield from walk(c, stop)


def words(e, stop=()):
    out = ""
    for c in walk(e, stop):
        out += (c.text or "") if c.tag == W + "t" else " " if c.tag in (W + "tab", W + "br") else "-" if c.tag == W + "noBreakHyphen" else ""
    return out


class SubDoc:
    def __init__(self, path):
        with zipfile.ZipFile(path) as z: self.files = {i.filename: z.read(i) for i in z.infolist()}
        self.main = self.target("", "officeDocument"); self.doc = self.xml(self.main); self.rels = self.links(self.main)
        self.read_records(); self.read_body(); self.read_comments()
        self.tracked = sum(1 for e in self.doc.iter() if e.tag in (W + "ins", W + "del", W + "moveFrom", W + "moveTo"))

    def xml(self, name): return ET.fromstring(self.files[name])
    def links(self, part):
        folder, name = posixpath.split(part); path = posixpath.join(folder, "_rels", name + ".rels")
        if path not in self.files: return {}
        return {r.get("Id"): (r.get("Type").rsplit("/", 1)[1], r.get("Target") if r.get("TargetMode") == "External" else posixpath.normpath(posixpath.join(folder, r.get("Target"))).lstrip("/") if not r.get("Target").startswith("/") else r.get("Target")[1:], r.get("TargetMode") == "External") for r in self.xml(path)}
    def target(self, part, kind): return next((t for k, t, _ in self.links(part).values() if k == kind), None)
    def related(self, kind):
        t = self.target(self.main, kind); return self.xml(t) if t in self.files else None

    def read_records(self):
        self.record, self.backup = None, None
        for name in self.files:
            if re.fullmatch(r"customXml/item\d+\.xml", name):
                root = self.xml(name)
                if root.tag == RECORD: self.record = root.text
        s = self.related("settings")
        for v in s.iter(W + "docVar") if s is not None else ():
            if v.get(W + "name") == "SubDocToolRecord": self.backup = v.get(W + "val")

    def pictures(self, e, stop=()):
        out = []
        for c in walk(e, stop):
            rid = c.get(R + "embed") or c.get(R + "link") if c.tag == A + "blip" else c.get(R + "id") if c.tag == V + "imagedata" else None
            if rid:
                _, target, external = self.rels.get(rid, (None, None, True)); data = None if external else self.files.get(target)
                out.append(hashlib.sha256(data).hexdigest()[:12] if data else f"not saved in the file ({target})")
        return out

    def read_body(self):
        self.rows, self.loose, self.entries, self.where, self.anchors = [], [], [], {}, {}
        entry = row = None; open_ranges = set()
        def visit(e, top):
            nonlocal entry, row
            for c in e:
                if c.tag in REMOVED or (c.tag == W + "tr" and c.find(f"{W}trPr/{W}del") is not None): continue
                mine = False
                if c.tag == W + "p" and top:
                    style = c.find(f"{W}pPr/{W}pStyle"); t = words(c); m = re.match(r"\s*((?:Old )?FN \d+)", t)
                    if style is not None and re.fullmatch(r"Heading\s*2", style.get(W + "val")) and m: entry = m.group(1); self.entries.append(entry)
                    elif entry and (clean(t) or self.pictures(c)): self.loose.append((entry, clean(t), self.pictures(c)))
                if c.tag == W + "tr" and top and entry: row = self.read_row(c, entry); self.rows.append(row); mine = True
                if c.tag == W + "commentRangeStart": open_ranges.add(c.get(W + "id")); self.where[c.get(W + "id")] = (entry, row); self.anchors[c.get(W + "id")] = ""
                elif c.tag == W + "commentRangeEnd": open_ranges.discard(c.get(W + "id"))
                elif c.tag == W + "commentReference": self.where.setdefault(c.get(W + "id"), (entry, row))
                elif c.tag == W + "t":
                    for i in open_ranges: self.anchors[i] += c.text or ""
                elif c.tag == A + "blip":
                    for i in open_ranges: self.anchors[i] += "[picture]"
                visit(c, top and c.tag != W + "tr")
                if mine: row = None
        visit(self.doc.find(W + "body"), True)

    def read_row(self, tr, entry):
        controls, bookmarks, notes, signs = [], [], [], []
        for c in walk(tr):
            tag = c.find(f"{W}sdtPr/{W}tag") if c.tag == W + "sdt" else None
            if tag is not None and (tag.get(W + "val") or "").startswith("sd:"): controls.append(tag.get(W + "val")[3:])
            if c.tag == W + "bookmarkStart" and c.get(W + "name", "").startswith("_sd_"): bookmarks.append(c.get(W + "name")[4:].replace("_", ".", 1))
        for c in walk(tr, (W + "tbl", W + "p")):
            if c.tag == W + "p" and not re.match(LABELS, words(c)):
                t = clean(re.sub(r"^\s*Notes\s*", "", words(c)))
                if t: notes.append(t)
            if c.tag == W + "tbl":
                for r in (x for x in walk(c, (W + "tr",)) if x.tag == W + "tr"):
                    cells = [x for x in walk(r, (W + "tc",)) if x.tag == W + "tc"]
                    if len(cells) < 4: notes.append("[table row] " + clean(words(r))); continue
                    if clean(words(cells[0])) == "Round": continue
                    signs.append(dict(round=clean(words(cells[0])), job=clean(words(cells[1])), who=self.value(cells[2])[0], **dict(zip(("date", "picked"), self.value(cells[3])))))
        return dict(entry=entry, controls=controls, bookmarks=bookmarks, notes=notes, signs=signs, pictures=self.pictures(tr), visible=[clean(words(c)) for c in walk(tr, (W + "tbl", W + "p")) if c.tag == W + "p" and re.match(LABELS, words(c)) and "No proof" not in words(c)])

    def value(self, cell):
        """What a person put in a name or date cell, and the date Word's picker remembers."""
        blank = any(c.tag == W + "sdt" and c.find(f"{W}sdtPr/{W}showingPlcHdr") is not None for c in walk(cell)); picked = ""
        for c in walk(cell):
            if c.tag == W + "sdt" and c.find(f"{W}sdtPr/{W}date") is not None: picked = (c.find(f"{W}sdtPr/{W}date").get(W + "fullDate") or "")[:10]
        if any(c.tag in (W + "fldSimple", W + "instrText") for c in walk(cell)): picked = "FIELD"
        t = clean(words(cell))
        for prompt in PROMPTS: t = clean(t.replace(prompt, ""))
        return ("" if blank and not t else t), picked

    def read_comments(self):
        self.comments = []; root = self.related("comments")
        if root is None: return
        ext, cids, cex = self.related("commentsExtended"), self.related("commentsIds"), self.related("commentsExtensible")
        state = {e.get(W15 + "paraId"): e for e in ext.iter(W15 + "commentEx")} if ext is not None else {}
        durable = {e.get(CID + "paraId"): e.get(CID + "durableId") for e in cids.iter(CID + "commentId")} if cids is not None else {}
        utc = {e.get(CEX + "durableId"): e.get(CEX + "dateUtc") for e in cex.iter(CEX + "commentExtensible")} if cex is not None else {}
        for c in root.iter(W + "comment"):
            ps = list(c.iter(W + "p")); para = ps[-1].get(W14 + "paraId") if ps else None; i = c.get(W + "id"); s = state.get(para); entry, row = self.where.get(i, (None, None))
            self.comments.append(dict(author=c.get(W + "author"), date=c.get(W + "date"), text=" / ".join(filter(None, (clean(words(p)) for p in ps))), para=para, durable=durable.get(para), utc=utc.get(durable.get(para)),
                 done=s is not None and s.get(W15 + "done") in ("1", "true"), parent=s.get(W15 + "paraIdParent") if s is not None else None, entry=entry, row=row, placed=i in self.where, anchor=clean(self.anchors.get(i, ""))))
        by = {c["para"]: c for c in self.comments}
        for c in self.comments: p = by.get(c["parent"]); c["replyTo"] = p["text"] if p else None


def read_date(sign):
    """How the real tool would have to read this date, and any doubt about it."""
    if sign["picked"] == "FIELD": return "a field that updates itself, so not a record of when it was done"
    if not sign["date"]: return "not done"
    formats = {"%b %d": 0, "%B %d": 0, "%m/%d": 0, "%d %b": 0, "%b %d, %Y": 1, "%B %d, %Y": 1, "%m/%d/%Y": 1, "%m/%d/%y": 1, "%Y-%m-%d": 1, "%b %d %Y": 1, "%B %d %Y": 1}
    for f, year in formats.items():
        try: d = datetime.strptime(sign["date"].replace("Sept ", "Sep ") + ("" if year else " 2024"), f if year else f + " %Y")
        except ValueError: continue
        if sign["picked"]:
            p = datetime.strptime(sign["picked"], "%Y-%m-%d")
            return f"{sign['picked']}" + ("" if year else " stored by Word; year not shown") if (p.month, p.day) == (d.month, d.day) and (not year or p.year == d.year) else f"TWO DATES: shows {sign['date']}, but Word has stored {sign['picked']}"
        return f"{d:%Y-%m-%d}" if year else "no year anywhere, only the text"
    return "CAN'T READ this as a date"


def compare(old, new):
    """Returns {area: [(status, message)]}. The first group in report() means lost; the second, an edit a person should recognize as theirs."""
    out = {a: [] for a in ("Record", "Markers", "Sourcing", "Comments")}; say = lambda area, status, message: out[area].append((status, message))
    same = lambda a, b: a is not None and b is not None and json.loads(a) == json.loads(b)
    for name, a, b in (("Hidden record", old.record, new.record), ("Backup copy of the record", old.backup, new.backup)):
        try: ok = same(a, b)
        except ValueError: ok = False
        say("Record", "OK" if ok else "MISSING" if b is None else "DAMAGED", name)

    label = {}  # source ID -> what a person would call it
    for r in old.rows:
        k = sum(x["entry"] == r["entry"] for x in old.rows[:old.rows.index(r)]) + 1; label[r["controls"][0]] = f"{r['entry']} source {k}"
    home = {p: s for r in old.rows for s in r["controls"] for p in r["pictures"]}; found = {}
    for kind, key in (("content control", "controls"), ("bookmark", "bookmarks")):
        seen = Counter(m for r in new.rows for m in r[key])
        for s, name in label.items():
            if seen[s] != 1: say("Markers", "MISSING" if not seen[s] else "DOUBLED", f"{name}: {kind}" + (f" found in {seen[s]} places" if seen[s] else ""))
        kept = sum(seen[s] == 1 for s in label); say("Markers", "OK" if kept == len(label) else "NOTE", f"{kept} of {len(label)} {kind} markers found exactly once")
    for i, r in enumerate(new.rows):
        marks = set(r["controls"]) | set(r["bookmarks"])
        if len(marks) > 1: say("Markers", "MIXED", f"One row in {r['entry']} has the markers of " + " and ".join(sorted(label.get(m, m) for m in marks)))
        copy = marks and any(len(found.get(m, [])) or any(x is not r and m in x["controls"] and m in x["bookmarks"] for x in new.rows) for m in marks) and not marks <= set(r["bookmarks"])
        if copy:
            say("Markers", "COPY", f"{r['entry']} has a copy of the row for {' and '.join(sorted(label.get(m, m) for m in marks))}, holding {len(r['pictures'])} picture(s), {len(r['signs'])} sign-off(s), notes \"{' / '.join(r['notes'])}\""); continue
        if marks and r["entry"] != label.get(min(marks), "").split(" source")[0]: say("Markers", "MOVED", f"{label.get(min(marks), min(marks))} is now under {r['entry']}")
        if not marks:
            holds = [f"{len(r['pictures'])} picture(s)"] * bool(r["pictures"]) + [f"notes \"{' / '.join(r['notes'])}\""] * bool(r["notes"]) + [f"{len(r['signs'])} sign-off(s)"] * bool(r["signs"])
            say("Markers", "NEW ROW", f"{r['entry']} has a row with no marker (row {sum(x['entry'] == r['entry'] for x in new.rows[:i + 1])} of that entry), holding " + (", ".join(holds) or "nothing"))
        for m in marks: found.setdefault(m, []).append(r)
    for e in Counter(old.entries) - Counter(new.entries): say("Markers", "MISSING", f"Heading of {e}")

    everywhere = Counter(p for r in new.rows for p in r["pictures"]) + Counter(p for _, _, ps in new.loose for p in ps)
    place = lambda p: next((" and ".join(sorted({label.get(m, m) for m in r["controls"] + r["bookmarks"]})) or f"an unmarked row in {r['entry']}" for r in new.rows if p in r["pictures"]), "outside any row")
    for r in old.rows:
        s = r["controls"][0]; name = label[s]; rows = found.get(s, [])
        for p in r["pictures"]:
            if any(p in x["pictures"] for x in rows):
                if everywhere[p] > 1: say("Sourcing", "DOUBLED", f"{name}: screenshot appears {everywhere[p]} times")
            elif everywhere[p]: say("Sourcing", "MOVED", f"{name}: screenshot is now in {place(p)}")
            else: say("Sourcing", "MISSING", f"{name}: screenshot" + (" (a new picture is there: it was replaced, or Word compressed it, so look)" if any(q not in home for x in rows for q in x["pictures"]) else f" (another row's screenshot is there now, so it was probably pasted over)" if any(x["pictures"] for x in rows) else ""))
        for p in (p for x in rows for p in x["pictures"]):
            if p.startswith("not saved"): say("Sourcing", "MISSING", f"{name}: a picture is {p}")
            elif p not in home: say("Sourcing", "ADDED", f"{name}: screenshot {p}")
        if not rows: say("Sourcing", "MISSING", f"{name}: no row can be tied to it, so its notes and sign-offs can't be either"); continue
        before, after = " / ".join(r["notes"]), " / ".join(n for x in rows for n in x["notes"])
        if before != after: say("Sourcing", "ADDED" if before in after else "MISSING" if not after else "CHANGED", f"{name}: notes" + (f" \"{before}\"" if before else "") + (f" -> \"{after}\"" if after else ""))
        now = [g for x in rows for g in x["signs"]]
        for g in r["signs"]:
            job = f"{name}: round {g['round']} {g['job']}"; hit = next((x for x in now if (x["round"], x["job"]) == (g["round"], g["job"])), None)
            if not hit: say("Sourcing", "MISSING", f"{job} sign-off ({g['who'] or 'no name'}, {g['date'] or 'no date'})"); continue
            now.remove(hit)
            for f, what in (("who", "name"), ("date", "date")):
                if g[f] != hit[f]: say("Sourcing", "MISSING" if not hit[f] else "ADDED" if not g[f] else "CHANGED", f"{job} {what}: \"{g[f]}\" -> \"{hit[f]}\"")
        for g in now: say("Sourcing", "ADDED", f"{name}: sign-off row (round {g['round'] or '?'}, {g['job'] or '?'}, {g['who'] or 'no name'}, {g['date'] or 'no date'})")
        if r["visible"] != [v for x in rows for v in x["visible"]]: say("Sourcing", "NOTE", f"{name}: ATL, BTL or citation text was edited. Harmless: the tool compares the hidden record.")
    for e, t, ps in new.loose:
        if (e, t, ps) not in old.loose: say("Sourcing", "LOOSE", f"Under {e} but outside any row: " + (f"\"{t}\" " if t else "") + (f"{len(ps)} picture(s)" if ps else ""))
    kept = sum(p in everywhere for p in home); say("Sourcing", "OK" if kept == len(home) else "NOTE", f"{kept} of {len(home)} original screenshots still in the file, unaltered")

    left = list(new.comments); pairs = []
    tests = (lambda a, b: all(a[k] == b[k] for k in ("text", "author", "date", "entry")), lambda a, b: a["durable"] and a["durable"] == b["durable"], lambda a, b: a["para"] and a["para"] == b["para"], lambda a, b: a["text"] == b["text"] and a["entry"] == b["entry"], lambda a, b: a["text"] == b["text"] and a["author"] == b["author"])
    todo = list(old.comments)
    for test in tests:
        for a in list(todo):
            b = next((b for b in left if test(a, b)), None)
            if b: pairs.append((a, b)); todo.remove(a); left.remove(b)
    call = lambda c: f"{c['entry'] or 'no entry'}: {'reply' if c['parent'] else 'comment'} by {c['author']}, \"{c['text'][:60]}\""
    for a in todo: say("Comments", "MISSING", call(a))
    for a, b in pairs:
        for k, what in (("author", "author"), ("date", "date"), ("text", "text"), ("entry", "entry"), ("anchor", "commented words")):
            if a[k] != b[k]: say("Comments", "MISSING" if k in ("author", "date") and not b[k] else "CHANGED", f"{call(a)}: {what} \"{a[k]}\" -> \"{b[k]}\"")
        if a["utc"] and b["utc"] and a["utc"] != b["utc"]: say("Comments", "CHANGED", f"{call(a)}: exact time {a['utc']} -> {b['utc']}")
        if a["replyTo"] != b["replyTo"]: say("Comments", "MISSING", f"{call(a)}: no longer a reply to \"{a['replyTo']}\"" if a["replyTo"] else f"{call(a)}: is now a reply to \"{b['replyTo']}\"")
        if a["done"] != b["done"] and not a["parent"]: say("Comments", "CHANGED", f"{call(a)}: was {'resolved' if a['done'] else 'open'}, now {'resolved' if b['done'] else 'open'}")
        if not b["placed"]: say("Comments", "MISSING", f"{call(a)}: no longer attached to any text")
    for b in left: say("Comments", "ADDED", call(b) + (f", replying to \"{b['replyTo'][:40]}\"" if b["replyTo"] else ""))
    say("Comments", "OK" if len(pairs) == len(old.comments) else "NOTE", f"{len(pairs)} of {len(old.comments)} original comments and replies found")
    for k, what in (("durable", "durable IDs"), ("para", "paragraph IDs"), ("utc", "exact (UTC) time")): say("Comments", "NOTE", f"{sum(a[k] == b[k] for a, b in pairs)} of {len(pairs)} kept their {what} (for the design; not a loss)")
    return out, label


def report(old, new, name):
    out, label = compare(old, new); lost = ("MISSING", "DAMAGED", "DOUBLED", "MIXED"); look = ("CHANGED", "MOVED", "ADDED", "NEW ROW", "COPY", "LOOSE"); bad = False
    print(f"Checking {name}\n")
    for area, lines in out.items():
        broken = sum(s in lost for s, _ in lines); edits = sum(s in look for s, _ in lines); bad |= broken > 0
        print(f"{area.upper()}: " + ("INTACT" if not broken else f"NOT INTACT, {broken} problem(s)") + (f", {edits} edit(s) to compare with what you did" if edits else ""))
        for s, m in sorted(lines, key=lambda x: (x[0] not in lost, x[0] not in look)): print(f"  {s:<9} {m}")
        print()
    print("EVERY NAME AND DATE\n  Sign-offs")
    for r in new.rows:
        marks = sorted(set(r["controls"] + r["bookmarks"]))
        for g in r["signs"]: print(f"  {' + '.join(label.get(m, m) for m in marks) or r['entry'] + ' (no marker)':<18} round {g['round'] or '?'} {g['job'] or '?':<3} {g['who'] or '(no name)':<22} {g['date'] or '(no date)':<14} {read_date(g)}{'; DATE WITHOUT A NAME' if g['date'] and not g['who'] else ''}")
    print("  Comments")
    for c in new.comments: print(f"  {c['entry'] or '(no entry)':<8} {'  reply  ' if c['parent'] else 'comment  '} {c['author'] or '(no author)':<16} {(c['date'] or '(no date)').replace('T', ' ')[:16]}  {'resolved' if c['done'] else 'open    '}  {c['text'][:70]}")
    if new.tracked: print(f"\nThere are tracked changes. They were read as if accepted.")
    edits = any(x in look for l in out.values() for x, _ in l)
    print("\nRESULT: " + ("NOT INTACT. Something is missing, damaged or doubled: see the lines marked " + ", ".join(sorted({x for l in out.values() for x, _ in l if x in lost})) + ". If you did that on purpose, that's fine; if not, it was lost."
          if bad else "nothing is missing. Check that you made every edit listed above." if edits else "everything survived, with no edits."))
    return bad


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    if len(sys.argv) < 2: sys.exit(__doc__)
    try: files = [SubDoc(p) for p in (sys.argv[2] if len(sys.argv) > 2 else ORIGINAL, sys.argv[1])]
    except (zipfile.BadZipFile, KeyError, ET.ParseError, OSError) as e: sys.exit(f"Can't read that as a Word file (.docx): {e}")
    sys.exit(report(*files, os.path.basename(sys.argv[1])))
