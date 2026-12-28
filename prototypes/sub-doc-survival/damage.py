"""PROTOTYPE. Damages copies of the test sub doc on purpose, to show that check.py names what is missing."""
import contextlib, io, os, re, sys, tempfile, zipfile
from check import ORIGINAL, SubDoc, report

DOC, SET, COM, EXT = "word/document.xml", "word/settings.xml", "word/comments.xml", "word/commentsExtended.xml"
CASES = [  # (what was damaged, part, pattern, replacement, words the report must contain)
    ("hidden record removed", "customXml/item2.xml", "(?s).*", None, "MISSING   Hidden record"),
    ("one letter changed in the record", "customXml/item2.xml", "Permit fees", "Permit feez", "DAMAGED   Hidden record"),
    ("backup copy removed", SET, "<w:docVars>.*</w:docVars>", "", "MISSING   Backup copy"),
    ("content control marker removed", DOC, '<w:tag w:val="sd:f3.s1"/>', "", "MISSING   FN 4 source 1: content control"),
    ("bookmark marker removed", DOC, 'w:name="_sd_f3_s1"', 'w:name="x"', "MISSING   FN 4 source 1: bookmark"),
    ("screenshot file replaced", "word/media/image2.png", "(?s).*", "not the same", "MISSING   FN 3 source 1: screenshot"),
    ("note removed", DOC, "Source says twelve states", "", 'MISSING   FN 4 source 1: notes "Source says twelve states"'),
    ("name removed", DOC, '(?s)(w:name="FN_4".*?)Person C', r"\1", 'MISSING   FN 4 source 1: round 2 CC name: "Person C" -> ""'),
    ("date removed", DOC, "Oct 6", "", 'MISSING   FN 1 source 1: round 1 CC date: "Oct 6" -> ""'),
    ("unreadable date", DOC, "Oct 9", "soon", "CAN'T READ"),
    ("a reply removed", COM, '<w:comment w:id="1".*?</w:comment>', "", 'MISSING   FN 1: reply by Person B, "The survey says 41 of 60."'),
    ("reply cut loose from its thread", EXT, ' w15:paraIdParent="5A000000"', "", "no longer a reply to"),
    ("resolved status dropped", EXT, 'w15:done="1"', 'w15:done="0"', "was resolved, now open"),
    ("comment author replaced", COM, 'w:author="Zo[^"]*"', 'w:author="Author"', '-> "Author"'),
    ("comment date removed", COM, ' w:date="2026-10-06T23:50:00Z"', "", "MISSING   FN 5: comment by Person D"),
    ("all comments removed", COM, "<w:comment .*</w:comment>", "", "0 of 12 original comments"),
]
sys.stdout.reconfigure(encoding="utf-8"); old = SubDoc(ORIGINAL); failed = 0
with tempfile.TemporaryDirectory() as folder:
    for what, part, find, put, expect in CASES:
        path = os.path.join(folder, "damaged.docx")
        with zipfile.ZipFile(ORIGINAL) as a, zipfile.ZipFile(path, "w") as b:
            for i in a.infolist():
                data = a.read(i)
                if i.filename == part:
                    if put is None: continue
                    if find == "(?s).*": data = put.encode()
                    else:
                        new, n = re.subn(find, lambda m: m.expand(put), data.decode("utf-8"), count=1); assert n, what; data = new.encode("utf-8")
                b.writestr(i.filename, data)
        out = io.StringIO()
        with contextlib.redirect_stdout(out): report(old, SubDoc(path), "damaged.docx")
        ok = expect in out.getvalue(); failed += not ok; print("named " if ok else "MISSED", what)
        if not ok: print(out.getvalue()[:1500])
sys.exit(failed > 0)
