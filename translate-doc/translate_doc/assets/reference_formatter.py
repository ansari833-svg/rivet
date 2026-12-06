# Reference formatter: a worked example, NOT a drop-in tool.
#
# This is the script that produced the finished edition of al-Judayʿ,
# "Ijtihad: Its Function and Reality", from a translate-doc output file whose
# footnotes were inline "(1) …" runs and whose page markers were literal
# [[page N]]. It is mounted into the formatting agent's sandbox so the agent
# can see techniques that worked:
#   - page-by-page splitting on page markers
#   - stripping the running header and printed page numbers at each page top
#   - promoting each section title's first occurrence to a heading and
#     deleting its repeats at later page tops
#   - matching inline footnote references to page-end definitions, carrying
#     unmatched references across page breaks
#   - sentence-based paragraphing that protects abbreviations
#   - markdown escaping, then a pandoc build with a reference doc
#
# BOOK-SPECIFIC PARTS (do not reuse blindly): the TITLES list, the running
# header pattern (HDR), the basmala start marker, and the junk patterns were
# written for that one book. Derive the equivalents from the book you are
# formatting, especially from its own table of contents.
#
# Usage in its original setting:
#   python reference_formatter.py input.docx out.md
#   pandoc out.md -o book.docx --reference-doc=ref.docx

import re, statistics, sys
from docx import Document

SRC = sys.argv[1] if len(sys.argv) > 1 else "ij2.docx"
OUT = sys.argv[2] if len(sys.argv) > 2 else "ij2_clean.md"

doc = Document(SRC)
paras = [p.text for p in doc.paragraphs]
text = " ".join(t for t in paras[2:] if t.strip())

# ---------- global cleanup ----------
text = text.replace('<br>', ' ')
text = re.sub(r'</?\s*sup\s*>', '', text, flags=re.I)
text = re.sub(r'[\u3000-\u9fff\uac00-\ud7ff\u3040-\u30ff《》\U0001F5D6🗖]', '', text)
m = re.search(r'In the Name of Allah, the Most Gracious, the Most Merciful', text)
text = text[m.start():]
toc = text.find('Page Subject Introduction')
if toc > 0:
    text = text[:toc]
text = re.sub(r'\[\s*\*\s*\]', '\x01', text)
text = re.sub(r'\*\s*\*\s*\*', ' ', text)
text = re.sub(r'\*([^*\x01]{2,150}?)\*', '\x06\\1\x07', text)
text = re.sub(r'\[Note:[^\]]*duplicate[^\]]*\]', '', text)
text = re.sub(r'(?:﴿\s*the Appropriate\s*)+', '', text)
text = re.sub(r'﴿\s*﴿', '', text)
text = re.sub(r'\s+', ' ', text)

# ---------- running header (book title) ----------
HDR = re.compile(r'\b[\dv\u0660-\u0669]{0,3}\s*Ijtih[aā]d[:,]\s+(?:(?:Its|The|the|Function,?|and)\s*(?:\x01\s*)?){1,4}(?:Reality|Obstacles|Impediments)\b(?:\s+and\s+Obstacles)?(?:\s*\x01)?(?:\s+[\dv\u0660-\u0669\u06f0-\u06f9]{1,3}\b)?', re.I)

# ---------- chapter structure (from the book's table of contents) ----------
TITLES = [
 (1, 'The History of Ijtihad', r'The History of Ijtihad'),
 (1, 'The Renewal of Ijtihad', r'The Renewal of Ijtih[aā]d(?: \[independent legal reasoning\])?'),
 (1, 'Conclusion: On Five Issues Connected to the Activation of Ijtihad', r'Conclusion On Five Issues Connected to the Activation of Ijtihad'),
 (1, 'List of References', r'List of References'),
 (2, 'What Is Ijtihad?', r'What is Ijtih[aā]d\?'),
 (2, 'The Relationship Between Ijtihād and Qiyās', r'The Relationship Between Ijtih[aā]d and Qiy[aā]s(?: \[Analogy\]| \(Analogical Reasoning\))?'),
 (2, 'The Term “Ijtihād” Is Prophetic', r'The Term ["“]Ijtih[aā]d["”] is (?:Prophetic|of prophetic origin)'),
 (2, 'The Mujtahid Is the Jurist', r'The Mujtahid Is the Jurist'),
 (2, 'The Importance of Ijtihad', r'The Importance of Ijtih[aā]d(?: \[[^\]]{0,30}\])?'),
 (2, 'The Ruling on Producing Mujtahids', r'The Ruling on (?:Bringing Forth|Producing) Mujtahids'),
 (2, 'First: Ijtihād Before the Schools of Law', r'First: Ijtih[aā]d Before the (?:Madh[aā]{1,2}hib|Schools)(?: \([^)]*\))?'),
 (2, 'Second: Ijtihād After the Schools of Law', r'Second: Ijtih[aā]d After the (?:Madh[aā]{1,2}hib|Schools)(?: \([^)]*\))?'),
 (2, 'May the Muqallid Issue a Fatwa?', r'(?:May Allah \[bless us\]: )?Is it permissible for the muqallid(?: \([^)]*\))? to issue a fatwa\?'),
 (2, 'The Decline of Ijtihad', r'(?-i:THE RECESSION OF IJTIH[AĀ]D)'),
 (2, 'The Reason for Falling Short of the Rank of Ijtihad', r'The Reason for (?:the Cessation from|Falling Short of) the Rank of Ijtihad'),
 (2, 'Intellectual and Creative Backwardness as a Cause of the Decline of Ijtihad', r'Intellectual and Creative Backwardness (?:As|Was) a Cause of the (?:Decline|Recession) of Ijtihad'),
 (2, 'Loss of Boldness as a Cause of the Decline of Ijtihad', r'Loss of Boldness (?:is|as) a Cause of the (?:Decline|Recession) of Ijtihad'),
 (2, 'Can an Age Be Devoid of a Mujtahid?', r'Can an age be devoid of a mujtahid(?: \([^)]*\))?\?'),
 (2, 'Third: Contemporary Reality and Its View of the Concept of Ijtihad and Its Applications', r'Third: Contemporary Reality and Its View of the Concept of Ijtih[aā]d and Its Applications\??'),
 (2, 'The Crisis of Ijtihad in Contemporary Reality', r'The Crisis of Ijtihad in Contemporary Reality'),
 (2, 'Types of Ijtihad in Reality: Independence and Adherence to Schools of Law', r'Types of Ijtihad in Reality from the (?:Standpoint|Aspect|Perspective) of Independence and [^.\d\x04?]{0,45}?(?:Affiliation|Dependency|Subordination|Schools of Law)'),
 (2, 'Activating Ijtihād to Keep Pace with the Era', r'Activating Ijtih[aā]d to Keep Pace with the Era'),
 (2, 'The First Pause: Re-establishing the Foundation of the Concept of Ijtihād', r'The First Pause: Re-establishing the Foundation of the Concept of Ijtih[aā]d'),
 (2, 'The Second Pause: Renewal in the Science of the Principles of Jurisprudence', r'The Second Pause: Renewal in the Science of the Principles of Jurisprudence(?: \(Usul al-Fiqh\))?'),
 (2, 'The Third Pause: Renewal of Ijtihad in the Branches of Jurisprudence', r"The Third Pause: (?:Renewal of|Renewing) Ijtihad in the Branches(?: \[of (?:Fiqh|Jurisprudence)\])?(?: \(Furu'\))?"),
 (2, 'What Is Required to Activate Ijtihad?', r'What is Required to (?:Enable|Activate) Ijtihad\?'),
 (2, 'Ijtihad in Deriving the Appropriate Ruling', r'Ijtihad in (?:Extracting|Deriving) the (?:Appropriate|Suitable) Ruling'),
 (2, 'The First Issue: Anomaly in Religious Rulings', r'The First Issue: (?:Deviance|Anomaly) in (?:the Fatwa|Religious Rulings)(?: \(Fatwa\))?'),
 (2, 'The Second Issue: May One Who Falls Short of Ijtihad in the Texts Issue Fatwas?', r'The Second Issue: Is it permissible for one who falls short of (?:\[the capacity for\] )?ijtihad in the texts of the Book (?:\d{1,3} )?and the Sunnah to issue (?:fatwas|religious rulings)(?: \(Fatwa\))?\??'),
 (2, 'The Third Issue: Defining the Domain of Ijtihad', r'The Third Issue: Defining the Domain of Ijtihad'),
 (2, 'The Fourth Issue: Observing the Objectives of the Sharia in Applying Its Texts', r'The Fourth Issue: Observ\w+ (?:of )?the Objectives of the Sharia(?: \([^)]*\))? within the Framework of the Applications? of (?:Its|the) Texts'),
 (2, 'The Fifth Issue: A Critique of the Role of Reason in Ijtihad', r'The Fifth (?:Issue|Question): (?:A )?Critique of the Role of Reason in Ijtih[aā]d!?'),
]
SP = r'(?:\s*\x01)?\s+'
def flex(rx):
    return rx.replace(' ', SP)
TC_I = [(lvl, disp, re.compile(flex(rx), re.I)) for lvl, disp, rx in TITLES]
TC_S = [(lvl, disp, re.compile(flex(rx))) for lvl, disp, rx in TITLES]
NUM = r'[\dv\u0660-\u0669\u06f0-\u06f9]{1,3}'
LEAD = re.compile(r'^\s*(?:' + NUM + r'\s+)?(?:\x01\s*)?')
TAILNUM = re.compile(r'^(?:\s*\x01)?(?:\s+' + NUM + r'(?=\s+(?![-–]\s)))?')

H = {}            # marker id -> (level, title)
seen = set()
def marker(lvl, disp):
    i = len(H); H[i] = (lvl, disp); seen.add(disp)
    return f' \x04{i}\x05 '

def handle_titles(seg):
    seg = HDR.sub(' ', seg)
    prefix = ''
    # strip/promote titles sitting at the top of the page (running section headers)
    while True:
        lead = LEAD.match(seg)
        rest = seg[lead.end():]
        hit = None
        for lvl, disp, rx in TC_I:
            mm = rx.match(rest)
            if mm:
                hit = (lvl, disp, mm); break
        if not hit:
            break
        lvl, disp, mm = hit
        after = rest[mm.end():]
        after = after[TAILNUM.match(after).end():]
        if disp not in seen:
            prefix += marker(lvl, disp)
        seg = after
    # promote first occurrences that appear mid-page (Title Case only, never delete prose)
    for lvl, disp, rx in TC_S:
        if disp in seen:
            continue
        mm = rx.search(seg)
        if mm:
            tail = seg[mm.end():]
            tail = tail[TAILNUM.match(tail).end():]
            seg = seg[:mm.start()] + marker(lvl, disp) + tail
    return prefix + ' ' + seg

segs = [handle_titles(x) for x in re.split(r'\[\[page\s*\d+\]\]', text)]

# ---------- footnotes: inline (N) refs  <->  page-end "(1) … (2) …" notes ----------
MK = re.compile(r'(?<![\d/\-])\((\d{1,2})\)')
CIT2 = re.compile(r'\(\s*\d+\s*/\s*\d+|\((?:p|no|pp)\s*[.:]|\bp\.\s*\d|\bno\.\s*\d|,\s*by\b|\bby\s+(?:al-|Ibn|Abu|Imam|Shaykh)|^(?:See|Narrated|Reported|Related|Recorded|Transmitted|It appears|Agreed upon|The electronic website|The Academy)|date of visit|https?://', re.I)
footnotes = {}; gid = 0
pending = []; repls = {}; cut = {}; dropped = 0
for j, seg in enumerate(segs):
    ms = list(MK.finditer(seg))
    defstart = None
    ones = [i for i, x in enumerate(ms) if x.group(1) == '1']
    if ones:
        i = ones[-1]
        tail = ms[i:]
        seq = all(int(x.group(1)) == k + 1 for k, x in enumerate(tail))
        after = seg[ms[i].end():ms[i].end() + 160].lstrip()
        has_ref = len(ones) >= 2 or any(p[3] == 1 for p in pending)
        if seq and (has_ref or CIT2.search(after)) and (CIT2.search(after) or len(after) < 160):
            defstart = ms[i]
    for x in ms:
        if defstart is None or x.start() < defstart.start():
            pending.append((j, x.start(), x.end(), int(x.group(1))))
    if defstart is not None:
        block = seg[defstart.start():]; cut[j] = defstart.start()
        expected = 1; pieces = []; last = None
        for x in MK.finditer(block):
            if int(x.group(1)) == expected:
                if last: pieces.append((last[0], block[last[1]:x.start()]))
                last = (expected, x.end()); expected += 1
        if last: pieces.append((last[0], block[last[1]:]))
        for n, t in pieces:
            t = re.sub(r'\s+', ' ', t).strip()
            # a heading marker can't live inside a note: move it back to the body
            for hm in re.findall(r'\x04\d+\x05', t):
                repls.setdefault(j, []).append((defstart.start(), defstart.start(), hm))
            t = re.sub(r'\x04\d+\x05', ' ', t).strip()
            gid += 1; footnotes[gid] = t
            cand = [p for p in pending if p[3] == n]
            if cand:
                p = cand[-1]; pending.remove(p)
                repls.setdefault(p[0], []).append((p[1], p[2], f'\x02{gid}\x03'))
            else:
                repls.setdefault(j, []).append((defstart.start(), defstart.start(), f'\x02{gid}\x03'))
        dropped += len(pending); pending = []
bodies = []
for j, seg in enumerate(segs):
    t = seg[:cut[j]] if j in cut else seg
    for a, b, r in sorted(repls.get(j, []), key=lambda x: (-x[0], -x[1])):
        if a <= len(t): t = t[:a] + r + t[b:]
    bodies.append(t)

body = re.sub(r'\s+', ' ', " ".join(bodies)).strip()
body = re.sub(r'([.!?\u061F])([A-Z"\u201C])', r'\1 \2', body)
body = f' \x04{len(H)}\x05 ' + body; H[len(H)] = (2, 'Introduction')

# ---------- paragraphing ----------
SENT = re.compile(r'(?<!\bp)(?<!\bpp)(?<!\bno)(?<!\bvol)(?<!\bd)(?<!\bcf)(?<!\bi\.e)(?<!\be\.g)([.!?\u061F\u2026]["\u201D\u2019\')\]»]*(?:\s*\x01)?(?:\s*\x02\d+\x03)*)(\s+)(?=[A-Z"\u201C\u2018«(\x06])')
MARK = re.compile(r'^\s*(As for\b|The first\b|The second\b|Then\b|Accordingly\b|Therefore\b|Thus\b|Hence\b|In summary\b|Know that\b|He said:|And Allah\b|Allah,? (the|Exalted|Most High)\b|Ibn\b|Al-|\d+\s*[-–]\s|First:|Second:|Third:|Fourth:|Fifth:|Sixth:)', re.I)
def paragraphs(t):
    sents = []; last = 0
    for x in SENT.finditer(t):
        sents.append(t[last:x.end(1)]); last = x.end()
    if t[last:].strip(): sents.append(t[last:])
    out = []; cur = ''; n = 0
    for s in sents:
        st = s.strip()
        if n >= 1 and len(cur) >= 160 and MARK.match(st): out.append(cur); cur = ''; n = 0
        cur += (' ' if cur else '') + st; n += 1
        if n >= 2 and len(cur) >= 420: out.append(cur); cur = ''; n = 0
    if cur.strip(): out.append(cur)
    return out

def esc(t):
    t = t.replace('\\', '\\\\')
    for c in '*_`[]<>^~#|$@':
        t = t.replace(c, '\\' + c)
    return t
def render(t):
    t = esc(t)
    t = re.sub(r'\x02(\d+)\x03', r'[^\1]', t)
    return t.replace('\x01', '^\\*^').replace('\x06', '*').replace('\x07', '*')
def safe_start(p):
    p = re.sub(r'^\\?\((\d+)\\?\)', r'\\(\1)', p)
    p = re.sub(r'^(\d+)\.', r'\1\\.', p)
    p = re.sub(r'^([-+])\s', r'\\\1 ', p)
    return p

blocks = []
in_refs = False
for chunk in re.split(r'(\x04\d+\x05)', body):
    mh = re.fullmatch(r'\x04(\d+)\x05', chunk)
    if mh:
        lvl, title = H[int(mh.group(1))]
        blocks.append(('#' * lvl) + ' ' + esc(title))
        in_refs = (title == 'List of References')
        continue
    c = chunk.strip()
    if not c: continue
    if in_refs:
        c = re.sub(r'\s+(?:List of References)\s+' + NUM + r'\b', ' ', c)
        for e in re.split(r'\s+(?=\d{1,3}\s*[-–]\s)', c):
            if e.strip(): blocks.append(safe_start(render(e.strip())))
        continue
    for p in paragraphs(c):
        if p.strip():
            blocks.append(safe_start(render(p.strip())))

fixed = []
for b in blocks:
    if fixed and not b.startswith('#') and not fixed[-1].startswith('#') and (b.startswith('[^') or len(re.sub(r'[^A-Za-z]', '', b)) < 12):
        fixed[-1] += ' ' + b
    else:
        fixed.append(b)

defs = "\n".join(f'[^{k}]: {render(v)}' for k, v in footnotes.items())
open(OUT, 'w', encoding='utf-8').write("\n\n".join(fixed) + "\n\n" + defs + "\n")
L = [len(b) for b in fixed if not b.startswith('#')]
print("footnotes:", len(footnotes), "| refs left inline:", dropped + len(pending),
      "| headings:", len(H), "| paras:", len(L), "| median:", round(statistics.median(L)), "| >1500:", sum(x > 1500 for x in L))
missing = [d for _, d, _ in TITLES if d not in seen]
print("titles not found:", missing)
