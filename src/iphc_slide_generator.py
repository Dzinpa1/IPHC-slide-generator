"""
IPHC Sunday Service Slide Generator
===================================
Drag the weekly order-of-service PDF onto the .exe -> two ready-to-use .pptx files
(prayer points + confessions) appear next to the PDF, in exactly the style of the template deck.

What goes on the slides (set by the template deck):
  1. Title slide  - the "Sermon of the Week" section of the PDF
  2. PRAYER POINTS / FOR THE WEEK heading slide
  3. One slide per prayer point, with its Bible verse
  4. CONFESSIONS / FOR THE WEEK heading slide
  5. The confessions for the week

Every output slide is a CLONE of the matching template slide (background picture,
colours, font, red box, orange rule ...) with only the words swapped, so the look
cannot drift away from the template. The font is whatever the template uses (Tahoma).
"""
import sys
import os
import re
import copy
import json
import math
import time
import urllib.request
import urllib.parse

import pypdf
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn

# --------------------------------------------------------------------------
# Settings
# --------------------------------------------------------------------------
TEMPLATE_NAMES = [
    "IPHC_Prayer_Points_6_Slides_New_Template.pptx",
    "IPHC_Prayer_Points_6_Slides_New Template.pptx",
    "IPHC_Prayer_Points_6_Slides_New Templat.pptx",
]
CACHE_FILENAME = "bible_cache.json"
FULL_BIBLE_FILENAME = "kjv_bible.json"
FULL_BIBLE_URL = "https://raw.githubusercontent.com/thiagobodruk/bible/master/json/en_kjv.json"

# Text budgets (characters per slide before a passage is split in two)
MAX_CHARS_TEXT = 210
# Line-height factor used when checking that text fits (tuned on the template)
LINE_K = 1.207          # Tahoma's natural line height

WARNINGS = []


def warn(msg):
    WARNINGS.append(msg)
    print("  ! " + msg)


# --------------------------------------------------------------------------
# Text measuring (Tahoma widths, in em) so text can be sized to fit
# without needing the font installed on the machine running the .exe
# --------------------------------------------------------------------------
_W_BOLD = [0.293, 0.343, 0.489, 0.818, 0.637, 1.199, 0.781, 0.275, 0.454, 0.454, 0.637, 0.818, 0.312, 0.431, 0.312, 0.577, 0.637, 0.637, 0.637, 0.637, 0.637, 0.637, 0.637, 0.637, 0.637, 0.637, 0.363, 0.363, 0.818, 0.818, 0.818, 0.566, 0.92, 0.685, 0.686, 0.667, 0.757, 0.615, 0.581, 0.745, 0.764, 0.483, 0.5, 0.696, 0.572, 0.893, 0.771, 0.77, 0.657, 0.77, 0.726, 0.633, 0.612, 0.739, 0.675, 1.028, 0.685, 0.67, 0.623, 0.454, 0.577, 0.454, 0.818, 0.637, 0.546, 0.599, 0.632, 0.527, 0.629, 0.594, 0.382, 0.629, 0.64, 0.302, 0.363, 0.603, 0.302, 0.954, 0.64, 0.617, 0.629, 0.629, 0.434, 0.515, 0.416, 0.64, 0.579, 0.89, 0.604, 0.576, 0.503, 0.623, 0.637, 0.623, 0.818]
_W_REG = [0.312, 0.332, 0.401, 0.728, 0.546, 0.977, 0.674, 0.211, 0.383, 0.383, 0.546, 0.728, 0.303, 0.363, 0.303, 0.382, 0.546, 0.546, 0.546, 0.546, 0.546, 0.546, 0.546, 0.546, 0.546, 0.546, 0.354, 0.354, 0.728, 0.728, 0.728, 0.474, 0.909, 0.6, 0.589, 0.601, 0.678, 0.561, 0.521, 0.667, 0.675, 0.373, 0.417, 0.588, 0.498, 0.771, 0.667, 0.708, 0.551, 0.708, 0.621, 0.557, 0.584, 0.656, 0.597, 0.902, 0.581, 0.576, 0.559, 0.383, 0.382, 0.383, 0.728, 0.546, 0.546, 0.525, 0.553, 0.461, 0.553, 0.526, 0.318, 0.553, 0.558, 0.229, 0.282, 0.498, 0.229, 0.84, 0.558, 0.543, 0.553, 0.553, 0.36, 0.446, 0.334, 0.558, 0.498, 0.742, 0.495, 0.498, 0.444, 0.48, 0.382, 0.48, 0.728]


def _char_w(ch, table):
    o = ord(ch)
    if 32 <= o <= 126:
        return table[o - 32]
    return 0.5


def text_w(s, table):
    return sum(_char_w(c, table) for c in s)


def count_lines(text, width_in, size_pt, table=_W_BOLD):
    """Number of wrapped lines `text` takes in a box `width_in` wide."""
    max_w = width_in * 72.0 / size_pt / 1.12   # 12% safety margin (other fonts, kerning)
    space = _char_w(" ", table)
    n = 0
    for para in text.split("\n"):
        n += 1
        cur = 0.0
        for word in para.split():
            ww = text_w(word, table)
            if cur == 0:
                cur = ww
            elif cur + space + ww <= max_w:
                cur += space + ww
            else:
                n += 1
                cur = ww
    return n


def fit_size(paragraphs, width_in, height_in, sizes, lnspc, table=_W_BOLD, gap_pt=0.0):
    """Largest size from `sizes` (descending) at which the text fits the box."""
    for sz in sizes:
        lines = sum(count_lines(p, width_in, sz, table) for p in paragraphs)
        total = lines * sz * lnspc * LINE_K + gap_pt * max(0, len(paragraphs) - 1)
        if total <= height_in * 72.0:
            return sz
    return sizes[-1]


def size_range(hi, lo):
    return [float(s) for s in range(int(hi), int(lo) - 1, -1)]


# --------------------------------------------------------------------------
# Files
# --------------------------------------------------------------------------
def app_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(sys.argv[0]))


def resource_path(relative_path):
    if hasattr(sys, "_MEIPASS"):
        bundled = os.path.join(sys._MEIPASS, relative_path)
        if os.path.exists(bundled):
            return bundled
    local_file = os.path.join(app_dir(), relative_path)
    if os.path.exists(local_file):
        return local_file
    return os.path.abspath(relative_path)


def find_template_path():
    for name in TEMPLATE_NAMES:
        path = resource_path(name)
        if os.path.exists(path):
            return path
    for folder in (getattr(sys, "_MEIPASS", None), app_dir()):
        if folder and os.path.isdir(folder):
            for f in sorted(os.listdir(folder)):
                low = f.lower()
                if low.endswith(".pptx") and "template" in low and not low.endswith("_slides.pptx"):
                    return os.path.join(folder, f)
    return None


# --------------------------------------------------------------------------
# Bible lookup (offline KJV json, downloaded once if it is not bundled)
# --------------------------------------------------------------------------
BIBLE_BOOKS = {
    "gen": "Genesis", "ex": "Exodus", "exo": "Exodus", "lev": "Leviticus",
    "num": "Numbers", "deut": "Deuteronomy", "deu": "Deuteronomy", "dt": "Deuteronomy",
    "josh": "Joshua", "jos": "Joshua", "judg": "Judges", "judges": "Judges", "jdg": "Judges",
    "ruth": "Ruth", "1 sam": "1 Samuel", "1sam": "1 Samuel", "i sam": "1 Samuel",
    "2 sam": "2 Samuel", "2sam": "2 Samuel", "ii sam": "2 Samuel",
    "1 kgs": "1 Kings", "1 kings": "1 Kings", "2 kgs": "2 Kings", "2 kings": "2 Kings",
    "1 chr": "1 Chronicles", "1 chron": "1 Chronicles", "2 chr": "2 Chronicles",
    "2 chron": "2 Chronicles", "ezra": "Ezra", "neh": "Nehemiah", "esth": "Esther",
    "job": "Job", "ps": "Psalms", "psa": "Psalms", "psalm": "Psalms", "psalms": "Psalms",
    "prov": "Proverbs", "pro": "Proverbs", "eccl": "Ecclesiastes", "ecc": "Ecclesiastes",
    "song": "Song of Solomon", "isa": "Isaiah", "is": "Isaiah", "jer": "Jeremiah",
    "lam": "Lamentations", "ezek": "Ezekiel", "eze": "Ezekiel", "dan": "Daniel",
    "hos": "Hosea", "joel": "Joel", "amos": "Amos", "obad": "Obadiah", "jonah": "Jonah",
    "mic": "Micah", "nah": "Nahum", "hab": "Habakkuk", "zeph": "Zephaniah",
    "zep": "Zephaniah", "hag": "Haggai", "zech": "Zechariah", "zec": "Zechariah",
    "mal": "Malachi", "matt": "Matthew", "mat": "Matthew", "mt": "Matthew",
    "mk": "Mark", "mark": "Mark", "lk": "Luke", "luke": "Luke", "jn": "John",
    "john": "John", "acts": "Acts", "rom": "Romans", "1 cor": "1 Corinthians",
    "1cor": "1 Corinthians", "2 cor": "2 Corinthians", "2cor": "2 Corinthians",
    "gal": "Galatians", "eph": "Ephesians", "phil": "Philippians", "php": "Philippians",
    "col": "Colossians", "1 thess": "1 Thessalonians", "2 thess": "2 Thessalonians",
    "1 tim": "1 Timothy", "2 tim": "2 Timothy", "tit": "Titus", "phlm": "Philemon",
    "heb": "Hebrews", "jas": "James", "james": "James", "1 pet": "1 Peter",
    "2 pet": "2 Peter", "1 jn": "1 John", "1 john": "1 John", "2 jn": "2 John",
    "2 john": "2 John", "3 jn": "3 John", "3 john": "3 John", "jude": "Jude",
    "rev": "Revelation", "re": "Revelation", "psm": "Psalms", "pss": "Psalms", "prv": "Proverbs",
    "sol": "Song of Solomon", "sos": "Song of Solomon", "songs": "Song of Solomon", "heb": "Hebrews",
    "1 co": "1 Corinthians", "2 co": "2 Corinthians", "1 th": "1 Thessalonians", "2 th": "2 Thessalonians",
    "1 ti": "1 Timothy", "2 ti": "2 Timothy", "1 pe": "1 Peter", "2 pe": "2 Peter", "1 jo": "1 John",
    "2 jo": "2 John", "3 jo": "3 John", "1 sa": "1 Samuel", "2 sa": "2 Samuel", "1 ki": "1 Kings",
    "2 ki": "2 Kings", "1 ch": "1 Chronicles", "2 ch": "2 Chronicles", "mrk": "Mark", "luk": "Luke",
    "jhn": "John", "jn": "John", "act": "Acts", "gn": "Genesis", "nm": "Numbers", "lv": "Leviticus",
    "dn": "Daniel", "hb": "Habakkuk", "mk": "Mark", "ro": "Romans", "ga": "Galatians", "ep": "Ephesians",
    "jm": "James", "jud": "Jude", "ob": "Obadiah", "na": "Nahum", "zp": "Zephaniah", "zc": "Zechariah",
    "ml": "Malachi", "est": "Esther", "ne": "Nehemiah", "ec": "Ecclesiastes", "la": "Lamentations",
    "eze": "Ezekiel", "hos": "Hosea", "joe": "Joel", "am": "Amos", "jon": "Jonah", "mi": "Micah",
    "hag": "Haggai", "phm": "Philemon", "tit": "Titus", "col": "Colossians", "php": "Philippians",
}

_FULL_BIBLE_DATA = None


def load_or_download_full_bible():
    global _FULL_BIBLE_DATA
    if _FULL_BIBLE_DATA is not None:
        return _FULL_BIBLE_DATA
    bible_path = resource_path(FULL_BIBLE_FILENAME)
    if not os.path.exists(bible_path):
        try:
            print("Downloading the KJV Bible file (one-time setup)...")
            req = urllib.request.Request(FULL_BIBLE_URL, headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req, timeout=30) as resp:
                raw = resp.read().decode("utf-8-sig")
            _FULL_BIBLE_DATA = json.loads(raw)
            with open(os.path.join(app_dir(), FULL_BIBLE_FILENAME), "w", encoding="utf-8") as f:
                json.dump(_FULL_BIBLE_DATA, f, ensure_ascii=False)
            return _FULL_BIBLE_DATA
        except Exception:
            _FULL_BIBLE_DATA = []
            return _FULL_BIBLE_DATA
    try:
        with open(bible_path, "r", encoding="utf-8-sig") as f:
            _FULL_BIBLE_DATA = json.load(f)
    except Exception:
        _FULL_BIBLE_DATA = []
    return _FULL_BIBLE_DATA


_ORDINALS = {"i": "1", "ii": "2", "iii": "3", "1st": "1", "2nd": "2", "3rd": "3",
             "first": "1", "second": "2", "third": "3", "1": "1", "2": "2", "3": "3"}
_FULL_BOOKS = sorted(set(BIBLE_BOOKS.values()))


def _book_from_abbrev(num, name):
    """'I', 'cor' -> '1 Corinthians'. Tries the abbreviation table, then a unique name prefix."""
    key = (num + " " if num else "") + name.lower()
    if key in BIBLE_BOOKS:
        return BIBLE_BOOKS[key]
    for full in _FULL_BOOKS:                       # e.g. 'Corinth', 'Thess', 'Revel'
        low = full.lower()
        if num and not low.startswith(num + " "):
            continue
        if not num and low[0].isdigit():
            continue
        base = low.split(" ", 1)[1] if low[0].isdigit() else low
        if len(name) >= 2 and base.startswith(name.lower()):
            cands = [f for f in _FULL_BOOKS if (f.lower().split(" ", 1)[-1] if f[0].isdigit() else f.lower()).startswith(name.lower())
                     and (not num or f.lower().startswith(num + " "))]
            if len(cands) == 1:
                return cands[0]
    return None


def normalize_reference(raw_ref):
    """'Ps.91:11-12', 'I Cor. 15:58', '1st Cor 15:58' ... -> 'Psalms 91:11-12', '1 Corinthians 15:58'"""
    ref = raw_ref.strip("()[] .;_")
    ref = re.sub(r"\s+", " ", ref)
    m = re.match(r"^(?:(1st|2nd|3rd|first|second|third|[123])\s*\.?\s*|(III|II|I)(?:\s+|\.\s*))?([A-Za-z]+)\.?\s*(\d+.*)$", ref, re.IGNORECASE)
    if not m:
        return ref
    num = _ORDINALS.get((m.group(1) or m.group(2) or "").lower(), "")
    name, rest = m.group(3), m.group(4)
    # "Is 5:1" / "I Sam": a lone I/II/III followed by a word is a number, but a book called 'Is'/'Isa' stays a book
    book = _book_from_abbrev(num, name)
    if book is None and num:
        book = _book_from_abbrev("", num + name) or _book_from_abbrev("", name)
    if book is None:
        book = ((num + " ") if num else "") + name.title()
    rest = re.sub(r"\s*:\s*", ":", rest)
    rest = re.sub(r"\s*[-\u2013\u2014]\s*", "-", rest)
    return f"{book} {rest}"


def lookup_in_offline_bible(reference):
    bible = load_or_download_full_bible()
    if not bible:
        return ""
    m = re.match(r"^(.+?)\s+(\d+):(.+)$", reference.strip())
    if not m:
        return ""
    book_name = m.group(1).strip().lower()
    if book_name == "psalm":
        book_name = "psalms"
    chap_idx = int(m.group(2)) - 1
    spec = m.group(3).strip()
    for book in bible:
        if book.get("name", "").lower() != book_name:
            continue
        chapters = book.get("chapters", [])
        if not (0 <= chap_idx < len(chapters)):
            return ""
        verses = chapters[chap_idx]
        out = []

        def add(v):
            if 1 <= v <= len(verses):
                out.append(re.sub(r"\{([^}]*)\}", r"\1", verses[v - 1]).strip())

        for part in spec.split(","):
            part = part.strip()
            if re.search(r"[-–]", part):
                a, b = re.split(r"[-–]", part)[:2]
                if a.strip().isdigit() and b.strip().isdigit():
                    for v in range(int(a), int(b) + 1):
                        add(v)
            elif part.isdigit():
                add(int(part))
        return " ".join(out)
    return ""


def fetch_scripture_text(reference):
    cache_path = os.path.join(app_dir(), CACHE_FILENAME)
    cache = {}
    if os.path.exists(cache_path):
        try:
            with open(cache_path, "r", encoding="utf-8") as f:
                cache.update(json.load(f))
        except Exception:
            pass
    if reference in cache and cache[reference]:
        return cache[reference]
    txt = lookup_in_offline_bible(reference)
    if txt:
        cache[reference] = txt
        try:
            with open(cache_path, "w", encoding="utf-8") as f:
                json.dump(cache, f, indent=2, ensure_ascii=False)
        except Exception:
            pass
    return txt


# --------------------------------------------------------------------------
# Text cleaning
# --------------------------------------------------------------------------
_VOCAB = None


def _vocab():
    """Word list (from the Bible file) used to repair words the PDF split, e.g. 'ch urch'."""
    global _VOCAB
    if _VOCAB is None:
        _VOCAB = set()
        for book in load_or_download_full_bible() or []:
            for chap in book.get("chapters", []):
                for v in chap:
                    _VOCAB.update(re.findall(r"[a-z]+", v.lower()))
        _VOCAB.update(["iphc", "ghana", "church", "breakthrough", "supernaturally", "area", "areas",
                       "replication", "outreach", "ministry", "ministries", "solution", "centre",
                       "gospel", "tracts", "tract", "harvest", "operation", "conserving", "fellowship",
                       "fellowships", "disciples", "discipleship", "generation", "prosperity",
                       "testimony", "testimonies", "obedience", "instructions", "spiritual"])
    return _VOCAB


def repair_split_words(text):
    vocab = _vocab()
    if not vocab:
        return text
    tokens = text.split(" ")
    out = []
    i = 0
    while i < len(tokens):
        t = tokens[i]
        if i + 1 < len(tokens):
            a = t
            m = re.match(r"^([A-Za-z]+)([^A-Za-z]*)$", tokens[i + 1])
            if a.isalpha() and m:
                b, tail = m.group(1), m.group(2)
                la, lb, lj = a.lower(), b.lower(), (a + b).lower()
                if lj in vocab and (la not in vocab or lb not in vocab):
                    out.append(a + b + tail)
                    i += 2
                    continue
        out.append(t)
        i += 1
    return " ".join(out)


CORRECTIONS_FILE = "corrections.txt"
_CORRECTIONS = None

CORRECTIONS_HELP = """# Fixes applied to the text taken from the PDF.
# One fix per line, written as:   wrong text => right text
# Lines starting with # are ignored. Matching is exact (capital letters matter).
# Examples (remove the # to switch one on):
# 2. perfect redemption => 2. O perfect redemption
# pattern of job => pattern of Job
"""


def load_corrections():
    global _CORRECTIONS
    if _CORRECTIONS is None:
        _CORRECTIONS = []
        path = os.path.join(app_dir(), CORRECTIONS_FILE)
        if os.path.exists(path):
            try:
                with open(path, "r", encoding="utf-8-sig") as f:
                    for line in f:
                        line = line.rstrip("\r\n")
                        if line.strip() and not line.lstrip().startswith("#") and "=>" in line:
                            wrong, right = line.split("=>", 1)
                            if wrong.strip():
                                _CORRECTIONS.append((wrong.strip(), right.strip()))
            except Exception:
                pass
    return _CORRECTIONS


def ensure_corrections_file():
    path = os.path.join(app_dir(), CORRECTIONS_FILE)
    if not os.path.exists(path):
        try:
            with open(path, "w", encoding="utf-8") as f:
                f.write(CORRECTIONS_HELP)
        except Exception:
            pass


def clean_line(text):
    text = text.replace("’", "'").replace("‘", "'")
    text = text.replace("“", '"').replace("”", '"')
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"(\w) ?' ?(s|ll|re|ve|d|t|m)\b", r"\1'\2", text)
    text = re.sub(r"s ' (?=[A-Z])", "s' ", text)
    text = re.sub(r"(\w) +-(?=\w)", r"\1-", text)
    text = re.sub(r"(?<=\w)- +(?=[a-z])", "-", text)
    text = re.sub(r"\bI'II\b", "I'll", text)
    text = re.sub(r"(?<=[a-z]) s(?=[ ,.;:!?]|$)", "s", text)      # 'member s' -> 'members' (a lone s is never a word)
    text = repair_split_words(text)
    # typos seen in the bulletin
    for pat, repl in [(r"\bpattern of job\b", "pattern of Job"),
                      (r"\brenew hunger\b", "renewed hunger"),
                      (r"\bfire l once\b", "fire I once")]:
        text = re.sub(pat, repl, text)
    text = text.strip()
    for wrong, right in load_corrections():
        text = text.replace(wrong, right)
    return text


def clean_text(text):
    return "\n".join(clean_line(l) for l in text.splitlines())


def norm_par(text):
    text = re.sub(r"\s+", " ", text).strip()
    text = re.sub(r"\s+([,.;:?!])", r"\1", text)
    return text


_ABBR = r"\b(Int|Prov|Sam|Deut|Zeph|Jn|Eph|Rom|Col|Matt|Isa|Acts|Judg|No|St|Mr|Mrs|Dr|Gen|Ex|Lev|Num|Ps|Jer|Heb|Rev|Cor|Phil|Thess|Tim|Pet)\."


def split_sentences(text):
    protected = re.sub(_ABBR, r"\1<DOT>", text)
    parts = re.split(r"(?<=[.?!])\s+(?=[\"'A-Z0-9(])", protected)
    return [p.replace("<DOT>", ".").strip() for p in parts if p.strip()]


def chunk_sentences(sentences, max_chars):
    """Group sentences into the fewest, evenly sized slides of about max_chars."""
    total = len(" ".join(sentences))
    if total <= max_chars or len(sentences) <= 1:
        return [" ".join(sentences)]
    n = math.ceil(total / max_chars)
    target = total / n
    chunks, cur = [], []
    for s in sentences:
        cur_len = len(" ".join(cur))
        new_len = len(" ".join(cur + [s]))
        if cur and len(chunks) < n - 1 and abs(cur_len - target) <= abs(new_len - target):
            chunks.append(" ".join(cur))
            cur = [s]
        else:
            cur.append(s)
    if cur:
        chunks.append(" ".join(cur))
    if len(chunks) > 1 and len(chunks[-1]) < 45:
        last = chunks.pop()
        chunks[-1] = chunks[-1] + " " + last
    return chunks


def smart_title(text):
    small = {"a", "an", "the", "and", "but", "or", "for", "nor", "on", "at", "to",
             "by", "in", "of", "up", "as"}
    words = text.strip().lower().split()
    out = []
    for i, w in enumerate(words):
        out.append(w if (i and w in small) else w[:1].upper() + w[1:])
    return " ".join(out)


MONTHS = {"jan": "January", "feb": "February", "mar": "March", "apr": "April",
          "may": "May", "jun": "June", "jul": "July", "aug": "August",
          "sep": "September", "oct": "October", "nov": "November", "dec": "December"}


def part_suffix(i, n):
    return f" • PART {i} OF {n}" if n > 1 else ""


# --------------------------------------------------------------------------
# PDF -> list of slide descriptions
# --------------------------------------------------------------------------
def section(text, start_pat, end_pat, flags=re.DOTALL | re.IGNORECASE):
    m = re.search(start_pat + r"(.*?)" + (end_pat if end_pat else r"\Z"), text, flags)
    return m.group(1) if m else None


def tidy_refs(line):
    """'Scripture Reference: 1 Jn. 5:4, Eph. 6:16 ...' -> full book names, en dash in ranges."""
    label, _, refs = line.partition(":")
    parts = re.split(r",\s*(?=(?:[123I]{1,3}\s*)?[A-Za-z]+\.?\s+\d)", refs.strip())
    norm = [re.sub(r"(?<=\d)\s*-\s*(?=\d)", "–", normalize_reference(p)) for p in parts if p.strip()]
    return f"{label.strip()}: " + ", ".join(norm)


def parse_sermon_section(full):
    """The 'SERMON OF THE WEEK' box of the bulletin -> (title, [detail lines])."""
    m = re.search(
        r"(?mi)^[ \t]*SERMON OF THE WEEK[ \t]*\n(.*?)"
        r"(?=^[ \t]*INTERNATIONAL PRAYER HOUSE CHAPEL|^[ \t]*A WARFARE PRAYER|"
        r"^[ \t]*PRAYER POINTS FOR THE WEEK|\Z)", full, re.DOTALL)
    if not m:
        return None, []
    lines = [l.strip() for l in m.group(1).splitlines() if l.strip()]
    items = []
    for l in lines:
        nm = re.match(r"^\d+[.)]\s*(.*)$", l)
        if nm:
            items.append([nm.group(1)])
        elif items:
            items[-1].append(l)
        else:
            items.append([l])
    title, details = None, []
    for it in items:
        first = it[0]
        tm = re.match(r"(?i)^title\s*:\s*(.*)$", first)
        if tm and title is None:
            title = smart_title(tm.group(1))
            if len(it) > 1:
                details.append(" ".join(it[1:]))
        elif re.match(r"^[A-Za-z][A-Za-z ]{2,24}:\s*\S", first):      # "Scripture Reference: ..."
            line = " ".join(it)
            if line.lower().startswith("scripture"):
                line = tidy_refs(line)
            details.append(line)
        elif title is None:                                            # event style: first line is the title
            title = smart_title(first)
            details.extend(it[1:])
        else:
            details.append(" ".join(it))
    return title, details


def parse_bulletin(pdf_path):
    reader = pypdf.PdfReader(pdf_path)
    full = clean_text("\n".join((p.extract_text() or "") for p in reader.pages))
    slides = []

    # 1. Title slide = Sermon of the Week -------------------------------------
    dm = None
    for m in re.finditer(r"(\d{1,2})\s*(?:st|nd|rd|th)?\s+([A-Za-z]{3,9})\.?,?\s+(20\d{2})", full):
        if m.group(2)[:3].lower() in MONTHS:
            dm = m
            break
    date_txt = ""
    if dm:
        d = int(dm.group(1))
        suf = "th" if 11 <= d % 100 <= 13 else {1: "st", 2: "nd", 3: "rd"}.get(d % 10, "th")
        date_txt = f"{d}{suf} {MONTHS[dm.group(2)[:3].lower()]}, {dm.group(3)}"
    else:
        warn("Could not find the service date in the PDF.")
    title, details = parse_sermon_section(full)
    if not title:
        tm = re.search(r"Title:\s*([^\n]+)", full, re.IGNORECASE) or \
            re.search(r"LIFE IMPACT SERVICE\s*-\s*\(([^)]+)\)", full, re.IGNORECASE)
        title = smart_title(tm.group(1)) if tm else "Sunday Worship Service"
        warn("Could not find the 'Sermon of the Week' section; the title slide may be incomplete.")
    if any(re.match(r"(?i)^date\s*:", x) for x in details):
        date_txt = ""                       # the sermon box already carries its own date
    slides.append({"type": "title", "title": title, "date": date_txt, "details": details})

    # 2. Prayer points --------------------------------------------------------
    pp = re.search(
        r"\A(.*?)(?=\n\s*['\"]?\s*Lord in the name of Jesus,\s*I come against|\n\s*WEEKDAY MEETINGS|\n\s*Monday)",
        full, re.DOTALL | re.IGNORECASE)
    points = []
    if pp:
        parts = re.split(r"\n\s*(?=\d+\.\s+)", pp.group(1).strip())
        points = [norm_par(p) for p in parts[1:] if norm_par(p)]
    if points:
        slides.append({"type": "heading_points"})
        for idx, pt in enumerate(points, 1):
            pt = re.sub(r"^\d+\.\s*", "", pt)
            ref = verse = ""
            m = re.search(r"\(([^()]+)\)[\s._\-–—*'\"]*$", pt)
            if m and re.search(r"\d+:\d+", m.group(1)):
                pt = pt[:m.start()].strip()
                ref = normalize_reference(m.group(1))
                verse = fetch_scripture_text(ref)
                if not verse:
                    warn(f"No verse text found for '{ref}' (check the reference).")
            slides.append({"type": "point", "n": idx, "body": pt, "ref": ref, "verse": verse})
    else:
        warn("Could not find the prayer points.")

    # 3. Confessions for the week ----------------------------------------------
    cf = section(full, r"CONFESSIONS FOR THE WEEK", r"(?=Current Events|OUR SLOGAN|CONGREGATIONAL\s*\(SONG\)|PROPHE[CT]+IC DECLARATION|\Z)")
    if cf and cf.strip():
        paras = [norm_par(p) for p in re.split(r"\n\s*\n", cf.strip()) if norm_par(p)]
        chunks = []
        for p in paras:
            if chunks and len(p) < 45 and len(chunks[-1]) + len(p) < MAX_CHARS_TEXT + 40:
                chunks[-1] = chunks[-1] + " " + p
            else:
                chunks.extend(chunk_sentences(split_sentences(p), MAX_CHARS_TEXT))
        slides.append({"type": "heading_confessions"})
        for c in chunks:
            slides.append({"type": "confession", "body": c})
    else:
        warn("Could not find the confessions for the week.")
    return slides


def check_slides(slides):
    """Warn about text that looks wrong, so it can be fixed before Sunday."""
    for n, d in enumerate(slides, 1):
        pieces = []
        for key in ("title", "date", "body"):
            if d.get(key):
                pieces.append(d[key])
        pieces.extend(d.get("details", []))
        label = d["type"] if d["type"] != "point" else f"prayer point {d.get('n')}"
        for t in pieces:
            if "_" in t:
                warn(f"Slide {n} ({label}): stray underscore _ in the text.")
            m = re.search(r"(?<![\w'’])(?!(?:a|I|A|O)\b)([A-Za-z]) ([a-z]{2,})\b", t)
            if m:
                warn(f"Slide {n} ({label}): possible split word '{m.group(0)}'.")
            if d["type"] == "point" and t is d.get("body") and re.search(r"\d+:\d+", t):
                warn(f"Slide {n} ({label}): a verse reference was left in the text and not recognised.")
            if re.search(r"\.\.|,,|;;", t):
                warn(f"Slide {n} ({label}): doubled punctuation.")


# --------------------------------------------------------------------------
# Building the deck from the template
# --------------------------------------------------------------------------
def _text_shapes(slide):
    return sorted([s for s in slide.shapes if s.has_text_frame and s.text_frame.text.strip()],
                  key=lambda s: s.top)


def _paras(shape):
    return shape._element.find(qn("p:txBody")).findall(qn("a:p"))


def find_prototypes(prs):
    protos = {}
    for s in prs.slides:
        shs = _text_shapes(s)
        texts = " | ".join(sh.text_frame.text.strip() for sh in shs).upper()
        has_rule = any(sh.shape_type == 1 and not (sh.has_text_frame and sh.text_frame.text.strip())
                       for sh in s.shapes)
        if "FOR THE WEEK" in texts and "PRAYER POINTS" in texts:
            protos.setdefault("heading_points", s)
        elif "FOR THE WEEK" in texts and "CONFESSIONS" in texts:
            protos.setdefault("heading_confessions", s)
        elif has_rule and len(shs) >= 2:
            protos.setdefault("title", s)
        elif len(shs) == 2 and len(_paras(shs[1])) >= 2:
            protos.setdefault("point", s)
        elif len(shs) == 1:
            protos.setdefault("confession", s)
    return protos


def clone_slide(prs, proto):
    new = prs.slides.add_slide(proto.slide_layout)
    for sh in list(new.shapes):
        sh._element.getparent().remove(sh._element)
    cSld = new._element.find(qn("p:cSld"))
    bg = proto._element.find(qn("p:cSld")).find(qn("p:bg"))
    if bg is not None:
        nbg = copy.deepcopy(bg)
        for blip in nbg.iter(qn("a:blip")):
            rid = blip.get(qn("r:embed"))
            if rid:
                part = proto.part.related_part(rid)
                blip.set(qn("r:embed"), new.part.relate_to(part, RT.IMAGE))
        cSld.insert(0, nbg)
    tree = new.shapes._spTree
    for el in proto.shapes._spTree:
        if el.tag in (qn("p:sp"), qn("p:pic"), qn("p:grpSp"), qn("p:cxnSp")):
            tree.append(copy.deepcopy(el))
    return new


def _set_sz(el, size_pt):
    if el is not None and size_pt:
        el.set("sz", str(int(round(size_pt * 100))))


def _fill_paragraph(p, text, size=None, lnspc=None):
    """Keep the paragraph and its first run's formatting; replace the words."""
    runs = p.findall(qn("a:r"))
    for extra in runs[1:]:
        p.remove(extra)
    for br in p.findall(qn("a:br")):
        p.remove(br)
    r = runs[0]
    r.find(qn("a:t")).text = text
    rpr = r.find(qn("a:rPr"))
    if rpr is not None and "err" in rpr.attrib:
        del rpr.attrib["err"]
    _set_sz(rpr, size)
    _set_sz(p.find(qn("a:endParaRPr")), size)
    if lnspc is not None:
        el = p.find(qn("a:pPr") + "/" + qn("a:lnSpc") + "/" + qn("a:spcPct"))
        if el is not None:
            el.set("val", str(int(lnspc * 100000)))


def set_paragraphs(shape, items, size=None, template_index=0):
    """Replace all paragraphs of `shape`. items: text, or (text, size, line_spacing)."""
    txBody = shape._element.find(qn("p:txBody"))
    paras = txBody.findall(qn("a:p"))
    proto_p = copy.deepcopy(paras[min(template_index, len(paras) - 1)])
    for p in paras:
        txBody.remove(p)
    for it in items:
        text, sz, ls = (it, size, None) if isinstance(it, str) else (it + (None,) * 3)[:3]
        p = copy.deepcopy(proto_p)
        _fill_paragraph(p, text, sz if sz else size, ls)
        txBody.append(p)


def set_box(shape, x=None, y=None, w=None, h=None, anchor=None, insets=None):
    if x is not None:
        shape.left = Inches(x)
    if y is not None:
        shape.top = Inches(y)
    if w is not None:
        shape.width = Inches(w)
    if h is not None:
        shape.height = Inches(h)
    bodyPr = shape._element.find(qn("p:txBody")).find(qn("a:bodyPr"))
    if anchor:
        bodyPr.set("anchor", anchor)
    if insets is not None:
        bodyPr.set("lIns", str(int(insets * 914400)))
        bodyPr.set("rIns", str(int(insets * 914400)))
    for tag in ("a:spAutoFit", "a:normAutofit", "a:noAutofit"):
        for e in bodyPr.findall(qn(tag)):
            bodyPr.remove(e)
    bodyPr.append(bodyPr.makeelement(qn("a:noAutofit"), {}))


def _lnspc(shape, default=1.0):
    p = _paras(shape)[0]
    el = p.find(qn("a:pPr") + "/" + qn("a:lnSpc") + "/" + qn("a:spcPct"))
    return int(el.get("val")) / 100000.0 if el is not None else default


def _in(emu):
    return emu / 914400.0


def _lines(texts, w, sz, table=_W_BOLD):
    return sum(count_lines(t, w, sz, table) for t in texts)


_LABEL_RE = re.compile(r"^[A-Za-z][A-Za-z .]{1,24}:")


def _rule_colour(slide):
    """Accent colour of the little rule on the title slide (falls back to orange)."""
    for sh in slide.shapes:
        if not (sh.has_text_frame and sh.text_frame.text.strip()):
            for c in sh._element.iter(qn("a:srgbClr")):
                return c.get("val")
    return "F59E0B"


def plan_subtitle(d, accent):
    """Turn the Sermon-of-the-Week lines into styled lines: (text, size, colour, bold, italic, space_before_pt, letter_spacing)."""
    LIGHT, MUTED = "FAF7F2", "A8A29E"
    lines = []
    for x in d["details"]:                                   # tidy the PDF's lost dashes, e.g. '8:30AM 11:30AM'
        x = re.sub(r"(\d{1,2}:\d{2}\s*[AaPp][Mm])\s+(?=\d{1,2}:\d{2})", lambda m: m.group(1) + " – ", x)
        x = re.sub(r"(\d)\s*[-\u2013\u2014]\s*(\d)", lambda m: m.group(1) + "–" + m.group(2), x) if "Date" not in x[:6] else x
        lines.append(x.strip())
    merged = []                                              # a line with no label that starts with a time belongs to the line before
    for x in lines:
        if merged and not _LABEL_RE.match(x) and re.match(r"^\d{1,2}:\d{2}", x) and _LABEL_RE.match(merged[-1]):
            merged[-1] += "  \u00b7  " + x
        else:
            merged.append(x)
    plan = []
    if d["date"]:
        plan.append((d["date"], 30, MUTED, True, False, 8, 0))
    seen_main = False
    for i, x in enumerate(merged):
        low = x.lower().rstrip(".:")
        if low == "presents":
            plan.append((x.upper(), 16, accent, True, False, 10, 400))
        elif _LABEL_RE.match(x) and x.lower().startswith(("theme", "topic")):
            plan.append((x, 26, LIGHT, True, False, 14, 0))
        elif _LABEL_RE.match(x):
            plan.append((x, 20, MUTED, True, False, 8, 0))
        elif not seen_main and not any(_LABEL_RE.match(y) for y in merged[:i]):
            seen_main = True                                  # the event name, e.g. '4 DAYS OF DIVINE ENCOUNTER'
            plan.append((x, 30, LIGHT, True, False, 6, 0))
        else:
            plan.append((x, 22, accent, True, True, 16, 0))   # closing slogan
    return plan


def _style_para(p, colour, bold, italic, space_before, letter_sp):
    r = p.find(qn("a:r"))
    rpr = r.find(qn("a:rPr"))
    rpr.set("b", "1" if bold else "0")
    rpr.set("i", "1" if italic else "0")
    if letter_sp:
        rpr.set("spc", str(letter_sp))
    for c in rpr.iter(qn("a:srgbClr")):
        c.set("val", colour)
    sb = p.find(qn("a:pPr") + "/" + qn("a:spcBef") + "/" + qn("a:spcPts"))
    if sb is not None:
        sb.set("val", str(int(space_before * 100)))


def fill_title(s, d):
    shs = _text_shapes(s)
    title, sub = shs[0], shs[1]
    accent = _rule_colour(s)
    W, X = 11.13, 1.1
    tsz = 34.0
    for sz in size_range(54, 34):                           # biggest title size that fits on at most 2 lines
        if count_lines(d["title"], W, sz) <= 2:
            tsz = sz
            break
    t_ln = _lnspc(title)
    t_h = count_lines(d["title"], W, tsz) * tsz * t_ln * LINE_K / 72.0
    plan = plan_subtitle(d, accent)
    LN = 1.15
    top_limit, avail = 0.55, 4.95                            # keep clear of the orange rule at y = 5.9in

    def plan_h(scale):
        h = 0.0
        for (t, sz, col, b, it, sp, ls) in plan:
            z = max(12.0, sz * scale)
            h += count_lines(t, W, z) * z * LN * LINE_K / 72.0 + sp * scale / 72.0
        return h

    scale = 1.0
    while scale > 0.5 and t_h + 0.15 + plan_h(scale) > avail:
        scale -= 0.04
    sub_h = plan_h(scale)
    total = t_h + (0.15 + sub_h if plan else 0)
    y0 = top_limit + max(0.0, (avail - total) / 2)
    set_paragraphs(title, [d["title"]], tsz)
    set_box(title, x=X, w=W, y=y0, h=t_h + 0.05)
    if plan:
        set_paragraphs(sub, [(t, round(max(12.0, sz * scale), 1), LN) for (t, sz, *_r) in plan])
        for p, (t, sz, col, b, it, sp, ls) in zip(_paras(sub), plan):
            _style_para(p, col, b, it, sp * scale, ls)
        set_box(sub, x=X, w=W, y=y0 + t_h + 0.15, h=sub_h + 0.1)
    else:
        sub._element.getparent().remove(sub._element)


def fill_point(s, d):
    shs = _text_shapes(s)
    body, scrip = shs[0], shs[1]
    BW, BI = 12.36, 0.15
    bw = BW - 2 * BI
    ln = _lnspc(body)
    sw = 12.36 - 0.2
    has_ref = bool(d["ref"])
    verse = d["verse"]
    gap, top_min, bot_max = 0.3, 0.3, 7.1

    def body_h(sz):
        return max(2.0, _lines([d["body"]], bw, sz) * sz * ln * LINE_K / 72.0 + 0.7)

    def scrip_h(vsz):
        h = 24 * LINE_K / 72.0
        if verse:
            h += _lines([verse], sw, vsz, _W_REG) * vsz * LINE_K / 72.0
        return h + 0.2

    choice = None
    if not has_ref:
        for bs in size_range(36, 26):
            if body_h(bs) <= bot_max - top_min:
                choice = (bs, 24.0)
                break
    else:
        for min_v in (20, 16):                 # keep the verse readable before shrinking the prayer point
            for bs in size_range(36, 26):
                for vs in size_range(24, min_v):
                    if body_h(bs) + gap + scrip_h(vs) <= bot_max - top_min:
                        choice = (bs, vs)
                        break
                if choice:
                    break
            if choice:
                break
    if choice is None:
        choice = (26.0, 14.0)
    bs, vs = choice
    bh = body_h(bs)
    sh_ = scrip_h(vs) if has_ref else 0.0
    total = bh + (gap + sh_ if has_ref else 0)
    y0 = max(top_min, (7.5 - total) / 2)

    set_paragraphs(body, [d["body"]], bs)
    set_box(body, x=0.46, w=BW, y=y0, h=bh, anchor="ctr", insets=BI)
    if has_ref:
        txBody = scrip._element.find(qn("p:txBody"))
        paras = txBody.findall(qn("a:p"))
        ref_p, ver_p = copy.deepcopy(paras[0]), copy.deepcopy(paras[1])
        for p in paras:
            txBody.remove(p)
        _fill_paragraph(ref_p, d["ref"], 24)
        txBody.append(ref_p)
        if verse:
            _fill_paragraph(ver_p, verse, vs)
            txBody.append(ver_p)
        set_box(scrip, x=0.46, w=BW, y=y0 + bh + gap, h=sh_ + 0.1, anchor="t")
    else:
        scrip._element.getparent().remove(scrip._element)


def fill_confession(s, d):
    body = _text_shapes(s)[0]
    ln = _lnspc(body)
    W = 12.13
    size = fit_size([d["body"]], W, 5.6, size_range(36, 26), ln, _W_BOLD)
    set_paragraphs(body, [d["body"]], size)
    set_box(body, x=0.6, w=W, y=0.95, h=5.6, anchor="ctr")


FILLERS = {"title": fill_title, "point": fill_point, "confession": fill_confession,
           "heading_points": None, "heading_confessions": None}


def build_from_template(slides_data, template_path, output_pptx):
    prs = Presentation(template_path)
    n_orig = len(prs.slides)
    protos = find_prototypes(prs)
    need = {d["type"] for d in slides_data}
    missing = [k for k in need if k not in protos]
    if missing:
        raise RuntimeError("The template deck is missing these slide styles: " + ", ".join(sorted(missing)))
    for d in slides_data:
        new = clone_slide(prs, protos[d["type"]])
        fill = FILLERS[d["type"]]
        if fill:
            fill(new, d)
    sldIdLst = prs.slides._sldIdLst
    for sldId in list(sldIdLst)[:n_orig]:
        prs.part.drop_rel(sldId.rId)
        sldIdLst.remove(sldId)
    prs.save(output_pptx)



# --------------------------------------------------------------------------
def main():
    print("=" * 58)
    print("  IPHC SUNDAY SERVICE SLIDE GENERATOR")
    print("  Drag and drop the weekly order-of-service PDF onto this file")
    print("=" * 58)
    if len(sys.argv) < 2:
        input("\nNo PDF given. Press Enter to exit...")
        return
    pdf_path = sys.argv[1]
    if not os.path.isfile(pdf_path) or not pdf_path.lower().endswith(".pdf"):
        input("\nError: please drop a valid .pdf file.\nPress Enter to exit...")
        return
    # optional 2nd argument: path to a template .pptx (otherwise it is looked for next to the program)
    template_path = sys.argv[2] if len(sys.argv) > 2 and os.path.isfile(sys.argv[2]) else find_template_path()
    if not template_path:
        input("\nError: template .pptx not found (it should be bundled or next to this program).\nPress Enter to exit...")
        return
    try:
        print(f"\nReading {os.path.basename(pdf_path)} ...")
        ensure_corrections_file()
        slides_data = parse_bulletin(pdf_path)
        check_slides(slides_data)
        base = os.path.splitext(pdf_path)[0]
        conf_types = {"heading_confessions", "confession"}
        prayer_data = [d for d in slides_data if d["type"] not in conf_types]
        conf_data = [d for d in slides_data if d["type"] in conf_types]
        outputs = []
        print("Building slides ...")
        if prayer_data:
            out = base + "_Prayer_Points.pptx"
            build_from_template(prayer_data, template_path, out)
            outputs.append((out, len(prayer_data)))
        if conf_data:
            out = base + "_Confessions.pptx"
            build_from_template(conf_data, template_path, out)
            outputs.append((out, len(conf_data)))
    except PermissionError:
        input("\nCould not save - is the previous .pptx still open in PowerPoint/EasyWorship? Close it and try again.\nPress Enter to exit...")
        return
    except Exception as e:
        import traceback
        traceback.print_exc()
        input(f"\nSomething went wrong: {e}\nPress Enter to exit...")
        return
    print("\nDone!")
    for path, n in outputs:
        print(f"  {n} slides -> {path}")
    if WARNINGS:
        input("\nPlease check the warnings above (marked with !). Press Enter to exit...")
    else:
        time.sleep(2)


if __name__ == "__main__":
    main()
