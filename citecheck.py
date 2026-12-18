#!/usr/bin/env python3
"""
citecheck.py -- compare author-date citations in a paper with its reference list.

A deterministic first pass. It finds
  * ORPHANS: works cited in the text (body or footnotes) with no matching entry
    in the reference list;
  * NEAR MISSES: an orphan whose author is in the list under a different year
    or letter suffix (e.g. text says Costall 2012, list has Costall 2006);
  * UNUSED: entries in the reference list that are never cited;
  * BARE DATES: year-only citations such as "(2000, 649)" whose author has to be
    read from the surrounding text. The script guesses an author where it can,
    but these always need a human look.

It is meant for author-date styles (Chicago author-date, APA, Harvard, and the
usual philosophy variants). It does not handle numbered styles ([1], [2]), and
it does not check whether reference entries are correct (volumes, pages, DOIs).
Expect some false alarms: treat the output as a list of things to look at, not
as a verdict.

Input: .docx (read directly, including footnotes and endnotes; no pandoc
needed), .md or .txt (e.g. pandoc or pdftotext output), or .pdf (needs
pdftotext on the PATH).

Usage:
    python3 citecheck.py paper.docx
    python3 citecheck.py paper.md -o paper-citecheck.md
    python3 citecheck.py paper.pdf --refs-heading "Works Cited"
    python3 citecheck.py paper.docx --verbose    # also list every citation found

Requires only the Python 3 standard library (3.8+).
"""

import argparse
import os
import re
import subprocess
import sys
import unicodedata
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict

# ---------------------------------------------------------------------------
# Reading the input
# ---------------------------------------------------------------------------

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _para_text(p):
    """Text of a w:p element: visible runs only (deleted text is in w:delText,
    which is skipped; field instructions are in w:instrText, also skipped)."""
    out = []
    for el in p.iter():
        if el.tag == W + "t" and el.text:
            out.append(el.text)
        elif el.tag in (W + "tab",):
            out.append(" ")
        elif el.tag in (W + "br", W + "cr"):
            out.append(" ")
        elif el.tag == W + "noBreakHyphen":
            out.append("-")
    return "".join(out)


def read_docx(path):
    """Return (body_paragraphs, note_paragraphs)."""
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        doc = ET.fromstring(z.read("word/document.xml"))
        body = [_para_text(p) for p in doc.iter(W + "p")]
        notes = []
        for part, tag in (("word/footnotes.xml", "footnote"), ("word/endnotes.xml", "endnote")):
            if part in names:
                root = ET.fromstring(z.read(part))
                for fn in root.iter(W + tag):
                    try:
                        if int(fn.get(W + "id", "0")) <= 0:
                            continue  # separators
                    except ValueError:
                        pass
                    t = " ".join(_para_text(p) for p in fn.iter(W + "p")).strip()
                    if t:
                        notes.append(t)
    return body, notes


def read_text(path):
    """Return (body_lines, note_lines) for .md/.txt. Pandoc footnote
    definitions ([^n]: ...) are treated as notes."""
    with open(path, encoding="utf-8", errors="replace") as f:
        lines = f.read().splitlines()
    body, notes = [], []
    in_note = False
    for ln in lines:
        if re.match(r"^\[\^[^\]]+\]:", ln):
            notes.append(re.sub(r"^\[\^[^\]]+\]:\s*", "", ln))
            in_note = True
        elif in_note and ln.startswith("    "):
            notes[-1] += " " + ln.strip()
        else:
            in_note = False
            body.append(ln)
    return body, notes


def read_pdf(path):
    try:
        out = subprocess.run(["pdftotext", "-enc", "UTF-8", path, "-"],
                             capture_output=True, text=True, check=True).stdout
    except (OSError, subprocess.CalledProcessError) as e:
        sys.exit(f"Could not run pdftotext on {path} ({e}). Convert the PDF to text first.")
    return out.splitlines(), []


# ---------------------------------------------------------------------------
# Splitting off the reference list
# ---------------------------------------------------------------------------

REF_HEADINGS = ["references", "bibliography", "works cited", "literature cited",
                "reference list", "works consulted", "cited works", "literature"]
STOP_HEADINGS = ["appendix", "appendices", "notes", "endnotes", "footnotes",
                 "acknowledgements", "acknowledgments", "supplementary material",
                 "tables", "figures"]


def _clean_heading(s):
    s = s.strip()
    s = re.sub(r"\\", "", s)
    s = re.sub(r"\{[^}]*\}", "", s)          # pandoc attributes {.underline}
    s = re.sub(r"^[#>\s]+", "", s)
    s = s.strip("*_[] \t:.")
    s = re.sub(r"^(?:\d+|[ivxlc]+)[.)]?\s+", "", s, flags=re.I)  # "9. References"
    s = s.strip("*_[] \t:.")
    return s.lower()


def split_refs(lines, heading=None):
    """Return (body_lines, ref_lines, after_lines, heading_index)."""
    wanted = [heading.lower()] if heading else REF_HEADINGS
    idx = None
    for i, ln in enumerate(lines):
        if len(ln.strip()) > 60:
            continue
        if _clean_heading(ln) in wanted:
            idx = i  # keep the last one
    if idx is None:
        return lines, [], [], None
    end = len(lines)
    for j in range(idx + 1, len(lines)):
        ln = lines[j]
        if len(ln.strip()) <= 60:
            h = _clean_heading(ln)
            if any(h == s or h.startswith(s + " ") for s in STOP_HEADINGS):
                end = j
                break
    return lines[:idx], lines[idx + 1:end], lines[end:], idx


ENTRY_START = re.compile(
    r"^\s*(?:[-‐‑‒–—―_]{2,}|[–—―](?=[\s.,(])|(?:(?:van|von|de|der|den|del|della|di|da|du|dos|das|le|la|ten|ter|al|el)\s+)*"
    r"[^\W\d_][\w'’\-‐‑\u00ad]*(?:\s+[^\W\d_][\w'’\-‐‑\u00ad]*){0,3},)", re.U)


def group_entries(ref_lines, one_per_line=False):
    """Turn reference-list lines into entries. Blank-line separated paragraphs
    are entries (docx, pandoc); inside a long paragraph (pdftotext), a new entry
    starts at a line that looks like 'Surname, ...' or a repeat-author dash."""
    # pandoc renders an indented list as a blockquote: "> entry" / ">"
    ref_lines = [re.sub(r"^\s*>\s?", "", ln) for ln in ref_lines]
    if one_per_line:   # .docx: every paragraph is its own entry
        ref_lines = [x for ln in ref_lines for x in (ln, "")]
    paras, cur = [], []
    for ln in ref_lines:
        if ln.strip() == "":
            if cur:
                paras.append(cur)
                cur = []
        else:
            cur.append(ln)
    if cur:
        paras.append(cur)
    entries = []
    for p in paras:
        if len(p) == 1:
            entries.append(p[0].strip())
            continue
        buf, pieces = "", []
        for ln in p:
            s = ln.strip()
            if buf and ENTRY_START.match(s) and re.search(r"[.)]\s*$|\d\s*$|\.$|(?:doi|https?:)\S*\s*$", buf.strip()):
                pieces.append(buf.strip())
                buf = s
            else:
                buf = (buf + " " + s) if buf else s
        if buf:
            pieces.append(buf.strip())
        # A piece with no year is a continuation line that merely looked like
        # an entry start ("Noûs, 37 (1), 1-24."): put it back.
        merged = []
        for pc in pieces:
            if merged and not re.search(YEAR_RE, pc, re.I) and not DASH_AUTHOR.match(pc):
                merged[-1] += " " + pc
            else:
                merged.append(pc)
        entries.extend(merged)
    out = []
    for e in entries:
        e = re.sub(r"^\s*>\s*", "", e)
        e = re.sub(r"^\s*(?:\[\d+\]|\d+\.)\s+", "", e)
        if len(e) > 8 and not re.fullmatch(r"[\W\d]+", e):
            out.append(e)
    return out


# ---------------------------------------------------------------------------
# Names and years
# ---------------------------------------------------------------------------

PARTICLES = {"van", "von", "de", "der", "den", "del", "della", "di", "da", "du",
             "dos", "das", "le", "la", "ten", "ter", "al", "el", "st", "vander"}

YEAR_RE = r"(?:1[4-9]\d\d|20\d\d)[a-z]?(?:\s?[/–-]\s?(?:1[4-9]\d\d|20\d\d|\d\d)[a-z]?)?|(?i:n\.\s?d\.|forthcoming|in press|in preparation|unpublished|manuscript)"
YEAR_ONE = re.compile(r"(?<![\d.])(1[4-9]\d\d|20\d\d)([a-z]?)(?![\d])", re.I)


def strip_accents(s):
    return "".join(c for c in unicodedata.normalize("NFKD", s) if not unicodedata.combining(c))


def name_key(name):
    """Normalise a surname for matching: accents, case, apostrophes and leading
    particles removed. 'van Elswyk' -> 'elswyk'; "D'Arms" -> 'darms'."""
    s = strip_accents(name).replace("’", "'")
    toks = s.split()
    while len(toks) > 1 and toks[0].lower().strip(".") in PARTICLES:
        toks = toks[1:]
    s = " ".join(toks)
    s = re.sub(r"['\s.]", "", s).lower()
    return s


def year_keys(ytext):
    """'1739/1978' -> ['1739','1978']; '2020a' -> ['2020a']; 'n.d.' -> ['nd']."""
    y = ytext.strip().lower()
    if re.match(r"n\.?\s?d\.?", y):
        return ["nd"]
    if y.startswith("forthcoming") or y.startswith("in press") or y.startswith("in prep"):
        return ["forthcoming"]
    if y in ("unpublished", "manuscript"):
        return ["unpublished"]
    ys = YEAR_ONE.findall(y)
    out = [a + b.lower() for a, b in ys]
    # '2010-11' style second part
    m = re.match(r"(\d{4})[a-z]?\s?[/–-]\s?(\d\d)$", y)
    if m:
        out = [m.group(1), m.group(1)[:2] + m.group(2)]
    return out or [y]


DASH_AUTHOR = re.compile(r"^\s*(?:[-‐‑‒–—―_]{2,}|[–—―](?=[\s.,(]))\s*[.,]?")


class Ref:
    def __init__(self, text, first, authors, years, ok, multi=False):
        self.text, self.first, self.authors, self.years, self.ok = text, first, authors, years, ok
        self.multi = multi      # more than one author
        self.cited = 0


def parse_reference(entry, prev_first, prev_authors):
    """Extract first-author key, all author keys, and years from one entry."""
    text = entry
    repeat = bool(DASH_AUTHOR.match(text))
    # Locate the year: first year-like token after the author part.
    ym = re.search(r"\(?\b(" + YEAR_RE + r")\)?", text, re.I)
    if not ym:
        if repeat:
            return Ref(entry, prev_first, prev_authors, [], False)
        f0 = re.split(r"[,.]", text, maxsplit=1)[0].strip().strip("*_[]")
        return Ref(entry, name_key(f0) if f0 else None, [], [], False)
    author_part = text[:ym.start()]
    years = year_keys(ym.group(1))
    # "(1972) 1980", "[1972] 1980": original and reprint dates both count
    more = re.match(r"\s*[\])]?\s*[.,]?\s*\[?((?:1[4-9]\d\d|20\d\d)[a-z]?)(?![\d])", text[ym.end():ym.end() + 12])
    if more:
        years += year_keys(more.group(1))
    if repeat:
        first, authors = prev_first, list(prev_authors)
        extra = DASH_AUTHOR.sub("", author_part)
        authors += [name_key(w) for w in re.findall(r"[^\W\d_][\w'’\-‐‑\u00ad]+", extra)
                    if w[0].isupper() and len(w) > 1]
    else:
        ap = re.sub(r"\(eds?\.?\)|\beds?\.|\btrans\.|\bed\.", " ", author_part, flags=re.I)
        if "," in ap:
            first_raw = ap.split(",")[0]
        else:
            first_raw = ap.strip().rstrip(".").split(" ")[-1] if ap.strip() else ""
            # "Plato." / "Aristotle" / "Ásta"
        first_raw = first_raw.strip().strip(".*_[]")
        first = name_key(first_raw) if first_raw else None
        authors = [first] if first else []
        # all capitalised words in the author part (co-authors, either order)
        for w in re.findall(r"[^\W\d_][\w'’\-‐‑\u00ad]+", ap):
            if w[0].isupper() and len(w) > 1:
                k = name_key(w)
                if k not in authors:
                    authors.append(k)
    ok = bool(first) and bool(years)
    multi = bool(re.search(r"&|\band\b|et al", author_part)) if not repeat else bool(re.search(r"&|\band\b", author_part))
    return Ref(entry, first, authors, years, ok, multi)


# ---------------------------------------------------------------------------
# Finding citations
# ---------------------------------------------------------------------------

# A surname: optional lowercase particles, then a capitalised word (letters,
# apostrophes, hyphens), e.g. "van Elswyk", "D'Arms", "Lasonen-Aarnio", "Ásta".
SURNAME = (r"(?:(?:[A-Z]\.\s?){1,3}\s*)?"
           r"(?:(?:[Vv]an|[Vv]on|[Dd]e|[Dd]er|[Dd]en|[Dd]el|[Dd]ella|[Dd]i|[Dd]a|[Dd]u|dos|das|[Ll]e|[Ll]a|ten|ter|al|el)\s+)*"
           r"(?:[A-Z]|[À-ÖØ-Þ]|[ĀĂĄĆĈĊČĎĐĒĔĖĘĚĜĞĠĢĤĦĨĪĬĮİĴĶĹĻĽĿŁŃŅŇŊŌŎŐŒŔŖŘŚŜŞŠŢŤŦŨŪŬŮŰŲŴŶŸŹŻŽ])"
           r"[\w'’\-‐‑\u00ad]*\w"
           r"(?:\s+(?:[A-Z]|[À-ÖØ-Þ])[\w'’\-‐‑\u00ad]*\w){0,2}")
AUTHORS = (rf"{SURNAME}(?:\s*,\s*{SURNAME})*(?:\s*,?\s+(?:and|&)\s+{SURNAME})?(?:\s+et\s+al\.?)?")
YEARS = rf"(?:{YEAR_RE})(?:\s*(?:,|&|\band\b)\s*(?:{YEAR_RE}))*"
LEADIN = r"(?:(?:see|cf\.?|e\.g\.|i\.e\.|also|esp\.?|especially|compare|contra|pace|following|after|but|and|although|though|as in|for example|for discussion|for more|for a review|discussed in|quoted in|qtd\.? in|cited in|among others|inter alia)\s*,?\s+)*"

PAREN_CHUNK = re.compile(rf"^\s*(?i:{LEADIN})(?P<auth>{AUTHORS})(?:['’]s)?\s*,?\s*\(?(?P<years>{YEARS})\)?")
BARE_CHUNK = re.compile(rf"^\s*{LEADIN}(?P<years>{YEARS})(?P<rest>\s*[,:][^()]{{0,40}})?\s*$", re.I)
UNBRACKETED = re.compile(rf"(?<![\w'’\-‐‑\u00ad])(?P<auth>{AUTHORS})(?:['’]s)?,?\s+(?P<years>(?:1[4-9]\d\d|20\d\d)[a-z]?(?:\s*(?:,|&)\s*(?:1[4-9]\d\d|20\d\d)[a-z]?)*)(?![\w])")
NARRATIVE_BEFORE = re.compile(rf"(?<![\w'’\-‐‑\u00ad])(?P<auth>{AUTHORS})(?:['’]s?)?\s*$")

STOPWORDS = {"the", "in", "see", "this", "that", "these", "those", "and", "but", "as",
             "chapter", "section", "sections", "figure", "table", "appendix", "part",
             "note", "footnote", "volume", "vol", "edition", "ed", "p", "pp", "cf",
             "i", "we", "it", "on", "for", "of", "to", "a", "an", "since", "until",
             "after", "before", "by", "from", "january", "february", "march", "april",
             "may", "june", "july", "august", "september", "october", "november",
             "december", "spring", "summer", "fall", "autumn", "winter", "ad", "bc",
             "bce", "ce", "c", "ca", "circa", "around", "about", "eg", "ie", "so",
             "also", "however", "thus", "here", "there", "then", "when", "where",
             "while", "if", "though", "although", "because", "both", "each", "all",
             "some", "most", "many", "few", "one", "two", "three", "my", "our",
             "his", "her", "their", "its", "what", "which", "who", "whom", "how",
             "first", "second", "third", "fourth", "finally", "recently", "similarly",
             "likewise", "indeed", "moreover", "famously", "notably", "unlike", "like",
             "against", "contra", "pace", "following", "according", "compare", "consider",
             "nonetheless", "nevertheless", "instead", "rather", "again", "later",
             "earlier", "elsewhere", "originally", "importantly", "crucially", "yet",
             "still", "even", "only", "just", "now", "today", "recall", "note", "notice"}


def clean_for_scan(s):
    s = re.sub(r"\[\^[^\]]+\]", " ", s)                 # pandoc footnote refs
    s = re.sub(r"\\([\[\]()*_'\"$])", r"\1", s)         # pandoc escapes
    s = re.sub(r"[*_]{1,3}(?=\S)|(?<=\S)[*_]{1,3}", "", s)  # emphasis markers
    s = re.sub(r"\{[.#][^}]*\}", "", s)                 # pandoc attributes
    s = s.replace("\u00a0", " ")
    # "[1974] 1999" (original date, edition used) -> "1974/1999"
    s = re.sub(r"\[((?:1[4-9]|20)\d\d)\]\s*((?:1[4-9]|20)\d\d[a-z]?)", r"\1/\2", s)
    return s


def split_authors(auth):
    """'Lewis and Langton' -> ['Lewis','Langton']; 'Smith et al.' -> ['Smith'];
    'Brown, Smith, and Jones' -> three names."""
    a = re.sub(r"\s+et\s+al\.?", "", auth, flags=re.I)
    parts = re.split(r"\s*,\s*(?:and\s+|&\s+)?|\s+(?:and|&)\s+", a)
    out = []
    for p in parts:
        p = re.sub(r"['’]s?$", "", p.strip())
        p = re.sub(r"^(?:[A-Z]\.\s?)+", "", p).strip()
        toks = p.split()
        while len(toks) > 1 and strip_accents(toks[0]).lower().strip(".,") in STOPWORDS:
            toks = toks[1:]     # "Following Simonton" -> "Simonton"
        p = " ".join(toks)
        if not p:
            continue
        if strip_accents(p.split()[-1]).lower().strip(".") in STOPWORDS:
            if not out:      # leading sentence word ("First, Whiting (2017)")
                continue
        out.append(p)
    return out


def _bad_name(names):
    if not names:
        return True
    first = names[0]
    toks = first.split()
    return strip_accents(toks[-1]).lower().strip(".'’") in STOPWORDS


class Cite:
    def __init__(self, names, year, where, context, kind, etal=False):
        self.names, self.year, self.where, self.context, self.kind = names, year, where, context, kind
        self.etal = etal


def find_citations(units, where_label):
    """units: list of strings (paragraphs or notes). Returns (cites, bare)."""
    cites, bare = [], []
    for ui, raw in enumerate(units):
        text = clean_for_scan(raw)
        if not re.search(r"(?:1[4-9]\d\d|20\d\d|n\.\s?d\.|forthcoming)", text, re.I):
            continue
        where = f"{where_label} {ui + 1}"
        # 1. Parenthetical / bracketed groups containing a year.
        for m in re.finditer(r"[(\[]([^()\[\]]{0,400}?)[)\]]", text):
            inner = m.group(1)
            if not re.search(r"(?:1[4-9]\d\d|20\d\d|n\.\s?d\.|forthcoming|in press)", inner, re.I):
                continue
            ctx = text[max(0, m.start() - 70):m.end() + 10].replace("\n", " ")
            chunks = [re.sub(r"^.*?[–—]\s*(?=[A-Z])", "", c) if PAREN_CHUNK.match(c) is None else c
                      for c in re.split(r";", inner)]
            last_names = None
            for ci, chunk in enumerate(chunks):
                pm = PAREN_CHUNK.match(chunk)
                if pm and not _bad_name(split_authors(pm.group("auth"))):
                    names = split_authors(pm.group("auth"))
                    for y in re.findall(YEAR_RE, pm.group("years"), re.I):
                        cc = Cite(names, y, where, ctx, "parenthetical", "et al" in pm.group("auth"))
                        cc.pre = text[max(0, m.start() - 300):m.start()]
                        cites.append(cc)
                    last_names = names
                    continue
                bm = BARE_CHUNK.match(chunk)
                if not bm:
                    continue
                years = re.findall(YEAR_RE, bm.group("years"), re.I)
                if last_names:  # "(Schroeder 2010; 2021, ch. 7)"
                    for y in years:
                        cites.append(Cite(last_names, y, where, ctx, "parenthetical (author carried over)"))
                    continue
                if ci == 0:
                    st = max(0, m.start() - 200)
                    before = text[st:m.start()]
                    if st > 0:
                        before = re.sub(r"^\S*\s", "", before)  # drop a cut-off word
                    nm = NARRATIVE_BEFORE.search(before)
                    if nm:
                        names = split_authors(nm.group("auth"))
                        # trim a sentence-initial capitalised non-name: "In Lewis (1986)"
                        if not _bad_name(names):
                            for y in years:
                                cc = Cite(names, y, where, ctx, "narrative", "et al" in nm.group("auth"))
                                cc.pre = text[max(0, m.start() - 300):m.start()]
                                cites.append(cc)
                            last_names = names
                            continue
                for y in years:
                    bc = Cite([], y, where, ctx, "bare date")
                    bc.pre = text[max(0, m.start() - 300):m.start()]
                    bare.append(bc)
        # 2. Citations with no brackets: "see McDonald 2022; Wanderer 2023",
        #    common in footnotes. Bracketed groups are blanked out first so
        #    nothing is counted twice.
        nb = re.sub(r"[(\[][^()\[\]]{0,400}?[)\]]", lambda mm: " " * len(mm.group(0)), text)
        for m in UNBRACKETED.finditer(nb):
            names = split_authors(m.group("auth"))
            if _bad_name(names):
                continue
            ctx = text[max(0, m.start() - 60):m.end() + 30]
            for y in re.findall(YEAR_RE, m.group("years"), re.I):
                cc = Cite(names, y, where, ctx, "unbracketed", "et al" in m.group("auth"))
                cc.pre = text[max(0, m.start() - 300):m.start()]
                cites.append(cc)
    return cites, bare


# ---------------------------------------------------------------------------
# Matching
# ---------------------------------------------------------------------------

def build_index(refs):
    by_first = defaultdict(list)
    by_any = defaultdict(list)
    for r in refs:
        if r.first:
            by_first[r.first].append(r)
        for a in r.authors:
            by_any[a].append(r)
    return by_first, by_any


def match_cite(c, by_first, by_any):
    """Return ('ok', ref) / ('near', [refs], note) / ('orphan', None)."""
    if len(c.names) > 1:
        res = _match(c, by_first, by_any)
        if res[0] != "ok":
            for k in range(1, len(c.names)):
                sub = Cite(c.names[k:], c.year, c.where, c.context, c.kind)
                r2 = _match(sub, by_first, by_any)
                if r2[0] == "ok":
                    c.names = c.names[k:]
                    return r2
        return res
    return _match(c, by_first, by_any)


def _match(c, by_first, by_any):
    nm = c.names[0]
    variants = [name_key(nm)]
    toks = nm.split()
    for k in range(1, len(toks)):   # "Following Simonton" -> "Simonton"
        variants.append(name_key(" ".join(toks[k:])))
    best = None
    for v in variants:
        res = _match1(c, v, by_first, by_any)
        if res[0] == "ok":
            return res
        if res[0] == "near" and best is None:
            best = res
    return best or ("orphan", None, "")


def _match1(c, first, by_first, by_any):
    ykeys = year_keys(c.year)
    cands = by_first.get(first, [])
    others = [name_key(n) for n in c.names[1:]]
    # exact (and, if a co-author is named, prefer an entry that has them)
    exact = [r for r in cands if any(y in r.years for y in ykeys)]
    if exact:
        if others:
            withco = [r for r in exact if any(o in r.authors for o in others)]
            if withco:
                return ("ok", withco[0], "")
            alt = [r for r in cands if any(o in r.authors for o in others)]
            if alt:
                return ("near", alt, "co-authored entry has a different year")
        if c.etal or len(c.names) > 1:
            pref = [r for r in exact if r.multi]
        else:
            pref = [r for r in exact if not r.multi]
        return ("ok", (pref or exact)[0], "")
    # author present under another name position (cited as 2nd author, or the
    # list orders co-authors differently)
    for r in by_any.get(first, []):
        if any(y in r.years for y in ykeys):
            others = [name_key(n) for n in c.names[1:]]
            if not others or any(o in r.authors for o in others) or len(c.names) == 1:
                return ("ok", r, "matched on a co-author name")
    # same year, suffix problem
    base = [re.sub(r"[a-z]$", "", y) for y in ykeys]
    near = [r for r in cands if any(re.sub(r"[a-z]$", "", ry) in base for ry in r.years)]
    if near:
        return ("near", near, "letter suffix differs")
    if cands:
        return ("near", cands, "author listed, but not with this year")
    return ("orphan", None, "")


# ---------------------------------------------------------------------------
# Report
# ---------------------------------------------------------------------------

ADJ_ENDINGS = {"ian", "ean", "an", "ians", "eans", "ite", "ites", "ism", "ist"}


def guess_bare_author(c, _unused, refs):
    """For a bare date, look in the text before it for a surname that has an
    entry with this year. An exact year match (with its letter) beats a match
    on the bare year; the nearest name wins."""
    yk = year_keys(c.year)
    base = [re.sub(r"[a-z]$", "", y) for y in yk]
    pre = getattr(c, "pre", c.context)
    words = [re.sub(r"['’]s?$", "", w) for w in re.findall(r"[^\W\d_][\w'’\-‐‑]+", pre)]
    best, best_score = None, (-1, -1)
    for r in refs:
        if not r.first:
            continue
        if any(y in r.years for y in yk):
            exact = 1
        elif any(re.sub(r"[a-z]$", "", ry) in base for ry in r.years):
            exact = 0
        else:
            continue
        for i, w in enumerate(words):
            k = name_key(w)
            if k == r.first or (k.startswith(r.first) and k[len(r.first):] in ADJ_ENDINGS):
                score = (exact, i)
                if score > best_score:
                    best, best_score = r, score
    return best


def short(s, n=110):
    s = re.sub(r"\s+", " ", s).strip()
    return s if len(s) <= n else s[: n - 1] + "…"


def run(path, heading=None, verbose=False):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".docx":
        body, notes = read_docx(path)
    elif ext == ".pdf":
        body, notes = read_pdf(path)
    else:
        body, notes = read_text(path)

    body_lines, ref_lines, after, hidx = split_refs(body, heading)
    report = []
    title = os.path.basename(path)
    report.append(f"# Citation check: {title}\n")
    if hidx is None:
        report.append("**Could not find a reference-list heading** (tried: "
                      + ", ".join(REF_HEADINGS) + "). Use --refs-heading to name it.\n")
        return "\n".join(report), 2

    entries = group_entries(ref_lines, one_per_line=(ext == ".docx"))
    refs, prev_first, prev_auth = [], None, []
    for e in entries:
        r = parse_reference(clean_for_scan(e), prev_first, prev_auth)
        r.text = e
        refs.append(r)
        if r.first:
            prev_first, prev_auth = r.first, r.authors
    good = [r for r in refs if r.ok]
    by_first, by_any = build_index(good)

    # Paragraphs after the reference list (appendices etc.) still get scanned.
    scan_body = body_lines + after
    # For .md/.txt the units are lines; for pdftotext, join to paragraphs so
    # that parentheses broken across lines are seen whole.
    if ext in (".pdf", ".txt"):
        units, cur = [], []
        for ln in scan_body:
            if ln.strip():
                cur.append(ln.strip())
            elif cur:
                units.append(" ".join(cur))
                cur = []
        if cur:
            units.append(" ".join(cur))
        scan_body = [re.sub(r"(\w)- (\w)", r"\1\2", u) for u in units]
    cites, bare = find_citations(scan_body, "para")
    nc, nb = find_citations(notes, "note")
    cites += nc
    bare += nb

    ok, near, orphan = [], [], []
    for c in cites:
        res = match_cite(c, by_first, by_any)
        if res[0] == "ok":
            res[1].cited += 1
            ok.append((c, res[1], res[2]))
        elif res[0] == "near":
            near.append((c, res[1], res[2]))
        else:
            # A "name" that is not in the list at all may be a word like
            # "Stichian" or "Theory of Creativity"; if the preceding text names
            # a listed author with this year, treat it as a bare date.
            if name_key(c.names[0]) not in by_any:
                g = guess_bare_author(c, None, good)
                if g:
                    c.kind = f"read as bare date (\"{c.names[0]}\" is not a listed author)"
                    bare.append(c)
                    continue
            orphan.append(c)
    bare_rows = []
    for c in bare:
        g = guess_bare_author(c, None, good)
        if g:
            g.cited += 1
        bare_rows.append((c, g))
    unparsed_by_author = defaultdict(list)
    for r in refs:
        if not r.ok and r.first:
            unparsed_by_author[r.first].append(r)
    unused = [r for r in good if r.cited == 0]
    unparsed = [r for r in refs if not r.ok]

    def dedupe(rows, keyf):
        seen, out = {}, []
        for row in rows:
            k = keyf(row)
            if k in seen:
                seen[k][1].append(row[0].where if isinstance(row, tuple) else row.where)
                continue
            item = [row, [row[0].where if isinstance(row, tuple) else row.where]]
            seen[k] = item
            out.append(item)
        return out

    report.append(f"Reference list: {len(refs)} entries parsed "
                  f"({len(unparsed)} could not be parsed). Citations found: {len(cites)} "
                  f"with an author, {len(bare)} bare dates. Body paragraphs scanned: {len(scan_body)}; "
                  f"notes scanned: {len(notes)}.\n")
    report.append(f"**Summary:** {len({(name_key(c.names[0]), c.year) for c in orphan})} orphan(s), "
                  f"{len({(name_key(c.names[0]), c.year) for c, _, _ in near})} near miss(es), "
                  f"{len(unused)} unused reference(s), {len(bare)} bare date(s) to check.\n")

    report.append("## Orphans: cited, not in the reference list\n")
    rows = dedupe(orphan, lambda c: (name_key(c.names[0]), c.year.lower()))
    if not rows:
        report.append("None found.\n")
    for (c, wheres) in rows:
        hint = ""
        if name_key(c.names[0]) in unparsed_by_author:
            hint = " (an entry for this author exists but has no year the script could read)"
        report.append(f"- **{' & '.join(c.names)} {c.year}** ({', '.join(dict.fromkeys(wheres))}){hint}: "
                      f"\"{short(c.context)}\"")
    report.append("")

    report.append("## Near misses: author in the list, but year or suffix differs\n")
    rows = dedupe(near, lambda t: (name_key(t[0].names[0]), t[0].year.lower()))
    if not rows:
        report.append("None found.\n")
    for (t, wheres) in rows:
        c, rs, note = t
        listed = "; ".join(sorted({f"{r.first} {'/'.join(r.years)}" for r in rs}))
        report.append(f"- **{' & '.join(c.names)} {c.year}** ({', '.join(dict.fromkeys(wheres))}): {note}. "
                      f"Listed: {listed}. Context: \"{short(c.context, 90)}\"")
    report.append("")

    report.append("## Unused: in the reference list, never cited\n")
    if not unused:
        report.append("None found.\n")
    for r in unused:
        report.append(f"- {short(r.text, 140)}")
    report.append("")

    report.append("## Bare dates: year-only citations (check by reading)\n")
    if not bare_rows:
        report.append("None found.\n")
    unguessed = [(c, g) for c, g in bare_rows if not g]
    guessed = [(c, g) for c, g in bare_rows if g]
    if unguessed:
        report.append("No author found nearby (most likely to be a problem):\n")
    for c, g in unguessed:
        report.append(f"- **{c.year}** ({c.where}): \"{short(c.context, 100)}\"")
    if guessed:
        report.append("\nAuthor guessed from the preceding text (usually fine; skim):\n")
    for c, g in guessed:
        note = f"; {c.kind}" if c.kind.startswith("read as") else ""
        if not re.search(r"[a-z]$", c.year) and any(re.search(r"\d[a-z]$", y) for y in g.years):
            note += "; AMBIGUOUS: the list has letter-suffixed years for this author"
        report.append(f"- {c.year} ({c.where}) -> {short(g.text, 60)}{note}")
    report.append("")

    if unparsed:
        report.append("## Reference entries the script could not parse\n")
        report.append("These were left out of the matching; check them by eye.\n")
        for r in unparsed:
            report.append(f"- {short(r.text, 140)}")
        report.append("")

    if verbose:
        report.append("## All matched citations\n")
        for c, r, note in ok:
            extra = f" ({note})" if note else ""
            report.append(f"- {' & '.join(c.names)} {c.year} -> {short(r.text, 70)} [{c.where}]{extra}")
        report.append("")

    report.append("---\nDeterministic check by citecheck.py. It can miss citations in unusual "
                  "forms and can raise false alarms (bare years that are not citations, unusual "
                  "name forms, multi-word surnames). Treat it as a list of things to look at.")
    status = 1 if (orphan or near) else 0
    return "\n".join(report) + "\n", status


def main():
    ap = argparse.ArgumentParser(description="Compare author-date citations with the reference list.")
    ap.add_argument("paper", help=".docx, .md, .txt or .pdf")
    ap.add_argument("-o", "--output", help="write the report here instead of printing it")
    ap.add_argument("--refs-heading", help="the reference-list heading, if not a standard one")
    ap.add_argument("--verbose", action="store_true", help="also list every matched citation")
    a = ap.parse_args()
    text, status = run(a.paper, a.refs_heading, a.verbose)
    if a.output:
        with open(a.output, "w", encoding="utf-8") as f:
            f.write(text)
        print(f"wrote {a.output}")
    else:
        sys.stdout.write(text)
    sys.exit(status if status == 2 else 0)


if __name__ == "__main__":
    main()
