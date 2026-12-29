#!/usr/bin/env python3
"""
keyword_generator.py

Assigns keywords to academic papers (PDF) and writes them to an Excel file
together with each paper's title and authors.

The method is rule based: it works offline, uses no AI and always gives the
same result for the same inputs and settings.

How a keyword is chosen
-----------------------
(Version 3. A word is no longer counted where it is
 part of a longer phrase, equivalent dictionary keywords can be grouped, the
 dictionary has a smaller head start and words split into pieces are repaired.)

1. The PDF text is split into sections: title, the paper's own "Keywords:"
   line, abstract, introduction, conclusions and the remaining body text.
2. Candidate keywords are (a) every term of the keyword dictionary found in
   the text and (b) new phrases of 1 to N words that contain no stopword.
3. Each candidate gets a score:

       score = sum over sections( section_weight * repetition(count) )
               * (1 + dictionary_bonus * term_weight)   if it is a dictionary term
               * (1 + phrase_length_bonus * (words - 1))
               * single_word_factor            if it is a new one-word keyword

4. The best scoring candidates are kept, skipping any that is contained in
   (or contains) a keyword already chosen, and any new phrase that would
   repeat a word already used in max_keywords_sharing_a_word keywords.

term_weight (0 to 1) reflects how often the term is used in the literature,
taken from a count column of the dictionary (see "dictionary_weighting").

All numbers are read from config.json; word lists are plain text files.

Usage
-----
    python keyword_generator.py                      # reads ./pdfs
    python keyword_generator.py my_papers -o out.xlsx -d my_dictionary.xlsx
"""

from __future__ import annotations

import argparse
import csv
import json
import math
import re
import sys
import unicodedata
from collections import Counter, defaultdict
from pathlib import Path

try:
    from pdfminer.high_level import extract_pages
    from pdfminer.layout import LAParams, LTChar, LTFigure, LTTextBoxHorizontal, LTTextLineHorizontal
    from pdfminer.pdfdocument import PDFDocument
    from pdfminer.pdfparser import PDFParser
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Alignment, Font
except ImportError as exc:  # pragma: no cover
    sys.exit(
        f"Missing library ({exc.name}). Install the requirements first:\n"
        "    pip install -r requirements.txt"
    )

__version__ = "3.0.0"
__author__ = "Jorge Soria Ruiz-Ogarrio, Carlos Estévez-Mendoza, Miguel Martín Parra"
__license__ = "MIT"
# If you use this script or its results, cite it: see README.md and CITATION.cff.

SECTIONS = ["title", "author_keywords", "abstract", "introduction", "conclusions", "body"]

DEFAULT_CONFIG = {
    "keywords_per_paper": 5,
    "max_words_per_keyword": 5,
    "section_weights": {
        "title": 5.0,
        "author_keywords": 4.0,
        "abstract": 3.0,
        "introduction": 2.0,
        "conclusions": 2.0,
        "body": 1.0,
    },
    "dictionary_bonus": 1.0,
    "dictionary_weighting": "equivalents",
    "dictionary_min_weight": 0.25,
    "max_new_keywords": None,
    "repetition": "log",
    "phrase_length_bonus": 0.3,
    "single_word_factor": 0.5,
    "single_word_factor_dictionary": 0.7,
    "count_inside_longer_phrases": False,
    "reserved_new_keywords": 1,
    "reserved_new_min_ratio": 0.5,
    "max_keywords_sharing_a_word": 2,
    "min_count_for_new_keyword": 2,
    "fallback_fraction": 0.1,
    "max_introduction_words": 2000,
    "dictionary_file": "dictionary.csv",
    "dictionary_column": 1,
    "dictionary_count_column": 2,
    "dictionary_equivalents_column": 3,
    "dictionary_group_column": 4,
    "synonyms_file": "",
    "repair_split_words": True,
    "english_words_file": "english_words.txt",
    "stopwords_file": "stopwords.txt",
    "generic_words_file": "generic_words.txt",
}

# Fixed internal limits (rarely worth changing).
ABSTRACT_MAX_WORDS = 500      # an abstract with no clear end is cut here
SUBPHRASE_ABSORB_RATIO = 0.8  # "convolutional neural" is dropped when it almost
                              # always occurs inside "convolutional neural network"
DETAIL_ROWS_PER_PAPER = 15    # candidates listed per paper in the Details sheet
SPLIT_PAGE_SHARE = 0.08       # a page is repaired when joining pieces removes this share of its words
SPLIT_PAGE_MIN_WORDS = 30

# Filled when the dictionary and the English word list are loaded.
GROUPS = {}         # key of a dictionary term -> key of its group of equivalent keywords
GROUP_NAMES = {}    # key of a group -> the keyword shown for the whole group
ENGLISH_WORDS = set()


# --------------------------------------------------------------------------
# Settings and word lists
# --------------------------------------------------------------------------

def load_config(path: Path) -> dict:
    config = json.loads(json.dumps(DEFAULT_CONFIG))  # deep copy
    if path.exists():
        with open(path, encoding="utf-8") as handle:
            user = json.load(handle)
        for key, value in user.items():
            if key == "section_weights":
                config["section_weights"].update(value)
            else:
                config[key] = value
    else:
        print(f"Note: {path} not found, using built-in default settings.")
    if config["dictionary_weighting"] not in ("equivalents", "count", "equal"):
        sys.exit('config: "dictionary_weighting" must be "equivalents", "count" or "equal".')
    if config["repetition"] not in ("log", "sqrt", "linear"):
        sys.exit('config: "repetition" must be "log", "sqrt" or "linear".')
    return config


def load_word_list(path: Path) -> set:
    if not path.exists():
        print(f"Note: word list {path} not found, continuing without it.")
        return set()
    words = set()
    with open(path, encoding="utf-8-sig") as handle:
        for line in handle:
            line = line.strip().lower()
            if line and not line.startswith("#"):
                words.add(unicodedata.normalize("NFKC", line))
    return words


def to_number(value) -> float:
    try:
        number = float(str(value).strip().replace(" ", "").replace(",", "."))
        return number if number > 0 else 0.0
    except (TypeError, ValueError):
        return 0.0


def term_tokens(term: str) -> list:
    """Words of a dictionary term. Punctuation separates words, as it does in the
    papers, so "tax/subsidy structure" is three words and not just "structure"."""
    return [t for t in tokenize_fragment(re.sub(r"[^\w\s'’\-]+", " ", term)) if t]


def load_synonyms(path: Path, terms: dict, counts: dict) -> int:
    """Read a synonyms file: one group of equivalent keywords per line, separated
    by semicolons. The first keyword of a line is the one shown for the group.
    Keywords that are not in the dictionary are added to it. Returns the number of groups."""
    groups = 0
    with open(path, encoding="utf-8-sig") as handle:
        for line in handle:
            names = [" ".join(name.split()) for name in re.split(r"[;\t]", line)]
            members = []
            for name in names:
                tokens = term_tokens(name)
                if tokens:
                    members.append((make_key(tokens), name))
            if len(members) < 2:
                continue
            groups += 1
            group, shown = members[0]
            group = GROUPS.get(group, group)  # the first keyword may already belong to a group
            GROUP_NAMES.setdefault(group, shown)
            for key, name in members:
                terms.setdefault(key, name)
                counts.setdefault(key, 0.0)
                GROUPS[key] = group
    return groups


def load_dictionary(path: Path, config: dict, synonyms_path: Path = None) -> tuple:
    """Read the keyword dictionary.

    Returns ({key: term as written}, {key: weight between 0 and 1}).
    An optional fourth column names the preferred keyword of a group of
    equivalent keywords ("ndc" -> "notional defined contribution"). The terms of
    a group are counted together and shown as that preferred keyword.
    The weight comes from the count column chosen with "dictionary_weighting":
    "equivalents" (count including equivalent keywords), "count" (plain count)
    or "equal" (every dictionary term weighs the same).
    """
    if not path.exists():
        print(f"Note: keyword dictionary {path} not found, all keywords will be new ones.")
        return {}, {}
    max_words = int(config["max_words_per_keyword"])
    mode = config["dictionary_weighting"]
    term_column = int(config["dictionary_column"])
    count_column = {"equivalents": int(config["dictionary_equivalents_column"]),
                    "count": int(config["dictionary_count_column"]), "equal": 0}[mode]
    rows = []
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        sheet = load_workbook(path, read_only=True, data_only=True).worksheets[0]
        for row in sheet.iter_rows(values_only=True):
            rows.append(["" if cell is None else str(cell) for cell in row])
    else:
        with open(path, encoding="utf-8-sig", newline="") as handle:
            sample = handle.read(4096)
            handle.seek(0)
            delimiter = ";" if sample.count(";") > sample.count(",") else ","
            if "\t" in sample:
                delimiter = "\t"
            rows = list(csv.reader(handle, delimiter=delimiter))

    terms, counts = {}, {}
    GROUPS.clear()
    GROUP_NAMES.clear()
    group_column = int(config.get("dictionary_group_column") or 0)
    too_long = 0
    for index, row in enumerate(rows):
        if len(row) < term_column:
            continue
        term = " ".join(row[term_column - 1].split())
        if not term:
            continue
        count = to_number(row[count_column - 1]) if count_column and len(row) >= count_column else 0.0
        if index == 0 and (term.lower() in ("keyword", "keywords", "term", "terms")
                           or (count_column and len(row) >= count_column and count == 0.0)):
            continue  # header row
        tokens = term_tokens(term)
        if not tokens:
            continue
        if len(tokens) > max_words:
            too_long += 1
            continue
        key = make_key(tokens)
        terms.setdefault(key, term)  # first spelling wins
        counts[key] = max(counts.get(key, 0.0), count)
        if group_column and len(row) >= group_column:
            name = " ".join(row[group_column - 1].split())
            name_tokens = term_tokens(name)
            if name_tokens and not (index == 0 and to_number(row[count_column - 1] if count_column
                                                             and len(row) >= count_column else "") == 0.0):
                group = make_key(name_tokens)
                GROUPS.setdefault(key, group)
                GROUP_NAMES.setdefault(group, name)
    if synonyms_path is not None:
        if synonyms_path.exists():
            print(f"Synonyms: {load_synonyms(synonyms_path, terms, counts)} groups read from {synonyms_path.name}.")
        else:
            print(f"Note: synonyms file {synonyms_path} not found, no synonyms are used.")
    if too_long:
        print(f"Note: {too_long} dictionary terms have more than {max_words} words and were ignored.")

    # Weight of each term: log-scaled share of the largest count, never below the floor.
    floor = min(max(float(config["dictionary_min_weight"]), 0.0), 1.0)
    largest = max(counts.values(), default=0.0)
    if mode != "equal" and largest <= 0 and terms:
        print(f"Note: no usable counts in column {count_column} of {path.name}; "
              "all dictionary terms get the same weight.")
    weights = {}
    for key in terms:
        if mode == "equal" or largest <= 0:
            weights[key] = 1.0
        else:
            share = math.log1p(counts[key]) / math.log1p(largest)
            weights[key] = round(floor + (1.0 - floor) * share, 6)
    # the terms of a group share the weight of its strongest member
    best = {}
    for key in terms:
        group = GROUPS.get(key, key)
        best[group] = max(best.get(group, 0.0), weights[key])
    for key in terms:
        weights[key] = best[GROUPS.get(key, key)]
    return terms, weights


# --------------------------------------------------------------------------
# Text helpers
# --------------------------------------------------------------------------

FRAGMENT_SPLIT = re.compile(r"[^\w\s'’\-]+|_+|\s[\-–—]+\s")
WORD = re.compile(r"^[^\W\d_]+(?:[\-'’][^\W\d_]+)*$")
KEEP_PLURAL = {"series", "species", "analysis", "basis", "thesis", "crisis", "bias",
               "status", "focus", "process", "access", "class", "physics", "economics",
               "mathematics", "politics", "ethics", "statistics", "news", "always"}


ACCENT_GAP = re.compile(r"\s([\u0300-\u036f])\s?([^\W\d_])")  # NFKC turns "´" into space + mark
SHORT_WORDS = set("a an and are as at be been but by can for from had has have if in into is it its may more "
                  "most no not of on one or our so some such than that the their then there these they this "
                  "those to two was we were what when which who will with would also all any both each new "
                  "other over under only first last between about after before during through per very much "
                  "many how why where while his her he she you your us my i do does did".split())
LIGATURE_WORDS = {"fi", "fl", "wifi", "hifi", "scifi", "lofi"}


def LIGATURE_JOIN(match) -> str:
    word, following = match.group(1), match.group(2)
    apart = (word.lower() in LIGATURE_WORDS and len(word) > 2) or following in SHORT_WORDS
    return word + (" " if apart else "") + following


def clean_text(text: str) -> str:
    text = unicodedata.normalize("NFKC", text)
    text = re.sub(r"\(cid:\d+\)", " ", text)
    text = text.replace("\u00ad", "").replace("’", "'").replace("‘", "'")
    # accents printed as separate marks (common in TeX PDFs): "Garc´ıa" -> "García"
    if "ı" in text or ACCENT_GAP.search(text):
        text = ACCENT_GAP.sub(lambda m: unicodedata.normalize(
            "NFC", ("i" if m.group(2) == "ı" else m.group(2)) + m.group(1)), text)
        text = text.replace("ı", "i")
    # broken ligatures: "Defi ned" -> "Defined", "bene fi t" -> "benefit", "the fi rst" -> "the first"
    text = re.sub(r"([^\W\d_]+) (fi|fl|ff|ffi|ffl) (?=[a-z])",
                  lambda m: m.group(1) + (" " if m.group(1).lower() in SHORT_WORDS else "") + m.group(2), text)
    text = re.sub(r"\b([^\W\d_]*(?:fi|fl)) ([a-z]{2,})\b", LIGATURE_JOIN, text)
    return text


def load_english_words(path: Path, dictionary: dict, stopwords: set) -> None:
    """Word list used only to repair words that a PDF stores in pieces."""
    ENGLISH_WORDS.clear()
    if not path.exists():
        print(f"Note: {path.name} not found, words split into pieces will not be repaired.")
        return
    with open(path, encoding="utf-8") as handle:
        ENGLISH_WORDS.update(line.strip().lower() for line in handle if line.strip())
    ENGLISH_WORDS.update(stopwords)
    for key in dictionary:
        ENGLISH_WORDS.update(key)
    for term in dictionary.values():
        ENGLISH_WORDS.update(part for part in re.split(r"[^a-z]+", term.lower()) if len(part) > 1)


PIECE = re.compile(r"^([^\w]*)([^\W\d_]+)([^\w]*)$")


def join_pieces(text: str) -> str:
    """'the pub lic pen sion sys tem' -> 'the public pension system'."""
    tokens = text.split(" ")
    if len(tokens) > 1 and tokens[-1] in ("-", "\u2010") and tokens[-2].isalpha():
        tokens[-2:] = [tokens[-2] + "-"]  # 'sys -' at a line end: let the next line complete it
    parts = [PIECE.match(token) for token in tokens]
    out = []
    i = 0
    while i < len(tokens):
        joined = 0
        if parts[i] and not parts[i].group(3):
            for n in range(min(5, len(tokens) - i), 1, -1):
                group = parts[i:i + n]
                if not all(group):
                    continue
                # nothing but letters between the pieces, and no capital after the first piece
                if any(m.group(3) for m in group[:-1]) or any(m.group(1) or not m.group(2).islower()
                                                              for m in group[1:]):
                    continue
                pieces = [m.group(2).lower() for m in group]
                word = "".join(pieces)
                if word not in ENGLISH_WORDS:
                    continue
                if all(piece in SHORT_WORDS or (len(piece) > 2 and piece in ENGLISH_WORDS) for piece in pieces) \
                        and any(piece in SHORT_WORDS for piece in pieces):
                    continue  # 'a part', 'in to': real words, leave them
                out.append(group[0].group(1) + "".join(m.group(2) for m in group) + group[-1].group(3))
                joined = n
                break
        if joined:
            i += joined
        else:
            out.append(tokens[i])
            i += 1
    return " ".join(out)


def repair_split_words(lines: list) -> int:
    """Rejoin words stored in pieces ("con tri bu tions"). A page is changed only
    when joining shortens it clearly, which normal text never does. Returns the
    number of repaired pages."""
    if not ENGLISH_WORDS:
        return 0
    by_page = defaultdict(list)
    for line in lines:
        by_page[line.page].append(line)
    repaired = 0
    for page in sorted(by_page):
        before = sum(len(line.text.split()) for line in by_page[page])
        if before < SPLIT_PAGE_MIN_WORDS:
            continue
        joined = [join_pieces(line.text) for line in by_page[page]]
        after = sum(len(text.split()) for text in joined)
        if after > (1.0 - SPLIT_PAGE_SHARE) * before:
            continue
        for line, text in zip(by_page[page], joined):
            line.text = text
        repaired += 1
    return repaired


def tokenize_fragment(fragment: str) -> list:
    """Lower-case words of a fragment. Anything that is not a word becomes None."""
    tokens = []
    for raw in clean_text(fragment).lower().split():
        word = raw.strip("-'")
        if word.endswith("'s"):
            word = word[:-2]
        if len(word) >= 2 and WORD.match(word):
            tokens.append(word)
        else:
            tokens.append(None)
    return tokens


def fragments(text: str) -> list:
    """Split text at punctuation and return one token list per fragment."""
    result = []
    for piece in FRAGMENT_SPLIT.split(clean_text(text)):
        tokens = tokenize_fragment(piece)
        if any(tokens):
            result.append(tokens)
    return result


def make_key(words) -> tuple:
    """Comparison key of a phrase: singular forms, hyphens treated as spaces,
    so 'power-law distributions' and 'power law distribution' are the same."""
    key = []
    for word in words:
        key.extend(singular(part) for part in word.split("-"))
    return tuple(key)


def singular(word: str) -> str:
    """Very light plural folding, so 'networks' and 'network' count together."""
    head, sep, last = word.rpartition("-")
    if len(last) <= 3 or last in KEEP_PLURAL:
        return word
    if last.endswith("ies") and len(last) > 4:
        last = last[:-3] + "y"
    elif last.endswith(("sses", "shes", "ches", "xes", "zes")):
        last = last[:-2]
    elif last.endswith("s") and not last.endswith(("ss", "us", "is")):
        last = last[:-1]
    return head + sep + last


# --------------------------------------------------------------------------
# Reading the PDF
# --------------------------------------------------------------------------

BOLD_FONT = re.compile(r"bold|black|heavy|semibold|demi|cmbx|-bd\b|\.b\b|,b\b", re.I)


class Line:
    """One text line of the PDF with the layout facts the heuristics need."""
    __slots__ = ("page", "box", "text", "size", "bold", "font", "top", "bottom", "rel")

    def __init__(self, page, box, text, size, bold, font, top, bottom, rel):
        self.page, self.box, self.text, self.size = page, box, text, size
        self.bold, self.font, self.top, self.bottom, self.rel = bold, font, top, bottom, rel


def line_text(text_line, size: float) -> str:
    """Text of a line without superscripts (footnote and affiliation marks),
    and with small capitals rejoined ("I NTRODUCTION" -> "INTRODUCTION")."""
    items = list(text_line)
    out = []
    for index, item in enumerate(items):
        if isinstance(item, LTChar):
            if item.size < 0.8 * size and not item.get_text().isspace():
                # much smaller than the line: a superscript mark; keep real small text
                # only when it is a letter run of small capitals (handled by the size vote)
                if not item.get_text().isupper():
                    continue
            out.append(item.get_text())
        else:  # LTAnno: a space or line end added by the layout analysis
            before = items[index - 1] if index else None
            after = items[index + 1] if index + 1 < len(items) else None
            if isinstance(before, LTChar) and isinstance(after, LTChar) \
                    and before.get_text().isupper() and after.get_text().isupper() \
                    and before.size > after.size * 1.1:
                continue  # gap between a capital and its small capitals
            out.append(item.get_text())
    return " ".join(clean_text("".join(out)).split())


def text_boxes(container):
    """All text boxes of a page, including those nested inside figure objects."""
    for element in container:
        if isinstance(element, LTTextBoxHorizontal):
            yield element
        elif isinstance(element, LTFigure):
            yield from text_boxes(element)


def read_pdf_lines(path: Path) -> tuple:
    """Return (lines in reading order, number of pages)."""
    lines = []
    pages = 0
    box_id = 0
    for page_number, layout in enumerate(extract_pages(str(path), laparams=LAParams(all_texts=True))):
        pages += 1
        height = float(layout.height) or 1.0
        boxes = [element for element in layout if isinstance(element, LTTextBoxHorizontal)]
        if sum(len(box.get_text()) for box in boxes) < 200:
            # Some PDFs wrap the whole page in a "figure" object. Text inside figures
            # is read only for such pages, so that chart labels stay out otherwise.
            boxes = list(text_boxes(layout))
        for element in boxes:
            box_id += 1
            for text_line in element:
                if not isinstance(text_line, LTTextLineHorizontal):
                    continue
                sizes = Counter()
                fonts = Counter()
                for ch in text_line:
                    if isinstance(ch, LTChar) and not ch.get_text().isspace():
                        sizes[round(ch.size, 1)] += 1
                        fonts[ch.fontname] += 1
                if not sizes:
                    continue
                size = sorted(sizes.items(), key=lambda kv: (-kv[1], -kv[0]))[0][0]
                font = sorted(fonts.items(), key=lambda kv: (-kv[1], kv[0]))[0][0]
                text = line_text(text_line, size)
                if len(text) < 2:
                    continue  # empty, or stray single characters (e.g. rotated margin stamps)
                lines.append(Line(page_number, box_id, text, size, bool(BOLD_FONT.search(font)), font,
                                  round(text_line.y1, 1), round(text_line.y0, 1),
                                  round(1.0 - text_line.y1 / height, 3)))
    return lines, pages


JUNK_PROPERTY = re.compile(r"(?i)^(world bank document|untitled|no job name|microsoft word\b|document\s?\d*$|"
                           r"slide \d|title$|.*\.(pdf|docx?|dvi|tex|indd|qxd)$)")


def read_pdf_metadata(path: Path) -> dict:
    try:
        with open(path, "rb") as handle:
            info = PDFDocument(PDFParser(handle)).info
        meta = {}
        for entry in info:
            for key in ("Title", "Author"):
                value = entry.get(key)
                if isinstance(value, bytes):
                    if value.startswith(b"\xfe\xff"):
                        value = value.decode("utf-16", "ignore")
                    else:
                        value = value.decode("utf-8", "ignore")
                if isinstance(value, str) and value.strip():
                    meta.setdefault(key, " ".join(clean_text(value).split()))
        if JUNK_PROPERTY.match(meta.get("Title", "")):
            del meta["Title"]  # placeholder left by the software that made the PDF
        return meta
    except Exception:
        return {}


def drop_headers_and_footers(lines: list, pages: int) -> list:
    """Remove page numbers and running heads or feet (lines repeated across pages)."""
    def norm(text):
        return re.sub(r"\d+", "#", text.lower())

    anywhere = defaultdict(set)
    at_edge = defaultdict(set)
    for line in lines:
        if len(line.text) < 120:
            anywhere[norm(line.text)].add(line.page)
            if line.rel < 0.09 or line.rel > 0.9:
                at_edge[norm(line.text)].add(line.page)
    repeated = {key for key, where in anywhere.items() if pages >= 4 and len(where) > pages / 2}
    repeated |= {key for key, where in at_edge.items() if pages >= 4 and len(where) >= max(3, pages / 4)}
    first_page = lines[0].page if lines else 0
    sizes = Counter()
    for line in lines:
        sizes[line.size] += len(line.text)
    usual = sorted(sizes.items(), key=lambda kv: (-kv[1], kv[0]))[0][0] if sizes else 10.0
    kept = []
    for line in lines:
        if line.size < 4.5:
            continue  # invisible text
        if re.fullmatch(r"[\divxlc\s\-–—|/.]*|page \d+( of \d+)?", line.text.lower()):
            continue
        edge = line.rel < 0.09 or line.rel > 0.9
        # the title and the authors are often repeated as running heads: keep
        # their first, real occurrence in the middle of the first page
        if norm(line.text) in repeated and (line.page != first_page or (edge and line.size <= usual * 1.15)):
            continue
        kept.append(line)
    return kept


# --------------------------------------------------------------------------
# Title and authors
# --------------------------------------------------------------------------

NOT_A_TITLE = re.compile(
    r"^(arxiv|doi\b|https?:|www\.|vol\.|volume\b|journal\b|proceedings\b|published\b|received\b|"
    r"accepted\b|©|copyright\b|research article|original article|review article|article$|"
    r"open access|contents lists|issn\b|university of|this (is|may be|article|paper)|citation|"
    r"(\w+ )?(discussion|working|policy|research|occasional|conference|staff) papers?\b|nber working|"
    r"electronic copy|views expressed|printed in|downloaded|chapter contents|table of contents|"
    r"contents$|pdflib|.*\bheinonline\b|.*@|social protection (&|and) jobs|labou?r studies$|"
    r"provided by|brought to you|see discussions|available (online|at)|a dissertation)", re.I)
COVER_PAGE = re.compile(
    r"downloaded from|downloaded by|citation for published version|author'?s'? (version|accepted)|"
    r"accepted manuscript|link to publication|document version|this version is available|general rights|"
    r"take down policy|your use of the jstor archive|terms and conditions of use|heinonline|"
    r"page inserted by evaluation version|see discussions, stats, and author profiles|"
    r"this document is discoverable|view metadata, citation and similar papers|expressly forbidden|"
    r"terms (&|and) conditions of access|publication details, including instructions", re.I)
AFFILIATION = re.compile(
    r"\b(universit|universidad|department|dept|institut|school|college|laborator|\blab\b|cent(er|re)\b|"
    r"faculty|research|inc\b|ltd|gmbh|corp|compan|hospital|academy|google|microsoft|corresponding|e-?mail|"
    r"abstract|street|road|avenue|box\b|usa\b|uk\b|contribut|equal|author|division|group|foundation|"
    r"ministry|agency|council|national|polytechnic|technolog|science|engineering|brain\b|team\b|"
    r"version|article|package|document|details|review|publish|journal|licen[cs]e|keywords|paper\b|"
    r"open access|copyright|rights|press\b|volume|issue\b|limitations|editor|manuscript|bank\b|"
    r"states\b|kingdom|republic|economist|professor|director|senior|fellow\b|received|revised|accepted|"
    r"online|january|february|march|april|june|july|august|september|october|november|december|"
    r"\bvia\b|\brue\b|strasse|straße|platz\b|piazza|calle\b|avenida|house\b|hall\b|building|floor\b|"
    r"economics|insurance\b|studies|affairs|sociology|statistics|mathematics|management|finance\b|business|"
    r"office|board\b|commission|organi[sz]ation|association|society|dissertation|degree|doctor|"
    r"philosophy|fulfil|chapter|contents|introduction|appendix|series|edited|eds?\b|supervisor)", re.I)
AFFILIATION_START = re.compile(r"(?i)^(\W*(department|faculty|school|institute|university|centre|center|"
                               r"adviser|advisor|head of|professor|consultant|director|ministry)\b)")
NOT_NAME_WORDS = set("the of for in on at by with from as is are was were this that these those its their "
                     "which into between about after before during through over under what when where why "
                     "how not new other first last all any both each some such than then there they our "
                     "also only very much many while would been have had but if or it be".split())
NAME_PARTICLES = {"de", "del", "della", "der", "den", "di", "da", "dos", "du", "la", "le", "van",
                  "von", "bin", "ibn", "al", "el", "ter", "ten", "y", "e", "st"}
NAME_TOKEN = re.compile(r"^[^\W\d_a-z][^\W\d_]*(?:[\-'.][^\W\d_]*)*\.?$")


def norm_letters(text: str) -> str:
    return re.sub(r"[\W\d_]+", "", unicodedata.normalize("NFKD", text).encode("ascii", "ignore").decode().lower())


def same_text(a: str, b: str) -> bool:
    """True when two normalised strings are the same title (one may be cut short)."""
    if len(a) < 12 or len(b) < 12:
        return False
    short, long = (a, b) if len(a) <= len(b) else (b, a)
    return short in long


def join_title(texts: list) -> str:
    """Join the lines of a title; a line ending in a hyphen continues a compound."""
    out = ""
    for text in texts:
        out = out + text if out.endswith("-") else (out + " " + text if out else text)
    return re.sub(r"(?<=[^\W\d_])\s?[*†‡§¶∗]+$", "", out).strip()


def front_page(lines: list) -> list:
    """Lines of the first page from top to bottom (PDFs do not always store
    them in reading order)."""
    if not lines:
        return []
    page = lines[0].page
    return sorted((line for line in lines if line.page == page), key=lambda line: line.rel)


def title_groups(front: list) -> list:
    """Blocks of consecutive lines that share size and font and are not
    separated by a large vertical gap. Returns (start, end, text, size, bold)."""
    groups = []
    i = 0
    while i < len(front):
        j = i
        while j + 1 < len(front):
            cur, nxt = front[j], front[j + 1]
            gap = cur.bottom - nxt.top
            if abs(nxt.size - cur.size) >= 0.3 or nxt.font != cur.font \
                    or gap > 1.6 * cur.size or gap < -0.5 * cur.size:
                break
            j += 1
        groups.append((i, j + 1, join_title([line.text for line in front[i:j + 1]]),
                       front[i].size, front[i].bold))
        i = j + 1
    return groups


def name_list_like(text: str) -> bool:
    """Capitalised words separated by commas or "and": probably a list of people."""
    words = [w for w in re.split(r"[\s,;&]+", re.sub(r"[\d*†‡§¶∗]+", "", text)) if w and w.lower() != "and"]
    capitalised = sum(1 for w in words if w[:1].isupper() or w.lower() in NAME_PARTICLES)
    return bool(re.search(r",|\band\b|&", text)) and len(words) >= 3 and capitalised >= 0.8 * len(words)


def continue_with_hints(front: list, groups: list, number: int, text: str, end: int, hints: list) -> tuple:
    """Add following blocks to the title for as long as a hint (file name, PDF
    properties, cover sheet) contains the longer text. Blocks from a neighbouring
    column may sit in between, so a few blocks are looked at each time."""
    progress = True
    while progress:
        progress = False
        for ahead in range(number + 1, min(number + 6, len(groups))):
            n_start, n_end, n_text, n_size, n_bold = groups[ahead]
            joined = norm_letters(text + n_text)
            if len(norm_letters(n_text)) >= 3 and len(joined) >= 15 \
                    and any(joined in hint for hint in hints if hint):
                text, end, number, progress = join_title([text, n_text]), n_end, ahead, True
                break
    return text, end


def acceptable_title(text: str) -> bool:
    words = re.findall(r"[^\W\d_]{2,}", text)
    letters = sum(ch.isalpha() for ch in text)
    return len(words) >= 2 and len(text.split()) <= 45 and letters >= 0.6 * len(text.replace(" ", "")) \
        and not NOT_A_TITLE.match(text)


def find_title(front: list, body_size: float, hints: list, lower_words: Counter, file_hint: str = "") -> tuple:
    """Find the title on the first page.

    A block that agrees with a hint (title in the PDF properties, file name)
    wins; otherwise the largest text wins. Lines of the same size right below
    are added, and so is a subtitle in smaller display type.
    Returns (title, start, end, confident, size) with positions in `front`.
    """
    groups = title_groups(front)
    candidates = []
    for number, (start, end, text, size, bold) in enumerate(groups):
        if not acceptable_title(text):
            continue
        normal = norm_letters(text)
        if any(same_text(normal, hint) for hint in hints):
            text, end = continue_with_hints(front, groups, number, text, end, hints + [file_hint])
            return text, start, end, True, size
        if any((norm_letters(line.text) == normal or line.rel < 0.09 or line.rel > 0.9)
               and text.lower() in line.text.lower()
               for i, line in enumerate(front) if not start <= i < end):
            continue  # repeated elsewhere on the page: a journal name or running head
        if len(text.split()) <= 12 and looks_like_names(text, lower_words):
            continue  # an author line set in large type
        candidates.append((size, bold, start, end, text, number))
    if not candidates:
        return "", 0, 0, False, 0.0
    top = max(c[0] for c in candidates)
    size, bold, start, end, text, number = sorted(
        (c for c in candidates if c[0] > top - 0.05), key=lambda c: (not c[1], c[2]))[0]
    confident = size >= body_size * 1.15 or (bold and size >= body_size)

    def usable(group_text):
        return len(group_text) >= 2 and not NOT_A_TITLE.match(group_text) and not heading_kind(group_text) \
            and not looks_like_names(group_text, lower_words) and not AFFILIATION_START.match(group_text) \
            and "@" not in group_text

    # the title may continue in the next block: when the file name or the PDF
    # properties say so, or when it is display type of the same size
    longer, longer_end = continue_with_hints(front, groups, number, text, end, hints + [file_hint])
    if longer_end > end:
        number += sum(1 for g in groups if end <= g[0] < longer_end)
        text, end, confident = longer, longer_end, True
    while size > body_size * 1.15:
        # next block of the same size, skipping smaller text from a neighbouring column
        following = next((n for n in range(number + 1, min(number + 5, len(groups)))
                          if abs(groups[n][3] - size) < 0.3), None)
        if following is None or any(groups[n][3] > size for n in range(number + 1, following)):
            break
        n_start, n_end, n_text, n_size, n_bold = groups[following]
        gap = front[end - 1].bottom - front[n_start].top
        if gap <= 2.2 * size and usable(n_text) and len((text + " " + n_text).split()) <= 45:
            text, end, number = join_title([text, n_text]), n_end, following
        else:
            break
    # subtitle: display type between the body size and the title size
    if number + 1 < len(groups) and size > body_size * 1.15:
        n_start, n_end, n_text, n_size, n_bold = groups[number + 1]
        gap = front[end - 1].bottom - front[n_start].top
        if 0.7 * size <= n_size < size and n_size >= body_size * 1.15 and gap <= 3 * size \
                and 2 <= len(n_text.split()) <= 25 and usable(n_text) and acceptable_title(n_text) \
                and not re.match(r"[(\d]", n_text) and not name_list_like(n_text):
            text = text + (" " if text.endswith((":", "?", "!", ".", "—", "–", "-")) else ": ") + n_text
            end = n_end
    return text, start, end, confident, size


def looks_like_names(text: str, lower_words: Counter = None, title_norm: str = "") -> list:
    """Return the person names on a line, or [] if the line is not a list of names."""
    if AFFILIATION.search(text) or "@" in text or "http" in text.lower():
        return []
    text = re.sub(r"^\s*(by|authors?:?)\s+", "", text, flags=re.I)
    text = re.sub(r"[\d*†‡§¶∗⋆♯♠♣♦♥#⇤✉]+", " ", text)
    text = re.sub(r"\s+,", ",", text)
    if sum(1 for t in text.split() if t.isupper() and len(t.strip(".,")) >= 4) >= 1:
        text = " ".join(t.title() if t.isupper() and len(t.strip(".,")) >= 2 and "." not in t else t
                        for t in text.split())  # "JOHN B. WILLIAMSON and MARÍA DEL CARMEN"
    if ";" in text and "," in text:  # "Last, First; Last, First"
        flipped = []
        for part in text.split(";"):
            bits = [b.strip() for b in part.split(",")]
            flipped.append(" ".join(bits[1:] + bits[:1]) if len(bits) == 2 else part)
        text = ", ".join(flipped)
    parts = [p.strip(" .") for p in re.split(r",|;|\band\b|&|·|•|\|", text, flags=re.I)]
    parts = [p for p in parts if p and not (len(p) <= 2 and " " not in p)]  # stray letters
    names = []
    for part in parts:
        tokens = part.split()
        # several names on one line with no separator are kept as one piece
        limit = 5 if len(parts) > 1 else 14
        if not 2 <= len(tokens) <= limit:
            return []
        common = 0
        for position, token in enumerate(tokens):
            low = token.lower().strip(".")
            if low in NAME_PARTICLES and position > 0:
                continue
            if not NAME_TOKEN.match(token):
                return []
            if low in NOT_NAME_WORDS:
                return []  # "The Backdrop", "Objectives For Asset Management"
            # words used in lower case in the running text are rarely names ("Pension Reform")
            if lower_words is not None and len(low) > 1 and lower_words.get(low, 0) >= 3:
                common += 1
        if common * 2 > len(tokens) or (common and len(tokens) == 2 and tokens[0][:1] in "A" and len(tokens[0]) == 1):
            return []
        letters = [t.strip(".") for t in tokens]
        if not any(len(t) >= 3 for t in letters) or sum(t.isupper() and 2 <= len(t) <= 3 for t in letters) >= 2:
            return []  # spaced-out headings ("A R T I C L E") and postal codes ("CB2 1DA")
        if title_norm and len(norm_letters(part)) >= 8 and norm_letters(part) in title_norm:
            return []  # a piece of the title
        names.append(" ".join(tokens))
    return names


def join_names(texts: list) -> str:
    out = ""
    for text in texts:
        out = out + text if out.endswith("-") else (out + " " + text if out else text)
    return out


def find_authors(front: list, title_start: int, title_end: int, lower_words: Counter, title: str,
                 body_size: float, body_bold: bool, stored_order: list = None) -> tuple:
    """Name-like lines just below (or just above) the title. Returns (names, confident).

    The lines are read from top to bottom and, when given, also in the order
    stored in the PDF (better for author blocks beside a text column); the
    reading that finds more names wins.
    """
    best = scan_authors(front, title_start, title_end, lower_words, title, body_size, body_bold)
    if stored_order:
        other = scan_authors(stored_order, 0, 0, lower_words, title, body_size, body_bold, above=False)
        if len(other[0]) > len(best[0]):
            best = other
    return best


def scan_authors(front: list, title_start: int, title_end: int, lower_words: Counter, title: str,
                 body_size: float, body_bold: bool, above: bool = True) -> tuple:
    title_norm = norm_letters(title)

    def parse(text):
        return looks_like_names(text, lower_words, title_norm)

    names, first_hit, misses, last_rel, miss_rel = [], None, 0, None, None
    window = front[title_end:title_end + 30]
    offset = 0
    while offset < len(window):
        line = window[offset]
        if heading_kind(line.text) in ("abstract", "keywords", "introduction"):
            if names or offset > 6:
                break
            window = window[:offset + 9]  # authors may be printed beside the abstract
            offset += 1
            continue
        if last_rel is not None and abs(line.rel - last_rel) > 0.2:
            break  # too far from the last author line
        # an author list may run over two or three lines
        chain = [line]
        while len(chain) < 4 and offset + len(chain) < len(window):
            nxt = window[offset + len(chain)]
            if abs(nxt.size - line.size) >= 0.3 or nxt.font != line.font \
                    or chain[-1].bottom - nxt.top > 1.6 * line.size:
                break
            chain.append(nxt)
        found, used = [], 1
        for length in range(len(chain), 1, -1):
            texts = [c.text for c in chain[:length]]
            joined = parse(join_names(texts))
            marked = all(re.search(r"(,|-|&|\band)\s*[*†‡§¶∗\d]*$", a, flags=re.I)
                         or re.match(r"(and\b|&)", b, flags=re.I) for a, b in zip(texts, texts[1:]))
            alone = [parse(t) for t in texts]
            if joined and (marked or (not all(alone) and len(joined) > sum(len(a) for a in alone))):
                found, used = joined, length
                break
        if not found:
            found = parse(line.text)
        if found:
            if first_hit is None:
                first_hit = offset
            misses = 0
            last_rel = window[offset + used - 1].rel
            for name in found:
                if name not in names:
                    names.append(name)
        elif names:
            # affiliations and e-mail lines may sit between author lines
            if is_heading(line, body_size, body_bold) and not AFFILIATION.search(line.text):
                break  # a section heading: the author block is over
            same_row = miss_rel is not None and abs(line.rel - miss_rel) < 0.004  # columns side by side
            miss_rel = line.rel
            if same_row:
                pass
            elif AFFILIATION.search(line.text) or "@" in line.text or len(line.text.split()) <= 3:
                misses += 1
            else:
                misses += 2
            if misses >= 8:
                break
        offset += used
    if not names and above:  # some layouts print the authors above the title
        for line in reversed(front[max(0, title_start - 4):title_start]):
            found = parse(line.text)
            if found:
                names = found + names
        return names, False
    confident = first_hit is not None and first_hit <= 2 and all(len(n.split()) <= 5 for n in names)
    return names, confident


LABEL = re.compile(r"^[A-Z][\w ()/]{2,28}:(\s|$)")
AUTHOR_LABEL = re.compile(r"(?i)^(chapter\s+)?authors?\s*(\(s\))?\s*:\s*(.+)$")
TITLE_LABEL = re.compile(r"(?i)^(chapter\s+|article\s+)?title\s*:\s*(.+)$")


def labelled_title_and_authors(page_lines: list) -> tuple:
    """Read "Title: ..." and "Author(s): ..." lines, as printed on the cover
    sheets of archives such as JSTOR. Returns (title, names)."""
    title, names = "", []
    for index, line in enumerate(page_lines):
        match_author = AUTHOR_LABEL.match(line.text)
        match_title = TITLE_LABEL.match(line.text)
        if not match_author and not match_title:
            continue
        pieces = [(match_author or match_title).group(3 if match_author else 2)]
        for nxt in page_lines[index + 1:index + 4]:
            if nxt.box != line.box or LABEL.match(nxt.text):
                break
            pieces.append(nxt.text)
        if match_title and not title:
            title = join_title(pieces)
        if match_author and not names:
            names = looks_like_names(join_names(pieces))
            if not title:  # the title is the block printed right above the authors
                above = []
                for prev in reversed(page_lines[max(0, index - 5):index]):
                    if LABEL.match(prev.text) or (above and prev.box != above[-1].box) \
                            or abs(prev.size - line.size) >= 0.3:
                        break
                    above.append(prev)
                text = join_title([p.text for p in reversed(above)])
                if acceptable_title(text):
                    title = text
    return title, names


# --------------------------------------------------------------------------
# Sections
# --------------------------------------------------------------------------

HEAD_NUMBER = re.compile(r"^\s*(?:(?:[Cc]hapter|CHAPTER|[Ss]ection|SECTION|[Pp]art|PART)\s+)?(?:(?:\d{1,2}(?:\.\d{1,2})*|[IVXivx]{1,5})[.):]?|[A-Za-z][.)])\s+")
ABSTRACT_HEAD = re.compile(r"^(a\s?b\s?s\s?t\s?r\s?a\s?c\s?t|summary|executive summary)\b\s*[.:—–\-]*\s*", re.I)
ABSTRACT_RUN_IN = re.compile(r"^(a\s?b\s?s\s?t\s?r\s?a\s?c\s?t|summary)\s*[.:—–\-]+\s*\S", re.I)
KEYWORDS_HEAD = re.compile(r"^(key\s?-?words?( and phrases)?|index terms)\b\s*[.:—–\-]*\s*", re.I)
CAPTION = re.compile(r"^(table|figure|fig\.|box|chart|graph|annex table|source|note)s?\b", re.I)
INTRO_NAMES = ("introduction", "introductionandoverview", "introductionandbackground",
               "introductionandmotivation", "introductionandsummary", "backgroundandintroduction",
               "generalintroduction", "introductoryremarks", "motivation", "overview")
CONCLUSION_WORDS = re.compile(
    r"conclusions?\b|concluding (remarks?|comments?|observations?|thoughts?|notes?)|"
    r"(final|closing|summary) (remarks?|comments?|observations?|thoughts?)|summary and outlook|"
    r"lessons learn(ed|t)|^summary( and [\w ]+| assessment)?$|^discussion$|^outlook$", re.I)
REFERENCE_NAMES = ("references", "reference", "bibliography", "workscited", "literaturecited",
                   "referencelist", "listofreferences", "literature", "referencesandnotes",
                   "referencesandfurtherreading", "selectedbibliography", "selectedreferences")
SKIP_NAMES = ("acknowledgements", "acknowledgments", "acknowledgement", "acknowledgment", "funding",
              "declarations", "declaration", "conflictofinterest", "conflictsofinterest",
              "declarationofcompetinginterest", "authorcontributions", "dataavailability",
              "dataavailabilitystatement", "disclosurestatement", "orcid", "notesoncontributors")


def strip_number(text: str) -> str:
    return HEAD_NUMBER.sub("", text, count=1).strip(" .:")


def heading_kind(text: str) -> str:
    """Classify a line by its words alone: 'abstract', 'keywords', 'introduction',
    'conclusions', 'references', 'skip' or ''."""
    if KEYWORDS_HEAD.match(text):
        return "keywords"
    if ABSTRACT_RUN_IN.match(text):
        return "abstract"  # "Abstract. This paper ..."
    if len(text.split()) > 12:
        return ""
    bare = strip_number(text)
    normal = norm_letters(bare)
    if normal in ("abstract", "summary", "executivesummary", "articleinfoabstract", "abstractarticleinfo",
                  "abstractresume", "abstractandkeywords"):
        return "abstract"
    if normal in INTRO_NAMES[:8] or (normal.startswith("introduction") and len(bare.split()) <= 8) \
            or normal in ("introductoryremarks", "someintroductoryremarks", "introductorycomments"):
        return "introduction"
    if normal in REFERENCE_NAMES:
        return "references"
    if normal in SKIP_NAMES:
        return "skip"
    if len(bare.split()) <= 9 and not bare.endswith((".", ";")) and CONCLUSION_WORDS.search(bare.rstrip(",")) \
            and bare[:1].isupper():
        return "conclusions"
    return ""


def is_heading(line, body_size: float, body_bold: bool) -> bool:
    """A short line that is set apart as a section heading: numbered, larger,
    bold or in capitals."""
    text = line.text
    words = text.split()
    if not 1 <= len(words) <= 14 or len(text) < 4 or text.endswith((".", ",", ";")):
        return False
    if CAPTION.match(text) or not (text[0].isupper() or text[0].isdigit()):
        return False
    if sum(ch.isalpha() for ch in text) < 0.6 * len(text.replace(" ", "")):
        return False
    numbered = bool(HEAD_NUMBER.match(text)) and strip_number(text)[:1].isupper() and len(words) >= 2
    larger = line.size >= body_size + 0.7
    bold = line.bold and not body_bold and line.size >= body_size - 0.3
    capitals = text.isupper() and len(text) >= 6 and line.size >= body_size - 0.3
    return numbered or larger or bold or capitals


def join_lines(texts: list) -> str:
    """Join text lines, repairing words hyphenated at a line break."""
    out = ""
    for text in texts:
        if out.endswith("-") and text[:1].islower():
            out = out[:-1] + text
        elif out:
            out += " " + text
        else:
            out = text
    return out


def split_sections(lines: list, title: str, after_title: int, body_size: float, body_bold: bool,
                   body_font: str, config: dict) -> tuple:
    """Return ({section: text}, notes)."""
    notes = []
    parts = {name: [] for name in SECTIONS}
    total = len(lines)
    first_page = lines[0].page if lines else 0

    def kind_of(line):
        kind = heading_kind(line.text)
        # "Discussion", "Summary" or "Overview" only count when set as a heading
        if kind == "conclusions" and not is_heading(line, body_size, body_bold) \
                and not (line.bold and not body_bold) and not line.text.isupper() \
                and not HEAD_NUMBER.match(line.text) and line.size < body_size + 0.7 \
                and not re.fullmatch(r"(?i)(conclusions?|concluding remarks)[.:]?", line.text):
            return ""
        return kind

    kinds = [kind_of(line) for line in lines]
    abstract_at = next((i for i in range(after_title, min(total, after_title + 400))
                        if kinds[i] == "abstract" and lines[i].page <= first_page + 2), None)
    keywords_at = next((i for i in range(after_title, min(total, after_title + 400))
                        if kinds[i] == "keywords" and lines[i].page <= first_page + 2), None)
    unlabelled = None
    if abstract_at is None and keywords_at is not None:
        # No "Abstract" heading, but a "Keywords:" line: the abstract is the text
        # block printed just before the keywords.
        start = keywords_at
        box = None
        words = 0
        while start > after_title:
            prev = lines[start - 1]
            if prev.page != lines[keywords_at].page or kinds[start - 1]:
                break
            if box is not None and prev.box != box and words >= 60:
                break
            if len(prev.text.split()) < 6 and words < 60 and box is not None and prev.box != box:
                break
            box = prev.box
            words += len(prev.text.split())
            start -= 1
        if 40 <= words <= ABSTRACT_MAX_WORDS:
            unlabelled = (start, keywords_at)

    if abstract_at is None and unlabelled is None:
        # No heading and no keywords: an abstract is often the first block after the
        # authors that is set in another font or a smaller size than the body text.
        run = []
        for i in range(after_title, min(total, after_title + 60)):
            line = lines[i]
            if line.page != first_page or (run and kinds[i]):
                break
            styled = (line.font != body_font or line.size <= body_size - 0.4) and line.rel < 0.62 \
                and len(line.text.split()) >= 6 and "@" not in line.text \
                and not AFFILIATION_START.match(line.text) and not re.match(r"[*†‡§¶\d]", line.text)
            if styled and (not run or (line.font == lines[run[-1]].font and i == run[-1] + 1)):
                run.append(i)
            elif run:
                if len(run) >= 4:
                    break
                run = [i] if styled else []
        words = sum(len(lines[i].text.split()) for i in run)
        if len(run) >= 4 and 60 <= words <= 400:
            unlabelled = (run[0], run[-1] + 2)  # +1 for the short last line of the paragraph
            if run[-1] + 1 < total and (len(lines[run[-1] + 1].text.split()) >= 6
                                        or lines[run[-1] + 1].font != lines[run[-1]].font):
                unlabelled = (run[0], run[-1] + 1)

    has_abstract = abstract_at is not None or unlabelled is not None
    section = "front" if has_abstract else "body"
    found_intro = found_conclusions = False
    abstract_words = intro_words = 0
    abstract_box = None
    index = after_title
    while index < total:
        line = lines[index]
        text = line.text
        kind = kinds[index]
        here = index
        index += 1
        if kind == "references" and here > 0.2 * total:
            # stop here unless real text follows (references of one chapter in a collection)
            break
        if unlabelled and unlabelled[0] <= here < unlabelled[1]:
            parts["abstract"].append(text)
            section = "body"
            continue
        if section == "front":
            if here == abstract_at:
                section = "abstract"
                match = ABSTRACT_HEAD.match(text)
                rest = text[match.end():] if match and ABSTRACT_RUN_IN.match(text) else ""
                if rest:
                    parts["abstract"].append(rest)
                    abstract_words += len(rest.split())
                    abstract_box = line.box
                continue
            if kind != "keywords":
                continue
        if kind == "keywords":
            match = KEYWORDS_HEAD.match(text)
            keyword_lines = [text[match.end():]]
            while index < total and lines[index].box == line.box and len(keyword_lines) < 4 \
                    and not kinds[index] and not re.match(r"(?i)jel\b", lines[index].text):
                keyword_lines.append(lines[index].text)
                index += 1
            parts["author_keywords"].append(join_lines([k for k in keyword_lines if k]))
            if section == "abstract" and abstract_words >= 40:
                section = "body"
            continue
        if kind == "introduction":
            section, found_intro = "introduction", True
            continue
        if kind == "conclusions":
            section, found_conclusions = "conclusions", True
            continue
        if kind == "skip":
            section = "skip"
            continue
        if kind == "abstract":
            continue
        if is_heading(line, body_size, body_bold):
            if (section == "introduction" and intro_words >= 50) or section == "skip" \
                    or (section == "conclusions" and sum(len(t.split()) for t in parts["conclusions"]) >= 40) \
                    or (section == "abstract" and abstract_words >= 40):
                section = "body"
            if section == "body":
                parts["body"].append(text + " .")
                continue
        if section == "abstract":
            if re.match(r"(?i)(jel\b|article history|received\b|available online|©|doi\b)", text):
                continue
            if abstract_box is None:
                abstract_box = line.box
            if (line.box != abstract_box and abstract_words >= 80) or abstract_words >= ABSTRACT_MAX_WORDS:
                section = "body"
            else:
                abstract_box = line.box
                abstract_words += len(text.split())
        if section == "introduction":
            intro_words += len(text.split())
            if intro_words > config["max_introduction_words"]:
                section = "body"
        if section in parts:
            parts[section].append(text)

    texts = {name: join_lines(chunks) for name, chunks in parts.items()}
    texts["author_keywords"] = " ; ".join(parts["author_keywords"])
    texts["title"] = title

    # Fallback by position when no headings were recognised.
    fraction = float(config["fallback_fraction"])
    estimated = []
    body_words = texts["body"].split()
    full_length = len(body_words)
    if not found_intro and fraction > 0 and full_length > 200:
        cut = int(full_length * fraction)
        texts["introduction"] = " ".join(body_words[:cut])
        body_words = body_words[cut:]
        estimated.append("introduction")
    if (not found_conclusions or not texts["conclusions"]) and fraction > 0 and full_length > 200:
        cut = int(full_length * fraction)
        texts["conclusions"] = " ".join(body_words[-cut:])
        body_words = body_words[:-cut]
        estimated.append("conclusions")
    texts["body"] = " ".join(body_words)
    if not texts["abstract"]:
        notes.append("no abstract found")
    if estimated:
        notes.append(" and ".join(estimated) + " estimated by position")
    return texts, notes


# --------------------------------------------------------------------------
# Scoring
# --------------------------------------------------------------------------

# Words that never belong to a new keyword: they come from publisher lines,
# download stamps and journal names. Dictionary terms are not affected.
NOISE_WORDS = set("journal publishing publisher publishers ltd press vol volume papers paper review user "
                  "university universidad conference congress proceedings doi isbn issn copyright "
                  "downloaded www http https".split())
# Words ending in -ly are adverbs ("particularly", "directly") and end a new
# phrase like a stopword does, except these.
LY_KEPT = set("early family elderly supply apply reply imply comply rely ally italy july assembly anomaly "
              "monopoly oligopoly multiply likely unlikely costly timely orderly daily weekly monthly "
              "quarterly yearly hourly".split())


def breaks_phrase(token: str, stopwords: set) -> bool:
    return token in stopwords or token in NOISE_WORDS \
        or (len(token) > 5 and token.endswith("ly") and token not in LY_KEPT)


def count_candidates(texts: dict, dictionary: dict, stopwords: set, generic: set, max_words: int,
                     inside_longer: bool = False) -> tuple:
    """Count dictionary terms and new phrases per section.

    Returns (counts, surface forms, totals). counts[key][section] is the number
    of occurrences that are not part of a longer phrase of the paper (a longer
    dictionary term, or a longer new phrase that occurs at least twice), unless
    `inside_longer` is true. totals[key] counts every occurrence.
    """
    new_counts = defaultdict(Counter)
    dict_counts = defaultdict(Counter)
    surface = defaultdict(Counter)
    longest_term = max((len(key) for key in dictionary), default=0)
    found = []  # per fragment: (section, [(start, end, key), ...]) in positions of `keys`

    for section in SECTIONS:
        for tokens in fragments(texts.get(section, "")):
            keys = []    # hyphenated words are split so both spellings match
            starts = []  # position in `keys` where each token begins
            for token in tokens:
                starts.append(len(keys))
                keys.extend(make_key([token]) if token else [None])
            starts.append(len(keys))
            here = []
            # (a) dictionary terms, matched as written (stopwords allowed inside)
            for n in range(1, longest_term + 1):
                for i in range(len(keys) - n + 1):
                    gram = tuple(keys[i:i + n])
                    if None not in gram and gram in dictionary:
                        dict_counts[gram][section] += 1
                        here.append((i, i + n, gram))
            # (b) new phrases: runs of words without stopwords
            run = []  # token positions
            for position, token in enumerate(tokens + [None]):
                if token and not breaks_phrase(token, stopwords):
                    run.append(position)
                    continue
                for n in range(1, max_words + 1):
                    for i in range(len(run) - n + 1):
                        words = [tokens[j] for j in run[i:i + n]]
                        if n == 1 and len(words[0]) < 3:
                            continue
                        if all(w in generic or singular(w) in generic for w in words):
                            continue
                        key = make_key(words)
                        if len(set(key)) < len(key):
                            continue  # "yes yes yes": a table column, not a phrase
                        new_counts[key][section] += 1
                        surface[key][" ".join(words)] += 1
                        if key not in dictionary:
                            here.append((starts[run[i]], starts[run[i + n - 1] + 1], key))
                run = []
            found.append((section, here))

    # Drop fragments of longer phrases ("convolutional neural" inside "... network").
    totals = {key: sum(c.values()) for key, c in new_counts.items()}
    absorbed = set()
    for key, total in totals.items():
        if len(key) < 2:
            continue
        for sub in (key[:-1], key[1:]):
            if sub in totals and sub not in dictionary and total >= SUBPHRASE_ABSORB_RATIO * totals[sub]:
                absorbed.add(sub)
    counts = {key: c for key, c in new_counts.items() if key not in absorbed and key not in dictionary}
    counts.update(dict_counts)
    totals = {key: sum(c.values()) for key, c in counts.items()}
    if inside_longer:
        return counts, surface, totals

    # Occurrences inside a longer phrase of the paper belong to that phrase:
    # "pension" in "pension system" is not also counted for "pension".
    phrases = {key for key, total in totals.items() if len(key) > 1 and (key in dictionary or total >= 2)}
    for section, here in found:
        spans = [(start, end) for start, end, key in here if key in phrases]
        if not spans:
            continue
        for start, end, key in here:
            if key in counts and any(s <= start and end <= e and e - s > end - start for s, e in spans):
                counts[key][section] -= 1
    counts = {key: Counter({s: n for s, n in c.items() if n > 0}) for key, c in counts.items()}
    return counts, surface, totals


def repetition_value(count: int, mode: str) -> float:
    if count <= 0:
        return 0.0
    if mode == "log":
        return 1.0 + math.log(count)
    if mode == "sqrt":
        return math.sqrt(count)
    return float(count)


def contains(long: tuple, short: tuple) -> bool:
    n = len(short)
    return any(long[i:i + n] == short for i in range(len(long) - n + 1))


def rank_keywords(counts: dict, surface: dict, dictionary: dict, term_weights: dict, config: dict,
                  totals: dict = None) -> list:
    """Return every eligible candidate, best first, with a 'selected' flag."""
    weights = config["section_weights"]
    totals = totals or {key: sum(c.values()) for key, c in counts.items()}

    # Equivalent dictionary keywords are one candidate: their counts are added.
    merged = {}
    for key in sorted(counts):
        group = GROUPS.get(key, key) if key in dictionary else key
        entry = merged.setdefault((key in dictionary, group), {"keys": [], "counts": Counter(), "total": 0})
        entry["keys"].append(key)
        entry["counts"].update(counts[key])
        entry["total"] += totals.get(key, 0)

    rows = []
    for (in_dictionary, key), entry in merged.items():
        per_section = entry["counts"]
        if not in_dictionary and entry["total"] < config["min_count_for_new_keyword"] \
                and not per_section.get("title") and not per_section.get("author_keywords"):
            continue
        score = sum(float(weights.get(s, 0.0)) * repetition_value(per_section.get(s, 0), config["repetition"])
                    for s in SECTIONS)
        if in_dictionary:
            text = GROUP_NAMES.get(key) or dictionary[entry["keys"][0]]
            weight = max(term_weights.get(k, 1.0) for k in entry["keys"])
            score *= 1.0 + float(config["dictionary_bonus"]) * weight
        else:
            text = sorted(surface[key].items(), key=lambda kv: (-kv[1], kv[0]))[0][0]
            weight = None
        words = len(text.split())
        score *= 1.0 + float(config["phrase_length_bonus"]) * (words - 1)
        if words == 1:
            score *= float(config["single_word_factor_dictionary" if in_dictionary else "single_word_factor"])
        if score <= 0:
            continue
        rows.append({"key": key, "keys": entry["keys"], "keyword": text, "score": round(score, 6),
                     "source": "dictionary" if in_dictionary else "new",
                     "term_weight": weight, "counts": dict(per_section), "selected": False})
    rows.sort(key=lambda r: (-r["score"], -len(r["key"]), r["keyword"]))

    wanted = int(config["keywords_per_paper"])
    max_new = config.get("max_new_keywords")
    max_share = config.get("max_keywords_sharing_a_word")

    def overlaps(row, others) -> bool:
        return any(contains(a, b) or contains(b, a) for other in others for a in other["keys"] for b in row["keys"])

    def words_of(row) -> set:
        return {word for k in row["keys"] for word in k}

    chosen = []
    new_used = 0
    word_use = Counter()
    for row in rows:
        if len(chosen) >= wanted:
            break
        if overlaps(row, chosen):
            continue
        if max_share is not None and row["source"] == "new" \
                and any(word_use[word] >= int(max_share) for word in words_of(row)):
            continue  # keeps the keywords of a paper varied
        if row["source"] == "new":
            if max_new is not None and new_used >= int(max_new):
                continue
            new_used += 1
        row["selected"] = True
        chosen.append(row)
        word_use.update(words_of(row))

    # Places kept for new phrases: a strong new phrase replaces the weakest
    # dictionary keyword, so the result is not limited to what the dictionary knows.
    reserved = int(config.get("reserved_new_keywords") or 0)
    if max_new is not None:
        reserved = min(reserved, int(max_new))
    ratio = float(config.get("reserved_new_min_ratio") or 0.0)
    while len(chosen) >= wanted and sum(1 for c in chosen if c["source"] == "new") < reserved:
        weakest = [c for c in chosen if c["source"] == "dictionary"][-1]
        others = [c for c in chosen if c is not weakest]
        use = Counter()
        for c in others:
            use.update(words_of(c))
        candidate = None
        for row in rows:
            if row["selected"] or row["source"] != "new" or len(row["keyword"].split()) < 2:
                continue
            if not any(row["counts"].get(section) for section in SECTIONS if section != "body"):
                continue  # seen only in the main text: not strong enough to displace a dictionary keyword
            if row["score"] < ratio * weakest["score"]:
                break
            if overlaps(row, others):
                continue
            if max_share is not None and any(use[word] >= int(max_share) for word in words_of(row)):
                continue
            candidate = row
            break
        if candidate is None:
            break
        weakest["selected"] = False
        candidate["selected"] = True
        chosen = sorted(others + [candidate], key=lambda r: -r["score"])
    return rows


# --------------------------------------------------------------------------
# One paper
# --------------------------------------------------------------------------

def file_name_hint(path: Path) -> str:
    """The file name without leading numbers and author tags, as a possible title."""
    stem = re.sub(r"\(\d+\)$", "", path.stem).strip()
    stem = re.sub(r"^\d+[\s_\-]+", "", stem)
    return re.sub(r"[_\-\s]+", " ", stem).strip()


def process_pdf(path: Path, dictionary: dict, term_weights: dict, stopwords: set, generic: set,
                config: dict) -> dict:
    result = {"file": path.name, "title": "", "authors": "", "keywords": [], "ranking": [], "notes": []}
    try:
        lines, pages = read_pdf_lines(path)
    except Exception as exc:
        result["notes"].append(f"could not read PDF ({type(exc).__name__})")
        return result
    if sum(len(line.text) for line in lines) < 500:
        result["notes"].append("skipped: no extractable text (scanned PDF?)")
        return result
    meta = read_pdf_metadata(path)
    return analyse_lines(result, lines, pages, meta, path, dictionary, term_weights, stopwords, generic, config)


def analyse_lines(result: dict, lines: list, pages: int, meta: dict, path: Path, dictionary: dict,
                  term_weights: dict, stopwords: set, generic: set, config: dict) -> dict:
    notes = result["notes"]
    if config.get("repair_split_words") and repair_split_words(lines):
        notes.append("split words repaired")
    lines = drop_headers_and_footers(lines, pages)

    # Cover sheets added by archives and publishers (up to two pages) are not part
    # of the paper, but their "Title:" and "Author(s):" lines are reliable.
    label_title, label_names = "", []
    for _ in range(2):
        if not lines:
            break
        first = lines[0].page
        page_lines = [line for line in lines if line.page == first]
        found_title, found_names = labelled_title_and_authors(page_lines)
        label_title, label_names = label_title or found_title, label_names or found_names
        first_text = " ".join(line.text for line in page_lines)
        if first < pages - 1 and COVER_PAGE.search(first_text) and len(first_text.split()) < 450 \
                and not any(heading_kind(line.text) == "abstract" for line in page_lines):
            lines = [line for line in lines if line.page > first]
            if "cover page ignored" not in notes:
                notes.append("cover page ignored")
        else:
            break
    if sum(len(line.text) for line in lines) < 500:
        notes.append("skipped: no extractable text after the cover page (scanned PDF?)")
        return result

    size_weight, bold_weight, font_weight, lower_words = Counter(), Counter(), Counter(), Counter()
    for line in lines:
        size_weight[line.size] += len(line.text)
        bold_weight[line.bold] += len(line.text)
        font_weight[line.font] += len(line.text)
        lower_words.update(re.findall(r"(?<![^\W\d_])[a-zà-ÿ]{2,}(?![^\W\d_])", line.text))
    body_size = sorted(size_weight.items(), key=lambda kv: (-kv[1], kv[0]))[0][0]
    body_font = sorted(font_weight.items(), key=lambda kv: (-kv[1], kv[0]))[0][0]
    body_bold = bold_weight[True] > bold_weight[False]

    file_title = file_name_hint(path)
    name_hint = norm_letters(file_title)
    hints = [norm_letters(text) for text in (meta.get("Title", ""), label_title) if len(text.split()) >= 3]

    def agrees_with_file_name(text, strong=False):
        # strong: the text covers at least half of the file name, not just a few words of it
        normal = norm_letters(text)
        if strong and len(normal) < 0.5 * len(name_hint) and not (len(normal) >= 25 and name_hint.startswith(normal[:25])):
            return False
        return len(normal) >= 12 and (normal in name_hint or (len(name_hint) >= 20 and name_hint in normal)
                                      or (len(normal) >= 25 and normal[:25] in name_hint))

    front = front_page(lines)
    title, start, end, confident, size = find_title(front, body_size, hints, lower_words, name_hint)
    agrees = bool(title) and agrees_with_file_name(title)
    confident = confident or agrees
    if not agrees and (not confident or len(name_hint) >= 20):
        # The file name is often the title: look for a block that agrees with it,
        # on the first page and then on the next three (journal covers, title pages).
        first = lines[0].page
        for page in range(first, min(first + 6, pages)):
            page_front = front_page([line for line in lines if line.page >= page])
            match = next((g for g in title_groups(page_front)
                          if acceptable_title(g[2]) and len(norm_letters(g[2])) >= 15
                          and agrees_with_file_name(g[2], strong=True)), None)
            if match:
                if page > first:
                    lines = [line for line in lines if line.page >= page]
                    notes.append("cover page ignored")
                front = page_front
                number = title_groups(front).index(match)
                title, end = continue_with_hints(front, title_groups(front), number, match[2], match[1],
                                                 hints + [name_hint])
                start, size, confident = match[0], match[3], True
                break
    if label_title:
        if not (title and same_text(norm_letters(title), norm_letters(label_title))):
            start, end = 0, 0
        title, confident = label_title, True
    elif title and not confident and size < body_size * 1.08:
        title, start, end = "", 0, 0  # body-sized text is not a believable title

    if title and norm_letters(title) == name_hint and len(title.split()) >= len(file_title.split()) + 2:
        title = file_title  # same letters, but the PDF stores the words broken apart
    if not title and len(meta.get("Title", "").split()) >= 3 and not NOT_A_TITLE.match(meta["Title"]):
        title = meta["Title"]
        notes.append("title taken from PDF properties, check it")
    elif not title:
        title = file_title
        notes.append("title taken from file name, check it")
    elif not confident:
        notes.append("check title")
    result["title"] = title

    position = {id(line): index for index, line in enumerate(lines)}
    after_title = max((position[id(line)] for line in front[start:end]), default=-1) + 1
    stored = [line for line in lines[after_title:after_title + 40] if line.page == lines[0].page]
    names, sure = find_authors(front, start, end, lower_words, title, body_size, body_bold, stored)
    if label_names and len(label_names) != len(names):
        names, sure = label_names, True  # same count: keep the spelling printed in the paper itself
    elif label_names:
        sure = True
    if names and not sure:
        notes.append("check authors")
    if not names and len(meta.get("Author", "")) > 5 and " " in meta["Author"].strip() \
            and not re.search(r"(?i)\beditors?\b", meta["Author"]):
        names = [meta["Author"]]
        notes.append("authors taken from PDF properties, check them")
    elif not names:
        notes.append("authors not found")
    result["authors"] = ", ".join(names)

    texts, section_notes = split_sections(lines, title, after_title, body_size, body_bold, body_font, config)
    notes.extend(section_notes)
    result["sections"] = {name: len(texts.get(name, "").split()) for name in SECTIONS}
    counts, surface, totals = count_candidates(texts, dictionary, stopwords, generic,
                                               int(config["max_words_per_keyword"]),
                                               bool(config.get("count_inside_longer_phrases")))
    result["ranking"] = rank_keywords(counts, surface, dictionary, term_weights, config, totals)
    result["keywords"] = sorted((row for row in result["ranking"] if row["selected"]), key=lambda r: -r["score"])
    if len(result["keywords"]) < int(config["keywords_per_paper"]):
        notes.append("fewer keywords than requested")
    return result


# --------------------------------------------------------------------------
# Excel output
# --------------------------------------------------------------------------

def write_excel(results: list, config: dict, output: Path, dictionary_path: Path, dictionary_size: int) -> None:
    wanted = int(config["keywords_per_paper"])
    book = Workbook()
    sheet = book.active
    sheet.title = "Keywords"
    header = ["Title", "Authors"] + [f"Keyword {i + 1}" for i in range(wanted)] + ["New keywords", "Check", "File"]
    sheet.append(header)
    for result in results:
        words = [row["keyword"] for row in result["keywords"]]
        new = [row["keyword"] for row in result["keywords"] if row["source"] == "new"]
        sheet.append([result["title"], result["authors"]] + words + [""] * (wanted - len(words))
                     + ["; ".join(new), "; ".join(result["notes"]), result["file"]])
    widths = [60, 40] + [26] * wanted + [40, 40, 30]
    for column, width in zip(sheet.columns, widths):
        sheet.column_dimensions[column[0].column_letter].width = width
    for cell in sheet[1]:
        cell.font = Font(bold=True)
    for row in sheet.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    sheet.freeze_panes = "A2"

    details = book.create_sheet("Details")
    details.append(["File", "Rank", "Keyword", "Chosen", "Source", "Dictionary weight", "Score"] + [f"Count in {s}" for s in SECTIONS])
    for result in results:
        for rank, row in enumerate(result["ranking"][:DETAIL_ROWS_PER_PAPER], start=1):
            details.append([result["file"], rank, row["keyword"], "yes" if row["selected"] else "",
                            row["source"], row["term_weight"], row["score"]] + [row["counts"].get(s, 0) for s in SECTIONS])
    for cell in details[1]:
        cell.font = Font(bold=True)
    details.column_dimensions["A"].width = 30
    details.column_dimensions["C"].width = 36
    details.freeze_panes = "A2"

    settings = book.create_sheet("Settings")
    settings.append(["Setting", "Value"])
    settings.append(["script version", __version__])
    settings.append(["dictionary used", f"{dictionary_path.name} ({dictionary_size} terms)"])
    for key, value in config.items():
        if isinstance(value, dict):
            for sub, sub_value in value.items():
                settings.append([f"{key}.{sub}", sub_value])
        else:
            settings.append([key, "" if value is None else value])
    for cell in settings[1]:
        cell.font = Font(bold=True)
    settings.column_dimensions["A"].width = 36
    settings.column_dimensions["B"].width = 36

    try:
        book.save(output)
    except PermissionError:
        sys.exit(f"Could not write {output}. Close the file in Excel and run the script again.")


# --------------------------------------------------------------------------
# Command line
# --------------------------------------------------------------------------

def main() -> None:
    here = Path(__file__).resolve().parent
    parser = argparse.ArgumentParser(description="Assign keywords to academic PDFs and write them to Excel.")
    parser.add_argument("input", nargs="?", default="pdfs", help="folder with PDFs, or one PDF (default: pdfs)")
    parser.add_argument("-o", "--output", default="keywords.xlsx", help="Excel file to write (default: keywords.xlsx)")
    parser.add_argument("-d", "--dictionary", help="keyword dictionary, .csv or .xlsx (default: from config.json)")
    parser.add_argument("-s", "--synonyms", help="synonyms file, one group of equivalent keywords per line "
                                                 "separated by semicolons (default: from config.json)")
    parser.add_argument("-c", "--config", default=str(here / "config.json"), help="settings file (default: config.json)")
    args = parser.parse_args()

    config_path = Path(args.config)
    config = load_config(config_path)
    base = config_path.resolve().parent if config_path.exists() else here

    def beside_config(name):
        path = Path(name)
        return path if path.is_absolute() else base / path

    stopwords = load_word_list(beside_config(config["stopwords_file"]))
    generic = load_word_list(beside_config(config["generic_words_file"]))
    dictionary_path = Path(args.dictionary) if args.dictionary else beside_config(config["dictionary_file"])
    synonyms_path = None
    if args.synonyms or config.get("synonyms_file"):
        synonyms_path = Path(args.synonyms) if args.synonyms else beside_config(config["synonyms_file"])
        config["synonyms_file"] = synonyms_path.name  # shown on the Settings sheet
    dictionary, term_weights = load_dictionary(dictionary_path, config, synonyms_path)
    if config.get("repair_split_words"):
        load_english_words(beside_config(config["english_words_file"]), dictionary, stopwords)

    source = Path(args.input)
    if source.is_file():
        pdfs = [source]
    elif source.is_dir():
        pdfs = sorted((p for p in source.iterdir() if p.suffix.lower() == ".pdf"), key=lambda p: p.name.lower())
    else:
        sys.exit(f"Input not found: {source}\nCreate a folder called 'pdfs' next to the script and put "
                 "your papers in it, or give the folder as the first argument.")
    if not pdfs:
        sys.exit(f"No PDF files found in {source}")

    results = []
    for number, pdf in enumerate(pdfs, start=1):
        print(f"[{number}/{len(pdfs)}] {pdf.name}")
        results.append(process_pdf(pdf, dictionary, term_weights, stopwords, generic, config))

    output = Path(args.output)
    write_excel(results, config, output, dictionary_path, len(dictionary))
    flagged = sum(1 for r in results if r["notes"])
    print(f"Done. {len(results)} papers written to {output} ({flagged} with a note in the Check column).")


if __name__ == "__main__":
    main()
