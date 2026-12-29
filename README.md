# Keyword generator for academic papers

A small Python script that reads academic papers in PDF and writes an Excel file
with each paper's **title**, **authors** and **5 keywords** (1 to 5 words each).

- Works offline. No AI model and no internet connection are used.
- Deterministic: the same PDFs, dictionary and settings always give the same result.
- Prefers keywords from your own field dictionary, and proposes new ones when the
  dictionary does not cover a paper.
- English papers only (the word lists are English).

The package has two scripts:

- `keyword_generator.py` assigns the keywords.
- `ocr_scanned_pdfs.py` is an optional helper that makes scanned PDFs readable
  first (see "Scanned PDFs" below).

> **Citation required.** If you use this package or results produced with it,
> cite it as described under "Authors and citation" below.

## Install

You need Python 3.9 or newer.

```
pip install -r requirements.txt
```

## Use

1. Put your PDFs in a folder called `pdfs` next to the script.
2. Put your field keywords in `dictionary.csv`, or point to your own `.csv` or
   `.xlsx` file with `-d`. See "Keyword dictionary" below for the three columns.
3. Run:

```
python keyword_generator.py
```

The result is written to `keywords.xlsx`.

Other options:

```
python keyword_generator.py my_folder                 # another folder, or a single PDF
python keyword_generator.py -d my_keywords.xlsx       # another dictionary
python keyword_generator.py -o results.xlsx           # another output file
python keyword_generator.py -c my_settings.json       # another settings file
```

## What the Excel file contains

| Sheet | Content |
|---|---|
| **Keywords** | One row per paper: title, authors, keywords 1 to 5, which of them are new (not in the dictionary), a **Check** column and the file name. |
| **Details** | The 15 best candidates of each paper with their score, whether they come from the dictionary, and how often they occur in each section. Use it to tune the settings. |
| **Settings** | The settings used for the run, so a result can be reproduced. |

The **Check** column tells you when something needs a human look, for example
`check title`, `title taken from file name, check it`, `authors not found`,
`no abstract found`, `introduction and conclusions estimated by position`,
`cover page ignored` or `skipped: no extractable text (scanned PDF?)`.
Many book chapters and reports really have no abstract or no "Introduction"
heading, so those two notes are often just information.

## How keywords are chosen

1. The text is split into six sections: **title**, the paper's own **Keywords:** line,
   **abstract**, **introduction**, **conclusions** and the remaining **body**.
   The reference list and acknowledgements are ignored.
2. Candidates are every dictionary term found in the text, plus new phrases of
   1 to 5 consecutive words that contain no stopword. Plural and singular forms
   and hyphen variants (`power-law`, `power law`) are counted together.
3. Each candidate gets a score:

```
score = sum over sections( section_weight x repetition(count in that section) )
        x (1 + dictionary_bonus x term_weight)   if it is a dictionary term
        x (1 + phrase_length_bonus x (words - 1))
        x single_word_factor                     if it is a new one-word keyword
```

4. The highest scores win. A candidate is skipped when it is contained in a keyword
   already chosen (or contains one), so you do not get both `learning` and
   `machine learning`.

## How titles, authors and sections are found

- **Titles.** The largest text on the first page is the starting point, but a
  block that agrees with the file name or with the title stored in the PDF
  properties wins. Titles printed over several blocks, and subtitles, are put
  together. Series labels ("Discussion Paper"), download stamps and journal names
  are not taken as titles. If nothing believable is found, the file name is used
  and the row is marked.
- **Cover sheets.** Pages added by archives and publishers (JSTOR, university
  repositories, journal covers) are skipped, and their "Author(s):" and
  "Title:" lines are used.
- **Authors.** Affiliation marks stuck to names ("Bellonia", "Levantesi1") are
  removed, names in capitals and names running over two lines are handled, author
  blocks beside or above the title are found, and headings or affiliations that
  only look like names ("The Backdrop", "World Bank") are rejected.
- **Sections.** Headings are recognised by their look (numbered, bold, larger or
  in capitals) as well as by their words, including "A B S T R A C T",
  "Abstract. Text ...", "Concluding remarks" and similar. An abstract without a
  heading is found when it is set in a different font or sits just before the
  keywords line.
- **Text repair.** Words broken by ligatures ("defi ned" for "defined") and
  accents stored as separate marks ("Garc´ıa") are repaired, which also makes
  more dictionary keywords match. Running heads and page numbers are removed
  more thoroughly.

Because the file name helps to confirm the title, naming a PDF after its title
improves the result. It is not required.

## How the choice is refined

- **Equivalent keywords are one keyword.** With a synonyms file or a fourth
  dictionary column (see below), "ndc" and "notional defined contribution" are
  counted together and are never both chosen for the same paper.
- **Words inside longer phrases.** With `count_inside_longer_phrases` set to
  `false`, "pension" inside "pension system" counts for the longer phrase only.
  This gives more specific keywords. The shipped setting is `true`.
- **New phrases.** `max_new_keywords` limits keywords that are not in the
  dictionary (0 = dictionary only). `reserved_new_keywords` does the opposite and
  keeps places for strong new phrases.
- **Words stored in pieces are repaired.** Some PDFs store "contributions" as
  "con tri bu tions". Pages where joining such pieces clearly shortens the text
  are repaired with the English word list `english_words.txt`, and the row gets
  the note `split words repaired`.
- **Cleaner new phrases.** Adverbs ending in -ly end a phrase, and words from
  publisher lines (journal, publishing, university, ...) cannot be part of a new
  keyword.

## The shipped settings

Two settings files are included:

- `config.json` is used by default. It favours dictionary terms found in the
  title and the abstract (title 8, abstract 8, introduction 2, conclusions 2,
  body 1, `dictionary_bonus` 4, `phrase_length_bonus` 0.8) and still proposes
  new keywords where the dictionary does not cover a paper. It works with any
  dictionary, also a small one.
- `config_adjusted.json` is the same with `max_new_keywords` 0, so only dictionary
  terms are chosen. Use it with `-c config_adjusted.json` when you have a complete
  dictionary of your field.

These values were tuned on 40 papers of the pension literature whose author
keywords were known but had been removed from the PDFs (187 author keywords).
With the authors' field dictionary and `config_adjusted.json`, the script matched
53 of them exactly (28%) and 83 exactly or as a variant (44%). On papers not used
for tuning (5-fold cross-validation) the figures are 25% and 41%. When each
paper's own keywords are first removed from the dictionary, unless another paper
supports them, they are 20% and 36%. A variant is the same synonym group or one
keyword contained in the other. The table below lists the values the script uses when a setting is
missing from the settings file.

## Keyword dictionary

A `.csv` or `.xlsx` file with one keyword per row and three columns (a fourth is
optional):

| Column | Content |
|---|---|
| 1 | The keyword. |
| 2 | How many times it appears in the analysed literature. |
| 3 | The same count including equivalent keywords (for example `pay-as-bid`, `pay as bid` and `PABA` together). |
| 4 (optional) | The preferred keyword of a group of equivalents. Rows with the same text here are treated as one keyword and shown with this text. Leave it empty for keywords without equivalents. Example: the rows `ndc` and `notional defined contribution` both get `notional defined contribution`. |

A header row is optional. The setting `dictionary_weighting` decides how the counts are used:

- `"equivalents"` (default): frequent keywords, by column 3, get a larger share of the dictionary bonus.
- `"count"`: the same, using column 2.
- `"equal"`: every dictionary keyword gets the full bonus. The count columns are ignored and may be missing.

The weight of a term is `log(1 + count) / log(1 + largest count)`, raised to at least
`dictionary_min_weight`, so even a rare dictionary keyword still beats an equally
strong new phrase. Spellings that differ only by hyphens or plural are treated as
one keyword. Other equivalents, such as abbreviations, are separate rows.

## Settings (`config.json`)

| Setting | Default | Meaning |
|---|---|---|
| `keywords_per_paper` | 5 | Keywords assigned to each paper. |
| `max_words_per_keyword` | 5 | Longest keyword allowed, in words. |
| `section_weights` | title 5, author_keywords 4, abstract 3, introduction 2, conclusions 2, body 1 | Importance of each section. A higher number makes words in that section count more. |
| `dictionary_bonus` | 1.0 | Extra weight for dictionary terms. 1.0 doubles their score, 0 gives no preference, a large value (for example 10) makes the dictionary win almost always. |
| `dictionary_weighting` | "equivalents" | Which dictionary count sets a term's weight: `"equivalents"` (column 3), `"count"` (column 2) or `"equal"` (same weight for all). |
| `dictionary_min_weight` | 0.25 | Share of the bonus that even the rarest dictionary term receives (0 to 1). |
| `max_new_keywords` | null | Maximum number of non-dictionary keywords per paper. `null` means no limit, `0` means dictionary terms only. |
| `repetition` | "log" | How repetition counts: `"log"` (1 + ln n, strong dampening), `"sqrt"` (medium) or `"linear"` (every repetition counts fully). |
| `phrase_length_bonus` | 0.3 | Extra weight per additional word, so specific phrases beat single words. |
| `single_word_factor` | 0.5 | Multiplier for new one-word keywords. Lower it to get fewer single words. |
| `single_word_factor_dictionary` | 0.7 | Multiplier for one-word dictionary keywords. 1.0 treats them like longer dictionary terms. |
| `count_inside_longer_phrases` | false | `false`: a word or phrase is not counted where it is part of a longer phrase of the paper. `true`: every occurrence counts. |
| `reserved_new_keywords` | 1 | Places kept for new phrases (not in the dictionary) when strong ones exist. 0 switches this off. |
| `reserved_new_min_ratio` | 0.5 | A new phrase takes a reserved place only if its score is at least this share of the score of the dictionary keyword it replaces. |
| `max_keywords_sharing_a_word` | 2 | Keeps keywords varied: a new phrase is skipped when one of its words is already used in this many chosen keywords. `null` switches it off. |
| `min_count_for_new_keyword` | 2 | A new phrase must occur at least this often, unless it is in the title or in the paper's own keywords. |
| `fallback_fraction` | 0.1 | When no "Introduction" or "Conclusions" heading is found, this share of the start and end of the text is used instead. |
| `max_introduction_words` | 2000 | Safety limit for the introduction when the next heading is not recognised. |
| `dictionary_file` | dictionary.csv | Default dictionary. |
| `dictionary_column`, `dictionary_count_column`, `dictionary_equivalents_column` | 1, 2, 3 | Where the keyword and the two counts are (1 = first column). |
| `dictionary_group_column` | 4 | Column with the preferred keyword of a group of equivalents. 0 ignores it. |
| `repair_split_words`, `english_words_file` | true, english_words.txt | Repair of words stored in pieces, and the word list it uses. |
| `stopwords_file`, `generic_words_file` | stopwords.txt, generic_words.txt | The two word lists described below. |

## Word lists

Both are plain text files, one word per line. Edit them freely.

- **`stopwords.txt`**: non-important words (`a`, `the`, `one`, `however`,
  `nevertheless`, `therefore` and so on). They are never counted and never appear
  inside a new keyword.
- **`generic_words.txt`**: words found in almost every paper (`study`, `results`,
  `method`, `model` and so on). A new keyword can never consist only of these words,
  so `results` is rejected while `regression analysis` is allowed.

Dictionary terms are matched exactly as you wrote them, so a term such as
`quality of life` works even though `of` is a stopword.

### Synonyms file

Instead of the fourth dictionary column you can give a separate text file with
one group of equivalent keywords per line, separated by semicolons:

```
notional defined contribution;ndc;ndc scheme;ndc system
pay-as-you-go;payg;paygo
```

The first keyword of a line is the one shown for the whole group. The others are
counted together with it and are never chosen next to it. Keywords of the file
that are missing from the dictionary are added to it, and the group gets the
weight of its strongest member. Use it with `-s`, or name it in the setting
`synonyms_file`:

```
python keyword_generator.py -s synonyms.txt
```

`english_words.txt` is a general English word list used only to repair
words stored in pieces. It comes from SCOWL by Kevin Atkinson; its licence is in
`english_words_LICENSE.txt` and must stay with the file.

## Known limits

- **Title and authors are estimated from the page layout** (largest text on the first
  page, name-like lines below it). They are right for most papers, but do check
  the rows marked in the Check column.
- **Scanned PDFs** without a text layer are skipped. Run `ocr_scanned_pdfs.py` on them first (see below).
- **No grammar analysis.** The script counts words and positions, so an occasional
  keyword can be an incomplete phrase. The Details sheet shows the alternatives.
- **English only.** For another language, replace the two word lists.

## Scanned PDFs (`ocr_scanned_pdfs.py`)

A PDF that is only a scan has no text, so the keyword script skips it. This
helper adds an invisible text layer to such PDFs (OCR). The pages look the same,
and afterwards the keyword script can read them.

One-time setup:

1. Install Tesseract OCR. On Windows use the installer from
   https://github.com/UB-Mannheim/tesseract/wiki and keep the default folder.
2. `pip install -r requirements-ocr.txt`

Then:

```
python ocr_scanned_pdfs.py --check     # only lists the PDFs that need OCR
python ocr_scanned_pdfs.py             # converts them (folder "pdfs")
python keyword_generator.py           # run the keywords again
```

- Only PDFs without text are touched, and only their image-only pages.
- The original files are kept: they are moved to `pdfs/scanned_originals` and the
  readable version takes their place under the same name. With `-o some_folder`
  the readable versions are written there instead and nothing is moved.
- It works offline and takes a few seconds per page.
- Other languages: install the language in Tesseract and use `-l`, for example `-l eng+fra`.
- OCR text has no reliable font sizes, so check the title and authors of these
  papers in the Excel file. The keywords are much less affected.

## Requirements

- [pdfminer.six](https://github.com/pdfminer/pdfminer.six) (MIT licence) to read PDFs
- [openpyxl](https://openpyxl.readthedocs.io) (MIT licence) to write Excel files
- Only for `ocr_scanned_pdfs.py`: [Tesseract](https://github.com/tesseract-ocr/tesseract) (Apache 2.0),
  [pytesseract](https://github.com/madmaze/pytesseract) (Apache 2.0),
  [pypdfium2](https://github.com/pypdfium2-team/pypdfium2) (Apache 2.0 or BSD) and
  [pypdf](https://github.com/py-pdf/pypdf) (BSD)

## Authors and citation

Jorge Soria Ruiz-Ogarrio, Carlos Estévez-Mendoza and Miguel Martín Parra.

**If you use this package, you must cite it.** This applies to any paper, report,
thesis, dataset or software that uses the scripts or results produced with them.
Cite it as:

> Soria Ruiz-Ogarrio, J., Estévez-Mendoza, C., & Martín Parra, M. (2026).
> *Keyword generator for academic papers* (Version 3.0.0) [Computer software].
> https://github.com/jorgesoriaro/Academic_Keywords_generator

The same details are in
`CITATION.cff`, which GitHub shows under "Cite this repository".

## Licence

The code is released under the MIT licence (see `LICENSE`). Copies and modified
versions must keep the copyright notice with the authors' names.

The citation requirement above is the authors' condition for academic and
professional use of the package. It is stated here separately and is not part of
the MIT licence text.
