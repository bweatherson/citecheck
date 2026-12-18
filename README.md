# citecheck

`citecheck.py` compares the author-date citations in a paper with its reference list. It is a single Python 3 file that needs only the standard library (Python 3.8 or later). No pandoc is needed for .docx files.

## What it reports

- **Orphans:** works cited in the body or the notes that have no entry in the reference list.
- **Near misses:** the author is in the list, but under a different year or letter suffix. For example, the text cites Weatherson 2012 and the list has Weatherson 2006, or the text cites 2009a and the list has only 2009b. These are usually real errors.
- **Unused references:** entries in the list that are never cited.
- **Bare dates:** citations that give only a year, such as "(2000, 649)", where the author has to be read from the surrounding text. These are split into two groups. The first is bare dates with no listed author nearby, which are the ones most likely to be a problem. The second is bare dates where the script guessed the author from the preceding text. A guessed bare date is flagged if the year has no letter but the list has 2005a and 2005b for that author.
- **Unparsed entries:** reference entries the script could not read, for example an entry with no year. These are listed so they can be checked by eye.

## Usage

    python3 citecheck.py paper.docx                 # print the report
    python3 citecheck.py paper.docx -o report.md    # write it to a file
    python3 citecheck.py paper.md                   # pandoc markdown; [^n]: notes are read as notes
    python3 citecheck.py paper.txt                  # e.g. pdftotext output
    python3 citecheck.py paper.pdf                  # needs pdftotext (poppler) installed
    python3 citecheck.py paper.docx --refs-heading "Literature"   # non-standard heading
    python3 citecheck.py paper.docx --verbose       # also list every matched citation

With a .docx, the script reads the footnotes and endnotes as well as the body. It ignores deleted tracked-change text and Zotero/EndNote field codes.

## What it understands

- **Parenthetical citations:** "(Lewis 1986)", "(Lewis, 1986, p. 3)", "(see Lewis 1986; cf. Stalnaker 1984a, 1984b)", "(Schroeder 2010; 2021, ch. 7)". In the last example, the author carries over to the second year.
- **Narrative citations:** "Lewis (1986)", "Lewis's (1986)", "Lewis and Langton (1998)", "Smith et al. (2020)".
- **Citations without brackets:** "see Anderson 2022; Moss 2023". These are common in footnotes.
- **Original and edition dates:** "Kripke [1972] 1980" and "1739/1978".
- **Surname forms:**
  - particles, as in "van Fraassen" and "de Beauvoir";
  - apostrophes, as in "D'Arms";
  - hyphens, as in "Lasonen-Aarnio";
  - accents, as in "Ásta" and "Svavarsdóttir";
  - leading initials, as in "R. H. Thomason".
- **Reference list formats:**
  - Chicago author-date, APA and Harvard;
  - the repeat-author dash ("———.");
  - notes-bibliography entries with the year at the end.

The reference list is found by its heading: References, Bibliography, Works Cited, Literature Cited and similar. Any numbering or bold on the heading doesn't matter. The list ends at a later Appendix or Notes heading.

## Limits

- It is built for author-date styles. Numbered styles such as [1] and [2] are not supported, and neither are .tex/.bib sources. For those, compare the \cite keys with the .bib directly.
- It does not check whether entries are correct (volumes, pages, DOIs). That needs a lookup against Crossref or similar.
- It works by pattern-matching, so it can miss citations in unusual forms and raise some false alarms:
  - an adjective like "Stichian (1978)" (it tries to read these as the author's name);
  - a non-citation year in brackets;
  - an unusual multi-word surname;
  - institutional authors and legal cases ("United Nations General Assembly 1948", "*Roe v. Wade*"), which usually show up as unused;
  - ancient dates with fewer than four digits ("Augustine 395").
- Treat the report as a list of things to look at, not a verdict. The "para N" locations count paragraphs in the source file, including empty ones, so use the quoted context to find the place.

## Exit status

The exit status is 0 when the report was produced, whether or not it found problems. It is 2 when no reference-list heading was found.
