QCAA Word Count Tool - installation and use
============================================
Made by Edward Carroll and DeepSeek AI
Windows only: Word for Mac and Word Online cannot run the installer, the
add-in, or the update check.

WHAT IT DOES
Runs a QCAA-style adjusted word count on the open document and shows:
  QCAA-adjusted  - the count with QCAA exclusions applied
  Stated count   - if the document itself says "Word count: 796", it is shown
                   next to the detected count, with how far apart they are
  Standard       - Word's own count, for reference
  Worst case     - the adjusted count plus captions, raw-data tables, web
                   links, by-lines and struck-through text, for a "count
                   everything the marker might count" check
  Breakdown      - where the counted words came from (body, tables, notes,
                   text boxes) and where the excluded words went
It then offers optional verification copies:
  1  Highlighted exclusion copy (yellow = sections/captions/citations,
     turquoise = numbers and symbols, pink = headers/footers)
  2  Deleted-exclusions copy with a log of the removed material
  3  Combined copy (deleted-log version, then highlighted version)
  4  Excess-word highlight copy (asks for the word limit, default 2000)

INSTALL (one time)
1. Keep this folder together: the .bat and the .dotm must sit side by side.
2. Close Word completely.
3. Double-click "Install QCAA Word Count Tool.bat".
4. Start Word. A "QCAA" tab appears on the ribbon with a "QCAA Word Count"
   button and a "Check for updates" button.

IF YOU ONLY HAVE THE .DOTM (no .bat)
1. Close Word.
2. Press Win+R, type   %APPDATA%\Microsoft\Word\STARTUP   and press Enter.
   Create the STARTUP folder if it does not exist.
3. Copy "QCAA Word Count Tool.dotm" into that folder.
4. If the file came from the internet: right-click it, Properties, tick
   "Unblock", then OK.
5. Start Word. Do not double-click the .dotm itself - that opens a copy to
   edit rather than installing it.

USING IT
1. Open the student response.
2. Click QCAA > QCAA Word Count (or press Alt+F8 and run QCAA_Word_Count_Tool).
3. Read the count, then choose an output or press Cancel for count only.

CHECKING FOR UPDATES
1. Click QCAA > Check for updates, beside the word count button.
2. It compares this copy with the latest published version.
3. If a newer version exists, the message offers to open the download page.
   It may also list what changed in that version.
   Save your work, close Word, download the new zip, and run the installer
   again - it replaces the old copy.
Nothing is downloaded or installed automatically: the button only compares
version numbers and, if you say yes, opens a web page in your browser.
If the check cannot reach the internet it says so and suggests opening the
download page manually; the word count itself never needs the internet.

TROUBLESHOOTING
- No QCAA tab: File > Options > Add-ins. "QCAA Word Count Tool" must be under
  Active Application Add-ins and ticked. If it is not listed there, set the
  Manage dropdown at the bottom of that window to "Disabled Items", select
  "QCAA Word Count Tool" and click Enable, then restart Word. A build that
  misbehaves once can be disabled this way by Word without any message.
- Tab appears but the button does nothing: Word is blocking macros from the
  add-in. File > Options > Trust Center > Trust Center Settings > Macro
  Settings, then either allow macros or add
  %APPDATA%\Microsoft\Word\STARTUP as a trusted location.
- "every word was excluded" warning: a rule matched too much. Run output
  option 1 and look at the highlighting before trusting the count.
- Installer says Word is holding the file: close Word (including any hidden
  window) and run the installer again.

UNINSTALL
Run the same .bat with the argument uninstall, or delete
"%APPDATA%\Microsoft\Word\STARTUP\QCAA Word Count Tool.dotm".
Close Word first: the file cannot be deleted while Word is running.

ROLLING BACK
Each install keeps the version it replaced, as
"%APPDATA%\Microsoft\Word\STARTUP\QCAA Word Count Tool.dotm.bak".
Run the same .bat with the argument rollback to put that version back,
for example if a new version misbehaves.

WHAT IS COUNTED
- Body text, headings, table and figure text that is not data or calculations,
  quotations, footnotes and endnotes (unless the note is a bibliographic
  entry), text boxes in the body, abbreviations, units and chemical formulas
  (H2O and H2O with a subscript both count once).

WHAT IS NOT COUNTED
- Title pages, contents pages and lists of figures or tables, the abstract,
  captions, source lines and by-lines, headers/footers and page numbers,
  numbers and symbols, equations and calculation lines, raw or processed data
  tables and calculation tables, live and typed in-text citations, web links
  and email addresses, reference lists and bibliographies, appendices and
  annexes.

HOW THE BORDERLINE CASES ARE DECIDED
- Title page: a manual page break at the top, or, when there is no page
  break, a short block of title-page lines (Word count, Date, Prepared by,
  Name, Subject, Class, ...) that ends before the first real paragraph. A
  document that opens with a heading or plain body text is left alone.
- Data or calculation table: at least 50% of its non-empty cells are mostly
  numbers rather than words ("26", "0.5 kg", "25.4 C", "31/8/26"). That covers
  raw data, processed results and worked calculations, while a word-heavy table
  with a rating or a date in each row is counted. A table of words is counted,
  and a table with fewer than six cells is always counted.
- Caption: a short line that starts with Figure/Table/Chart/Map/etc. and a
  number, plus a separator or a short label-only line. A sentence such as
  "Table 2 shows the mean rate." is counted as body text, and a line in a
  heading style stays a heading even when it reads "Table of results".
- Reference list: found by its heading in the last part of the response, by an
  automatic bibliography field, or by a run of two or more reference-shaped
  paragraphs at the end. A bold body line such as "References made to the
  data" is not treated as a reference list. An appendix placed after the
  reference list is treated as its own section, not as references. Short
  responses are covered too: two entries are enough.
- Abstract: ends at the next heading, a blank line after 40 words, a long
  paragraph or 3000 characters.
- Calculation line: when a paragraph is mostly digits and operators, its
  single-letter variables (V, I, R) are not counted.
- Equation variable: a letter carrying a superscript (x², y², m²), a letter
  next to a Greek symbol (πr²) or a letter with a caret (R^2) is part of the
  equation and is not counted. H₂O and CO₂ still count once each.
- Footnote: counted unless it looks like a reference entry (author, year,
  Retrieval, doi, a URL).
- In-text citation: any parenthetical or narrative author-date form in APA 7
  or Harvard, including (Smith, 2020), (Smith 2020), (Smith & Jones, 2020,
  p. 4), (Smith and Jones 2020), (Smith et al., 2020), (Smith, 2019, 2020),
  (Smith, 2020; Jones, 2021), (Exposure Draft, n.d.), a web page title used as
  the author, and "According to the ... Report (n.d.), ...". Prose such as
  "(the study began in 2015 and ended in 2019)" and "(Figure 2, 2021)" is not
  treated as a citation.
- Words joined by a slash or a hyphen count once: little/no, and/or, km/h,
  H2O, in-school. This is how Word's own count reads them.
- Pages: the Word page total is reported next to the word count. It includes
  title, contents and reference pages, so subtract those yourself when a task
  limits the evidence pages.

LIMITS
- These rules are heuristics. Always spot-check with output option 1 before
  relying on a number.
- Output copies highlight excluded footnote and endnote text but do not delete
  it: removing note text can remove the reference mark as well.
- Endnotes use the same code path as footnotes but are less tested.
- If tracked changes are displayed, inserted text is counted and deleted text
  is not.

Uninstall and reinstall any time; the tool never modifies the document you
are counting.

Made by Edward Carroll and DeepSeek AI. The same credit appears at the bottom
of the count popup.

