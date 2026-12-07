"""Build the regression case documents and print the expected QCAA count.

Each case targets one failure mode found in the audit. The expected number is
the QCAA-adjusted count that a correct build must return.
"""
import os
import pathlib

from docx import Document

OUT = pathlib.Path(os.environ.get(
    "QCAA_CASE_DIR",
    pathlib.Path(os.environ.get("TEMP", ".")) / "qcqa-test" / "cases"))
OUT.mkdir(parents=True, exist_ok=True)

W40 = ("alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu nu xi "
       "omicron pi rho sigma tau upsilon phi chi psi omega north south east west "
       "upper lower inner outer first second third fourth fifth sixth seventh "
       "tenth").split()
assert len(W40) == 40, len(W40)
assert len(" ".join(W40).split()) == 40

expected = {}


def save(doc, name, count):
    path = OUT / name
    doc.save(path)
    expected[name] = count
    print(f"{name}: expected adjusted={count}")


# 1. A bold body line that starts with "References" must not delete the rest
#    of the response. Old build excluded everything from that line on.
doc = Document()
doc.add_paragraph(" ".join(W40))
bold = doc.add_paragraph()
bold.add_run("References made to the data").bold = True
doc.add_paragraph(" ".join(W40))
save(doc, "case1_references_in_body.docx", 40 + 5 + 40)

# 2. Parentheses containing a year only count as a citation at the start of
#    the group. Prose must stay counted; both citation styles must go.
doc = Document()
doc.add_paragraph("The trial ran from early spring (the study began in 2015 and "
                  "ended in 2019) and produced stable readings.")
doc.add_paragraph("The findings agree with earlier work (Smith, 2020) and with the "
                  "published review.")
doc.add_paragraph("A later source (How Does Temperature Relate to Collision Theory?, "
                  "2025) agrees.")
save(doc, "case2_prose_vs_citation.docx", 17 + 11 + 4)

# 3. A data table whose cells carry units is still a data table.
doc = Document()
doc.add_paragraph(" ".join(W40[:10]))
table = doc.add_table(rows=5, cols=3)
rows = [
    ("Sample", "Mass", "Temp"),
    ("A1", "1.2 kg", "25.4 \u00b0C"),
    ("A2", "2.4 kg", "26.1 \u00b0C"),
    ("A3", "3.6 kg", "27.3 \u00b0C"),
    ("A4", "4.8 kg", "28.0 \u00b0C"),
]
for r, values in enumerate(rows):
    for c, value in enumerate(values):
        table.cell(r, c).text = value
save(doc, "case3_data_table_units.docx", 10)

# 4. Chemical formulas with subscripts are one word each.
doc = Document()
doc.add_paragraph("Water (H\u2082O) and carbon dioxide (CO\u2082) were produced.")
save(doc, "case4_formula.docx", 8)

# 5. An abstract separated by a blank line from the body must stop at the
#    blank line, not swallow the body.
doc = Document()
head = doc.add_paragraph()
head.add_run("Abstract").bold = True
doc.add_paragraph(" ".join(W40[:50] + ["eleventh", "twelfth", "thirteenth",
                                       "fourteenth", "fifteenth", "sixteenth",
                                       "seventeenth", "eighteenth", "nineteenth",
                                       "twentieth"]))
doc.add_paragraph("")
doc.add_paragraph(" ".join(W40))
save(doc, "case5_abstract_blank_line.docx", 40)

# 6. A document that ends with a table: the deletion-log page must still be
#    created (option 2 run, checked separately).
doc = Document()
doc.add_paragraph(" ".join(W40[:12]))
table = doc.add_table(rows=2, cols=2)
table.cell(0, 0).text = "Left"
table.cell(0, 1).text = "Right"
table.cell(1, 0).text = "Top"
table.cell(1, 1).text = "Bottom"
save(doc, "case6_table_at_end.docx", 12 + 4)

lines = [f"{name} {count}" for name, count in expected.items()]
(OUT / "expected.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
print("expected file written")
