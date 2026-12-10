"""Generate a large, representative QCAA student response for benchmarking.

Not part of the test suite. The document deliberately contains the features
the add-in has to classify: title page, headings, body prose, in-text
citations, captions, a data table and a reference list.
"""
import pathlib
import random
import sys

from docx import Document

OUT = pathlib.Path(__file__).with_name("bench.docx")
PARAS = int(sys.argv[1]) if len(sys.argv) > 1 else 1500
if len(sys.argv) > 2:
    OUT = pathlib.Path(__file__).with_name(sys.argv[2])

random.seed(7)

WORDS = (
    "alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu nu xi "
    "omicron pi rho sigma tau upsilon phi chi psi omega north south east west "
    "upper lower inner outer first second third fourth fifth sixth seventh "
    "tenth reaction enzyme substrate catalyst temperature pressure volume mass "
    "energy force velocity acceleration current voltage resistance solution "
    "concentration particle molecule atom electron proton neutron"
).split()


def sentence(n):
    return " ".join(random.choice(WORDS) for _ in range(n))


doc = Document()

# Title page.
doc.add_paragraph("Student Name")
doc.add_paragraph("Date: 12 March 2026")
doc.add_paragraph("Word count: 1234")
doc.add_paragraph("Prepared by: A Student")
doc.add_page_break()

# Contents-ish block.
doc.add_paragraph("Contents").bold = True
for i in range(1, 9):
    doc.add_paragraph(f"{i}.0 Section heading {i} .......... {i}")

# Body.
for i in range(PARAS):
    if i % 25 == 0:
        doc.add_paragraph(f"{i // 25 + 1}.0 Section heading {i // 25 + 1}")
    para = sentence(random.randint(60, 120))
    if i % 17 == 0:
        para += " (Smith, 2020)."
    elif i % 31 == 0:
        para += " (Department of Education, 2019, p. 14)."
    doc.add_paragraph(para)
    if i % 60 == 0:
        doc.add_paragraph(f"Figure {i // 60 + 1}: Reaction rate over time")

# Data table.
table = doc.add_table(rows=8, cols=4)
for r in range(8):
    for c in range(4):
        table.cell(r, c).text = f"{random.randint(1, 999)}.{random.randint(0, 9)}"

# Reference list.
doc.add_paragraph("References").bold = True
for i in range(20):
    doc.add_paragraph(
        f"Author{i}, A. (20{10 + i % 10}). Title of source number {i}. "
        f"Journal of Testing, {i + 1}(2), 10-20. https://doi.org/10.1000/{i}"
    )

doc.save(OUT)
print(OUT)
