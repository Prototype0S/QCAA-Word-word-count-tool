"""Second batch of regression cases, added after comparing with the Python tool.

Run make_cases.py first (this only adds to the same folder).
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
       "ninth tenth").split()
W40 = W40[:40]
assert len(W40) == 40, len(W40)

expected = {}


def save(doc, name, count):
    doc.save(OUT / name)
    expected[name] = count
    print(f"{name}: expected adjusted={count}")


# 7. A reference list with no heading above it must still be excluded.
doc = Document()
doc.add_paragraph(" ".join(W40))
doc.add_paragraph("Smith, J. (2020). Testing materials. Journal of Testing, 12(3), 44-52.")
doc.add_paragraph("Jones, K., & Brown, L. (2019). Heat and motion. Science Press.")
doc.add_paragraph("Australian Bureau of Statistics (2021). Retrieved from https://www.abs.gov.au/statistics")
save(doc, "case7_unheaded_references.docx", 40)

# 8. A calculation line: the single-letter variables are not words.
doc = Document()
doc.add_paragraph(" ".join(W40[:10]))
doc.add_paragraph("V = 4.5 \u00d7 3")
doc.add_paragraph(" ".join(W40[10:20]))
save(doc, "case8_equation_line.docx", 20)

# 9. Caption with no separator, and a source line under it.
doc = Document()
doc.add_paragraph(" ".join(W40[:15]))
doc.add_paragraph("Table 1 Raw and processed readings")
doc.add_paragraph("Source: trial data collected in class")
doc.add_paragraph(" ".join(W40[15:25]))
save(doc, "case9_caption_and_source.docx", 25)

# 10. Ordinals: "3rd" is a number, so it is not a word.
doc = Document()
doc.add_paragraph(" ".join(W40[:10]) + " 3rd 4th 21st")
save(doc, "case10_ordinals.docx", 10)

# 11. Harvard in-text citation: no comma between author and year.
doc = Document()
doc.add_paragraph("The report was published by (World Health Organization 2023, p. 45) last year.")
save(doc, "case11_harvard_citation.docx", 7)

# 12. The same sentence in APA 7: comma before the year. Both must exclude.
doc = Document()
doc.add_paragraph("The report was published by (World Health Organization, 2023, p. 45) last year.")
save(doc, "case12_apa_citation.docx", 7)

lines = [f"{name} {count}" for name, count in expected.items()]
expected_path = OUT / "expected.txt"
existing = {}
if expected_path.exists():
    for line in expected_path.read_text(encoding="utf-8").splitlines():
        parts = line.split()
        if len(parts) >= 2:
            existing[parts[0]] = parts[1]
existing.update(expected)
expected_path.write_text(
    "\n".join(f"{name} {count}" for name, count in sorted(existing.items())) + "\n",
    encoding="utf-8")
print("expected file updated")
