import pathlib
from docx import Document

out = pathlib.Path(r"C:\Users\Edward Carroll\OneDrive\Documents\deepseek-harness\default-workspace\_qcqa-edge")
out.mkdir(parents=True, exist_ok=True)

BODY30 = ("This campaign targets secondary school students across the Brisbane region, "
          "using short video advertising, a school ambassador programme and a sponsored "
          "sporting event to build awareness before the enrolment period begins.")


def save(doc, name):
    p = out / name
    doc.save(p)
    print("wrote", p)


# E1: title block with metadata lines, no page break, then body
d = Document()
d.add_paragraph("Campaign Review")
d.add_paragraph("Name: Edward Carroll")
d.add_paragraph("Subject: Business and Communication")
d.add_paragraph("Date: 3 March 2026")
d.add_paragraph(BODY30)
save(d, "e1_title_metadata.docx")

# E2: no title page at all - a heading then body
d = Document()
d.add_heading("Introduction", level=1)
d.add_paragraph(BODY30)
save(d, "e2_no_title.docx")

# E3: heading that looks like a caption
d = Document()
d.add_heading("Table of results by site", level=2)
d.add_paragraph("The northern site recorded the highest uptake of vouchers during the trial period.")
save(d, "e3_heading_like_caption.docx")

# E4: equation variables in prose
d = Document()
d.add_paragraph("The area is 3m\u00b2 and x\u00b2 appears, with R^2 reported and y\u00b2 too.")
save(d, "e4_equation_tokens.docx")

# E5: chemical formulas with subscripts
d = Document()
d.add_paragraph("Water is H\u2082O and carbon dioxide is CO\u2082 in this sentence.")
save(d, "e5_formulas.docx")

# E6: a real caption with a single-letter label, then body
d = Document()
d.add_paragraph("Figure A \u2014 Flowchart of the enrolment process")
d.add_paragraph("The flowchart shows each step a student takes from enquiry to enrolment.")
save(d, "e6_caption_letter.docx")

# E7: appendix after references
d = Document()
d.add_paragraph("Students responded well to the campaign overall and uptake rose.")
d.add_heading("References", level=1)
d.add_paragraph("Smith, J. (2020). The citation manual for students. Wiley.")
d.add_paragraph("Jones, A., & Brown, B. (2019). Effects of sleep on memory. Journal of Cognitive Research, 12(3), 45-60.")
d.add_heading("Appendix A", level=1)
d.add_paragraph("Supplementary survey questions used during the campaign trial.")
save(d, "e7_appendix_after_refs.docx")

# E8: prose sentence that starts with "Table 2"
d = Document()
d.add_paragraph("Table 2 shows the mean rate of uptake for each of the three sites.")
save(d, "e8_prose_table_ref.docx")
