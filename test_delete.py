import docx

def delete_paragraph(paragraph):
    p = paragraph._element
    p.getparent().remove(p)
    p._p = p._element = None

doc_path = r"F:\Asia pacific Schoo\workshop\ilovepdf_merged.docx"
doc = docx.Document(doc_path)

# Let's keep only paragraph 10 to 15
for i, p in enumerate(list(doc.paragraphs)):
    if i < 10 or i > 15:
        delete_paragraph(p)

doc.save(r"F:\Asia pacific Schoo\AI_Stuff\QuestionGenerator\test_delete.docx")
print("Saved test_delete.docx")
