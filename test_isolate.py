import docx
import io
import os

doc_path = r"F:\Asia pacific Schoo\AI_Stuff\QuestionGenerator\ilovepdf_merged.docx"

def delete_paragraph(paragraph):
    p = paragraph._element
    if p.getparent() is not None:
        p.getparent().remove(p)
        p._p = p._element = None

doc = docx.Document(doc_path)
paras = list(doc.paragraphs)

# Keep only paragraphs 50 to 60 (arbitrary guess to find an image)
for i, p in enumerate(paras):
    if i < 50 or i > 60:
        delete_paragraph(p)

doc.save(r"F:\Asia pacific Schoo\AI_Stuff\QuestionGenerator\test_isolated.docx")
print("Saved isolated question to test_isolated.docx")
