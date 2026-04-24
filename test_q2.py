import docx
import io

def delete_paragraph(paragraph):
    p = paragraph._element
    if p.getparent() is not None:
        p.getparent().remove(p)
        p._p = p._element = None

doc_path = r"F:\Asia pacific Schoo\class 3\Question from 2,3,4,5,6.docx"
doc = docx.Document(doc_path)
paragraphs = list(doc.paragraphs)

# Let's keep Q2: 16 to 22
for i, p in enumerate(paragraphs):
    if i < 16 or i > 22:
        delete_paragraph(p)

doc.save(r"F:\Asia pacific Schoo\AI_Stuff\QuestionGenerator\test_q2.docx")
print("Saved test_q2.docx")
