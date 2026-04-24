from docxcompose.composer import Composer
from docx import Document
import io

# Let's try to compose a document using the same logic
master = Document()
master.add_paragraph("Master Header")

doc_path = r"F:\Asia pacific Schoo\class 3\Question from 2,3,4,5,6.docx"
q_doc = Document(doc_path)

def delete_paragraph(paragraph):
    p = paragraph._element
    if p.getparent() is not None:
        p.getparent().remove(p)
        p._p = p._element = None

# Delete paragraphs outside range [17, 21] (Question 3)
paragraphs = list(q_doc.paragraphs)
for p_idx, p in enumerate(paragraphs):
    if p_idx < 17 or p_idx >= 22:
        delete_paragraph(p)

# Save to temp
temp_io = io.BytesIO()
q_doc.save(temp_io)
temp_io.seek(0)

# Append to master
composer = Composer(master)
composer.append(Document(temp_io))

master.save(r"F:\Asia pacific Schoo\AI_Stuff\QuestionGenerator\test_composer.docx")
print("Saved test_composer.docx")
