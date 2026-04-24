import docx

doc_path = r"F:\Asia pacific Schoo\class 3\Question from 2,3,4,5,6.docx"
doc = docx.Document(doc_path)
for i, p in enumerate(doc.paragraphs):
    xml = p._p.xml
    if "drawing" in xml or "pict" in xml:
        print(f"Paragraph {i} has an image/drawing!")
        if "wp:anchor" in xml:
            print("  -> It's a FLOATING image (anchored)")
        if "wp:inline" in xml:
            print("  -> It's an INLINE image")
