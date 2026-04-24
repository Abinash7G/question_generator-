import docx

doc_path = r"F:\Asia pacific Schoo\class 3\Question from 2,3,4,5,6.docx"
try:
    doc = docx.Document(doc_path)
    print(f"Total top-level paragraphs: {len(doc.paragraphs)}")
    print(f"Total tables: {len(doc.tables)}")
    
    # Check what is inside the doc
    count = 0
    for element in doc.element.body:
        if element.tag.endswith('p'):
            p = docx.text.paragraph.Paragraph(element, doc)
            print(f"PARAGRAPH: {p.text.strip()}")
            count += 1
        elif element.tag.endswith('tbl'):
            print(f"TABLE found!")
            count += 1
        if count > 20:
            break
except Exception as e:
    print(f"Error: {e}")
