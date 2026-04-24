import docx

doc_path = r"F:\Asia pacific Schoo\workshop\ilovepdf_merged.docx"
try:
    doc = docx.Document(doc_path)
    print(f"Total paragraphs: {len(doc.paragraphs)}")
    print("--- First 50 non-empty paragraphs ---")
    count = 0
    for p in doc.paragraphs:
        text = p.text.strip()
        if text:
            print(f"[{p.style.name}] {text}")
            count += 1
            if count >= 50:
                break
except Exception as e:
    print(f"Error reading docx: {e}")
