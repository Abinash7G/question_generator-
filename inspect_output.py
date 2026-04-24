import docx

def inspect_output():
    doc = docx.Document(r"F:\Asia pacific Schoo\AI_Stuff\QuestionGenerator\output\Computer Science_Paper.docx")
    print(f"Total Paragraphs: {len(doc.paragraphs)}")
    for i, p in enumerate(doc.paragraphs[:20]):
        print(f"{i}: {p.text}")

if __name__ == "__main__":
    inspect_output()
