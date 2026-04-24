import win32com.client
import os

def test_win32():
    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    
    doc_path = r"F:\Asia pacific Schoo\AI_Stuff\QuestionGenerator\ilovepdf_merged.docx"
    doc = word.Documents.Open(os.path.abspath(doc_path))
    
    questions = []
    start_para = 1
    
    for i in range(1, doc.Paragraphs.Count + 1):
        try:
            p = doc.Paragraphs(i)
            text = p.Range.Text.strip()
            if text.lower().startswith("answer:") and len(text) < 100:
                questions.append((start_para, i))
                start_para = i + 1
        except Exception:
            pass

    if len(questions) > 1:
        print(f"Found {len(questions)} questions!")
        new_doc = word.Documents.Add()
        
        # Copy question 2 (index 1)
        q_start, q_end = questions[1]
        print(f"Copying Q2 from paragraphs {q_start} to {q_end}")
        
        rng = doc.Range(Start=doc.Paragraphs(q_start).Range.Start, End=doc.Paragraphs(q_end).Range.End)
        rng.Copy()
        
        paste_rng = new_doc.Range(Start=0, End=0)
        paste_rng.Paste()
        
        out_path = r"F:\Asia pacific Schoo\AI_Stuff\QuestionGenerator\test_win32.docx"
        new_doc.SaveAs(os.path.abspath(out_path))
        new_doc.Close(False)
        print("Saved test_win32.docx successfully!")
    else:
        print("Could not find questions.")
        
    doc.Close(False)
    word.Quit()

if __name__ == "__main__":
    test_win32()
