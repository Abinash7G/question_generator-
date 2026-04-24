import win32com.client
import os

def test_win32_multi():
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

    if len(questions) > 2:
        new_doc = word.Documents.Add()
        
        # Copy Q2
        q_start, q_end = questions[1]
        rng = doc.Range(Start=doc.Paragraphs(q_start).Range.Start, End=doc.Paragraphs(q_end).Range.End)
        rng.Copy()
        new_doc.Range(Start=new_doc.Content.End - 1, End=new_doc.Content.End - 1).Paste()
        
        # Insert a paragraph break
        new_doc.Range(Start=new_doc.Content.End - 1, End=new_doc.Content.End - 1).InsertParagraphAfter()
        
        # Copy Q3
        q_start, q_end = questions[2]
        rng = doc.Range(Start=doc.Paragraphs(q_start).Range.Start, End=doc.Paragraphs(q_end).Range.End)
        rng.Copy()
        new_doc.Range(Start=new_doc.Content.End - 1, End=new_doc.Content.End - 1).Paste()
        
        out_path = r"F:\Asia pacific Schoo\AI_Stuff\QuestionGenerator\test_win32_multi.docx"
        new_doc.SaveAs(os.path.abspath(out_path))
        new_doc.Close(False)
        print("Saved test_win32_multi.docx successfully!")
        
    doc.Close(False)
    word.Quit()

if __name__ == "__main__":
    test_win32_multi()
