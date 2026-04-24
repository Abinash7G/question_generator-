import win32com.client
import os
import pythoncom

def extract_image_questions():
    pythoncom.CoInitialize()
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        
        src_path = os.path.abspath(r"F:\Asia pacific Schoo\AI_Stuff\QuestionGenerator\ilovepdf_merged.docx")
        doc = word.Documents.Open(src_path)
        
        new_doc = word.Documents.Add()
        
        questions = []
        start_para = 1
        
        print(f"Total Paragraphs: {doc.Paragraphs.Count}")
        
        for i in range(1, doc.Paragraphs.Count + 1):
            p = doc.Paragraphs(i)
            text = p.Range.Text.strip()
            if text.lower().startswith("answer:") and len(text) < 100:
                questions.append((start_para, i))
                start_para = i + 1
        
        # Add the last block if it exists
        if start_para <= doc.Paragraphs.Count:
            questions.append((start_para, doc.Paragraphs.Count))
            
        print(f"Found {len(questions)} total question blocks.")
        
        count = 0
        for q_start, q_end in questions:
            q_range = doc.Range(Start=doc.Paragraphs(q_start).Range.Start, 
                               End=doc.Paragraphs(q_end).Range.End)
            
            # Check for images (Shapes or InlineShapes) in this range
            has_image = (q_range.InlineShapes.Count > 0 or q_range.ShapeRange.Count > 0)
            
            if has_image:
                count += 1
                print(f"Question {count}: Found image in paragraphs {q_start}-{q_end}")
                
                # Copy to new doc
                target_rng = new_doc.Range(Start=new_doc.Content.End - 1, End=new_doc.Content.End - 1)
                target_rng.InsertAfter(f"Image-Based Question {count}:\n")
                
                target_rng = new_doc.Range(Start=new_doc.Content.End - 1, End=new_doc.Content.End - 1)
                target_rng.FormattedText = q_range.FormattedText
                new_doc.Content.InsertAfter("\n\n")
        
        if count > 0:
            out_path = os.path.abspath(r"F:\Asia pacific Schoo\AI_Stuff\QuestionGenerator\image_only_questions.docx")
            new_doc.SaveAs(out_path)
            print(f"Successfully saved {count} image-based questions to {out_path}")
        else:
            print("No image-based questions found.")
            
        new_doc.Close(False)
        doc.Close(False)
        word.Quit()
    except Exception as e:
        print(f"Error: {e}")
    finally:
        pythoncom.CoUninitialize()

if __name__ == "__main__":
    extract_image_questions()
