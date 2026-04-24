import win32com.client
import os
import pythoncom

def test_anchor_sensitivity():
    pythoncom.CoInitialize()
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        src_path = os.path.abspath(r"F:\Asia pacific Schoo\AI_Stuff\QuestionGenerator\ilovepdf_merged.docx")
        doc = word.Documents.Open(src_path)
        
        # Test Q1: 1-4. 4 is Answer.
        # Copy 1-4
        r1_4 = doc.Range(Start=doc.Paragraphs(1).Range.Start, End=doc.Paragraphs(4).Range.End)
        print(f"Range 1-4: Inline={r1_4.InlineShapes.Count}, Shapes={r1_4.ShapeRange.Count}")
        
        # Copy 1-3 (Exclude Answer)
        r1_3 = doc.Range(Start=doc.Paragraphs(1).Range.Start, End=doc.Paragraphs(3).Range.End)
        print(f"Range 1-3: Inline={r1_3.InlineShapes.Count}, Shapes={r1_3.ShapeRange.Count}")
        
        doc.Close(False)
        word.Quit()
    finally:
        pythoncom.CoUninitialize()

if __name__ == "__main__":
    test_anchor_sensitivity()
