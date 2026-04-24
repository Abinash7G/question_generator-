import win32com.client
import os
import pythoncom

def check_anchors():
    pythoncom.CoInitialize()
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        doc_path = os.path.abspath(r"F:\Asia pacific Schoo\AI_Stuff\QuestionGenerator\ilovepdf_merged.docx")
        doc = word.Documents.Open(doc_path)
        
        print(f"Total Shapes: {doc.Shapes.Count}")
        for i in range(1, doc.Shapes.Count + 1):
            s = doc.Shapes(i)
            try:
                # Anchor property returns a Range
                anchor_para = s.Anchor.Paragraphs(1)
                # Find paragraph index
                para_idx = 0
                for j in range(1, doc.Paragraphs.Count + 1):
                    if doc.Paragraphs(j).Range.Start == anchor_para.Range.Start:
                        para_idx = j
                        break
                print(f"Shape {i}: Type={s.Type}, Anchored to Paragraph {para_idx}")
            except Exception as e:
                print(f"Shape {i}: Could not determine anchor. Error: {e}")
                
        print(f"Total InlineShapes: {doc.InlineShapes.Count}")
        for i in range(1, doc.InlineShapes.Count + 1):
            s = doc.InlineShapes(i)
            print(f"InlineShape {i}: Type={s.Type}")
            
        doc.Close(False)
        word.Quit()
    except Exception as e:
        print(f"Error: {e}")
    finally:
        pythoncom.CoUninitialize()

if __name__ == "__main__":
    check_anchors()
