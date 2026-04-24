import docx
import io

def extract_questions_from_docx(file_path):
    with open(file_path, "rb") as f:
        file_bytes = f.read()
    doc = docx.Document(io.BytesIO(file_bytes))
    questions = []
    
    current_q_start = 0
    current_q_text = []
    
    paragraphs = list(doc.paragraphs)
    for i, p in enumerate(paragraphs):
        text = p.text.strip()
        current_q_text.append(text)
        
        if text.lower().startswith("answer:") and len(text) < 100:
            questions.append({
                "start_idx": current_q_start,
                "end_idx": i,
                "lines": [t for t in current_q_text if t]
            })
            current_q_start = i + 1
            current_q_text = []
            
    if len([t for t in current_q_text if t]) > 1:
        questions.append({
            "start_idx": current_q_start,
            "end_idx": len(paragraphs) - 1,
            "lines": [t for t in current_q_text if t]
        })
        
    for idx, q in enumerate(questions):
        print(f"Q{idx+1}: [{q['start_idx']} to {q['end_idx']}]")
        for line in q['lines']:
            print(f"  {line}")
        print("-" * 20)

extract_questions_from_docx(r"F:\Asia pacific Schoo\class 3\Question from 2,3,4,5,6.docx")
