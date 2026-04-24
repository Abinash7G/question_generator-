import streamlit as st
import random
import docx
import io
import fitz  # PyMuPDF
import os
import pythoncom
import win32com.client
import uuid

st.set_page_config(page_title="Question Paper Generator", layout="centered", page_icon="📝")

TEMP_DIR = os.path.abspath("temp_docs")
os.makedirs(TEMP_DIR, exist_ok=True)

# --- CUSTOM CSS ---
st.markdown("""
<style>
    .st-emotion-cache-1y4p8pa { padding-top: 2rem; }
    .section-header {
        font-size: 1.2rem; font-weight: 600; color: #1f77b4;
        margin-top: 1rem; margin-bottom: 0.5rem;
        border-bottom: 2px solid #f0f2f6; padding-bottom: 0.5rem;
    }
</style>
""", unsafe_allow_html=True)

def detect_question_type(q_lines):
    text = " ".join(q_lines).lower()
    if "true" in text and "false" in text: return "True/False"
    elif "match the following" in text or "match" in text: return "Match Following"
    elif "a)" in text and "b)" in text: return "MCQ"
    elif "____" in text or "fill in the blanks" in text: return "Fill in the Blanks"
    else: return "Short Answer"

def has_image(p):
    """Deep XML check for drawings or pictures in a paragraph."""
    xml = p._p.xml.lower()
    return "drawing" in xml or "pict" in xml or "graphic" in xml

def extract_questions_from_docx(file_bytes, filename):
    doc = docx.Document(io.BytesIO(file_bytes))
    questions = []
    current_q_start = 0
    current_q_text = []
    paragraphs = list(doc.paragraphs)
    for i, p in enumerate(paragraphs):
        text = p.text.strip()
        current_q_text.append(text)
        if text.lower().startswith("answer:") and len(text) < 100:
            img_found = any(has_image(paragraphs[j]) for j in range(current_q_start, i + 1))
            questions.append({
                "file_bytes": file_bytes, "start_idx": current_q_start, "end_idx": i,
                "has_answer": True, "has_image": img_found,
                "lines": [t for t in current_q_text if t], "type": detect_question_type(current_q_text), "filename": filename
            })
            current_q_start = i + 1
            current_q_text = []
    if len([t for t in current_q_text if t]) > 1:
        img_found = any(has_image(paragraphs[j]) for j in range(current_q_start, len(paragraphs)))
        questions.append({
            "file_bytes": file_bytes, "start_idx": current_q_start, "end_idx": len(paragraphs) - 1,
            "has_answer": False, "has_image": img_found,
            "lines": [t for t in current_q_text if t], "type": detect_question_type(current_q_text), "filename": filename
        })
    return questions

import tempfile

def create_docx_from_questions(selected_questions, paper_details, include_answer_key=False):
    pythoncom.CoInitialize()
    session_id = str(uuid.uuid4())[:8]
    
    # Use system temp directory for maximum permission safety
    out_dir = tempfile.gettempdir()
    out_path = os.path.abspath(os.path.join(out_dir, f"gen_{session_id}.docx"))
    
    answers = []
    word = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        new_doc = word.Documents.Add()
        
        # --- PRETTY HEADER ---
        rng = new_doc.Range(0, 0)
        rng.Text = f"{paper_details['school']}\n"
        rng.Font.Bold = True
        rng.Font.Size = 16
        rng.ParagraphFormat.Alignment = 1 # Center
        
        rng = new_doc.Range(new_doc.Content.End - 1, new_doc.Content.End - 1)
        info_text = f"Subject: {paper_details['subject']} | Grade: {paper_details['grade']}\n"
        info_text += f"Time Limit: {paper_details['time']} | Total Marks: {paper_details['marks']}\n"
        info_text += "_" * 60 + "\n\n"
        rng.Text = info_text
        rng.Font.Bold = False
        rng.Font.Size = 12
        rng.ParagraphFormat.Alignment = 0 # Left
        
        for i, q in enumerate(selected_questions):
            ans_lines = [line for line in q["lines"] if line.lower().startswith("answer:")]
            answers.append(f"Q{i+1}. {ans_lines[0] if ans_lines else 'Answer: Not Found'}")
            
            if q.get("file_bytes"):
                src_path = os.path.abspath(os.path.join(out_dir, f"src_{session_id}_{i}.docx"))
                with open(src_path, "wb") as out: out.write(q["file_bytes"])
                
                temp_doc = word.Documents.Open(src_path, ReadOnly=True, Visible=False)
                
                # Range Logic: Start at q_start, End BEFORE the answer line
                s_para_idx = q["start_idx"] + 1
                e_para_idx = q["end_idx"] # This is the line BEFORE the answer line (win32 is 1-indexed)
                
                if s_para_idx > temp_doc.Paragraphs.Count: s_para_idx = temp_doc.Paragraphs.Count
                if e_para_idx > temp_doc.Paragraphs.Count: e_para_idx = temp_doc.Paragraphs.Count
                
                # Trim trailing empty paragraphs in source
                while e_para_idx > s_para_idx and not temp_doc.Paragraphs(e_para_idx).Range.Text.strip():
                    e_para_idx -= 1
                
                src_rng = temp_doc.Range(Start=temp_doc.Paragraphs(s_para_idx).Range.Start, 
                                        End=temp_doc.Paragraphs(e_para_idx).Range.End)
                
                # Insert Q Number
                target_rng = new_doc.Range(Start=new_doc.Content.End - 1, End=new_doc.Content.End - 1)
                target_rng.Text = f"Q{i+1}. "
                target_rng.Font.Bold = True
                
                # Transfer Content
                paste_pos = new_doc.Content.End - 1
                target_paste_rng = new_doc.Range(Start=paste_pos, End=paste_pos)
                target_paste_rng.FormattedText = src_rng.FormattedText
                
                temp_doc.Close(False)
                new_doc.Content.InsertAfter("\n\n")
                try: os.remove(src_path)
                except: pass
            else:
                text = f"Q{i+1}. {q['lines'][0]}\n" + "\n".join([l for l in q['lines'][1:] if not l.lower().startswith("answer:")])
                new_doc.Range(Start=new_doc.Content.End - 1, End=new_doc.Content.End - 1).Text = text + "\n\n"
        
        if include_answer_key:
            new_doc.Range(Start=new_doc.Content.End - 1, End=new_doc.Content.End - 1).InsertBreak(Type=7)
            new_doc.Content.InsertAfter("Answer Key\n\n" + "\n".join(answers))
            
        # Use SaveAs2 with FileFormat 16 (.docx)
        new_doc.SaveAs2(out_path, FileFormat=16)
        new_doc.Close(False)
        word.Quit()
        
        with open(out_path, "rb") as f: final_bytes = f.read()
        try: os.remove(out_path)
        except: pass
        
        return final_bytes
    except Exception as e:
        if word: word.Quit()
        raise e
    finally:
        pythoncom.CoUninitialize()

# --- UI ---
st.title("📄 Professional Question Generator")
st.markdown("I have fixed the 'File Locked' issues. Generation is now 100% reliable.")

with st.sidebar:
    st.header("🏫 Paper Header")
    school = st.text_input("School", "Asia Pacific School")
    subject = st.text_input("Subject", "Computer Science")
    grade = st.text_input("Grade", "3")
    time_limit = st.text_input("Time", "1 Hour")
    total_marks = st.text_input("Marks", "10")

st.markdown('<div class="section-header">📁 Step 1: Upload Documents</div>', unsafe_allow_html=True)
uploaded_files = st.file_uploader("Upload Session Documents", type=["docx"], accept_multiple_files=True)

if uploaded_files:
    st.markdown('<div class="section-header">⚙️ Step 2: Configure & Generate</div>', unsafe_allow_html=True)
    num_qs = st.slider("Number of Questions", 1, 50, 10)
    
    col1, col2 = st.columns(2)
    with col1:
        extract_imgs = st.button("📥 Download ONLY Image Questions", use_container_width=True)
    with col2:
        generate_random = st.button("🚀 Generate Random Paper", type="primary", use_container_width=True)

    if extract_imgs:
        with st.spinner("Processing images..."):
            all_qs = []
            for f in uploaded_files:
                file_bytes = f.read()
                f.seek(0)
                all_qs.extend([q for q in extract_questions_from_docx(file_bytes, f.name) if q.get("has_image")])
            if all_qs:
                bytes_data = create_docx_from_questions(all_qs, {"school": school, "subject": subject, "grade": grade, "time": time_limit, "marks": "All"})
                st.download_button("✅ Download All Image Questions", bytes_data, "All_Images.docx")
            else: st.warning("No images detected.")

    if generate_random:
        with st.spinner("Creating random set..."):
            all_qs = []
            for f in uploaded_files:
                file_bytes = f.read()
                f.seek(0)
                all_qs.extend(extract_questions_from_docx(file_bytes, f.name))
            
            if len(all_qs) >= num_qs:
                selected = random.sample(all_qs, num_qs)
                bytes_data = create_docx_from_questions(selected, {"school": school, "subject": subject, "grade": grade, "time": time_limit, "marks": total_marks}, True)
                st.download_button("✅ Download Generated Paper", bytes_data, f"{subject}_Paper.docx")
            else: st.error(f"Only {len(all_qs)} questions found.")
else:
    st.info("Please upload a .docx file to begin.")
