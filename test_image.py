import docx

doc = docx.Document(r"F:\Asia pacific Schoo\workshop\ilovepdf_merged.docx")
for i, p in enumerate(doc.paragraphs):
    if "making the Robot to turn left" in p.text:
        print(f"Found question at paragraph {i}: {p.text}")
        # Check next few paragraphs for images
        for j in range(i, i+5):
            if j < len(doc.paragraphs):
                p_next = doc.paragraphs[j]
                print(f"  P{j} text: {p_next.text}")
                print(f"  P{j} runs: {len(p_next.runs)}")
                for r_idx, run in enumerate(p_next.runs):
                    xml = run._r.xml
                    if "drawing" in xml or "pict" in xml:
                        print(f"    Run {r_idx} contains an image!")
        break
