import streamlit as st
import re
from io import BytesIO
from docx import Document
from docx.shared import Inches

st.set_page_config(page_title="MCQ Formatter", layout="wide")

st.title("📚 Bhargav's MCQ Formatter")

raw_text = st.text_area(
    "Paste Questions Here",
    height=400
)

if st.button("Format MCQs"):

    # Split blocks on question headers
    blocks = re.split(r'\n(?=Q\d+\.)', raw_text.strip())

    doc = Document()

    answer_map = {
        "A": "1",
        "B": "2",
        "C": "3",
        "D": "4"
    }

    total_questions = 0

    for block in blocks:

        if not block.strip():
            continue

        lines = [x.strip() for x in block.split("\n") if x.strip()]

        question_lines = []
        options = []
        solution_lines = []
        answer = ""

        after_options = False

        for line in lines:

            # 1. Parse Answer Lines (e.g., "Answer: (b) The exceptionally high...")
            if line.lower().startswith("answer"):
                # Extract just the option letter prefix cleanly (handles 'b', '(b)', 'b.', etc.)
                ans_match = re.search(r'answer\s*:\s*\(?([a-dA-D])[\.\)]?', line, re.IGNORECASE)
                if ans_match:
                    answer = ans_match.group(1).upper()
                    # Everything remaining on this line is part of the solution explanation
                    explanation_part = line[ans_match.end():].strip()
                    if explanation_part:
                        solution_lines.append(explanation_part)
                else:
                    # Fallback string split if the regex pattern differs
                    answer_text = line.split(":", 1)[-1].strip()
                    if len(answer_text) == 1:
                        answer = answer_text.upper()
                    else:
                        solution_lines.append(answer_text)
                after_options = True

            # 2. Parse Option lines (Handles: (a), a., a), (A), A., A))
            elif re.match(r'^\(?[A-Da-d][\.\)]', line):
                option_text = re.sub(r'^\(?[A-Da-d][\.\)]\s*', '', line)
                options.append(option_text)
                after_options = True

            # 3. Everything after options becomes solution text
            elif after_options:
                solution_lines.append(line)

            # 4. Question text accumulation
            else:
                question_lines.append(line)

        # Join question components
        question = "\n".join(question_lines)

        # Remove Q1. prefix pattern
        question = re.sub(r'^Q\d+\.\s*', '', question)

        # Remove bracket prefix metadata if present
        question = re.sub(r'^\([^)]*\)\s*', '', question)

        solution = "\n".join(solution_lines).strip()

        # Numeric translation mapping
        answer_numeric = answer_map.get(answer, answer)

        # Create table configuration structure
        table = doc.add_table(rows=0, cols=2)
        table.style = "Table Grid"

        # Column scaling variables
        table.columns[0].width = Inches(1.3)
        table.columns[1].width = Inches(5.8)

        # Table row compilation utility 
        def add_row(label, value):
            row = table.add_row().cells
            row[0].text = label
            row[1].text = value

            row[0].width = Inches(1.3)
            row[1].width = Inches(5.8)

        # Populate structured output rows
        add_row("Question", question)
        add_row("Type", "multiple_choice")

        for option in options:
            add_row("Option", option)

        add_row("Answer", answer_numeric)
        add_row("Solution", solution)
        add_row("Positive Marks", "2")
        add_row("Negative Marks", "0.5")

        doc.add_paragraph()
        total_questions += 1

    buffer = BytesIO()
    doc.save(buffer)

    st.success(f"{total_questions} questions detected.")

    st.download_button(
        "📥 Download Word",
        data=buffer.getvalue(),
        file_name="formatted_mcqs.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )