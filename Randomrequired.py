import random
from openpyxl import load_workbook
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT

# === Input file ===
input_file = "questionpaper.xlsx"
input_wb = load_workbook(input_file)
input_ws = input_wb.active

# === Read questions from Excel ===
questions = []
for row in input_ws.iter_rows(min_row=2, values_only=True):
    if row and len(row) >= 8:
        question = row[0]
        options = row[1:6]  # Assuming 4 options (A–D)
        correct_answer = row[6]
        marks = row[7]
        if question and all(options) and correct_answer and marks:
            questions.append((question, options, correct_answer, marks))

if not questions:
    print("No valid questions found in Excel!")
    exit()

# === Shuffle questions once ===
random.shuffle(questions)

# === User input for number of papers and questions per paper ===
num_papers = int(input("Enter how many question papers to generate: "))
que_per_paper = int(input("Enter number of questions per paper: "))

# === Calculate total available questions ===
total_questions = len(questions)
print(f"Total questions available: {total_questions}")

# === Repeat questions only after using all ===
used_index = 0

for paper_index in range(num_papers):
    # If we reach the end, reshuffle and start over
    if used_index + que_per_paper > total_questions:
        random.shuffle(questions)
        used_index = 0

    # Take a unique chunk
    que_chunk = questions[used_index:used_index + que_per_paper]
    used_index += que_per_paper

    # === Create Question Paper ===
    doc = Document()
    section = doc.sections[0]

    title = doc.add_heading(f"Test Paper {paper_index + 1} (MCQ)", level=1)
    title.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

    instr = doc.add_paragraph(
        "Choose the correct option for each question. Write the option (A/B/C/D) in the space provided."
    )
    instr.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    instr.runs[0].italic = True

    style = doc.styles['Normal']
    style.font.size = Pt(12)

    for i, (q_text, options, correct_answer, marks) in enumerate(que_chunk, start=1):
        doc.add_paragraph(f"{i}. {q_text}")
        doc.add_paragraph(f"A. {options[0]}")
        doc.add_paragraph(f"B. {options[1]}")
        doc.add_paragraph(f"C. {options[2]}")
        doc.add_paragraph(f"D. {options[3]}")
        doc.add_paragraph("Answer: __________\n")

    output_file = f"Test_Paper_{paper_index + 1}.docx"
    doc.save(output_file)

    # === Create Answer Key ===
    doc_key = Document()
    key_title = doc_key.add_heading(f"Answer Key - Paper {paper_index + 1}", level=1)
    key_title.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

    table = doc_key.add_table(rows=1, cols=2)
    table.style = 'Table Grid'
    hdr_cells = table.rows[0].cells
    hdr_cells[0].text = 'Number'
    hdr_cells[1].text = 'Answer'

    for i, (q_text, options, correct_answer, marks) in enumerate(que_chunk, start=1):
        row_cells = table.add_row().cells
        row_cells[0].text = str(i)
        row_cells[1].text = correct_answer

    answer_file = f"Answer_Key_{paper_index + 1}.docx"
    doc_key.save(answer_file)

    print(f"✅ Generated: {output_file}")
    print(f"✅ Generated: {answer_file}")

print("\n🎯 All requested papers have been generated successfully!")
