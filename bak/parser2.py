import os
from bs4 import BeautifulSoup
from docx import Document

def extract_to_word(html_file, output_docx):
    if not os.path.exists(html_file):
        print(f"Error: {html_file} not found.")
        return

    with open(html_file, 'r', encoding='utf-8') as f:
        soup = BeautifulSoup(f, 'html.parser')

    doc = Document()
    doc.add_heading('AZ-305 Exam Questions', 0)

    # 1. Try to find the main question containers
    # We look for common ExamTopics classes
    questions = soup.find_all('div', class_=['question-body', 'exam-question-card', 'card-body'])
    
    if not questions:
        print("Could not find questions using standard classes. Trying fallback...")
        # Fallback: Find any div that looks like it contains a question
        questions = soup.find_all('div', class_='card')

    found_count = 0

    for q in questions:
        # Identify if this is actually a question block
        # Usually contains a question number like "Question #1"
        header = q.find(['div', 'span', 'strong'], class_='question-title-bits')
        q_text_div = q.find('p', class_='card-text') or q.find('div', class_='question-content')
        
        if not q_text_div:
            continue

        found_count += 1
        
        # Add Header (Question #)
        title = header.get_text(strip=True) if header else f"Question {found_count}"
        doc.add_heading(title, level=1)

        # Add Question Content
        doc.add_paragraph(q_text_div.get_text(strip=True))

        # 2. Extract Options
        options = q.find_all('li', class_='multi-choice-item')
        for opt in options:
            # Clean up letters like "A. " from the start if they exist
            doc.add_paragraph(opt.get_text(strip=True), style='List Bullet')

        # 3. Extract Correct Answer (Visible if 'Reveal Solution' was clicked)
        answer_area = q.find('span', class_='correct-answer')
        if answer_area:
            p = doc.add_paragraph()
            run = p.add_run(f"Correct Answer: {answer_area.get_text(strip=True)}")
            run.bold = True

        # 4. Extract Explanation/Discussion if available
        notes = q.find('span', class_='answer-description')
        if notes:
            doc.add_paragraph("Explanation:", style='Intense Quote')
            doc.add_paragraph(notes.get_text(strip=True))

        doc.add_page_break()

    if found_count == 0:
        print("Still no questions found. Please check if you saved the 'Webpage, Complete' version.")
    else:
        doc.save(output_docx)
        print(f"Success! Extracted {found_count} questions to {output_docx}")

# EXECUTION
extract_to_word('page2.html', 'AZ305_Fixed.docx')