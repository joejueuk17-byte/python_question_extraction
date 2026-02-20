import os
import requests
import base64
from io import BytesIO
from bs4 import BeautifulSoup
from docx import Document
from docx.shared import Inches

def extract_to_word():
    # 1. Ask user for filenames
    html_input = input("Enter the input HTML filename (e.g., page2.html): ")
    docx_output = input("Enter the output Word filename (e.g., AZ305_Results.docx): ")

    if not os.path.exists(html_input):
        print(f"Error: {html_input} not found.")
        return

    with open(html_input, 'r', encoding='utf-8') as f:
        soup = BeautifulSoup(f, 'html.parser')

    doc = Document()
    doc.add_heading('AZ-305 Exam Questions', 0)

    # 2. Target the unique question cards to prevent duplicates
    # This selector finds the outermost container for each question
    questions = soup.find_all('div', class_='exam-question-card')
    
    if not questions:
        # Fallback if the site layout is slightly different
        questions = soup.select('div.card.exam-question-card')

    found_count = 0

    for q in questions:
        # 3. Get the Question Number from the specific header class
        header_div = q.find('div', class_='card-header')
        if header_div:
            # Cleans up the text (removes extra spaces/newlines)
            title_text = " ".join(header_div.get_text().split())
        else:
            title_text = f"Question {found_count + 1}"

        doc.add_heading(title_text, level=1)
        found_count += 1

        # 4. Extract Question Body
        q_body = q.find('div', class_='card-body')
        if not q_body:
            continue

        # Extract specific question text
        q_text_p = q_body.find('p', class_='card-text')
        if q_text_p:
            doc.add_paragraph(q_text_p.get_text(strip=True))

        # 5. HANDLE IMAGES (Requirement 2)
        images = q_body.find_all('img')
        for img in images:
            img_url = img.get('src')
            if not img_url:
                continue
            
            try:
                # Handle Base64 encoded images (common in saved HTML)
                if img_url.startswith('data:image'):
                    header, encoded = img_url.split(",", 1)
                    img_data = base64.b64decode(encoded)
                    image_stream = BytesIO(img_data)
                    doc.add_picture(image_stream, width=Inches(5.5))
                
                # Handle standard URLs
                else:
                    # Fix relative URLs if necessary
                    if img_url.startswith('/'):
                        img_url = "https://www.examtopics.com" + img_url
                    
                    response = requests.get(img_url, timeout=10)
                    if response.status_code == 200:
                        image_stream = BytesIO(response.content)
                        doc.add_picture(image_stream, width=Inches(5.5))
            except Exception as e:
                doc.add_paragraph(f"[Image could not be loaded: {img_url}]")
                print(f"Could not download image in {title_text}: {e}")

        # 6. Extract Options
        options = q_body.find_all('li', class_='multi-choice-item')
        for opt in options:
            doc.add_paragraph(opt.get_text(strip=True), style='List Bullet')

        # 7. Extract Correct Answer
        answer_span = q_body.find('span', class_='correct-answer')
        if answer_span:
            p = doc.add_paragraph()
            run = p.add_run(f"Correct Answer: {answer_span.get_text(strip=True)}")
            run.bold = True

        # 8. Extract Explanation
        explanation = q_body.find('span', class_='answer-description')
        if explanation:
            doc.add_paragraph("Explanation:", style='Intense Quote')
            doc.add_paragraph(explanation.get_text(strip=True))

        doc.add_page_break()

    if found_count == 0:
        print("No questions found. Try saving the HTML again using 'Inspect -> Copy OuterHTML' on the main container.")
    else:
        doc.save(docx_output)
        print(f"Success! Extracted {found_count} unique questions into {docx_output}")

if __name__ == "__main__":
    extract_to_word()