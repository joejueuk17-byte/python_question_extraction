import os
import requests
import base64
from io import BytesIO
from bs4 import BeautifulSoup
from docx import Document
from docx.shared import Inches

def download_image(img_url):
    """Helper to download image with proper headers to avoid being blocked."""
    # Add domain if it's a relative path
    if img_url.startswith('/'):
        img_url = "https://www.examtopics.com" + img_url
    elif not img_url.startswith('http'):
        img_url = "https://www.examtopics.com/" + img_url

    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36'
    }
    
    try:
        response = requests.get(img_url, headers=headers, timeout=15)
        if response.status_code == 200:
            return BytesIO(response.content)
    except Exception as e:
        print(f"   [Error] Failed to download {img_url}: {e}")
    return None

def extract_to_word():
    # 1. User Input
    html_input = input("Enter the input HTML filename (e.g., page2.html): ")
    docx_output = input("Enter the output Word filename (e.g., AZ305_Results.docx): ")

    if not os.path.exists(html_input):
        print(f"Error: {html_input} not found.")
        return

    with open(html_input, 'r', encoding='utf-8') as f:
        soup = BeautifulSoup(f, 'html.parser')

    doc = Document()
    doc.add_heading('AZ-305 Exam Questions', 0)

    # 2. Target the unique question cards
    questions = soup.find_all('div', class_='exam-question-card')
    
    if not questions:
        print("No questions found. Trying fallback selector...")
        questions = soup.select('div.card.exam-question-card')

    found_count = 0

    for q in questions:
        # 3. Extract Question Title (Blue header)
        header_div = q.find('div', class_='card-header')
        if header_div:
            title_text = " ".join(header_div.get_text().split())
        else:
            title_text = f"Question {found_count + 1}"

        doc.add_heading(title_text, level=1)
        found_count += 1
        print(f"Processing {title_text}...")

        # 4. Process the Card Body (Question + Images + Options)
        q_body = q.find('div', class_='card-body')
        if q_body:
            # We iterate through children to maintain order of text and images
            for element in q_body.find_all(['p', 'img', 'ul', 'div'], recursive=False):
                
                # Handle Text Paragraphs
                if element.name == 'p' and 'card-text' in element.get('class', []):
                    doc.add_paragraph(element.get_text(strip=True))
                
                # Handle Images in Question Section
                elif element.name == 'img':
                    img_data = download_image(element.get('src'))
                    if img_data:
                        doc.add_picture(img_data, width=Inches(5.5))

                # Handle Options (List)
                elif element.name == 'ul' or element.find('li', class_='multi-choice-item'):
                    options = element.find_all('li', class_='multi-choice-item')
                    for opt in options:
                        doc.add_paragraph(opt.get_text(strip=True), style='List Bullet')

        # 5. Extract Answer & Explanation (Including images inside them)
        answer_area = q.find('div', class_='question-answer-description') or q.find('span', class_='answer-description')
        
        # Check for the correct answer letter (e.g., "A")
        correct_span = q.find('span', class_='correct-answer')
        if correct_span:
            p = doc.add_paragraph()
            run = p.add_run(f"Correct Answer: {correct_span.get_text(strip=True)}")
            run.bold = True

        if answer_area:
            doc.add_paragraph("Explanation:", style='Intense Quote')
            
            # Extract text from explanation
            doc.add_paragraph(answer_area.get_text(strip=True))
            
            # Extract any images inside the explanation area
            exp_images = answer_area.find_all('img')
            for exp_img in exp_images:
                img_data = download_image(exp_img.get('src'))
                if img_data:
                    doc.add_picture(img_data, width=Inches(5.5))

        doc.add_page_break()

    if found_count == 0:
        print("Still no questions found. Please check your HTML file content.")
    else:
        doc.save(docx_output)
        print(f"\nSuccess! Extracted {found_count} unique questions into '{docx_output}'")

if __name__ == "__main__":
    extract_to_word()