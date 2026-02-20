import os
import requests
import time
from io import BytesIO
from bs4 import BeautifulSoup, NavigableString
from docx import Document
from docx.shared import Inches
from PIL import Image

def get_image_data(img_tag):
    """Downloads and converts image to PNG for Word compatibility."""
    # Check for lazy-loading attributes or standard src
    img_url = img_tag.get('data-src') or img_tag.get('data-original') or img_tag.get('src')
    
    if not img_url or "placeholder" in img_url:
        return None

    if img_url.startswith('/'):
        img_url = "https://www.examtopics.com" + img_url
    elif not img_url.startswith('http'):
        img_url = "https://www.examtopics.com/" + img_url

    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/121.0.0.0 Safari/537.36',
        'Referer': 'https://www.examtopics.com/',
    }

    try:
        time.sleep(1.5) # Human-like delay to avoid 403 blocks
        response = requests.get(img_url, headers=headers, timeout=15)
        if response.status_code == 200:
            img_bytes = BytesIO(response.content)
            # Use Pillow to ensure format is valid PNG for Word
            with Image.open(img_bytes) as img:
                output = BytesIO()
                img.convert("RGB").save(output, format="PNG")
                output.seek(0)
                return output
    except Exception as e:
        print(f"   [Error] Could not process image {img_url}: {e}")
    return None

def process_container(container, doc):
    """Iterates through a container's children to maintain exact sequence."""
    for child in container.children:
        # Ignore empty strings/newlines
        if isinstance(child, NavigableString):
            text = child.strip()
            if text:
                doc.add_paragraph(text)
            continue

        # Handle Images
        if child.name == 'img':
            data = get_image_data(child)
            if data:
                doc.add_picture(data, width=Inches(5.5))
        
        # Handle Paragraphs/Divs/Spans
        elif child.name in ['p', 'div', 'span']:
            # If the child contains an image itself, process its children recursively
            if child.find('img'):
                process_container(child, doc)
            else:
                text = child.get_text(strip=True)
                if text:
                    doc.add_paragraph(text)
        
        # Handle Lists (Options)
        elif child.name == 'ul':
            for li in child.find_all('li'):
                doc.add_paragraph(li.get_text(strip=True), style='List Bullet')

def extract_to_word():
    html_input = input("Enter input HTML filename (e.g., page1.html): ")
    docx_output = input("Enter output Word filename: ")

    if not os.path.exists(html_input):
        print("File not found.")
        return

    with open(html_input, 'r', encoding='utf-8') as f:
        soup = BeautifulSoup(f, 'html.parser')

    doc = Document()
    doc.add_heading('AZ-305 Exam Questions', 0)

    # Use the specific exam-question-card to ensure we get exactly 5 questions
    questions = soup.find_all('div', class_='exam-question-card')

    for q in questions:
        # 1. Title (Blue Header)
        header = q.find('div', class_='card-header')
        title = " ".join(header.get_text().split()) if header else "Question"
        print(f"\nProcessing {title}...")
        doc.add_heading(title, level=1)

        # 2. Card Body (Question + Images + Options in correct order)
        body = q.find('div', class_='card-body')
        if body:
            process_container(body, doc)

        # 3. Correct Answer & Explanation
        # These are usually inside a hidden div that appears after clicking "Reveal Solution"
        answer_div = q.find('div', class_='question-answer-description') or \
                     q.find('span', class_='answer-description')
        
        correct_answer_letter = q.find('span', class_='correct-answer')

        if correct_answer_letter:
            p = doc.add_paragraph()
            p.add_run(f"Correct Answer: {correct_answer_letter.get_text(strip=True)}").bold = True

        if answer_div:
            doc.add_paragraph("Explanation:", style='Intense Quote')
            # The explanation itself might have text and images mixed!
            process_container(answer_div, doc)

        doc.add_page_break()

    doc.save(docx_output)
    print(f"\nSuccess! Check '{docx_output}' for the results.")

if __name__ == "__main__":
    extract_to_word()