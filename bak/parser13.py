import os
import requests
import time
import re
from io import BytesIO
from bs4 import BeautifulSoup, NavigableString
from docx import Document
from docx.shared import Inches
from PIL import Image

def get_image_data(img_tag):
    """Downloads and converts image to PNG for Word compatibility."""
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
        time.sleep(1.2) 
        response = requests.get(img_url, headers=headers, timeout=15)
        if response.status_code == 200:
            img_bytes = BytesIO(response.content)
            with Image.open(img_bytes) as img:
                output = BytesIO()
                img.convert("RGB").save(output, format="PNG")
                output.seek(0)
                return output
    except Exception as e:
        print(f"   [Error] Could not process image {img_url}: {e}")
    return None

def clean_text(text):
    """Removes 'exam-view' patterns and collapses extra whitespace/newlines into a single line."""
    if not text:
        return ""
    # Requirement: ignore "exam-view" + numbers
    text = re.sub(r'exam-view\s*\d*', '', text, flags=re.IGNORECASE)
    # Collapse all newlines and multiple spaces into a single space
    text = " ".join(text.split())
    return text.strip()

def process_container(container, doc, is_option_list=False):
    """Iterates through a container's children to maintain exact sequence."""
    for child in container.children:
        if isinstance(child, NavigableString):
            text = clean_text(child)
            if text and not is_option_list: # Options are handled specifically below
                doc.add_paragraph(text)
            continue

        # Skip exam-view metadata elements
        if child.get('class') and any('exam-view' in c for c in child.get('class')):
            continue

        if child.name == 'img':
            data = get_image_data(child)
            if data:
                doc.add_picture(data, width=Inches(5.5))
        
        # Requirement 2: Handle Options (Alphabet + Detail + Most Voted on one line)
        elif 'multi-choice-container' in child.get('class', []) or child.name == 'ul':
            options = child.find_all('li', class_='multi-choice-item')
            for opt in options:
                # Combining everything inside the <li> into one clean line
                opt_line = clean_text(opt.get_text())
                if opt_line:
                    doc.add_paragraph(opt_line, style='List Bullet')
        
        elif child.name in ['p', 'div', 'span']:
            # Check if this is a single option item not in a list
            if 'multi-choice-item' in child.get('class', []):
                opt_line = clean_text(child.get_text())
                if opt_line:
                    doc.add_paragraph(opt_line, style='List Bullet')
            elif child.find('img'):
                process_container(child, doc)
            else:
                text = clean_text(child.get_text())
                if text:
                    doc.add_paragraph(text)

def extract_to_word():
    html_input = input("Enter input HTML filename (e.g., page1.html): ")
    docx_output = input("Enter output Word filename: ")

    if not os.path.exists(html_input):
        print(f"Error: {html_input} not found.")
        return

    with open(html_input, 'r', encoding='utf-8') as f:
        soup = BeautifulSoup(f, 'html.parser')

    doc = Document()
    doc.add_heading('AZ-305 Exam Questions', 0)

    questions = soup.find_all('div', class_='exam-question-card')

    for q in questions:
        # Requirement 1: Topic and Question on the same line
        header = q.find('div', class_='card-header')
        if header:
            # Find all parts (e.g., "Question #2" and "Topic 1")
            title_bits = header.find_all('span', class_='question-title-bits')
            if title_bits:
                title_text = " - ".join([clean_text(b.get_text()) for b in title_bits])
            else:
                title_text = clean_text(header.get_text())
        else:
            title_text = "Question"
            
        print(f"\nProcessing {title_text}...")
        doc.add_heading(title_text, level=1)

        # 2. Card Body
        body = q.find('div', class_='card-body')
        if body:
            process_container(body, doc)

        # 3. Correct Answer & Explanation
        answer_div = q.find('div', class_='question-answer-description') or \
                     q.find('span', class_='answer-description')
        
        correct_answer_letter = q.find('span', class_='correct-answer')

        if correct_answer_letter:
            p = doc.add_paragraph()
            ans_letter = clean_text(correct_answer_letter.get_text())
            p.add_run(f"Correct Answer: {ans_letter}").bold = True

        if answer_div:
            doc.add_paragraph("Explanation:", style='Intense Quote')
            process_container(answer_div, doc)

        doc.add_page_break()

    doc.save(docx_output)
    print(f"\nSuccess! Processed {len(questions)} questions into '{docx_output}'.")

if __name__ == "__main__":
    extract_to_word()