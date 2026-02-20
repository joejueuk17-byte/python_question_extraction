import os
import requests
import time
import re
from io import BytesIO
from bs4 import BeautifulSoup, NavigableString
from docx import Document
from docx.shared import Inches
from PIL import Image

# Use a global session to maintain cookies/connection across all image downloads
IMAGE_SESSION = requests.Session()
IMAGE_SESSION.headers.update({
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/121.0.0.0 Safari/537.36',
    'Referer': 'https://www.examtopics.com/'
})

def get_image_data(img_tag):
    """Downloads and converts image to PNG for Word compatibility."""
    # Check for all possible ExamTopics image attributes (lazy-loading support)
    img_url = img_tag.get('data-src') or img_tag.get('data-original') or img_tag.get('src')
    
    if not img_url or "placeholder" in img_url:
        return None

    if img_url.startswith('/'):
        img_url = "https://www.examtopics.com" + img_url
    elif not img_url.startswith('http'):
        img_url = "https://www.examtopics.com/" + img_url

    try:
        # HUMAN-LIKE DELAY: Crucial to prevent Cloudflare from blocking subsequent images
        time.sleep(2.0) 
        
        response = IMAGE_SESSION.get(img_url, timeout=15)
        if response.status_code == 200:
            img_bytes = BytesIO(response.content)
            with Image.open(img_bytes) as img:
                output = BytesIO()
                # Ensure it's PNG for Word and handle transparency (RGBA to RGB)
                if img.mode in ("RGBA", "P"):
                    img = img.convert("RGBA")
                    background = Image.new("RGB", img.size, (255, 255, 255))
                    background.paste(img, mask=img.split()[3])
                    img = background
                else:
                    img = img.convert("RGB")
                
                img.save(output, format="PNG")
                output.seek(0)
                return output
    except Exception as e:
        print(f"   [Error] Could not process image {img_url}: {e}")
    return None

def clean_text(text):
    """Removes 'exam-view' patterns and collapses whitespace/newlines."""
    if not text: return ""
    # Enhancement: Ignore "exam-view" + any following numbers
    text = re.sub(r'exam-view\s*\d*', '', text, flags=re.IGNORECASE)
    # Collapse all tabs/newlines into one line
    text = " ".join(text.split())
    return text.strip()

def process_container(container, doc, skip_elements=None):
    """Recursively walks through HTML to maintain exact sequence."""
    if skip_elements is None:
        skip_elements = []

    for child in container.children:
        # Ignore raw whitespace strings
        if isinstance(child, NavigableString):
            text = clean_text(child)
            if text:
                doc.add_paragraph(text)
            continue

        # Skip specific elements (like the explanation div during the body scan)
        if child in skip_elements:
            continue

        classes = child.get('class', [])
        
        # Skip 'exam-view' metadata items
        if any('exam-view' in c for c in classes):
            continue

        # 1. Handle Images (in current order)
        if child.name == 'img':
            data = get_image_data(child)
            if data:
                doc.add_picture(data, width=Inches(5.4))
        
        # 2. Handle Options (Ensures alphabet + text + votes on one line)
        elif 'multi-choice-item' in classes:
            line = clean_text(child.get_text())
            if line:
                doc.add_paragraph(line, style='List Bullet')
        
        # 3. Handle Nested Containers
        elif child.name in ['p', 'div', 'span', 'ul']:
            # If the container has an image or options inside, dive deeper
            if child.find('img') or child.find(class_='multi-choice-item'):
                process_container(child, doc, skip_elements)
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
    doc.add_heading('AZ-305 Exam Study Guide', 0)

    # Find the main question cards
    questions = soup.find_all('div', class_='exam-question-card')

    for q in questions:
        # 1. HEADER: Question and Topic on the same line
        header = q.find('div', class_='card-header')
        if header:
            bits = header.find_all('span', class_='question-title-bits')
            title = " - ".join([clean_text(b.get_text()) for b in bits]) if bits else clean_text(header.get_text())
        else:
            title = "Question"
        
        print(f"\nProcessing {title}...")
        doc.add_heading(title, level=1)

        # 2. PRE-IDENTIFY EXPLANATION: To avoid double-printing
        answer_div = q.find('div', class_='question-answer-description') or \
                     q.find('span', class_='answer-description')

        # 3. BODY SCAN: Process everything in card-body, skipping the answer_div specifically
        body = q.find('div', class_='card-body')
        if body:
            # We pass the actual 'answer_div' object to be skipped during this pass
            process_container(body, doc, skip_elements=[answer_div])

        # 4. ANSWER LETTER
        correct_span = q.find('span', class_='correct-answer')
        if correct_span:
            p = doc.add_paragraph()
            p.add_run(f"Correct Answer: {clean_text(correct_answer_letter.get_text()) if 'correct_answer_letter' in locals() else clean_text(correct_span.get_text())}").bold = True

        # 5. DEDICATED EXPLANATION SCAN: Process the answer_div exclusively
        if answer_div:
            # Only add the header if there is content inside
            if clean_text(answer_div.get_text()) or answer_div.find('img'):
                doc.add_paragraph("Explanation:", style='Intense Quote')
                process_container(answer_div, doc)

        doc.add_page_break()

    doc.save(docx_output)
    print(f"\nSuccess! Word document '{docx_output}' has been generated.")

if __name__ == "__main__":
    extract_to_word()