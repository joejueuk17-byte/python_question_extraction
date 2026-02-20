import os
import requests
import base64
from io import BytesIO
from bs4 import BeautifulSoup
from docx import Document
from docx.shared import Inches

def get_image_data(img_url, html_dir):
    """Handles Base64, Local Files, and Remote URLs with extra validation."""
    try:
        # CASE 1: Base64 Data
        if img_url.startswith('data:image'):
            header, encoded = img_url.split(",", 1)
            img_data = base64.b64decode(encoded)
            if len(img_data) > 0:
                return BytesIO(img_data)
            return None

        # CASE 2: Remote URL
        if img_url.startswith('/'):
            img_url = "https://www.examtopics.com" + img_url
        elif not img_url.startswith('http'):
            img_url = "https://www.examtopics.com/" + img_url

        headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
            'Referer': 'https://www.examtopics.com/'
        }
        
        r = requests.get(img_url, headers=headers, timeout=10)
        # Verify we actually got an image and not an error page
        if r.status_code == 200 and 'image' in r.headers.get('Content-Type', ''):
            if len(r.content) > 0:
                return BytesIO(r.content)
            
        print(f"   [Skip] URL did not return a valid image: {img_url} (Status: {r.status_code})")
    except Exception as e:
        print(f"   [Error] get_image_data failed for {img_url}: {e}")
    
    return None

def extract_to_word():
    html_input = input("Enter input HTML filename (e.g., page2.html): ")
    docx_output = input("Enter output Word filename (e.g., AZ305_Results.docx): ")

    if not os.path.exists(html_input):
        print("File not found.")
        return

    html_dir = os.path.dirname(os.path.abspath(html_input))

    with open(html_input, 'r', encoding='utf-8') as f:
        soup = BeautifulSoup(f, 'html.parser')

    doc = Document()
    doc.add_heading('AZ-305 Exam Questions', 0)

    # Use the specific exam-question-card to prevent duplicates
    questions = soup.find_all('div', class_='exam-question-card')

    for q in questions:
        header_div = q.find('div', class_='card-header')
        title_text = " ".join(header_div.get_text().split()) if header_div else "Question"
        print(f"\nProcessing {title_text}...")
        doc.add_heading(title_text, level=1)

        q_body = q.find('div', class_='card-body')
        if not q_body: continue

        # 1. Extract Question Text and Images in order
        for child in q_body.find_all(['p', 'img', 'div'], recursive=False):
            if child.name == 'p':
                doc.add_paragraph(child.get_text(strip=True))
            
            # Look for images inside the body or nested in divs
            target_imgs = child.find_all('img') if child.name != 'img' else [child]
            for im in target_imgs:
                src = im.get('src')
                if src:
                    data = get_image_data(src, html_dir)
                    if data:
                        try:
                            doc.add_picture(data, width=Inches(5.4))
                        except Exception as e:
                            print(f"   [Warning] Could not insert image into Word: {e}")

        # 2. Options
        options = q_body.find_all('li', class_='multi-choice-item')
        for opt in options:
            doc.add_paragraph(opt.get_text(strip=True), style='List Bullet')

        # 3. Answer and Explanation
        answer_area = q.find('div', class_='question-answer-description') or q.find('span', class_='answer-description')
        correct_span = q.find('span', class_='correct-answer')
        
        if correct_span:
            p = doc.add_paragraph()
            p.add_run(f"Correct Answer: {correct_span.get_text(strip=True)}").bold = True

        if answer_area:
            doc.add_paragraph("Explanation:", style='Intense Quote')
            doc.add_paragraph(answer_area.get_text(strip=True))
            
            for exp_img in answer_area.find_all('img'):
                src = exp_img.get('src')
                if src:
                    data = get_image_data(src, html_dir)
                    if data:
                        try:
                            doc.add_picture(data, width=Inches(4.5))
                        except:
                            pass

        doc.add_page_break()

    doc.save(docx_output)
    print(f"\nFinished! saved to {docx_output}")

if __name__ == "__main__":
    extract_to_word()