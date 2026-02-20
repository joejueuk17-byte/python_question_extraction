import os
import requests
import base64
import re
from io import BytesIO
from bs4 import BeautifulSoup
from docx import Document
from docx.shared import Inches

def get_image_data(img_url, html_dir):
    """Handles Base64, Local Files, and Remote URLs."""
    
    # CASE 1: Base64 Data
    if img_url.startswith('data:image'):
        try:
            print(f"   [Processing] Base64 image found.")
            header, encoded = img_url.split(",", 1)
            return BytesIO(base64.b64decode(encoded))
        except:
            return None

    # CASE 2: Local File (If you saved as 'Webpage, Complete')
    # Browsers often change src to "filename_files/image.png"
    local_path = os.path.join(html_dir, img_url.replace('/', os.sep))
    if os.path.exists(local_path) and os.path.isfile(local_path):
        print(f"   [Processing] Local image found: {local_path}")
        with open(local_path, 'rb') as f:
            return BytesIO(f.read())

    # CASE 3: Remote URL
    if img_url.startswith('/'):
        img_url = "https://www.examtopics.com" + img_url
    elif not img_url.startswith('http'):
        img_url = "https://www.examtopics.com/" + img_url

    print(f"   [Downloading] {img_url}")
    
    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
        'Referer': 'https://www.examtopics.com/',
        'Accept': 'image/avif,image/webp,image/apng,image/svg+xml,image/*,*/*;q=0.8'
    }
    
    try:
        r = requests.get(img_url, headers=headers, timeout=10)
        if r.status_code == 200:
            return BytesIO(r.content)
        else:
            print(f"   [Failed] Status Code: {r.status_code}")
    except Exception as e:
        print(f"   [Error] Connection error: {e}")
    
    return None

def extract_to_word():
    html_input = input("Enter the input HTML filename (e.g., page2.html): ")
    docx_output = input("Enter the output Word filename (e.g., AZ305_Results.docx): ")

    if not os.path.exists(html_input):
        print("File not found.")
        return

    # Get the directory of the HTML file to look for local images
    html_dir = os.path.dirname(os.path.abspath(html_input))

    with open(html_input, 'r', encoding='utf-8') as f:
        soup = BeautifulSoup(f, 'html.parser')

    doc = Document()
    doc.add_heading('AZ-305 Exam Questions', 0)

    questions = soup.find_all('div', class_='exam-question-card')

    for q in questions:
        header_div = q.find('div', class_='card-header')
        title_text = " ".join(header_div.get_text().split()) if header_div else "Question"
        print(f"\n--- {title_text} ---")
        doc.add_heading(title_text, level=1)

        q_body = q.find('div', class_='card-body')
        if not q_body: continue

        # 1. Question Text & Images
        # We find all children to preserve order
        for child in q_body.find_all(['p', 'img', 'div'], recursive=False):
            if child.name == 'p':
                doc.add_paragraph(child.get_text(strip=True))
            
            # This catches images directly in the body
            if child.name == 'img' or child.find('img'):
                target_imgs = [child] if child.name == 'img' else child.find_all('img')
                for im in target_imgs:
                    data = get_image_data(im.get('src'), html_dir)
                    if data:
                        doc.add_picture(data, width=Inches(5.5))

        # 2. Options
        options = q_body.find_all('li', class_='multi-choice-item')
        for opt in options:
            doc.add_paragraph(opt.get_text(strip=True), style='List Bullet')

        # 3. Answer and Explanation Images
        answer_area = q.find('div', class_='question-answer-description') or q.find('span', class_='answer-description')
        
        correct_span = q.find('span', class_='correct-answer')
        if correct_span:
            p = doc.add_paragraph()
            p.add_run(f"Correct Answer: {correct_span.get_text(strip=True)}").bold = True

        if answer_area:
            doc.add_paragraph("Explanation:", style='Intense Quote')
            doc.add_paragraph(answer_area.get_text(strip=True))
            
            # Find images inside the explanation
            for exp_img in answer_area.find_all('img'):
                data = get_image_data(exp_img.get('src'), html_dir)
                if data:
                    doc.add_picture(data, width=Inches(5))

        doc.add_page_break()

    doc.save(docx_output)
    print(f"\nProcess Complete. Check '{docx_output}'")

if __name__ == "__main__":
    extract_to_word()