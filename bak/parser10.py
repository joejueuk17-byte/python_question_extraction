import os
import requests
import time
from io import BytesIO
from bs4 import BeautifulSoup
from docx import Document
from docx.shared import Inches
from PIL import Image  # Added for image verification

def get_image_data(img_tag):
    # 1. Handle Lazy Loading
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
        'Accept': 'image/avif,image/webp,image/apng,image/svg+xml,image/*,*/*;q=0.8',
    }

    try:
        # HUMAN DELAY: Very important to avoid Cloudflare blocking the 2nd image
        time.sleep(2) 
        
        response = requests.get(img_url, headers=headers, timeout=15)
        
        if response.status_code == 200:
            # --- THE FIX: VERIFY IMAGE CONTENT ---
            img_bytes = BytesIO(response.content)
            try:
                # Open with Pillow to check if it's a real image
                with Image.open(img_bytes) as img:
                    # Convert to RGB/PNG format to ensure Word compatibility
                    # This fixes WebP or corrupted format issues
                    output = BytesIO()
                    img.convert("RGB").save(output, format="PNG")
                    output.seek(0)
                    return output
            except Exception as e:
                print(f"   [Error] Downloaded data is not a valid image (likely a 403 error page).")
                return None
        else:
            print(f"   [Failed] {img_url} - Status: {response.status_code}")
    except Exception as e:
        print(f"   [Error] Connection failed: {e}")
    return None

def extract_to_word():
    html_input = input("Enter input HTML filename: ")
    docx_output = input("Enter output Word filename: ")

    if not os.path.exists(html_input):
        print("File not found.")
        return

    with open(html_input, 'r', encoding='utf-8') as f:
        soup = BeautifulSoup(f, 'html.parser')

    doc = Document()
    doc.add_heading('AZ-305 Exam Questions', 0)

    questions = soup.find_all('div', class_='exam-question-card')

    for q in questions:
        header = q.find('div', class_='card-header')
        title = " ".join(header.get_text().split()) if header else "Question"
        print(f"\nProcessing {title}...")
        doc.add_heading(title, level=1)

        body = q.find('div', class_='card-body')
        if body:
            # Process all images in the body
            all_imgs = body.find_all('img')
            for img in all_imgs:
                data = get_image_data(img)
                if data:
                    doc.add_picture(data, width=Inches(5.5))
                    print("   [Success] Image added.")

            # Process text
            text_p = body.find('p', class_='card-text')
            if text_p:
                doc.add_paragraph(text_p.get_text(strip=True))

        # Options
        options = q.find_all('li', class_='multi-choice-item')
        for opt in options:
            doc.add_paragraph(opt.get_text(strip=True), style='List Bullet')

        # Check for images in the solution/explanation section too
        solution_area = q.find('div', class_='question-answer-description')
        if solution_area:
            for s_img in solution_area.find_all('img'):
                data = get_image_data(s_img)
                if data:
                    doc.add_picture(data, width=Inches(5.0))
                    print("   [Success] Solution image added.")

        doc.add_page_break()

    doc.save(docx_output)
    print(f"\nDone! File saved as {docx_output}")

if __name__ == "__main__":
    extract_to_word()