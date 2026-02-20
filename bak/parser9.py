import os
import requests
import time
from io import BytesIO
from bs4 import BeautifulSoup
from docx import Document
from docx.shared import Inches

def get_image_data(img_tag):
    """Checks for lazy-loading attributes and handles the download."""
    # Check multiple possible attributes for the real URL
    img_url = img_tag.get('data-src') or img_tag.get('data-original') or img_tag.get('src')
    
    if not img_url or "placeholder" in img_url:
        return None

    # Fix relative paths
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
        # Wait 1-2 seconds between images to avoid Cloudflare bot-detection
        time.sleep(1.5) 
        
        response = requests.get(img_url, headers=headers, timeout=15)
        if response.status_code == 200:
            return BytesIO(response.content)
        else:
            print(f"   [Failed] {img_url} - Code: {response.status_code}")
    except Exception as e:
        print(f"   [Error] Could not download {img_url}: {e}")
    return None

def extract_to_word():
    html_input = input("Enter input HTML filename: ")
    docx_output = input("Enter output Word filename: ")

    with open(html_input, 'r', encoding='utf-8') as f:
        soup = BeautifulSoup(f, 'html.parser')

    doc = Document()
    doc.add_heading('AZ-305 Exam Questions', 0)

    # Find the main question containers
    questions = soup.find_all('div', class_='exam-question-card')

    for q in questions:
        header = q.find('div', class_='card-header')
        title = " ".join(header.get_text().split()) if header else "Question"
        print(f"\nExtracing {title}...")
        doc.add_heading(title, level=1)

        # 1. Search the WHOLE card body for ANY image
        # This fixes the issue of missing images nested in different spots
        body = q.find('div', class_='card-body')
        if body:
            # Find every single <img> tag inside this specific question
            all_imgs = body.find_all('img')
            print(f"   Found {len(all_imgs)} image tags in this question.")
            
            for img in all_imgs:
                data = get_image_data(img)
                if data:
                    try:
                        doc.add_picture(data, width=Inches(5.5))
                        print(f"   [Success] Image added.")
                    except:
                        print(f"   [Warning] Word couldn't read the image format.")

            # 2. Add the question text (cleaner extraction)
            text_p = body.find('p', class_='card-text')
            if text_p:
                doc.add_paragraph(text_p.get_text(strip=True))

        # 3. Handle Options
        options = q.find_all('li', class_='multi-choice-item')
        for opt in options:
            doc.add_paragraph(opt.get_text(strip=True), style='List Bullet')

        doc.add_page_break()

    doc.save(docx_output)
    print(f"\nDone! Saved to {docx_output}")

if __name__ == "__main__":
    extract_to_word()