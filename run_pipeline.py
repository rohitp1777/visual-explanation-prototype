import os
import pdfplumber
import nltk
from nltk.tokenize import sent_tokenize
from pptx import Presentation

nltk.download('punkt')

def extract_pdf_text(pdf_path):
    text = ""
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            page_text = page.extract_text()
            if page_text:
                text += page_text + "\n"
    return text

def extract_key_points(text, max_points=6):
    sentences = sent_tokenize(text)
    unique_points = []

    for sentence in sentences:
        sentence = sentence.strip()

        if len(sentence) < 40:
            continue

        if sentence not in unique_points:
            unique_points.append(sentence)

        if len(unique_points) == max_points:
            break

    return unique_points

def create_slides(points, output_file):
    prs = Presentation()
    for point in points:
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = point[:50]
        slide.placeholders[1].text = point
    prs.save(output_file)

def main():
    text = extract_pdf_text("sample.pdf")
    points = extract_key_points(text)
    os.makedirs("output", exist_ok=True)
    create_slides(points, "output/slides.pptx")
    print("Slides created successfully!")

if __name__ == "__main__":
    main()
