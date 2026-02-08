import os
import cv2
import pytesseract
import numpy as np
from PIL import Image
from docx import Document
from docx.shared import Pt


IMAGE_DIR = "images_ocr"
PROCESSED_DIR = "processed_images"
OUTPUT_DIR = "output"

RAW_TEXT_PATH = os.path.join(OUTPUT_DIR, "book_raw.txt")
DOCX_PATH = os.path.join(OUTPUT_DIR, "book_final.docx")

pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

os.makedirs(PROCESSED_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)


def preprocess_image(img_path, out_path):
    img = cv2.imread(img_path, cv2.IMREAD_GRAYSCALE)

    img = cv2.adaptiveThreshold(
        img, 255,
        cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
        cv2.THRESH_BINARY,
        31, 15
    )

    cv2.imwrite(out_path, img)


def ocr_image(img_path):
    img = Image.open(img_path)
    text = pytesseract.image_to_string(img, lang="mkd+eng")
    return text


def main():
    images = sorted([
        f for f in os.listdir(IMAGE_DIR)
        if f.lower().endswith((".jpg", ".png", ".jpeg"))
    ])

    print(f"Пронајдени {len(images)} слики")

    full_text = ""

    for idx, img_name in enumerate(images):
        print(f"OCR страница {idx + 1}/{len(images)}: {img_name}")

        input_path = os.path.join(IMAGE_DIR, img_name)
        processed_path = os.path.join(PROCESSED_DIR, img_name)

        preprocess_image(input_path, processed_path)
        text = ocr_image(processed_path)

        full_text += f"\n\n--- Page {idx + 1} ---\n\n"
        full_text += text

    with open(RAW_TEXT_PATH, "w", encoding="utf-8") as f:
        f.write(full_text)

    print("RAW текст зачуван")

    doc = Document()
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Times New Roman'
    font.size = Pt(12)

    for block in full_text.split("\n\n"):
        if block.strip().isupper() and len(block.strip()) < 80:
            doc.add_heading(block.strip(), level=1)
        else:
            doc.add_paragraph(block)

    doc.save(DOCX_PATH)

    print("Word документ креиран")


if __name__ == "__main__":
    main()
