import fitz  # PyMuPDF
import os
import re
from openpyxl import Workbook

INPUT_FOLDER = "input_pdfs"
OUTPUT_FILE = "output/extracted_dimensions.xlsx"


def extract_highlighted_text(pdf_path):
    doc = fitz.open(pdf_path)
    extracted_data = []

    for page_number, page in enumerate(doc, start=1):
        annotations = page.annots()
        if not annotations:
            continue

        for annot in annotations:
            if annot.type[0] == 8:  # Highlight annotation
                rect = annot.rect
                text = page.get_text("text", clip=rect).strip()

                if text:
                    extracted_data.append({
                        "PDF_Name": os.path.basename(pdf_path),
                        "Page": page_number,
                        "Dimension_Text": text
                    })

    return extracted_data


def parse_dimension(text):
    """
    Parses realistic engineering dimensions and extracts:
    Nominal, +Tolerance, -Tolerance
    """

    original_text = text

    # Normalize text
    text = text.upper()
    text = text.replace("Ø", "")
    text = text.replace("R", "")
    text = re.sub(r"\b\d+X\b", "", text)  # remove 3X, 4X, etc.
    text = text.strip()

    # Case 1: Symmetric tolerance (±)
    match = re.search(r"(\d+\.?\d*)\s*±\s*(\d+\.?\d*)", text)
    if match:
        nominal = match.group(1)
        tol = match.group(2)
        return nominal, tol, tol

    # Case 2: Asymmetric tolerance (+ / -)
    match = re.search(
        r"(\d+\.?\d*)\s*\+\s*(\d+\.?\d*)\s*/\s*-\s*(\d+\.?\d*)",
        text
    )
    if match:
        nominal = match.group(1)
        plus_tol = match.group(2)
        minus_tol = match.group(3)
        return nominal, plus_tol, minus_tol

    # Case 3: Only nominal value
    match = re.search(r"(\d+\.?\d*)", text)
    if match:
        nominal = match.group(1)
        return nominal, "", ""

    return "", "", ""


def export_to_excel(data):
    wb = Workbook()
    ws = wb.active
    ws.title = "Tolerance Stack"

    ws.append([
        "PDF Name",
        "Page No",
        "Extracted Dimension",
        "Nominal",
        "+Tolerance",
        "-Tolerance",
        "Remarks"
    ])

    for item in data:
        nominal, plus_tol, minus_tol = parse_dimension(item["Dimension_Text"])

        ws.append([
            item["PDF_Name"],
            item["Page"],
            item["Dimension_Text"],
            nominal,
            plus_tol,
            minus_tol,
            ""
        ])

    wb.save(OUTPUT_FILE)


def main():
    all_data = []

    for file in os.listdir(INPUT_FOLDER):
        if file.lower().endswith(".pdf"):
            pdf_path = os.path.join(INPUT_FOLDER, file)
            print(f"Processing: {file}")
            extracted = extract_highlighted_text(pdf_path)
            all_data.extend(extracted)

    if all_data:
        export_to_excel(all_data)
        print("✅ Extraction completed. Excel generated.")
    else:
        print("⚠ No highlighted dimensions found.")


if __name__ == "__main__":
    main()
