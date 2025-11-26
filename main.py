import pytesseract
from pdf2image import convert_from_path
from openpyxl import Workbook
# Tesseract path
pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

PDF_PATH = "RohitResume.pdf"
EXCEL_PATH = "RohitOutput.xlsx"
POPPLER_PATH = r"C:\poppler\Release-25.11.0-0\poppler-25.11.0\Library\bin" 

def ocr_pdf_to_lines(pdf_path):
    pages = convert_from_path(pdf_path, poppler_path=POPPLER_PATH)
    all_lines = []

    for page in pages:
        text = pytesseract.image_to_string(page)
        for line in text.split("\n"):
            line = line.strip()
            if line:
                all_lines.append(line)

    return all_lines
def save_to_excel(lines, excel_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Extracted"

    ws.append(["Extracted text"])

    for line in lines:
        ws.append([line])

    wb.save(excel_path)
    print("Excel created:", excel_path)


# Run
lines = ocr_pdf_to_lines(PDF_PATH)
save_to_excel(lines, EXCEL_PATH)
