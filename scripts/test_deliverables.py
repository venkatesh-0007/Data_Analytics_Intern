import openpyxl
from docx import Document
from pptx import Presentation

def verify_files():
    print("Verifying generated file structures...")
    
    # 1. Excel Data Dictionary
    try:
        wb = openpyxl.load_workbook("Data_Dictionary.xlsx")
        sheets = wb.sheetnames
        print(f"Data_Dictionary.xlsx: PASS (Sheets: {sheets})")
        assert "Beneficiaries" in sheets
        assert "Donations" in sheets
        assert "Volunteers" in sheets
    except Exception as e:
        print(f"Data_Dictionary.xlsx: FAIL ({e})")
        
    # 2. Executive Summary Docx
    try:
        doc_es = Document("Executive_Summary.docx")
        paragraphs = len(doc_es.paragraphs)
        tables = len(doc_es.tables)
        print(f"Executive_Summary.docx: PASS (Paragraphs: {paragraphs}, Tables: {tables})")
        assert paragraphs > 5
        assert tables == 2
    except Exception as e:
        print(f"Executive_Summary.docx: FAIL ({e})")
        
    # 3. Final Report Docx
    try:
        doc_fr = Document("Final_Report.docx")
        paragraphs = len(doc_fr.paragraphs)
        tables = len(doc_fr.tables)
        print(f"Final_Report.docx: PASS (Paragraphs: {paragraphs}, Tables: {tables})")
        assert paragraphs > 20
        assert tables == 2
    except Exception as e:
        print(f"Final_Report.docx: FAIL ({e})")
        
    # 4. Project Presentation Pptx
    try:
        prs = Presentation("Project_Presentation.pptx")
        slides = len(prs.slides)
        print(f"Project_Presentation.pptx: PASS (Slides: {slides})")
        assert slides == 8
    except Exception as e:
        print(f"Project_Presentation.pptx: FAIL ({e})")

if __name__ == '__main__':
    verify_files()
