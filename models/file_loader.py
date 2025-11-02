from PyPDF2 import PdfReader
import docx, pandas as pd

class FileLoad:
    
    def load_pdf(self, pdf_file):
        text = ""
        try:
            read = PdfReader(pdf_file)
            for page in read.pages:
                text += page.extract_text()
            return text
        except Exception as e:
            return f"File not uploaded! {e}"
        
    def load_doc(self, doc_file):
        text = ""
        # Opening the document
        try:
            read = docx.Document(doc_file)
            for para in read.paragraphs:
                text += para.text + "\n"
            return text
        except Exception as e:
            return f"Document not found! {e}"
        
    def load_csv(self, csv_file):
        try:
            df = pd.read_csv(csv_file)
            return df.to_string()
        except Exception as e:
            return f"CSV not found! {e}"