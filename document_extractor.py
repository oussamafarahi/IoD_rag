import os
from pathlib import Path
import PyPDF2
from docx import Document
from pptx import Presentation
import pandas as pd

class DocumentExtractor:
    """
    Notre machine magique qui lit tous les types de fichiers !
    Comme un super héros qui comprend tous les langages 🦸‍♂️
    """
    
    def __init__(self):
        print("🔧 Machine extractrice prête !")
    
    def extract_text_from_pdf(self, file_path):
        """Lire un fichier PDF comme un livre"""
        try:
            with open(file_path, 'rb') as file:
                reader = PyPDF2.PdfReader(file)
                text = ""
                for page in reader.pages:
                    text += page.extract_text() + "\n"
                return text
        except Exception as e:
            print(f"❌ Oops! Problème avec le PDF {file_path}: {e}")
            return ""
    
    def extract_text_from_docx(self, file_path):
        """Lire un fichier Word comme une lettre"""
        try:
            doc = Document(file_path)
            text = ""
            for paragraph in doc.paragraphs:
                text += paragraph.text + "\n"
            return text
        except Exception as e:
            print(f"❌ Oops! Problème avec le Word {file_path}: {e}")
            return ""
    
    def extract_text_from_pptx(self, file_path):
        """Lire un PowerPoint comme des images avec du texte"""
        try:
            ppt = Presentation(file_path)
            text = ""
            for slide in ppt.slides:
                for shape in slide.shapes:
                    if hasattr(shape, 'text'):
                        text += shape.text + "\n"
            return text
        except Exception as e:
            print(f"❌ Oops! Problème avec le PowerPoint {file_path}: {e}")
            return ""
    
    def extract_text_from_csv(self, file_path):
        """Lire un CSV comme un tableau"""
        try:
            df = pd.read_csv(file_path)
            # On transforme le tableau en texte
            text = df.to_string()
            return text
        except Exception as e:
            print(f"❌ Oops! Problème avec le CSV {file_path}: {e}")
            return ""
    
    def extract_text(self, file_path):
        """La fonction magique qui devine quel type de fichier et le lit !"""
        file_path = Path(file_path)
        extension = file_path.suffix.lower()
        
        print(f"📖 Je lis le fichier : {file_path.name}")
        
        if extension == '.pdf':
            return self.extract_text_from_pdf(file_path)
        elif extension == '.docx':
            return self.extract_text_from_docx(file_path)
        elif extension == '.pptx':
            return self.extract_text_from_pptx(file_path)
        elif extension == '.csv':
            return self.extract_text_from_csv(file_path)
        else:
            print(f"🤔 Je ne connais pas ce type de fichier : {extension}")
            return ""

# Test de notre machine !
if __name__ == "__main__":
    extractor = DocumentExtractor()
    # Tu peux tester avec tes fichiers comme ça :
    # text = extractor.extract_text("mon_fichier.pdf")
    # print(text[:200])  # Affiche les 200 premiers caractères