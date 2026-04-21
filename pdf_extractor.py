import os
import argparse
import pytesseract
from PIL import Image
import docx
from docx.shared import Inches
import fitz  # PyMuPDF
import re
import string

# Configuración para Windows - AJUSTA ESTA RUTA
TESSERACT_PATH = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
pytesseract.pytesseract.tesseract_cmd = TESSERACT_PATH

class PDFExtractor:
    def __init__(self):
        self.text_content = []
        
    def clean_text(self, text):
        """Limpiar texto de caracteres no XML compatibles"""
        if not text:
            return ""
        
        # Remover caracteres nulos y de control (excepto tabulaciones y saltos de línea)
        cleaned_text = re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]', '', text)
        
        # Reemplazar caracteres problemáticos pero mantener formato básico
        cleaned_text = cleaned_text.replace('\x0b', '\n')  # Vertical tab to newline
        cleaned_text = cleaned_text.replace('\x0c', '\n')  # Form feed to newline
        
        # Remover caracteres Unicode problemáticos pero comunes en OCR
        cleaned_text = re.sub(r'[\u2028\u2029\u200b-\u200f\u202a-\u202e]', '', cleaned_text)
        
        # Asegurar que el texto termine con un carácter válido
        cleaned_text = cleaned_text.strip()
        
        return cleaned_text

    def extract_from_scanned_pdf(self, pdf_path):
        """Extrae texto de PDFs escaneados usando OCR"""
        print(f"Procesando PDF escaneado: {pdf_path}")
        
        # Convertir PDF a imágenes usando PyMuPDF
        doc = fitz.open(pdf_path)
        
        for page_num in range(len(doc)):
            page = doc.load_page(page_num)
            
            # Convertir página a imagen (300 DPI para buena calidad OCR)
            mat = fitz.Matrix(300/72, 300/72)
            pix = page.get_pixmap(matrix=mat)
            
            # Guardar imagen temporalmente
            img_path = f"temp_page_{page_num}.png"
            pix.save(img_path)
            
            # Extraer texto con Tesseract OCR
            try:
                text = pytesseract.image_to_string(Image.open(img_path), lang='spa+eng')
                text = self.clean_text(text)  # Limpiar el texto
                self.text_content.append(text)
                print(f"✅ Página {page_num + 1} procesada")
            except Exception as e:
                print(f"❌ Error en OCR página {page_num + 1}: {e}")
                self.text_content.append("")
            
            # Eliminar imagen temporal
            if os.path.exists(img_path):
                os.remove(img_path)
            
        doc.close()
        return self.text_content
    
    def extract_from_digital_pdf(self, pdf_path):
        """Extrae texto de PDFs digitales (texto nativo)"""
        print(f"Procesando PDF digital: {pdf_path}")
        
        doc = fitz.open(pdf_path)
        
        for page_num in range(len(doc)):
            page = doc.load_page(page_num)
            
            # Extraer texto nativo y limpiarlo
            text = page.get_text()
            text = self.clean_text(text)  # Limpiar el texto
            self.text_content.append(text)
            print(f"✅ Página {page_num + 1} extraída")
                
        doc.close()
        return self.text_content
    
    def create_text_only_document(self, output_path):
        """Crear documento Word solo con texto (sin imágenes)"""
        doc = docx.Document()
        
        # Añadir título
        title = doc.add_heading('Texto Extraído del PDF', 0)
        self.safe_add_run(title, 'Texto Extraído del PDF')
        doc.add_paragraph()  # Espacio
        
        for i, text in enumerate(self.text_content):
            if text and text.strip():  # Solo si hay texto
                # Añadir encabezado de página
                if i > 0:
                    doc.add_paragraph()  # Espacio entre páginas
                
                page_heading = doc.add_heading(f'Página {i + 1}', level=2)
                self.safe_add_run(page_heading, f'Página {i + 1}')
                
                # Añadir texto formateado en párrafos pequeños
                self.add_safe_text(doc, text)
                
                print(f"📄 Texto de página {i + 1} añadido")
        
        # Guardar documento
        try:
            doc.save(output_path)
            print(f"✅ Documento Word guardado: {output_path}")
            return True
        except Exception as e:
            print(f"❌ Error al guardar documento: {e}")
            # Intentar guardar como TXT como respaldo
            txt_path = output_path.replace('.docx', '_backup.txt')
            self.export_to_txt(txt_path)
            return False
    
    def safe_add_run(self, paragraph, text):
        """Añadir texto de forma segura a un párrafo"""
        try:
            paragraph.add_run(text)
        except:
            # Si falla, intentar con texto limpio
            clean_text = self.clean_text(text)
            try:
                paragraph.add_run(clean_text)
            except:
                # Si aún falla, usar texto mínimo
                paragraph.add_run("Texto no disponible")
    
    def add_safe_text(self, doc, text):
        """Añadir texto en fragmentos seguros"""
        # Dividir el texto en líneas y procesar cada una
        lines = text.split('\n')
        for line in lines:
            if line.strip():
                try:
                    # Intentar añadir la línea completa
                    paragraph = doc.add_paragraph()
                    self.safe_add_run(paragraph, line)
                except:
                    # Si falla, dividir en caracteres seguros
                    safe_chars = []
                    for char in line:
                        if ord(char) >= 32 and ord(char) != 127:  # Caracteres imprimibles ASCII
                            safe_chars.append(char)
                        else:
                            safe_chars.append(' ')  # Reemplazar caracteres problemáticos con espacio
                    
                    safe_line = ''.join(safe_chars)
                    if safe_line.strip():
                        paragraph = doc.add_paragraph()
                        paragraph.add_run(safe_line)
    
    def export_to_txt(self, output_path):
        """Exportar a archivo de texto simple (alternativa más robusta)"""
        try:
            with open(output_path, 'w', encoding='utf-8', errors='replace') as f:
                for i, text in enumerate(self.text_content):
                    if text and text.strip():
                        f.write(f"--- Página {i + 1} ---\n")
                        # Limpiar texto para TXT
                        clean_text = self.clean_text(text)
                        f.write(clean_text)
                        f.write("\n\n")
            print(f"✅ Archivo TXT guardado: {output_path}")
            return True
        except Exception as e:
            print(f"❌ Error al guardar TXT: {e}")
            return False

def is_scanned_pdf(pdf_path):
    """Determinar si un PDF es escaneado (solo imágenes) o digital (con texto)"""
    try:
        doc = fitz.open(pdf_path)
        text_found = False
        for page_num in range(min(3, len(doc))):
            page = doc.load_page(page_num)
            text = page.get_text()
            if text.strip():
                text_found = True
                break
        doc.close()
        return not text_found
    except:
        return True

def main():
    parser = argparse.ArgumentParser(description='Extraer SOLO texto de PDFs (sin imágenes)')
    parser.add_argument('input_pdf', help='Ruta al archivo PDF de entrada')
    parser.add_argument('output_docx', help='Ruta al archivo Word de salida')
    parser.add_argument('--txt', help='También crear archivo TXT', action='store_true')
    args = parser.parse_args()
    
    # Verificar si el archivo existe
    if not os.path.exists(args.input_pdf):
        print(f"❌ Error: El archivo {args.input_pdf} no existe")
        return
    
    # Verificar si Tesseract está disponible
    try:
        pytesseract.get_tesseract_version()
    except:
        print("❌ Tesseract no encontrado. Verifica la instalación.")
        print(f"   Ruta configurada: {TESSERACT_PATH}")
        return
    
    # Verificar si el PDF es escaneado o digital
    scanned = is_scanned_pdf(args.input_pdf)
    
    # Procesar el PDF
    extractor = PDFExtractor()
    
    try:
        if scanned:
            print("🔍 PDF detectado como escaneado (usando OCR)...")
            text = extractor.extract_from_scanned_pdf(args.input_pdf)
        else:
            print("📄 PDF detectado como digital (texto nativo)...")
            text = extractor.extract_from_digital_pdf(args.input_pdf)
        
        # Crear documento Word
        success = extractor.create_text_only_document(args.output_docx)
        
        # Crear archivo TXT si se solicita
        if args.txt or not success:
            txt_path = args.output_docx.replace('.docx', '.txt')
            extractor.export_to_txt(txt_path)
        
        if success:
            print("🎉 Proceso completado exitosamente!")
            print(f"📊 Páginas procesadas: {len(text)}")
            print(f"📝 Caracteres extraídos: {sum(len(t) for t in text)}")
        else:
            print("⚠️ Documento Word falló, pero se creó archivo TXT como respaldo")
            
    except Exception as e:
        print(f"❌ Error durante el procesamiento: {e}")
        import traceback
        traceback.print_exc()
        
        # Intentar crear TXT como último recurso
        try:
            txt_path = args.output_docx.replace('.docx', '_error_backup.txt')
            extractor.export_to_txt(txt_path)
            print(f"✅ Se creó archivo de respaldo: {txt_path}")
        except:
            print("❌ No se pudo crear archivo de respaldo")

if __name__ == "__main__":
    main()