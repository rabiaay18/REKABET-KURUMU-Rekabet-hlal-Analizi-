import os
import io
import json
import uuid
from flask import Flask, render_template, request, jsonify, send_from_directory
from docx import Document
from openpyxl import load_workbook
import fitz  # PyMuPDF
from PIL import Image
import pytesseract
import requests
from dotenv import load_dotenv
import re
import shutil
import datetime
from werkzeug.utils import secure_filename
from pptx import Presentation

# --- Konfigürasyon ---
# Tesseract OCR motorunun yolunu ayarlayın.
# Bu satırı, Tesseract'ı kurduğunuz dizine göre düzenlemeniz gerekebilir.
pytesseract.pytesseract.tesseract_cmd = r'C:\Program Files\Tesseract-OCR\tesseract.exe'

load_dotenv()

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['MAX_CONTENT_LENGTH'] = 32 * 1024 * 1024

SESSION_FOLDER = 'sessions'
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
os.makedirs('static', exist_ok=True)
os.makedirs('templates', exist_ok=True)
os.makedirs(SESSION_FOLDER, exist_ok=True)

LLM_API_KEY = os.getenv('LLM_API_KEY')

if not LLM_API_KEY:
    print("UYARI: LLM_API_KEY ortam değişkeni ayarlanmamış. LLM analizi çalışmayabilir.")

ALLOWED_EXTENSIONS = {'doc', 'docx', 'xls', 'xlsx', 'pdf', 'png', 'jpg', 'jpeg', 'txt', 'pptx'}

def check_dependencies():
    warnings = []
    try:
        pytesseract.get_tesseract_version()
        print(f"INFO: Tesseract başarıyla bulundu: {pytesseract.pytesseract.tesseract_cmd}")
    except pytesseract.TesseractNotFoundError:
        warnings.append("**UYARI:** Tesseract OCR motoru bulunamadı. Görsel ve PDF OCR işlemleri çalışmayacaktır. Lütfen Tesseract'ın yüklü olduğundan ve PATH'inizde olduğundan veya `pytesseract.pytesseract.tesseract_cmd` yolunun doğru ayarlandığından emin olun.")
    except Exception as e:
        warnings.append(f"**UYARI:** Tesseract kontrol edilirken bir hata oluştu: {e}. Görsel ve PDF OCR işlemleri etkilenmiş olabilir.")
    try:
        from pptx import Presentation
    except ImportError:
        warnings.append("**UYARI:** `python-pptx` kütüphanesi bulunamadı. PPTX dosyalarının işlenmesi çalışmayacaktır. Lütfen `pip install python-pptx` komutunu çalıştırarak kütüphaneyi kurun.")
    return warnings

def cleanup_old_sessions(age_hours=24):
    now = datetime.datetime.now()
    for session_dir in os.listdir(SESSION_FOLDER):
        session_path = os.path.join(SESSION_FOLDER, session_dir)
        if os.path.isdir(session_path):
            try:
                mod_time = datetime.datetime.fromtimestamp(os.path.getmtime(session_path))
                if (now - mod_time).total_seconds() > age_hours * 3600:
                    shutil.rmtree(session_path)
                    print(f"INFO: Eski oturum klasörü silindi: {session_path}")
            except Exception as e:
                print(f"HATA: Oturum klasörü silinirken hata oluştu {session_path}: {e}")

def allowed_file(filename):
    return '.' in filename and \
           filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

def create_text_segments(text_content, file_extension, page_number=None):
    if not text_content:
        return []

    paragraphs = [p.strip() for p in text_content.split('\n') if p.strip()]
    
    segments = []
    for paragraph in paragraphs:
        segments.append({
            'id': str(uuid.uuid4()),
            'text': paragraph,
            'page_number': page_number,
            'file_extension': file_extension
        })
    return segments

def read_docx(filepath):
    text_content = []
    try:
        document = Document(filepath)
        for paragraph in document.paragraphs:
            text_content.append(paragraph.text)
        rels = document.part.rels
        for rel_id, rel in rels.items():
            if "image" in rel.reltype:
                if rel.target_part:
                    image_part = rel.target_part
                    image_stream = image_part.blob
                    try:
                        img = Image.open(io.BytesIO(image_stream))
                        ocr_text = pytesseract.image_to_string(img, lang='tur+eng')
                        if ocr_text.strip():
                            text_content.append(f"\n--- Gömülü Görselden Metin (OCR) ---\n{ocr_text}\n--- Bitiş ---\n")
                    except Exception as e:
                        print(f"DEBUG: Gömülü görsel işleme hatası (DOCX): {e}")
        return "\n".join(text_content) if text_content else None
    except Exception as e:
        print(f"HATA: DOCX okuma hatası '{filepath}': {e}")
        return None

def read_xlsx(filepath):
    text = []
    try:
        workbook = load_workbook(filepath)
        for sheet_name in workbook.sheetnames:
            sheet = workbook[sheet_name]
            text.append(f"--- XLSX Sayfa: {sheet_name} ---")
            for row in sheet.iter_rows():
                row_values = []
                for cell in row:
                    cell_value = str(cell.value) if cell.value is not None else ""
                    row_values.append(cell_value)
                text.append("\t".join(row_values))
        return "\n".join(text) if text else None
    except Exception as e:
        print(f"HATA: XLSX okuma hatası '{filepath}': {e}")
        return None

def read_pdf_hybrid_enhanced(filepath: str) -> list[dict] | None:
    try:
        doc = fitz.open(filepath)
    except Exception as e:
        print(f"HATA: Dosya açılamadı veya bozuk: {filepath} - {e}")
        return None

    pages_content = []
    for page_num, page in enumerate(doc):
        page_text = []
        direct_text = page.get_text("text")
        if direct_text.strip():
            page_text.append(direct_text)
        
        image_list = page.get_images(full=True)
        if image_list:
            for img_index, img_info in enumerate(image_list):
                xref = img_info[0]
                try:
                    base_image = doc.extract_image(xref)
                    image_bytes = base_image["image"]
                    image = Image.open(io.BytesIO(image_bytes))
                    ocr_text = pytesseract.image_to_string(image, lang='tur+eng')
                    if ocr_text and ocr_text.strip():
                        page_text.append(f"\n--- Görsel {img_index + 1} Metni (OCR) ---\n{ocr_text}")
                except Exception as ocr_err:
                    print(f"HATA: [Sayfa {page_num + 1} - Görsel {img_index + 1}] OCR hatası: {ocr_err}")

        combined_page_text = "\n".join(page_text).strip()
        if combined_page_text:
            pages_content.append({
                "page_number": page_num + 1,
                "text": combined_page_text
            })

    doc.close()
    return pages_content if pages_content else None

def read_pptx(filepath: str) -> list[dict] | None:
    """Bir PPTX dosyasındaki metin, notlar ve gömülü görsellerdeki metinleri okur."""
    text_content = []
    try:
        presentation = Presentation(filepath)
        for slide_num, slide in enumerate(presentation.slides):
            slide_text_parts = []
            
            # Slayt metin çerçevelerini oku
            for shape in slide.shapes:
                if shape.has_text_frame:
                    for paragraph in shape.text_frame.paragraphs:
                        if paragraph.text.strip():
                            slide_text_parts.append(paragraph.text)

            # Slayt notlarını oku
            if slide.has_notes_slide:
                notes_slide = slide.notes_slide
                notes_text_frame = notes_slide.notes_text_frame
                if notes_text_frame and notes_text_frame.has_text_frame:
                    for paragraph in notes_text_frame.text_frame.paragraphs:
                        if paragraph.text.strip():
                            slide_text_parts.append(f"--- Slayt Notu ---\n{paragraph.text}")

            # Gömülü görsellerden metinleri oku (OCR)
            for shape in slide.shapes:
                if hasattr(shape, 'image') and shape.image is not None:
                    try:
                        image_bytes = shape.image.blob
                        img = Image.open(io.BytesIO(image_bytes))
                        ocr_text = pytesseract.image_to_string(img, lang='tur+eng')
                        if ocr_text.strip():
                            slide_text_parts.append(f"\n--- Gömülü Görselden Metin (OCR) ---\n{ocr_text}\n--- Bitiş ---\n")
                    except Exception as ocr_err:
                        print(f"HATA: Slayt {slide_num + 1} görsel işleme hatası (OCR): {ocr_err}")
            
            combined_slide_text = "\n".join(slide_text_parts).strip()
            if combined_slide_text:
                text_content.append({
                    "page_number": slide_num + 1,
                    "text": combined_slide_text
                })
        return text_content if text_content else None
    except Exception as e:
        print(f"HATA: PPTX okuma hatası '{filepath}': {e}")
        return None

def read_image_text(filepath):
    try:
        img = Image.open(filepath)
        text = pytesseract.image_to_string(img, lang='tur+eng')
        return text if text.strip() else None
    except Exception as e:
        print(f"HATA: Görselden metin çıkarma hatası (OCR) '{filepath}': {e}")
        return None

def read_txt(filepath):
    try:
        with open(filepath, 'r', encoding='utf-8') as f:
            return f.read()
    except Exception as e:
        print(f"HATA: TXT okuma hatası '{filepath}': {e}")
        return None

def parse_llm_violations(llm_response):
    violations = []
    llm_response = re.sub(r'```json\n', '', llm_response)
    llm_response = re.sub(r'\n```', '', llm_response)
    
    matches = re.findall(r'\[VIOLATION_START\]\s*(\{.*?\})\s*\[VIOLATION_END\]', llm_response, re.DOTALL)
    
    if not matches:
        if "Metinde rekabet ihlali bulunmamaktadır" in llm_response or "rekabet ihlali tespit edilmedi" in llm_response.lower():
            return {"message": "Analiz tamamlandı ancak metinde rekabet ihlali bulunmamaktadır.", "violations_found": False}
        else:
            print(f"UYARI: LLM'den beklenmedik bir yanıt alındı ve ihlal formatı bulunamadı. Tam yanıt: \n{llm_response}")
            return {"message": f"LLM'den beklenmedik bir yanıt alındı veya formatlama hatası var.", "violations_found": False}

    for match in matches:
        try:
            violation_data = json.loads(match)
            excerpt_cleaned = violation_data.get("excerpt", "Metin pasajı belirtilmemiş.").strip()
            
            # Markdown temizleme
            excerpt_cleaned = re.sub(r'(\*\*|_|\*|`){1,2}(.*?)\1{1,2}', r'\2', excerpt_cleaned)
            # HTML varlıklarını temizleme
            excerpt_cleaned = (excerpt_cleaned.replace('&amp;', '&').replace('&lt;', '<')
                                 .replace('&gt;', '>').replace('&quot;', '"').replace('&#039;', "'"))
            # Ekstra boşlukları tek boşluğa indirgeme
            excerpt_cleaned = re.sub(r'\s+', ' ', excerpt_cleaned).strip()

            violations.append({
                "type": violation_data.get("type", "Bilinmeyen İhlal Türü"),
                "excerpt": excerpt_cleaned,
                "file": violation_data.get("file", "").strip(), 
                "page_or_section": violation_data.get("page_or_section", "Konum belirtilmemiş.").strip()
            })
        except json.JSONDecodeError as e:
            print(f"HATA: LLM çıktısı JSON ayrıştırma hatası: {e} - Hatalı Metin: '{match[:500]}...'")
            violations.append({
                "error": "JSON Ayrıştırma Hatası",
                "raw_text": match,
                "type": "JSON Hatası",
                "excerpt": f"LLM çıktısı ayrıştırılamadı. Hatalı kısım: {match[:200]}...",
                "file": "Bilinmiyor", 
                "page_or_section": "Bilinmiyor"
            })
    
    if not violations and matches:
        return {"message": "LLM yanıtında JSON formatında bir hata oluştu.", "violations_found": False}
    
    return {"violations": violations, "violations_found": True}

def analyze_with_llm(text_content, files_info):
    if not LLM_API_KEY:
        return "LLM API anahtarı eksik.", False

    DEEPSEEK_API_URL = "https://api.deepseek.com/v1/chat/completions"

    available_filenames = ", ".join([f["filename"] for f in files_info])
    
    system_message = {
        "role": "system", 
        "content": """
        Sen bir rekabet hukuku uzmanısın ve verilen metinlerdeki potansiyel rekabet ihlallerini tespit ediyorsun.
        Yanıtların **sadece ve sadece aşağıdaki JSON formatında olmalıdır**. Başka hiçbir açıklama, giriş veya sonuç metni ekleme. Eğer hiçbir rekabet ihlali tespit edemezsen, sadece şu cümleyi döndür: "Metinde rekabet ihlali bulunmamaktadır."

        Her bir ihlal maddesini `[VIOLATION_START]` ve `[VIOLATION_END]` etiketleri arasına al. İçindeki JSON objesi geçerli ve eksiksiz olmalıdır.

        `"type"` alanı: ihlalin türünü (örn: "Kartel", "Anlaşma", "Uygulama", "İstismar", "Haksız Rekabet").
        `"excerpt"` alanı: ihlale yol açan orijinal metin pasajını, kaynak metinden **birebir, tam ve doğru olarak** içermelidir. `"excerpt"` içinde **kesinlikle markdown (örneğin **, **), HTML etiketleri (<br>, <b>) veya özel karakterler kullanma**. Sadece ham metin olsun.
        `"file"` alanı: sağlanan 'Kullanılabilecek dosya adları' listesindeki dosya adlarından tam olarak biri olmalıdır (Örnek: "rapor.docx").
        `"page_or_section"` alanı: ihlalin belgedeki konumunu (örn: "Sayfa 3", "Paragraf 5", "Sayfa 10 - Satır 25") belirtmelidir.

        **ÖRNEK ÇIKTI (SADECE FORMAT ANLAYIŞI İÇİN):**
        [VIOLATION_START]{ "type": "Kartel Anlaşması", "excerpt": "Fiyatları belirlemek için rakip şirketlerle gizlice anlaştılar.", "file": "rapor.docx", "page_or_section": "Paragraf 7" }[VIOLATION_END]
        [VIOLATION_START]{ "type": "Haksız Rekabet", "excerpt": "Rakip ürün hakkında asılsız iddialarda bulundu.", "file": "email.txt", "page_or_section": "Sayfa 1, Satır 12" }[VIOLATION_END]
        """
    }

    prompt = f"""
    Aşağıdaki metni inceleyin ve potansiyel rekabet ihlallerini tespit edin.
    Eğer ihlal varsa, her birini yukarıda belirtilen JSON formatında `[VIOLATION_START]` ve `[VIOLATION_END]` etiketleri arasına alarak listele.
    Eğer hiçbir rekabet ihlali yoksa, sadece "Metinde rekabet ihlali bulunmamaktadır." cümlesini yaz.

    Kullanılabilecek dosya adları: {available_filenames if available_filenames else "Dosya adı mevcut değil."}

    Metin:
    ---
    {text_content}
    ---
    """
    
    if len(prompt) > 15000:
        prompt = prompt[:15000] + "\n...[Metin kısaltıldı]..."

    headers = {
        "Content-Type": "application/json",
        "Authorization": f"Bearer {LLM_API_KEY}"
    }

    data = {
        "model": "deepseek-chat",
        "messages": [
            system_message,
            {"role": "user", "content": prompt}
        ],
        "max_tokens": 2000,
        "temperature": 0.5,
        "top_p": 1,
        "stream": False
    }

    try:
        response = requests.post(DEEPSEEK_API_URL, headers=headers, json=data, timeout=180)
        response.raise_for_status()

        llm_response = response.json()
        
        if 'choices' in llm_response and len(llm_response['choices']) > 0:
            if 'message' in llm_response['choices'][0] and 'content' in llm_response['choices'][0]['message']:
                raw_content = llm_response['choices'][0]['message']['content']
                return raw_content, True
            else:
                return "DeepSeek'den geçerli yanıt içeriği alınamadı.", False
        elif 'error' in llm_response:
            return f"DeepSeek API hatası: {llm_response['error'].get('message', 'Bilinmeyen API hatası')}.", False
        else:
            return f"DeepSeek'den beklenmedik bir yanıt formatı alındı.", False

    except requests.exceptions.Timeout:
        return "DeepSeek API zaman aşımına uğradı.", False
    except requests.exceptions.RequestException as req_err:
        return f"DeepSeek API'ye bağlanırken hata oluştu: {req_err}.", False
    except Exception as e:
        return f"LLM analizinde beklenmeyen bir hata oluştu: {e}.", False

@app.route('/')
def index():
    dependency_warnings = check_dependencies()
    return render_template('index.html', dependency_warnings=dependency_warnings)

@app.route('/upload', methods=['POST'])
def upload_file():
    if 'file' not in request.files:
        return jsonify({'error': 'Hiçbir dosya yüklenmedi'}), 400

    files = request.files.getlist('file')
    
    session_id = str(uuid.uuid4())
    session_path = os.path.join(SESSION_FOLDER, session_id)
    os.makedirs(session_path, exist_ok=True)
    
    combined_text_for_llm = []
    all_files_data = [] 
    
    for file in files:
        if file.filename == '':
            continue

        if file and allowed_file(file.filename):
            original_filename = file.filename
            file_extension = original_filename.rsplit('.', 1)[1].lower()
            safe_filename = secure_filename(original_filename)
            
            temp_filepath = os.path.join(app.config['UPLOAD_FOLDER'], safe_filename)
            
            try:
                file.save(temp_filepath)
                session_filepath = os.path.join(session_path, safe_filename)
                shutil.copy(temp_filepath, session_filepath)
                
                extracted_data = None
                if file_extension in ['doc', 'docx']:
                    extracted_text = read_docx(session_filepath)
                    extracted_data = [{"page_number": 1, "text": extracted_text}] if extracted_text else None
                elif file_extension in ['xls', 'xlsx']:
                    extracted_text = read_xlsx(session_filepath)
                    extracted_data = [{"page_number": 1, "text": extracted_text}] if extracted_text else None
                elif file_extension == 'pdf':
                    extracted_data = read_pdf_hybrid_enhanced(session_filepath)
                elif file_extension == 'pptx':
                    extracted_data = read_pptx(session_filepath)
                elif file_extension in ['png', 'jpg', 'jpeg']:
                    extracted_text = read_image_text(session_filepath)
                    extracted_data = [{"page_number": 1, "text": extracted_text}] if extracted_text else None
                elif file_extension == 'txt':
                    extracted_text = read_txt(session_filepath)
                    extracted_data = [{"page_number": 1, "text": extracted_text}] if extracted_text else None
                
                if extracted_data:
                    file_segments = []
                    combined_file_text = []
                    for page_data in extracted_data:
                        page_number = page_data.get('page_number', 1)
                        page_text = page_data.get('text', '')
                        
                        combined_file_text.append(f"\n--- Dosya: {original_filename}, Sayfa: {page_number} ---\n{page_text}")
                        
                        segments_for_viewer = create_text_segments(page_text, file_extension, page_number)
                        file_segments.extend(segments_for_viewer)
                    
                    all_files_data.append({
                        'filename': original_filename,
                        'extension': file_extension,
                        'segments': file_segments
                    })
                    combined_text_for_llm.append("\n\n".join(combined_file_text))
                else:
                    print(f"UYARI: Dosyadan metin çıkarılamadı veya boş: {original_filename}.")
            
            except Exception as e:
                print(f"HATA: Dosya işleme hatası '{original_filename}': {e}")
            finally:
                if os.path.exists(temp_filepath):
                    os.remove(temp_filepath)
        else:
            return jsonify({'error': f'Desteklenmeyen dosya türü: {file.filename}'}), 400
    
    if not combined_text_for_llm:
        if os.path.exists(session_path):
            shutil.rmtree(session_path)
        return jsonify({'error': 'Yüklenen dosyalardan hiç metin çıkarılamadı veya desteklenen dosya bulunamadı.'}), 500

    full_text_content = "\n\n".join(combined_text_for_llm)
    
    raw_analysis_result, success = analyze_with_llm(full_text_content, all_files_data)
    
    if not success:
        return jsonify({
            'error': raw_analysis_result,
            'analysis_result_html': raw_analysis_result
        }), 500

    parsed_analysis = parse_llm_violations(raw_analysis_result)

    return jsonify({
        'analysis_result_html': raw_analysis_result,
        'analysis_result_parsed': parsed_analysis,
        'session_id': session_id, 
        'files_data_for_viewer': all_files_data
    })

@app.route('/sessions/<session_id>/<filename>')
def serve_session_file(session_id, filename):
    file_path = os.path.join(SESSION_FOLDER, session_id, secure_filename(filename))
    if os.path.exists(file_path):
        return send_from_directory(os.path.join(SESSION_FOLDER, session_id), secure_filename(filename))
    else:
        return "Dosya bulunamadı", 404

if __name__ == '__main__':
    cleanup_old_sessions(age_hours=1)
    
    warnings_from_check = check_dependencies()
    for warning in warnings_from_check:
        print(warning) 

    app.run(debug=True)