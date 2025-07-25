import os
import io # Gömülü görsel verilerini işlemek için gerekli
from flask import Flask, render_template, request, jsonify
from docx import Document # .docx dosyaları için
from openpyxl import load_workbook # .xlsx dosyaları için
from PyPDF2 import PdfReader # .pdf doğrudan metin okuma için
from PIL import Image # Görsel dosyaları için (Pillow)
import pytesseract # OCR için
import requests # API istekleri için
from dotenv import load_dotenv # Ortam değişkenleri için

# PDF2Image için ek import ve Poppler Path ayarı
from pdf2image import convert_from_path
# PDFInfoError ve PDFPopplerError'un bazı versiyonlarda olmaması nedeniyle sadece mevcut olanlar import edildi.
from pdf2image.exceptions import PDFPageCountError, PDFSyntaxError 

# ----- ÖNEMLİ: KENDİ POPPLER KURULUM YOLUNUZ -----
# Poppler'ın 'bin' klasörünün tam yolu:
POPPLER_PATH = r'C:\Poppler\poppler-24.08.0\Library\bin' 
# --------------------------------------------------

# .env dosyasındaki ortam değişkenlerini yükle
load_dotenv()

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = 'uploads' # Yüklenen dosyaların kaydedileceği klasör
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024 # 16 MB maksimum dosya boyutu

# Yükleme klasörü yoksa oluştur
if not os.path.exists(app.config['UPLOAD_FOLDER']):
    os.makedirs(app.config['UPLOAD_FOLDER'])

# LLM API bilgileri ortam değişkenlerinden alınır
LLM_API_KEY = os.getenv('LLM_API_KEY')

if not LLM_API_KEY:
    print("UYARI: LLM_API_KEY ortam değişkeni ayarlanmamış. LLM analizi çalışmayabilir.")

# Desteklenen dosya uzantıları
ALLOWED_EXTENSIONS = {'doc', 'docx', 'xls', 'xlsx', 'pdf', 'png', 'jpg', 'jpeg', 'txt'}

def allowed_file(filename):
    """Dosyanın izin verilen uzantılardan birine sahip olup olmadığını kontrol eder."""
    return '.' in filename and \
           filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

# --- Dosya Okuma Fonksiyonları ---

def read_docx(filepath):
    """DOCX dosyasından metin ve gömülü görsellerdeki metni çıkarır (OCR ile)."""
    text_content = []
    try:
        document = Document(filepath)
        for paragraph in document.paragraphs:
            text_content.append(paragraph.text)

        # Gömülü görselleri bul ve OCR uygula
        for rel in document.part.rels.values():
            if "image" in rel.reltype:
                image_part = rel.target_part
                image_stream = image_part.blob
                try:
                    img = Image.open(io.BytesIO(image_stream))
                    ocr_text = pytesseract.image_to_string(img, lang='tur+eng')
                    if ocr_text.strip(): # Sadece boş olmayan metni ekle
                        text_content.append(f"\n--- Gömülü Görselden Metin (OCR) ---\n{ocr_text}\n--- Bitiş ---\n")
                except Exception as e:
                    print(f"Gömülü görsel işleme hatası: {rel.target_ref} - Hata: {e}")

        return "\n".join(text_content) if text_content else None # Eğer metin yoksa None döndür
    except Exception as e:
        print(f"DOCX okuma hatası: {e}")
        return None

def read_xlsx(filepath):
    """XLSX dosyasından metin çıkarır."""
    text = []
    try:
        workbook = load_workbook(filepath)
        for sheet_name in workbook.sheetnames:
            sheet = workbook[sheet_name]
            text.append(f"Sayfa: {sheet_name}")
            for row in sheet.iter_rows():
                row_values = [str(cell.value) if cell.value is not None else "" for cell in row]
                text.append("\t".join(row_values)) # Tab ile sütunları ayır
        return "\n".join(text) if text else None
    except Exception as e:
        print(f"XLSX okuma hatası: {e}")
        return None

def read_pdf(filepath):
    """PDF dosyasından metin okur (hem doğrudan metin hem de OCR ile görsel metin)."""
    text = []
    try:
        reader = PdfReader(filepath)
        total_pages = len(reader.pages)

        for page_num in range(total_pages):
            page = reader.pages[page_num]
            page_text = page.extract_text()

            if page_text and page_text.strip(): # Sayfadan doğrudan metin çıkarılabiliyorsa
                text.append(f"\n--- Sayfa {page_num + 1} (Metin) ---\n")
                text.append(page_text)
            else:
                # Metin bulunamazsa veya boşsa, taralı PDF veya görsel PDF olabilir, OCR dene
                print(f"PDF Sayfa {page_num + 1}'de doğrudan metin bulunamadı, OCR deneniyor...")
                try:
                    # Poppler path'i pdf2image'a manuel olarak geçiyoruz
                    images = convert_from_path(filepath, first_page=page_num + 1, last_page=page_num + 1, poppler_path=POPPLER_PATH)
                    if images:
                        ocr_text = pytesseract.image_to_string(images[0], lang='tur+eng')
                        if ocr_text and ocr_text.strip():
                            text.append(f"\n--- Sayfa {page_num + 1} (OCR) ---\n")
                            text.append(ocr_text)
                        else:
                            text.append(f"\n--- Sayfa {page_num + 1} (OCR Metin Bulunamadı) ---\n")
                            print(f"Uyarı: PDF Sayfa {page_num + 1} için OCR ile de metin bulunamadı veya boş.")
                    else:
                        print(f"Uyarı: PDF Sayfa {page_num + 1} için görsel dönüştürülemedi.")
                        text.append(f"\n--- Sayfa {page_num + 1} (Görsel Dönüştürülemedi) ---\n")

                # Sadece mevcut olan hata sınıflarını yakalıyoruz. Diğerleri Exception ile yakalanacak.
                except (PDFPageCountError, PDFSyntaxError) as pdf_e: 
                    print(f"pdf2image hatası (PDF formatı sorunu olabilir) Sayfa {page_num + 1}: {pdf_e}")
                    text.append(f"\n--- Sayfa {page_num + 1} (PDF İşleme Hatası) ---\n")
                    text.append(f"PDF sayfa işleme hatası: {pdf_e}")
                except Exception as ocr_e: # Diğer tüm OCR ve beklenmeyen hataları bu blok yakalar
                    print(f"PDF sayfa {page_num + 1} için OCR hatası: {ocr_e}")
                    text.append(f"\n--- Sayfa {page_num + 1} (OCR Hatası) ---\n")
                    text.append(f"OCR işlemi başarısız oldu: {ocr_e}")
        
        return "\n".join(text) if text else None
    except Exception as e:
        print(f"Genel PDF okuma hatası (Dosya bozuk olabilir): {e}")
        return None

def read_image_text(filepath):
    """Görsel dosyasından metin okur (OCR)."""
    try:
        img = Image.open(filepath)
        text = pytesseract.image_to_string(img, lang='tur+eng')
        return text if text.strip() else None
    except Exception as e:
        print(f"Görselden metin çıkarma hatası (OCR): {e}")
        return None

def read_txt(filepath):
    """TXT dosyasından metin okur."""
    try:
        with open(filepath, 'r', encoding='utf-8') as f:
            return f.read()
    except Exception as e:
        print(f"TXT okuma hatası: {e}")
        return None

# --- LLM Analiz Fonksiyonu ---

def analyze_with_llm(text_content):
    """
    Verilen metni DeepSeek API'ye gönderir ve rekabet ihlali analizi ister.
    """
    if not LLM_API_KEY:
        return "LLM API anahtarı eksik. Lütfen .env dosyanızı kontrol edin."

    DEEPSEEK_API_URL = "https://api.deepseek.com/v1/chat/completions"

    prompt = f"""
    Aşağıdaki metni dikkatlice inceleyin ve rekabet ihlali olabilecek herhangi bir ifade, anlaşma, davranış veya durum içerip içermediğini belirleyin.
    Eğer rekabet ihlali varsa, lütfen her bir ihlali ayrı bir madde halinde belirtin. Her ihlal maddesi için:
    1. İhlalin türünü (kartel, tekel, hakim durumun kötüye kullanılması, dikey kısıtlamalar vb.) ve nedenini açıklayın.
    2. İhlale yol açtığını düşündüğünüz **orijinal metin pasajını veya anahtar cümleyi** çift tırnak içinde ("...") belirtin. LLM'in kendisinin bu ilgili pasajı tespit etmesi önemlidir. Eğer çok sayfalı bir belgeden geliyorsa ve tespit edebiliyorsa, tahmini sayfa numarasını da parantez içinde "(Sayfa X)" şeklinde ekleyin.
    3. Analizinizin sonunda, 'Metin Kaynağı Referansları' başlığı altında, bu analizdeki ihlal tespitlerine temel oluşturan orijinal metin pasajlarının bir özet listesini ekleyin. Her bir pasajı, "[Ref. X]: 'Orjinal Metinden İlgili Cümle/Paragraf' (Sayfa Y)" formatında listeyin (Sayfa Y kısmı isteğe bağlı, LLM'in tespitine bağlıdır).

    Eğer metinde rekabet ihlali yoksa, 'Metinde rekabet ihlali bulunmamaktadır.' şeklinde kısa ve net bir cevap verin.
    Cevabınızı sade, sadece analiz sonucunu içerecek şekilde formatlayın. Başka hiçbir ek bilgi veya girişe gerek yoktur.

    Metin:
    ---
    {text_content}
    ---

    Analiz Sonucu:
    """

    headers = {
        "Content-Type": "application/json",
        "Authorization": f"Bearer {LLM_API_KEY}"
    }

    data = {
        "model": "deepseek-chat",
        "messages": [
            {"role": "user", "content": prompt}
        ],
        "max_tokens": 2000, # LLM'den beklenen maksimum yanıt uzunluğu
        "temperature": 0.5, # Yaratıcılık/rastgelelik (0.0-1.0 arası)
        "top_p": 1,         # Örnekleme stratejisi
        "stream": False     # Yanıtın tek seferde mi yoksa parça parça mı geleceği
    }

    try:
        response = requests.post(DEEPSEEK_API_URL, headers=headers, json=data)
        response.raise_for_status() # HTTP hataları için istisna fırlat (4xx veya 5xx)

        llm_response = response.json()
        
        if 'choices' in llm_response and len(llm_response['choices']) > 0:
            if 'message' in llm_response['choices'][0] and 'content' in llm_response['choices'][0]['message']:
                return llm_response['choices'][0]['message']['content']
            else:
                return "DeepSeek'den geçerli yanıt içeriği alınamadı."
        elif 'error' in llm_response:
            return f"DeepSeek API hatası: {llm_response['error'].get('message', 'Bilinmeyen hata')}"
        else:
            return f"DeepSeek'den beklenmedik bir yanıt formatı alındı: {llm_response}"

    except requests.exceptions.HTTPError as http_err:
        print(f"HTTP hatası oluştu: {http_err} - Yanıt: {response.text}")
        return f"LLM servisi ile iletişimde HTTP hatası oluştu: {http_err.response.status_code}. Detay: {http_err.response.text}"
    except requests.exceptions.ConnectionError as conn_err:
        print(f"Bağlantı hatası oluştu: {conn_err}")
        return f"LLM servisine bağlanılamadı: {conn_err}. İnternet bağlantınızı ve API URL'nizi kontrol edin."
    except requests.exceptions.Timeout as timeout_err:
        print(f"Zaman aşımı hatası oluştu: {timeout_err}")
        return f"LLM servisi zaman aşımına uğradı. Lütfen tekrar deneyin."
    except requests.exceptions.RequestException as req_err:
        print(f"Genel istek hatası oluştu: {req_err}")
        return f"LLM servisine istek gönderilirken bir hata oluştu: {req_err}"
    except KeyError as ke:
        print(f"Yanıt ayrıştırma hatası (KeyError): {ke} - Tam yanıt: {llm_response}")
        return f"LLM yanıtını ayrıştırırken hata oluştu (beklenen anahtar bulunamadı). Yanıt formatı değişmiş olabilir."
    except Exception as e:
        print(f"LLM analizinde beklenmeyen bir hata oluştu: {e}")
        return f"LLM analizinde beklenmeyen bir hata oluştu: {e}"


@app.route('/')
def index():
    """Ana sayfayı render eder."""
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload_file():
    """
    Kullanıcıdan gelen dosyaları alır, metin çıkarır
    ve DeepSeek LLM'e analiz için gönderir.
    """
    if 'file' not in request.files:
        return jsonify({'error': 'Hiçbir dosya yüklenmedi'}), 400

    files = request.files.getlist('file') # Birden fazla dosya al
    
    combined_text = []
    
    for file in files:
        if file.filename == '':
            continue # Boş dosya adlarını atla

        if file and allowed_file(file.filename):
            original_filename = file.filename
            file_extension = original_filename.rsplit('.', 1)[1].lower()
            filepath = os.path.join(app.config['UPLOAD_FOLDER'], original_filename)
            file.save(filepath) # Dosyayı önce geçici olarak diske kaydet
            
            extracted_text = None
            try:
                if file_extension in ['doc', 'docx']:
                    extracted_text = read_docx(filepath)
                elif file_extension in ['xls', 'xlsx']:
                    extracted_text = read_xlsx(filepath)
                elif file_extension == 'pdf':
                    extracted_text = read_pdf(filepath)
                elif file_extension in ['png', 'jpg', 'jpeg']:
                    extracted_text = read_image_text(filepath)
                elif file_extension == 'txt':
                    extracted_text = read_txt(filepath)
                
                if extracted_text:
                    combined_text.append(extracted_text)
                else:
                    return jsonify({'error': f'Dosya okunamadı veya metin çıkarılamadı: {original_filename}. '
                                             f'Lütfen dosyanın içeriğini veya formatını kontrol edin.'}), 500

            except Exception as e:
                print(f"Dosya işleme hatası: {original_filename} - Hata: {e}")
                return jsonify({'error': f'Dosya işlenirken bir hata oluştu: {original_filename} - Detay: {e}'}), 500
            finally:
                # İşlem bittikten sonra yüklenen dosyayı sil
                if os.path.exists(filepath):
                    os.remove(filepath)
        else:
            return jsonify({'error': f'Desteklenmeyen dosya türü veya boş dosya adı: {file.filename}'}), 400
    
    if not combined_text:
        return jsonify({'error': 'Yüklenen dosyalardan hiç metin çıkarılamadı.'}), 500

    full_text_content = "\n\n".join(combined_text)
    
    # LLM analizini başlat
    analysis_result = analyze_with_llm(full_text_content)
    
    return jsonify({'analysis_result': analysis_result})

if __name__ == '__main__':
    # Flask uygulamasını başlatır. debug=True geliştirme aşamasında hataları görmenizi sağlar.
    app.run(debug=True)