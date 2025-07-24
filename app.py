import os
from flask import Flask, render_template, request, jsonify
from docx import Document
from openpyxl import load_workbook
from PyPDF2 import PdfReader
from PIL import Image
import pytesseract
import requests
from dotenv import load_dotenv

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
# LLM_API_URL artık doğrudan fonksiyon içinde tanımlanacak, .env'den çekilmiyor

if not LLM_API_KEY:
    print("UYARI: LLM_API_KEY ortam değişkeni ayarlanmamış. LLM analizi çalışmayabilir.")

# Desteklenen dosya uzantıları
ALLOWED_EXTENSIONS = {'doc', 'docx', 'xls', 'xlsx', 'pdf', 'png', 'jpg', 'jpeg'}

def allowed_file(filename):
    return '.' in filename and \
           filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

def read_docx(filepath):
    """DOCX dosyasından metin çıkarır."""
    try:
        document = Document(filepath)
        return "\n".join([paragraph.text for paragraph in document.paragraphs])
    except Exception as e:
        print(f"DOCX okuma hatası: {e}")
        return ""

def read_xlsx(filepath):
    """XLSX dosyasından metin çıkarır."""
    try:
        workbook = load_workbook(filepath)
        text_content = []
        for sheet_name in workbook.sheetnames:
            sheet = workbook[sheet_name]
            for row in sheet.iter_rows():
                for cell in row:
                    if cell.value is not None:
                        text_content.append(str(cell.value))
        return "\n".join(text_content)
    except Exception as e:
        print(f"XLSX okuma hatası: {e}")
        return ""

def read_pdf(filepath):
    """PDF dosyasından metin çıkarır."""
    try:
        reader = PdfReader(filepath)
        text_content = []
        for page in reader.pages:
            text_content.append(page.extract_text())
        return "\n".join(text_content)
    except Exception as e:
        print(f"PDF okuma hatası: {e}")
        return ""

def read_image_text(filepath):
    """Görselden metin çıkarır (OCR)."""
    try:
        # Tesseract'ın sistem PATH'inde olduğundan emin olmalısın
        # pytesseract.pytesseract.tesseract_cmd = r'<TESSERACT_KURULU_OLDUĞU_YOL>\tesseract.exe'
        # Örneğin: pytesseract.pytesseract.tesseract_cmd = r'C:\Program Files\Tesseract-OCR\tesseract.exe'
        return pytesseract.image_to_string(Image.open(filepath), lang='tur+eng')
    except Exception as e:
        print(f"Görselden metin çıkarma hatası (OCR): {e}")
        return ""

def analyze_with_llm(text_content):
    """
    Verilen metni DeepSeek API'ye gönderir ve rekabet ihlali analizi ister.
    """
    if not LLM_API_KEY:
        return "LLM API anahtarı eksik. Lütfen .env dosyanızı kontrol edin."

    # DeepSeek API URL'sini doğrudan burada tanımlıyoruz
    DEEPSEEK_API_URL = "https://api.deepseek.com/v1/chat/completions"

    prompt = f"""
    Aşağıdaki metni dikkatlice inceleyin ve rekabet ihlali olabilecek herhangi bir ifade, anlaşma, davranış veya durum içerip içermediğini belirleyin.
    Eğer rekabet ihlali varsa, lütfen ihlalin türünü (kartel, tekel, hakim durumun kötüye kullanılması, dikey kısıtlamalar vb.) ve nedenini açıklayın.
    Eğer rekabet ihlali yoksa, 'Metinde rekabet ihlali bulunmamaktadır.' şeklinde kısa ve net bir cevap verin.
    Cevabınızı sade, sadece analiz sonucunu içerecek şekilde formatlayın. Başka hiçbir ek bilgi veya girişe gerek yoktur.

    Metin:
    ---
    {text_content[:10000]} # DeepSeek'in token limitine göre ayarlayın (genellikle daha yüksek olabilir, ama bu güvenli bir başlangıç)
    ---

    Analiz Sonucu:
    """

    headers = {
        "Content-Type": "application/json",
        "Authorization": f"Bearer {LLM_API_KEY}"
    }

    # DeepSeek API isteği için gereken gövde (body) - OpenAI formatına benzer
    data = {
        "model": "deepseek-chat", # DeepSeek'in sohbet modeli
        "messages": [
            {"role": "user", "content": prompt}
        ],
        "max_tokens": 1000, # LLM'den beklenen maksimum yanıt uzunluğu
        "temperature": 0.5, # Yaratıcılık/rastgelelik (0.0-1.0 arası)
        "top_p": 1,
        "stream": False
    }

    try:
        response = requests.post(DEEPSEEK_API_URL, headers=headers, json=data) # Burada sabit URL kullanıldı
        response.raise_for_status() # HTTP hataları için istisna fırlat (4xx veya 5xx)

        llm_response = response.json()
        
        # DeepSeek'den gelen yanıtı ayrıştırma (OpenAI formatına benzer)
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
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload_file():
    if 'file' not in request.files:
        return jsonify({'error': 'Hiçbir dosya yüklenmedi'}), 400

    files = request.files.getlist('file') # Birden fazla dosya al
    
    combined_text = []
    
    for file in files:
        if file.filename == '':
            continue # Boş dosya adlarını atla

        if file and allowed_file(file.filename):
            original_filename = file.filename
            filepath = os.path.join(app.config['UPLOAD_FOLDER'], original_filename)
            file.save(filepath)
            
            file_extension = original_filename.rsplit('.', 1)[1].lower()

            text = ""
            if file_extension in ['doc', 'docx']:
                text = read_docx(filepath)
            elif file_extension in ['xls', 'xlsx']:
                text = read_xlsx(filepath)
            elif file_extension == 'pdf':
                text = read_pdf(filepath)
            elif file_extension in ['png', 'jpg', 'jpeg']:
                text = read_image_text(filepath)
            
            if text:
                combined_text.append(text)
            else:
                return jsonify({'error': f'Dosya okunamadı veya metin çıkarılamadı: {original_filename}'}), 500
        else:
            return jsonify({'error': 'Desteklenmeyen dosya türü veya boş dosya adı'}), 400
    
    if not combined_text:
        return jsonify({'error': 'Yüklenen dosyalardan hiç metin çıkarılamadı.'}), 500

    full_text_content = "\n\n".join(combined_text)
    
    analysis_result = analyze_with_llm(full_text_content)
    
    return jsonify({'analysis_result': analysis_result})

if __name__ == '__main__':
    # Tesseract'ın yolu sistem PATH'inde değilse buraya ekleyin
    # Örneğin: pytesseract.pytesseract.tesseract_cmd = r'C:\Program Files\Tesseract-OCR\tesseract.exe'
    app.run(debug=True)