import google.generativeai as genai
import os
import json
from PIL import Image
from dotenv import load_dotenv

load_dotenv()

# Gemini API'yi yapılandır
genai.configure(api_key=os.getenv("GEMINI_API_KEY"))

# Gemini 1.5 Flash modelini kullan
model = genai.GenerativeModel('gemini-2.5-flash-lite')

def extract_receipt_data(image_path: str) -> dict:
    """
    Fiş görüntüsünden bilgileri çıkarır ve JSON formatında döner.
    
    Args:
        image_path: Fiş görüntüsünün dosya yolu
        
    Returns:
        dict: Çıkarılan fiş bilgileri
    """
    try:
        # Görüntüyü aç
        img = Image.open(image_path)
        
        # Gemini için prompt hazırla
        prompt = """
Bu fiş görüntüsünden aşağıdaki bilgileri çıkar ve sadece JSON formatında döndür.
ÖNEMLI: Matrah + KDV = Toplam eşitliğini kontrol et. Eğer tutmazsa, tutarlı olacak şekilde düzelt.

JSON formatı:
{
    "company_name": "Firma adı",
    "tax_number": "VKN (Vergi Kimlik Numarası)",
    "subtotal": 100.00,
    "vat": 18.00,
    "total": 118.00,
    "receipt_date": "2024-01-15"
}

Kurallar:
- Tüm para değerlerini ondalık sayı olarak ver (float)
- Tarih formatı: YYYY-MM-DD
- Eğer bir bilgi bulunamazsa null döndür
- Matrah + KDV = Toplam kontrolünü yap
- Sadece JSON döndür, başka açıklama ekleme
"""
        
        # Gemini'ye sorgu gönder
        response = model.generate_content([prompt, img])
        
        # JSON yanıtını parse et
        response_text = response.text.strip()
        
        # Markdown kod bloklarını temizle
        if response_text.startswith("```json"):
            response_text = response_text[7:]
        if response_text.startswith("```"):
            response_text = response_text[3:]
        if response_text.endswith("```"):
            response_text = response_text[:-3]
        
        response_text = response_text.strip()
        
        # JSON'u parse et
        data = json.loads(response_text)
        
        # Matrah + KDV = Toplam kontrolü
        if data.get("subtotal") is not None and data.get("vat") is not None:
            calculated_total = round(data["subtotal"] + data["vat"], 2)
            if data.get("total") is not None:
                # Toplam varsa kontrol et, farklıysa hesaplananı kullan
                if abs(data["total"] - calculated_total) > 0.01:
                    print(f"UYARI: Toplam tutarsızlığı düzeltildi. Orijinal: {data['total']}, Hesaplanan: {calculated_total}")
                    data["total"] = calculated_total
            else:
                # Toplam yoksa hesapla
                data["total"] = calculated_total
        
        return data
        
    except json.JSONDecodeError as e:
        print(f"JSON Parse Hatası: {e}")
        print(f"Gelen yanıt: {response_text}")
        return {
            "error": "JSON parse hatası",
            "raw_response": response_text
        }
    except Exception as e:
        print(f"Genel Hata: {e}")
        return {
            "error": str(e)
        }