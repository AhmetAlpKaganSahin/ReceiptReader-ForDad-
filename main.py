from fastapi import FastAPI, UploadFile, File, Depends, HTTPException
from fastapi.responses import HTMLResponse, FileResponse
from fastapi.staticfiles import StaticFiles
from sqlalchemy.orm import Session
from datetime import datetime
import os
import shutil
from openpyxl import Workbook

from app.database import engine, get_db, Base
from app.models import Receipt
from app.ai_service import extract_receipt_data

# Veritabanı tablolarını oluştur
Base.metadata.create_all(bind=engine)

# FastAPI uygulamasını başlat
app = FastAPI(title="AI Destekli Fiş Okuma SaaS")

# Statik dosyalar için klasör
UPLOAD_DIR = "static/uploads"
os.makedirs(UPLOAD_DIR, exist_ok=True)

# Statik dosya sunumu
app.mount("/static", StaticFiles(directory="static"), name="static")

@app.get("/", response_class=HTMLResponse)
async def read_root():
    """Ana sayfayı döndür"""
    with open("templates/index.html", "r", encoding="utf-8") as f:
        return f.read()

@app.post("/upload")
async def upload_receipt(file: UploadFile = File(...), db: Session = Depends(get_db)):
    """
    Fiş yükleme ve AI ile işleme endpoint'i
    """
    try:
        # Dosya uzantısını kontrol et
        allowed_extensions = [".jpg", ".jpeg", ".png", ".webp"]
        file_extension = os.path.splitext(file.filename)[1].lower()
        
        if file_extension not in allowed_extensions:
            raise HTTPException(status_code=400, detail="Geçersiz dosya formatı. Sadece JPG, PNG, WEBP desteklenir.")
        
        # Benzersiz dosya adı oluştur
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"receipt_{timestamp}{file_extension}"
        file_path = os.path.join(UPLOAD_DIR, filename)
        
        # Dosyayı kaydet
        with open(file_path, "wb") as buffer:
            shutil.copyfileobj(file.file, buffer)
        
        # AI ile fiş bilgilerini çıkar
        extracted_data = extract_receipt_data(file_path)
        
        # Hata kontrolü
        if "error" in extracted_data:
            raise HTTPException(status_code=500, detail=f"AI işleme hatası: {extracted_data['error']}")
        
        # Veritabanına kaydet
        receipt = Receipt(
            company_name=extracted_data.get("company_name"),
            tax_number=extracted_data.get("tax_number"),
            subtotal=extracted_data.get("subtotal"),
            vat=extracted_data.get("vat"),
            total=extracted_data.get("total"),
            receipt_date=datetime.strptime(extracted_data["receipt_date"], "%Y-%m-%d").date() if extracted_data.get("receipt_date") else None,
            file_path=file_path
        )
        
        db.add(receipt)
        db.commit()
        db.refresh(receipt)
        
        return {
            "success": True,
            "message": "Fiş başarıyla yüklendi ve işlendi",
            "data": receipt.to_dict()
        }
        
    except Exception as e:
        # Hata durumunda dosyayı sil
        if os.path.exists(file_path):
            os.remove(file_path)
        raise HTTPException(status_code=500, detail=str(e))

@app.get("/list")
async def list_receipts(db: Session = Depends(get_db)):
    """
    Tüm fişleri listele
    """
    receipts = db.query(Receipt).order_by(Receipt.created_at.desc()).all()
    return {
        "success": True,
        "count": len(receipts),
        "data": [receipt.to_dict() for receipt in receipts]
    }

@app.get("/download-excel")
async def download_excel(db: Session = Depends(get_db)):
    """
    Tüm fişleri Excel dosyası olarak indir
    """
    receipts = db.query(Receipt).order_by(Receipt.created_at.desc()).all()
    
    # Excel workbook oluştur
    wb = Workbook()
    ws = wb.active
    ws.title = "Fişler"
    
    # Başlıklar
    headers = ["ID", "Firma Adı", "VKN", "Matrah", "KDV", "Toplam", "Fiş Tarihi", "Yüklenme Tarihi"]
    ws.append(headers)
    
    # Verileri ekle
    for receipt in receipts:
        ws.append([
            receipt.id,
            receipt.company_name,
            receipt.tax_number,
            receipt.subtotal,
            receipt.vat,
            receipt.total,
            receipt.receipt_date.strftime("%Y-%m-%d") if receipt.receipt_date else "",
            receipt.created_at.strftime("%Y-%m-%d %H:%M:%S") if receipt.created_at else ""
        ])
    
    # Sütun genişliklerini ayarla
    ws.column_dimensions['A'].width = 8
    ws.column_dimensions['B'].width = 30
    ws.column_dimensions['C'].width = 15
    ws.column_dimensions['D'].width = 12
    ws.column_dimensions['E'].width = 12
    ws.column_dimensions['F'].width = 12
    ws.column_dimensions['G'].width = 15
    ws.column_dimensions['H'].width = 20
    
    # Excel dosyasını kaydet
    excel_path = "static/fisler_raporu.xlsx"
    wb.save(excel_path)
    
    return FileResponse(
        path=excel_path,
        filename=f"fisler_raporu_{datetime.now().strftime('%Y%m%d')}.xlsx",
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=8000)