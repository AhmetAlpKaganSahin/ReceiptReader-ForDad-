from sqlalchemy import Column, Integer, String, Float, Date, DateTime
from sqlalchemy.sql import func
from app.database import Base

class Receipt(Base):
    __tablename__ = "receipts"
    
    id = Column(Integer, primary_key=True, index=True)
    company_name = Column(String(255), nullable=True)
    tax_number = Column(String(50), nullable=True)  # VKN
    subtotal = Column(Float, nullable=True)  # Matrah
    vat = Column(Float, nullable=True)  # KDV
    total = Column(Float, nullable=True)  # Toplam
    receipt_date = Column(Date, nullable=True)  # Fiş Tarihi
    file_path = Column(String(500), nullable=False)  # Dosya Yolu
    created_at = Column(DateTime(timezone=True), server_default=func.now())
    updated_at = Column(DateTime(timezone=True), onupdate=func.now())
    
    def to_dict(self):
        """Model'i dictionary'ye çevir"""
        return {
            "id": self.id,
            "company_name": self.company_name,
            "tax_number": self.tax_number,
            "subtotal": self.subtotal,
            "vat": self.vat,
            "total": self.total,
            "receipt_date": self.receipt_date.isoformat() if self.receipt_date else None,
            "file_path": self.file_path,
            "created_at": self.created_at.isoformat() if self.created_at else None,
            "updated_at": self.updated_at.isoformat() if self.updated_at else None
        }