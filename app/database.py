from sqlalchemy import create_engine
from sqlalchemy.ext.declarative import declarative_base
from sqlalchemy.orm import sessionmaker
import os
from dotenv import load_dotenv

# .env dosyasını yükle
load_dotenv()

# Veritabanı bağlantı URL'i
DATABASE_URL = os.getenv("DATABASE_URL")

# SQLAlchemy engine oluştur
engine = create_engine(DATABASE_URL, echo=True)

# Session factory oluştur
SessionLocal = sessionmaker(autocommit=False, autoflush=False, bind=engine)

# Base class oluştur
Base = declarative_base()

# Dependency: Her request için DB session
def get_db():
    db = SessionLocal()
    try:
        yield db
    finally:
        db.close()