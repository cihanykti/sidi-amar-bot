import io
import json
import os
import re
from datetime import datetime

import gspread
from google.oauth2.service_account import Credentials
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from telegram import (
    Update,
    BotCommand,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    ReplyKeyboardMarkup,
)
from telegram.ext import (
    Application,
    CommandHandler,
    CallbackQueryHandler,
    MessageHandler,
    ContextTypes,
    filters,
)

# ---------------- AYARLAR ----------------
# Tüm gizli bilgiler Railway → Variables üzerinden okunur.
BOT_TOKEN = os.getenv("BOT_TOKEN", "")
SHEET_ID = os.getenv("SHEET_ID", "")
DRIVE_FOLDER_ID = os.getenv("DRIVE_FOLDER_ID", "")  # İsteğe bağlı: fotoğraf klasörü ID'si
CREDENTIALS_DOSYASI = "credentials.json"
KRITIK_ORAN = 0.45  # Son girişin %45'inin altına düşünce uyarı verir
# -----------------------------------------

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive.file",
]
TARIH_DESENI = re.compile(r"\b(\d{2}\.\d{2}\.\d{4})\b")
PARANTEZ_DESENI = re.compile(r"\(([^)]+)\)")
BASLIKLAR = ["Tarih", "İşlem", "Miktar", "Birim", "Açıklama", "Kalan Stok", "Kullanıcı", "Fotoğraf"]
URUN_BASLIKLAR = ["kod", "ad", "birim", "sekme", "kritik", "ana_baslik", "alt_cins"]

HEADER_FONT = Font(bold=True, color="FFFFFF")
HEADER_FILL = PatternFill(start_color="1F4
