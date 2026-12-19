import io
import json
import os
import re
from datetime import datetime

import gspread
from google.oauth2.service_account import Credentials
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
# Buluta yüklerken ortam değişkenlerinden okunur; bilgisayarda test ederken sağdaki değerler kullanılır.
BOT_TOKEN =os.getenv"9208682023:AAE2Km8XWR02YeH5fgAJW-yO37Z5L_tBp8U", ""
SHEET_ID =os.getenv"1Qsduwm5SrQks61Fspk5bYrY1cmUwYluwohHT5_rMTx8", ""
CREDENTIALS_DOSYASI = "credentials.json"
# -----------------------------------------

SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]
TARIH_DESENI = re.compile(r"\b(\d{2}\.\d{2}\.\d{4})\b")

HEADER_FONT = Font(bold=True, color="FFFFFF")
HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")

SABIT_KLAVYE = ReplyKeyboardMarkup(
    [["🏠 Ana Menü", "📊 Tüm Stoklar"]],
    resize_keyboard=True,
    is_persistent=True,
)


def kod_olustur(metin: str) -> str:
    cevir = str.maketrans("çğıöşüÇĞİÖŞÜ ", "cgiosuCGIOSU_")
    temiz = metin.strip().translate(cevir).lower()
    return re.sub(r"[^a-z0-9_]", "", temiz)


def sayi_cevir(deger) -> float:
    if deger is None or str(deger).strip() == "":
        return 0.0
    return float(str(deger).strip().replace(",", "."))


def sheets_baglan():
    env_json = os.getenv("GOOGLE_CREDS_JSON")
    if env_json:
        info = json.loads(env_json)
        creds = Credentials.from_service_account_info(info, scopes=SCOPES)
    else:
        creds = Credentials.from_service_account_file(CREDENTIALS_DOSYASI, scopes=SCOPES)
    gc = gspread.authorize(creds)
    return gc.open_by_key(SHEET_ID)


def urunler_sekmesi_hazirla(sh):
    try:
        ws = sh.worksheet("Urunler")
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title="Urunler", rows=100, cols=4)
        ws.append_row(["kod", "ad", "birim", "sekme"])
        ws.append_row(["yag", "Yağ", "L", "Yağ"])
        ws.append_row(["mazot", "Mazot", "L", "Mazot"])
    return ws


def urunleri_yukle(sh) -> dict:
    ws = urunler_sekmesi_hazirla(sh)
    satirlar = ws.get_all_values()
    urunler = {}
    for row in satirlar[1:]:
        if len(row) >= 4 and row[0].strip():
            kod = row[0].strip()
            urunler[kod] = {
                "ad": row[1].strip(),
                "birim": row[2].strip(),
                "sekme": row[3].strip(),
            }
    return urunler


def urun_sekmesi_hazirla(sh, sekme_adi: str):
    try:
        ws = sh.worksheet(sekme_adi)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=sekme_adi, rows=1000, cols=6)
        ws.append_row(["Tarih", "İşlem", "Miktar", "Birim", "Açıklama", "Kalan Stok"])
    return ws


def stok_hesapla(ws):
    satirlar = ws.get_all_values()
    toplam_giris = 0.0
    toplam_cikis = 0.0
    son_tarih = "-"

    for row in satirlar[1:]:
        if len(row) < 3 or not row[2].strip():
            continue
        tarih, islem, miktar = row[0], row[1], sayi_cevir(row[2])
        if islem == "GİRİŞ":
            toplam_giris += miktar
        elif islem == "ÇIKIŞ":
            toplam_cikis += miktar
        son_tarih = tarih

    return toplam_giris, toplam_cikis, toplam_giris - toplam_cikis, son_tarih


def kayit_ekle(urun_kod: str, islem_tipi: str, miktar: float, tarih: str, aciklama: str):
    sh = sheets_baglan()
    urunler = urunleri_yukle(sh)
    bilgi = urunler[urun_kod]
    ws = urun_sekmesi_hazirla(sh, bilgi["sekme"])

    _, _, mevcut_kalan, _ = stok_hesapla(ws)
    yeni_kalan = mevcut_kalan + miktar if islem_tipi == "GİRİŞ" else mevcut_kalan - miktar

    ws.append_row([tarih, islem_tipi, miktar, bilgi["birim"], aciklama, yeni_kalan])
    return yeni_kalan, bilgi


def excel_olustur_bayt(ws, bilgi: dict) -> io.BytesIO:
    wb = Workbook()
    sayfa = wb.active
    sayfa.title = bilgi["sekme"][:31]

    satirlar = ws.get_all_values()
    for i, row in enumerate(satirlar, start=1):
        sayfa.append(row)
        if i == 1:
            for cell in sayfa[1]:
                cell.font = HEADER_FONT
                cell.fill = HEADER_FILL

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer


def tum_stok_metni(sh, urunler: dict) -> str:
    satirlar = ["📊 **Tüm Stoklar:**"]
    for kod, bilgi in urunler.items():
        try:
            ws = sh.worksheet(bilgi["sekme"])
            _, _, kalan, son_tarih = stok_hesapla(ws)
            satirlar.append(f"• {bilgi['ad']}: **{kalan:g} {bilgi['birim']}** (Son: {son_tarih})")
        except gspread.WorksheetNotFound:
            satirlar.append(f"• {bilgi['ad']}: Kayıt yok")
    return "\n".join(satirlar)


def girdi_cozumle(metin: str):
    tarih_eslesme = TARIH_DESENI.search(metin)
    if tarih_eslesme:
        tarih = tarih_eslesme.group(1)
        metin = metin.replace(tarih, "").strip()
    else:
        tarih = datetime.now().strftime("%d.%m.%Y")

    parcalar = metin.split()
    if not parcalar:
        return None

    miktar = float(parcalar[0].replace(",", "."))
    aciklama = " ".join(parcalar[1:]) if len(parcalar) > 1 else "-"
    return miktar, tarih, aciklama


# ---------------- MENÜLER ----------------
def ana_menu_klavye(urunler: dict):
    satirlar = []
    for kod, bilgi in urunler.items():
        satirlar.append([InlineKeyboardButton(f"📦 {bilgi['ad']}", callback_data=f"urun:{kod}")])
    satirlar.append([InlineKeyboardButton("➕ Yeni Ürün Ekle", callback_data="yeni_urun")])
    satirlar.append([InlineKeyboardButton("📊 Tüm Stoklar", callback_data="tum_stok")])
    return InlineKeyboardMarkup(satirlar)


def islem_klavye(urun_kod: str):
    return InlineKeyboardMarkup([
        [
            InlineKeyboardButton("➕ Giriş", callback_data=f"islem:{urun_kod}:GİRİŞ"),
            InlineKeyboardButton("➖ Çıkış", callback_data=f"islem:{urun_kod}:ÇIKIŞ"),
        ],
        [
            InlineKeyboardButton("📊 Güncel Stok", callback_data=f"stok:{urun_kod}"),
            InlineKeyboardButton("📁 Excel Al", callback_data=f"excel:{urun_kod}"),
        ],
        [InlineKeyboardButton("⬅️ Ana Menü", callback_data="ana_menu")],
    ])


# ---------------- HANDLERLAR ----------------
async def menu_ayarla(application: Application):
    await application.bot.set_my_commands([
        BotCommand("menu", "Ana menüyü aç"),
        BotCommand("start", "Botu başlat"),
    ])


async def menu_goster(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data.clear()
    sh = sheets_baglan()
    urunler = urunleri_yukle(sh)
    await update.message.reply_text("Stok takip menüsü hazır 👇", reply_markup=SABIT_KLAVYE)
    await update.message.reply_text("İşlem yapmak istediğin ürünü seç:", reply_markup=ana_menu_klavye(urunler))


async def buton_tiklandi(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    veri = query.data

    sh = sheets_baglan()
    urunler = urunleri_yukle(sh)

    if veri == "ana_menu":
        context.user_data.clear()
        await query.edit_message_text("İşlem yapmak istediğin ürünü seç:", reply_markup=ana_menu_klavye(urunler))

    elif veri == "yeni_urun":
        context.user_data.clear()
        context.user_data["mod"] = "yeni_urun"
        await query.edit_message_text(
            "Yeni ürünün **adını ve birimini** yaz.\n\n"
            "Örnekler:\n"
            "• `Demir kg`\n"
            "• `Çimento torba`\n"
            "• `Tuğla adet`\n"
            "(Birim yazmazsan otomatik `adet` olur.)",
            parse_mode="Markdown",
            reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("❌ İptal", callback_data="ana_menu")]]),
        )

    elif veri.startswith("urun:"):
        urun_kod = veri.split(":")[1]
        bilgi = urunler[urun_kod]
        context.user_data.clear()
        await query.edit_message_text(
            f"📌 **{bilgi['ad']}** seçildi. Ne yapmak istiyorsun?",
            parse_mode="Markdown",
            reply_markup=islem_klavye(urun_kod),
        )

    elif veri.startswith("islem:"):
        _, urun_kod, islem_tipi = veri.split(":")
        bilgi = urunler[urun_kod]
        context.user_data.clear()
        context.user_data["urun_kod"] = urun_kod
        context.user_data["islem_tipi"] = islem_tipi
        ornek = "300 İlk sevkiyat" if islem_tipi == "GİRİŞ" else "10 12.12.2026 şantiye"
        await query.edit_message_text(
            f"{bilgi['ad']} — **{islem_tipi}** miktarını yaz ({bilgi['birim']}).\n\n"
            f"Tarih ve açıklama isteğe bağlıdır.\n"
            f"Örnek: `{ornek}`",
            parse_mode="Markdown",
            reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("❌ İptal", callback_data=f"urun:{urun_kod}")]]),
        )

    elif veri.startswith("stok:"):
        urun_kod = veri.split(":")[1]
        bilgi = urunler[urun_kod]
        ws = urun_sekmesi_hazirla(sh, bilgi["sekme"])
        giris, cikis, kalan, son_tarih = stok_hesapla(ws)
        await query.edit_message_text(
            f"📊 **{bilgi['ad']} Durumu**\n"
            f"Toplam Giriş: {giris:g} {bilgi['birim']}\n"
            f"Toplam Çıkış: {cikis:g} {bilgi['birim']}\n"
            f"Kalan Stok: **{kalan:g} {bilgi['birim']}**\n"
            f"Son İşlem: {son_tarih}",
            parse_mode="Markdown",
            reply_markup=islem_klavye(urun_kod),
        )

    elif veri.startswith("excel:"):
        urun_kod = veri.split(":")[1]
        bilgi = urunler[urun_kod]
        ws = urun_sekmesi_hazirla(sh, bilgi["sekme"])
        dosya = excel_olustur_bayt(ws, bilgi)
        await query.message.reply_document(document=dosya, filename=f"{urun_kod}_stok.xlsx")

    elif veri == "tum_stok":
        await query.edit_message_text(
            tum_stok_metni(sh, urunler),
            parse_mode="Markdown",
            reply_markup=ana_menu_klavye(urunler),
        )


async def mesaj_geldi(update: Update, context: ContextTypes.DEFAULT_TYPE):
    metin = update.message.text.strip()
    sh = sheets_baglan()
    urunler = urunleri_yukle(sh)

    if metin == "🏠 Ana Menü":
        context.user_data.clear()
        await update.message.reply_text("İşlem yapmak istediğin ürünü seç:", reply_markup=ana_menu_klavye(urunler))
        return

    if metin == "📊 Tüm Stoklar":
        context.user_data.clear()
        await update.message.reply_text(
            tum_stok_metni(sh, urunler),
            parse_mode="Markdown",
            reply_markup=ana_menu_klavye(urunler),
        )
        return

    if context.user_data.get("mod") == "yeni_urun":
        parcalar = metin.split()
        if not parcalar:
            await update.message.reply_text("Lütfen bir ürün adı yaz. Örnek: `Demir kg`", parse_mode="Markdown")
            return
        ad = parcalar[0].capitalize() if len(parcalar) == 1 else " ".join(parcalar[:-1]).strip().title()
        birim = "adet" if len(parcalar) == 1 else parcalar[-1].strip()
        kod = kod_olustur(ad)

        if not kod:
            await update.message.reply_text("Geçerli bir ürün adı yaz.")
            return

        if kod in urunler:
            context.user_data.clear()
            await update.message.reply_text(
                f"ℹ️ **{urunler[kod]['ad']}** zaten listede var.",
                parse_mode="Markdown",
                reply_markup=ana_menu_klavye(urunler),
            )
            return

        ws_urunler = urunler_sekmesi_hazirla(sh)
        ws_urunler.append_row([kod, ad, birim, ad])
        urun_sekmesi_hazirla(sh, ad)
        urunler = urunleri_yukle(sh)
        context.user_data.clear()

        await update.message.reply_text(
            f"✅ **{ad}** ({birim}) eklendi ve Google Sheets'te sekmesi açıldı!",
            parse_mode="Markdown",
            reply_markup=ana_menu_klavye(urunler),
        )
        return

    urun_kod = context.user_data.get("urun_kod")
    islem_tipi = context.user_data.get("islem_tipi")

    if not urun_kod or not islem_tipi:
        await update.message.reply_text("İşlem yapmak için ürün seç:", reply_markup=ana_menu_klavye(urunler))
        return

    try:
        sonuc = girdi_cozumle(metin)
        if not sonuc:
            await update.message.reply_text("Lütfen en azından miktarı yaz. Örnek: `10` veya `10 12.12.2026 bakım`", parse_mode="Markdown")
            return
        miktar, tarih, aciklama = sonuc
        kalan, bilgi = kayit_ekle(urun_kod, islem_tipi, miktar, tarih, aciklama)
        context.user_data.clear()
        await update.message.reply_text(
            f"✅ **{bilgi['ad']} — {islem_tipi}** kaydedildi\n"
            f"Tarih: {tarih}\n"
            f"Miktar: {miktar:g} {bilgi['birim']}\n"
            f"Açıklama: {aciklama}\n"
            f"📊 Güncel {bilgi['ad']} stoku: **{kalan:g} {bilgi['birim']}**",
            parse_mode="Markdown",
            reply_markup=InlineKeyboardMarkup([
                [InlineKeyboardButton(f"↩️ {bilgi['ad']} Menüsü", callback_data=f"urun:{urun_kod}")],
                [InlineKeyboardButton("🏠 Ana Menü", callback_data="ana_menu")],
            ]),
        )
    except ValueError:
        await update.message.reply_text("Miktar sayısal olmalı. Örnek: `10` veya `10,5 12.12.2026 bakım`", parse_mode="Markdown")


def main():
    if BOT_TOKEN == "BURAYA_TOKEN_YAZIN" or SHEET_ID == "BURAYA_SHEET_ID_YAZIN":
        print("HATA: BOT_TOKEN ve SHEET_ID değerlerini doldurup kaydet.", flush=True)
        return

    app = Application.builder().token(BOT_TOKEN).post_init(menu_ayarla).build()
    app.add_handler(CommandHandler("start", menu_goster))
    app.add_handler(CommandHandler("menu", menu_goster))
    app.add_handler(CallbackQueryHandler(buton_tiklandi))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, mesaj_geldi))

    print("Bot Google Sheets modunda çalışıyor...", flush=True)
    app.run_polling()


if __name__ == "__main__":
    main()
