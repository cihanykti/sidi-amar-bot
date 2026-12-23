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


def kullanici_adi_al(user) -> str:
    if not user:
        return "-"
    ad = (user.full_name or "").strip()
    if user.username:
        return f"{ad} (@{user.username})" if ad else f"@{user.username}"
    return ad or str(user.id)


def otomatik_baslik_cikar(ad: str):
    temiz = ad.strip()
    parantez = PARANTEZ_DESENI.search(temiz)
    cins = ""
    if parantez:
        deger = parantez.group(1).strip()
        cins = f"{deger} cm" if deger.isdigit() else deger

    parcalar = temiz.split()
    if len(parcalar) >= 2 and (parantez or parcalar[0].lower() in ("tuğla", "tugla", "seramik", "çimento", "cimento")):
        return parcalar[0].title(), cins
    return temiz, cins


def kisa_ad_bul(ad: str, ana_baslik: str) -> str:
    if ad.lower().startswith(ana_baslik.lower() + " "):
        return ad[len(ana_baslik):].strip()
    return ad


def guvenli_sekme_adi(ad: str) -> str:
    temiz = re.sub(r"[\\/*?:\[\]]", "_", ad).strip()
    return (temiz or "Sayfa")[:31]


def sutun_genislik_ayarla(sayfa):
    for col in sayfa.columns:
        max_len = 10
        col_letter = col[0].column_letter
        for cell in col:
            if cell.value is not None:
                max_len = max(max_len, len(str(cell.value)) + 2)
        sayfa.column_dimensions[col_letter].width = min(max_len, 40)


def creds_al():
    env_json = os.getenv("GOOGLE_CREDS_JSON")
    if env_json:
        info = json.loads(env_json)
        return Credentials.from_service_account_info(info, scopes=SCOPES)
    return Credentials.from_service_account_file(CREDENTIALS_DOSYASI, scopes=SCOPES)


def sheets_baglan():
    gc = gspread.authorize(creds_al())
    return gc.open_by_key(SHEET_ID)


def drive_yukle(foto_bayt: bytes, dosya_adi: str) -> str:
    if not DRIVE_FOLDER_ID:
        return ""
    service = build("drive", "v3", credentials=creds_al())
    meta = {"name": dosya_adi, "parents": [DRIVE_FOLDER_ID]}
    media = MediaIoBaseUpload(io.BytesIO(foto_bayt), mimetype="image/jpeg", resumable=False)
    dosya = service.files().create(
        body=meta,
        media_body=media,
        fields="id, webViewLink",
    ).execute()
    service.permissions().create(
        fileId=dosya["id"],
        body={"type": "anyone", "role": "reader"},
    ).execute()
    return dosya.get("webViewLink", "")


def urunler_sekmesi_hazirla(sh):
    try:
        ws = sh.worksheet("Urunler")
        header = ws.row_values(1)
        if len(header) < len(URUN_BASLIKLAR):
            if ws.col_count < len(URUN_BASLIKLAR):
                ws.add_cols(len(URUN_BASLIKLAR) - ws.col_count)
            ws.update(range_name="A1:G1", values=[URUN_BASLIKLAR])
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title="Urunler", rows=100, cols=len(URUN_BASLIKLAR))
        ws.append_row(URUN_BASLIKLAR)
        ws.append_row(["yag", "Yağ", "L", "Yağ", "0", "Yağ", ""])
        ws.append_row(["mazot", "Mazot", "L", "Mazot", "0", "Mazot", ""])
    return ws


def urunleri_yukle(sh) -> dict:
    ws = urunler_sekmesi_hazirla(sh)
    satirlar = ws.get_all_values()
    urunler = {}
    for idx, row in enumerate(satirlar[1:], start=2):
        if len(row) >= 4 and row[0].strip():
            kod = row[0].strip()
            ad = row[1].strip()
            kritik = 0.0
            if len(row) >= 5 and row[4].strip():
                try:
                    kritik = sayi_cevir(row[4])
                except ValueError:
                    kritik = 0.0

            oto_baslik, oto_cins = otomatik_baslik_cikar(ad)
            ana_baslik = row[5].strip() if len(row) >= 6 and row[5].strip() else oto_baslik
            alt_cins = row[6].strip() if len(row) >= 7 and row[6].strip() else oto_cins

            urunler[kod] = {
                "ad": ad,
                "birim": row[2].strip(),
                "sekme": row[3].strip(),
                "kritik": kritik,  # 0 ise otomatik: son girişin %45'i
                "ana_baslik": ana_baslik,
                "ana_kod": kod_olustur(ana_baslik),
                "alt_cins": alt_cins,
                "satir": idx,
            }
    return urunler


def kategorileri_grupla(urunler: dict) -> dict:
    gruplar = {}
    for kod, bilgi in urunler.items():
        ak = bilgi["ana_kod"]
        if ak not in gruplar:
            gruplar[ak] = {"ad": bilgi["ana_baslik"], "urunler": []}
        gruplar[ak]["urunler"].append((kod, bilgi))
    return gruplar


def urun_sekmesi_hazirla(sh, sekme_adi: str):
    try:
        ws = sh.worksheet(sekme_adi)
        mevcut_baslik = ws.row_values(1)
        if len(mevcut_baslik) < len(BASLIKLAR):
            if ws.col_count < len(BASLIKLAR):
                ws.add_cols(len(BASLIKLAR) - ws.col_count)
            ws.update(range_name="A1:H1", values=[BASLIKLAR])
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=sekme_adi, rows=1000, cols=len(BASLIKLAR))
        ws.append_row(BASLIKLAR)
    return ws


def stok_hesapla(ws):
    satirlar = ws.get_all_values()
    toplam_giris = 0.0
    toplam_cikis = 0.0
    son_giris = 0.0
    son_tarih = "-"

    for row in satirlar[1:]:
        if len(row) < 3 or not row[2].strip():
            continue
        tarih, islem, miktar = row[0], row[1], sayi_cevir(row[2])
        if islem == "GİRİŞ":
            toplam_giris += miktar
            son_giris = miktar
        elif islem == "ÇIKIŞ":
            toplam_cikis += miktar
        son_tarih = tarih

    return toplam_giris, toplam_cikis, toplam_giris - toplam_cikis, son_tarih, son_giris


def kritik_esik_bul(bilgi: dict, son_giris: float) -> float:
    if bilgi["kritik"] > 0:
        return bilgi["kritik"]
    return son_giris * KRITIK_ORAN if son_giris > 0 else 0.0


def kayit_ekle(
    urun_kod: str,
    islem_tipi: str,
    miktar: float,
    tarih: str,
    aciklama: str,
    kullanici: str,
    foto_link: str = "",
):
    sh = sheets_baglan()
    urunler = urunleri_yukle(sh)
    bilgi = urunler[urun_kod]
    ws = urun_sekmesi_hazirla(sh, bilgi["sekme"])

    _, _, mevcut_kalan, _, son_giris = stok_hesapla(ws)
    yeni_kalan = mevcut_kalan + miktar if islem_tipi == "GİRİŞ" else mevcut_kalan - miktar
    if islem_tipi == "GİRİŞ":
        son_giris = miktar

    ws.append_row([
        tarih,
        islem_tipi,
        miktar,
        bilgi["birim"],
        aciklama,
        yeni_kalan,
        kullanici,
        foto_link or "-",
    ])
    return yeni_kalan, bilgi, son_giris


def excel_olustur_bayt(ws, bilgi: dict) -> io.BytesIO:
    wb = Workbook()
    sayfa = wb.active
    sayfa.title = guvenli_sekme_adi(bilgi["sekme"])

    satirlar = ws.get_all_values()
    for i, row in enumerate(satirlar, start=1):
        sayfa.append(row)
        if i == 1:
            for cell in sayfa[1]:
                cell.font = HEADER_FONT
                cell.fill = HEADER_FILL

    sutun_genislik_ayarla(sayfa)
    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer


def tum_stok_excel_olustur(sh, urunler: dict) -> io.BytesIO:
    """Özet + her ürünün kendi hareket sekmesi olan tek bir canlı Excel üretir."""
    wb = Workbook()
    ozet = wb.active
    ozet.title = "Tüm Stok Özeti"
    ozet_baslik = [
        "Ana Başlık",
        "Ürün / Marka",
        "Cins / Ebat",
        "Toplam Giriş",
        "Toplam Çıkış",
        "Kalan Stok",
        "Birim",
        "Kritik Sınır",
        "Durum",
        "Son İşlem",
    ]
    ozet.append(ozet_baslik)
    for cell in ozet[1]:
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL

    kullanilan_isimler = {"Tüm Stok Özeti"}

    for kod, bilgi in urunler.items():
        try:
            ws = sh.worksheet(bilgi["sekme"])
            satirlar = ws.get_all_values()
            giris, cikis, kalan, son_tarih, son_giris = stok_hesapla(ws)
            esik = kritik_esik_bul(bilgi, son_giris)
            durum = "KRİTİK" if (esik > 0 and kalan < esik) else "Normal"
        except gspread.WorksheetNotFound:
            satirlar = [BASLIKLAR]
            giris, cikis, kalan, son_tarih, esik = 0.0, 0.0, 0.0, "-", 0.0
            durum = "Kayıt yok"

        ozet.append([
            bilgi["ana_baslik"],
            bilgi["ad"],
            bilgi["alt_cins"] or "-",
            giris,
            cikis,
            kalan,
            bilgi["birim"],
            round(esik, 2) if esik > 0 else "-",
            durum,
            son_tarih,
        ])

        sayfa_adi = guvenli_sekme_adi(bilgi["sekme"])
        sayac = 1
        while sayfa_adi in kullanilan_isimler:
            sayac += 1
            sayfa_adi = f"{guvenli_sekme_adi(bilgi['sekme'])[:28]}_{sayac}"
        kullanilan_isimler.add(sayfa_adi)

        ws_xl = wb.create_sheet(title=sayfa_adi)
        for i, row in enumerate(satirlar, start=1):
            ws_xl.append(row)
            if i == 1:
                for cell in ws_xl[1]:
                    cell.font = HEADER_FONT
                    cell.fill = HEADER_FILL
        sutun_genislik_ayarla(ws_xl)

    sutun_genislik_ayarla(ozet)
    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer


def kategori_stok_metni(sh, kategori_adi: str, liste: list) -> str:
    satirlar = [f"📊 **{kategori_adi} Stok Durumu:**"]
    cins_toplam = {}
    genel_gelen = 0.0
    genel_kalan = 0.0
    varsayilan_birim = liste[0][1]["birim"] if liste else "adet"

    for kod, bilgi in liste:
        kisa = kisa_ad_bul(bilgi["ad"], kategori_adi)
        try:
            ws = sh.worksheet(bilgi["sekme"])
            giris, cikis, kalan, son_tarih, son_giris = stok_hesapla(ws)
            esik = kritik_esik_bul(bilgi, son_giris)
            uyari = " 🚨" if (esik > 0 and kalan < esik) else ""
            satirlar.append(
                f"• {kisa}: **{kalan:g} {bilgi['birim']}**{uyari} "
                f"(Gelen: {giris:g} | Son: {son_tarih})"
            )
            genel_gelen += giris
            genel_kalan += kalan
            cins = bilgi["alt_cins"] or "Diğer"
            if cins not in cins_toplam:
                cins_toplam[cins] = {"kalan": 0.0, "gelen": 0.0, "birim": bilgi["birim"]}
            cins_toplam[cins]["kalan"] += kalan
            cins_toplam[cins]["gelen"] += giris
        except gspread.WorksheetNotFound:
            satirlar.append(f"• {kisa}: Kayıt yok")

    if len(cins_toplam) > 1 or (len(cins_toplam) == 1 and "Diğer" not in cins_toplam):
        satirlar.append(f"\n📌 **{kategori_adi} — Cins / Ebat Toplamları:**")
        for cins in sorted(cins_toplam.keys(), key=lambda s: (int(re.search(r"\d+", s).group()) if re.search(r"\d+", s) else 9999, s)):
            v = cins_toplam[cins]
            satirlar.append(f"• **{cins}:** {v['kalan']:g} {v['birim']} (Gelen: {v['gelen']:g})")

    satirlar.append(f"\n📦 **Toplam {kategori_adi}: {genel_kalan:g} {varsayilan_birim}** (Toplam Gelen: {genel_gelen:g})")
    return "\n".join(satirlar)


def tum_stok_metni(sh, urunler: dict) -> str:
    gruplar = kategorileri_grupla(urunler)
    satirlar = ["📊 **Tüm Stoklar:**"]

    for ak, grp in gruplar.items():
        if len(grp["urunler"]) == 1:
            kod, bilgi = grp["urunler"][0]
            try:
                ws = sh.worksheet(bilgi["sekme"])
                _, _, kalan, son_tarih, son_giris = stok_hesapla(ws)
                esik = kritik_esik_bul(bilgi, son_giris)
                uyari = " 🚨" if (esik > 0 and kalan < esik) else ""
                satirlar.append(f"• {bilgi['ad']}: **{kalan:g} {bilgi['birim']}**{uyari} (Son: {son_tarih})")
            except gspread.WorksheetNotFound:
                satirlar.append(f"• {bilgi['ad']}: Kayıt yok")
        else:
            satirlar.append("\n" + kategori_stok_metni(sh, grp["ad"], grp["urunler"]))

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
    gruplar = kategorileri_grupla(urunler)
    satirlar = []
    for ak, grp in gruplar.items():
        if len(grp["urunler"]) == 1:
            kod, bilgi = grp["urunler"][0]
            satirlar.append([InlineKeyboardButton(f"📦 {bilgi['ad']}", callback_data=f"urun:{kod}")])
        else:
            satirlar.append([InlineKeyboardButton(f"📁 {grp['ad']} ({len(grp['urunler'])})", callback_data=f"kat:{ak}")])
    satirlar.append([InlineKeyboardButton("➕ Yeni Ürün / Başlık Ekle", callback_data="yeni_urun")])
    satirlar.append([InlineKeyboardButton("📊 Tüm Stoklar", callback_data="tum_stok")])
    return InlineKeyboardMarkup(satirlar)


def tum_stok_klavye():
    return InlineKeyboardMarkup([
        [InlineKeyboardButton("📥 Tüm Stoklar Excel İndir", callback_data="tum_stok_excel")],
        [InlineKeyboardButton("⬅️ Ana Menü", callback_data="ana_menu")],
    ])


def kategori_klavye(ana_kod: str, grp: dict):
    satirlar = []
    for kod, bilgi in grp["urunler"]:
        kisa = kisa_ad_bul(bilgi["ad"], grp["ad"])
        satirlar.append([InlineKeyboardButton(f"📦 {kisa}", callback_data=f"urun:{kod}")])
    satirlar.append([InlineKeyboardButton(f"📊 {grp['ad']} Stok Özeti", callback_data=f"katstok:{ana_kod}")])
    satirlar.append([InlineKeyboardButton(f"➕ {grp['ad']} Altına Marka/Ebat Ekle", callback_data=f"kat_ekle:{ana_kod}")])
    satirlar.append([InlineKeyboardButton("⬅️ Ana Menü", callback_data="ana_menu")])
    return InlineKeyboardMarkup(satirlar)


def islem_klavye(urun_kod: str, ana_kod: str, coklu_mu: bool):
    geri_hedef = f"kat:{ana_kod}" if coklu_mu else "ana_menu"
    geri_yazi = "⬅️ Üst Başlığa Dön" if coklu_mu else "⬅️ Ana Menü"
    return InlineKeyboardMarkup([
        [
            InlineKeyboardButton("➕ Giriş", callback_data=f"islem:{urun_kod}:GİRİŞ"),
            InlineKeyboardButton("➖ Çıkış", callback_data=f"islem:{urun_kod}:ÇIKIŞ"),
        ],
        [
            InlineKeyboardButton("📊 Güncel Stok", callback_data=f"stok:{urun_kod}"),
            InlineKeyboardButton("📁 Excel Al", callback_data=f"excel:{urun_kod}"),
        ],
        [
            InlineKeyboardButton("↩️ Son İşlemi Geri Al", callback_data=f"gerial:{urun_kod}"),
            InlineKeyboardButton("🔔 Kritik Seviye", callback_data=f"kritik:{urun_kod}"),
        ],
        [InlineKeyboardButton(geri_yazi, callback_data=geri_hedef)],
    ])


# ---------------- KAYIT TAMAMLAMA ----------------
async def kaydi_tamamla(mesaj_objesi, context, user, foto_link: str = ""):
    bekleyen = context.user_data.get("bekleyen_kayit")
    if not bekleyen:
        return

    urun_kod = bekleyen["urun_kod"]
    islem_tipi = bekleyen["islem_tipi"]
    miktar = bekleyen["miktar"]
    tarih = bekleyen["tarih"]
    aciklama = bekleyen["aciklama"]
    kullanici = kullanici_adi_al(user)

    kalan, bilgi, son_giris = kayit_ekle(
        urun_kod, islem_tipi, miktar, tarih, aciklama, kullanici, foto_link
    )
    context.user_data.clear()

    metin = (
        f"✅ **{bilgi['ad']} — {islem_tipi}** kaydedildi\n"
        f"Tarih: {tarih}\n"
        f"Miktar: {miktar:g} {bilgi['birim']}\n"
        f"Açıklama: {aciklama}\n"
        f"👤 İşlemi Yapan: {kullanici}\n"
        f"📊 Güncel {bilgi['ad']} stoku: **{kalan:g} {bilgi['birim']}**"
    )
    if foto_link:
        metin += f"\n📸 [Fotoğrafı Aç]({foto_link})"

    esik = kritik_esik_bul(bilgi, son_giris)
    if islem_tipi == "ÇIKIŞ" and esik > 0 and kalan < esik:
        kaynak_notu = (
            f"son gelen **{son_giris:g} {bilgi['birim']}** malzemenin %45'i"
            if bilgi["kritik"] <= 0
            else "özel kritik sınır"
        )
        metin += (
            f"\n\n🚨 **KRİTİK STOK UYARISI!**\n"
            f"{bilgi['ad']} stoğu **{esik:g} {bilgi['birim']}** ({kaynak_notu}) altına düştü!"
        )

    klavye = InlineKeyboardMarkup([
        [InlineKeyboardButton(f"↩️ {bilgi['ad']} Menüsü", callback_data=f"urun:{urun_kod}")],
        [InlineKeyboardButton("🏠 Ana Menü", callback_data="ana_menu")],
    ])
    await mesaj_objesi.reply_text(metin, parse_mode="Markdown", reply_markup=klavye, disable_web_page_preview=True)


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
    await update.message.reply_text("İşlem yapmak istediğin başlığı seç:", reply_markup=ana_menu_klavye(urunler))


async def buton_tiklandi(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    veri = query.data

    sh = sheets_baglan()
    urunler = urunleri_yukle(sh)
    gruplar = kategorileri_grupla(urunler)

    if veri == "ana_menu":
        context.user_data.clear()
        await query.edit_message_text("İşlem yapmak istediğin başlığı seç:", reply_markup=ana_menu_klavye(urunler))

    elif veri.startswith("kat:"):
        ana_kod = veri.split(":", 1)[1]
        grp = gruplar[ana_kod]
        context.user_data.clear()
        await query.edit_message_text(
            f"📁 **{grp['ad']}** — alt marka/ebat seç veya toplu stok özetini gör:",
            parse_mode="Markdown",
            reply_markup=kategori_klavye(ana_kod, grp),
        )

    elif veri.startswith("katstok:"):
        ana_kod = veri.split(":", 1)[1]
        grp = gruplar[ana_kod]
        await query.edit_message_text(
            kategori_stok_metni(sh, grp["ad"], grp["urunler"]),
            parse_mode="Markdown",
            reply_markup=kategori_klavye(ana_kod, grp),
        )

    elif veri.startswith("kat_ekle:"):
        ana_kod = veri.split(":", 1)[1]
        grp = gruplar[ana_kod]
        context.user_data.clear()
        context.user_data["mod"] = "yeni_alt_urun"
        context.user_data["ana_baslik"] = grp["ad"]
        context.user_data["ana_kod"] = ana_kod
        await query.edit_message_text(
            f"➕ **{grp['ad']}** altına eklenecek marka / ebat ve birimi yaz:\n\n"
            f"Örnekler:\n"
            f"• `YeniMarka(20) adet`\n"
            f"• `Kale(60x60) m2`\n"
            f"• `Bursa(50kg) torba`\n"
            f"(Birim yazmazsan otomatik `adet` olur.)",
            parse_mode="Markdown",
            reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("❌ İptal", callback_data=f"kat:{ana_kod}")]]),
        )

    elif veri == "yeni_urun":
        context.user_data.clear()
        context.user_data["mod"] = "yeni_urun"
        await query.edit_message_text(
            "Yeni **ana başlık veya alt ürün** yaz:\n\n"
            "• **Tekli ürün:** `Demir kg`\n"
            "• **Alt başlıklı ürün (`/` ile):**\n"
            "  `Seramik / Kale(60x60) m2`\n"
            "  `Çimento / Lafarge(50kg) torba`\n"
            "  `Tuğla / YeniMarka(20) adet`",
            parse_mode="Markdown",
            reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("❌ İptal", callback_data="ana_menu")]]),
        )

    elif veri.startswith("urun:"):
        urun_kod = veri.split(":", 1)[1]
        bilgi = urunler[urun_kod]
        coklu_mu = len(gruplar[bilgi["ana_kod"]]["urunler"]) > 1
        context.user_data.clear()
        ws = urun_sekmesi_hazirla(sh, bilgi["sekme"])
        _, _, _, _, son_giris = stok_hesapla(ws)
        esik = kritik_esik_bul(bilgi, son_giris)
        if bilgi["kritik"] > 0:
            kritik_yazi = f"{esik:g} {bilgi['birim']} (özel)"
        elif esik > 0:
            kritik_yazi = f"{esik:g} {bilgi['birim']} (son girişin %45'i)"
        else:
            kritik_yazi = "Otomatik (ilk girişin %45'i)"
        await query.edit_message_text(
            f"📌 **{bilgi['ad']}** seçildi\n"
            f"🔔 Kritik sınır: {kritik_yazi}\n"
            f"Ne yapmak istiyorsun?",
            parse_mode="Markdown",
            reply_markup=islem_klavye(urun_kod, bilgi["ana_kod"], coklu_mu),
        )

    elif veri.startswith("islem:"):
        _, urun_kod, islem_tipi = veri.split(":", 2)
        bilgi = urunler[urun_kod]
        context.user_data.clear()
        context.user_data["mod"] = "miktar"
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

    elif veri == "foto_atla":
        await kaydi_tamamla(query.message, context, query.from_user, foto_link="")

    elif veri.startswith("stok:"):
        urun_kod = veri.split(":", 1)[1]
        bilgi = urunler[urun_kod]
        coklu_mu = len(gruplar[bilgi["ana_kod"]]["urunler"]) > 1
        ws = urun_sekmesi_hazirla(sh, bilgi["sekme"])
        giris, cikis, kalan, son_tarih, son_giris = stok_hesapla(ws)
        esik = kritik_esik_bul(bilgi, son_giris)
        uyari = f"\n🚨 **Kritik seviye ({esik:g} {bilgi['birim']}) altında!**" if (esik > 0 and kalan < esik) else ""
        esik_satir = f"\nKritik Sınır: {esik:g} {bilgi['birim']}" if esik > 0 else ""
        await query.edit_message_text(
            f"📊 **{bilgi['ad']} Durumu**\n"
            f"Toplam Giriş: {giris:g} {bilgi['birim']}\n"
            f"Toplam Çıkış: {cikis:g} {bilgi['birim']}\n"
            f"Kalan Stok: **{kalan:g} {bilgi['birim']}**{esik_satir}\n"
            f"Son İşlem: {son_tarih}{uyari}",
            parse_mode="Markdown",
            reply_markup=islem_klavye(urun_kod, bilgi["ana_kod"], coklu_mu),
        )

    elif veri.startswith("excel:"):
        urun_kod = veri.split(":", 1)[1]
        bilgi = urunler[urun_kod]
        ws = urun_sekmesi_hazirla(sh, bilgi["sekme"])
        dosya = excel_olustur_bayt(ws, bilgi)
        await query.message.reply_document(document=dosya, filename=f"{urun_kod}_stok.xlsx")

    elif veri == "tum_stok_excel":
        tarih_etiket = datetime.now().strftime("%d_%m_%Y")
        dosya = tum_stok_excel_olustur(sh, urunler)
        await query.message.reply_document(
            document=dosya,
            filename=f"Tum_Stok_Raporu_{tarih_etiket}.xlsx",
            caption="📊 Tüm stok özeti ve ürün hareket sayfaları hazır!",
        )

    elif veri.startswith("gerial:"):
        urun_kod = veri.split(":", 1)[1]
        bilgi = urunler[urun_kod]
        coklu_mu = len(gruplar[bilgi["ana_kod"]]["urunler"]) > 1
        ws = urun_sekmesi_hazirla(sh, bilgi["sekme"])
        satirlar = ws.get_all_values()
        if len(satirlar) <= 1:
            await query.edit_message_text(
                f"ℹ️ **{bilgi['ad']}** için silinecek kayıt yok.",
                parse_mode="Markdown",
                reply_markup=islem_klavye(urun_kod, bilgi["ana_kod"], coklu_mu),
            )
            return
        son = satirlar[-1]
        detay = f"{son[0]} | {son[1]} | {son[2]} {son[3]} | {son[4] if len(son) > 4 else '-'}"
        await query.edit_message_text(
            f"↩️ **{bilgi['ad']}** son kaydı silinsin mi?\n\n`{detay}`",
            parse_mode="Markdown",
            reply_markup=InlineKeyboardMarkup([
                [
                    InlineKeyboardButton("🗑 Evet, Sil", callback_data=f"gerial_onay:{urun_kod}"),
                    InlineKeyboardButton("❌ Vazgeç", callback_data=f"urun:{urun_kod}"),
                ]
            ]),
        )

    elif veri.startswith("gerial_onay:"):
        urun_kod = veri.split(":", 1)[1]
        bilgi = urunler[urun_kod]
        coklu_mu = len(gruplar[bilgi["ana_kod"]]["urunler"]) > 1
        ws = urun_sekmesi_hazirla(sh, bilgi["sekme"])
        satirlar = ws.get_all_values()
        if len(satirlar) <= 1:
            await query.edit_message_text(
                "Silinecek kayıt bulunamadı.",
                reply_markup=islem_klavye(urun_kod, bilgi["ana_kod"], coklu_mu),
            )
            return
        ws.delete_rows(len(satirlar))
        _, _, kalan, son_tarih, _ = stok_hesapla(ws)
        await query.edit_message_text(
            f"🗑 Son kayıt silindi.\n"
            f"📊 Güncel **{bilgi['ad']}** stoku: **{kalan:g} {bilgi['birim']}** (Son: {son_tarih})",
            parse_mode="Markdown",
            reply_markup=islem_klavye(urun_kod, bilgi["ana_kod"], coklu_mu),
        )

    elif veri.startswith("kritik:"):
        urun_kod = veri.split(":", 1)[1]
        bilgi = urunler[urun_kod]
        context.user_data.clear()
        context.user_data["mod"] = "kritik"
        context.user_data["urun_kod"] = urun_kod
        await query.edit_message_text(
            f"🔔 **{bilgi['ad']}** için özel kritik sınır yaz ({bilgi['birim']}).\n"
            f"• **`0` yazarsan:** Otomatik mod (**son gelen malzemenin %45'i**)\n"
            f"• Sayı yazarsan (ör. `50`): Sabit sınır olarak kullanılır.",
            parse_mode="Markdown",
            reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("❌ İptal", callback_data=f"urun:{urun_kod}")]]),
        )

    elif veri == "tum_stok":
        await query.edit_message_text(
            tum_stok_metni(sh, urunler),
            parse_mode="Markdown",
            reply_markup=tum_stok_klavye(),
        )


async def foto_geldi(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if context.user_data.get("mod") != "foto_bekle" or not context.user_data.get("bekleyen_kayit"):
        await update.message.reply_text(
            "Fotoğrafı bir giriş/çıkış işleminden sonra gönderdiğinde kayda otomatik eklenir.",
            reply_markup=ana_menu_klavye(urunleri_yukle(sheets_baglan())),
        )
        return

    foto_link = ""
    if DRIVE_FOLDER_ID:
        try:
            bekleyen = context.user_data["bekleyen_kayit"]
            en_buyuk = update.message.photo[-1]
            tg_dosya = await en_buyuk.get_file()
            bayt = bytes(await tg_dosya.download_as_bytearray())
            zaman = datetime.now().strftime("%Y%m%d_%H%M%S")
            dosya_adi = f"{bekleyen['urun_kod']}_{zaman}.jpg"
            foto_link = drive_yukle(bayt, dosya_adi)
        except Exception as hata:
            print(f"Drive yükleme hatası: {hata}", flush=True)
            await update.message.reply_text("⚠️ Fotoğraf Drive'a yüklenemedi, kayıt fotoğrafsız ekleniyor...")
    else:
        await update.message.reply_text(
            "ℹ️ Railway'de `DRIVE_FOLDER_ID` henüz ayarlı olmadığı için kayıt fotoğrafsız ekleniyor."
        )

    await kaydi_tamamla(update.message, context, update.effective_user, foto_link=foto_link)


def alt_urun_kaydet(sh, urunler: dict, ana_baslik: str, icerik: str):
    parcalar = icerik.strip().split()
    if not parcalar:
        return None, None
    alt_isim = parcalar[0] if len(parcalar) == 1 else " ".join(parcalar[:-1]).strip()
    birim = "adet" if len(parcalar) == 1 else parcalar[-1].strip()
    tam_ad = f"{ana_baslik} {alt_isim}".strip()
    _, alt_cins = otomatik_baslik_cikar(tam_ad)
    kod = kod_olustur(tam_ad)[:40]

    if kod in urunler:
        return urunler[kod], True

    ws_urunler = urunler_sekmesi_hazirla(sh)
    ws_urunler.append_row([kod, tam_ad, birim, tam_ad, "0", ana_baslik, alt_cins])
    urun_sekmesi_hazirla(sh, tam_ad)
    return {"ad": tam_ad, "birim": birim, "ana_baslik": ana_baslik, "alt_cins": alt_cins}, False


async def mesaj_geldi(update: Update, context: ContextTypes.DEFAULT_TYPE):
    metin = update.message.text.strip()
    sh = sheets_baglan()
    urunler = urunleri_yukle(sh)

    if metin == "🏠 Ana Menü":
        context.user_data.clear()
        await update.message.reply_text("İşlem yapmak istediğin başlığı seç:", reply_markup=ana_menu_klavye(urunler))
        return

    if metin == "📊 Tüm Stoklar":
        context.user_data.clear()
        await update.message.reply_text(
            tum_stok_metni(sh, urunler),
            parse_mode="Markdown",
            reply_markup=tum_stok_klavye(),
        )
        return

    mod = context.user_data.get("mod")

    if mod == "yeni_alt_urun":
        ana_baslik = context.user_data.get("ana_baslik")
        ana_kod = context.user_data.get("ana_kod")
        kayit, zaten_var = alt_urun_kaydet(sh, urunler, ana_baslik, metin)
        urunler = urunleri_yukle(sh)
        gruplar = kategorileri_grupla(urunler)
        context.user_data.clear()

        if not kayit:
            await update.message.reply_text("Geçerli bir isim yaz. Örnek: `YeniMarka(20) adet`", parse_mode="Markdown")
            return
        if zaten_var:
            await update.message.reply_text(
                f"ℹ️ **{kayit['ad']}** zaten listede var.",
                parse_mode="Markdown",
                reply_markup=kategori_klavye(ana_kod, gruplar[ana_kod]),
            )
            return
        await update.message.reply_text(
            f"✅ **{kayit['ad']}** ({kayit['birim']}) **{ana_baslik}** başlığı altına eklendi!",
            parse_mode="Markdown",
            reply_markup=kategori_klavye(ana_kod, gruplar[ana_kod]),
        )
        return

    if mod == "yeni_urun":
        if "/" in metin:
            sol, sag = metin.split("/", 1)
            ana_baslik = sol.strip().title()
            kayit, zaten_var = alt_urun_kaydet(sh, urunler, ana_baslik, sag)
            urunler = urunleri_yukle(sh)
            context.user_data.clear()
            if not kayit:
                await update.message.reply_text("Örnek: `Seramik / Kale(60x60) m2`", parse_mode="Markdown")
                return
            if zaten_var:
                await update.message.reply_text(
                    f"ℹ️ **{kayit['ad']}** zaten listede var.",
                    parse_mode="Markdown",
                    reply_markup=ana_menu_klavye(urunler),
                )
                return
            await update.message.reply_text(
                f"✅ **{kayit['ad']}** ({kayit['birim']}) **{ana_baslik}** başlığı altına eklendi!",
                parse_mode="Markdown",
                reply_markup=ana_menu_klavye(urunler),
            )
            return

        parcalar = metin.split()
        if not parcalar:
            await update.message.reply_text("Lütfen bir ürün adı yaz. Örnek: `Demir kg`", parse_mode="Markdown")
            return
        ad = parcalar[0].capitalize() if len(parcalar) == 1 else " ".join(parcalar[:-1]).strip().title()
        birim = "adet" if len(parcalar) == 1 else parcalar[-1].strip()
        kod = kod_olustur(ad)[:40]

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
        ws_urunler.append_row([kod, ad, birim, ad, "0", ad, ""])
        urun_sekmesi_hazirla(sh, ad)
        urunler = urunleri_yukle(sh)
        context.user_data.clear()

        await update.message.reply_text(
            f"✅ **{ad}** ({birim}) eklendi ve Google Sheets'te sekmesi açıldı!\n"
            f"🔔 Kritik uyarı otomatik olarak **son gelen malzemenin %45'i** olarak ayarlandı.",
            parse_mode="Markdown",
            reply_markup=ana_menu_klavye(urunler),
        )
        return

    if mod == "kritik":
        urun_kod = context.user_data.get("urun_kod")
        bilgi = urunler[urun_kod]
        gruplar = kategorileri_grupla(urunler)
        coklu_mu = len(gruplar[bilgi["ana_kod"]]["urunler"]) > 1
        try:
            seviye = sayi_cevir(metin)
            if seviye < 0:
                raise ValueError
            ws_urunler = urunler_sekmesi_hazirla(sh)
            ws_urunler.update_cell(bilgi["satir"], 5, str(seviye))
            context.user_data.clear()
            yazi = f"**{seviye:g} {bilgi['birim']}** (sabit)" if seviye > 0 else "**Otomatik (son girişin %45'i)**"
            await update.message.reply_text(
                f"🔔 **{bilgi['ad']}** kritik stok uyarısı güncellendi: {yazi}",
                parse_mode="Markdown",
                reply_markup=islem_klavye(urun_kod, bilgi["ana_kod"], coklu_mu),
            )
        except ValueError:
            await update.message.reply_text("Lütfen geçerli bir sayı yaz. Örnek: `50` veya `0`", parse_mode="Markdown")
        return

    if mod == "miktar":
        urun_kod = context.user_data.get("urun_kod")
        islem_tipi = context.user_data.get("islem_tipi")
        try:
            sonuc = girdi_cozumle(metin)
            if not sonuc:
                await update.message.reply_text("Lütfen en azından miktarı yaz. Örnek: `10` veya `10 12.12.2026 bakım`", parse_mode="Markdown")
                return
            miktar, tarih, aciklama = sonuc
            context.user_data["mod"] = "foto_bekle"
            context.user_data["bekleyen_kayit"] = {
                "urun_kod": urun_kod,
                "islem_tipi": islem_tipi,
                "miktar": miktar,
                "tarih": tarih,
                "aciklama": aciklama,
            }
            await update.message.reply_text(
                "📸 Bu işlem için irsaliye / sayaç **fotoğrafı gönder** veya aşağıdaki butona bas:",
                reply_markup=InlineKeyboardMarkup([
                    [InlineKeyboardButton("⏭ Fotoğrafsız Kaydet", callback_data="foto_atla")],
                    [InlineKeyboardButton("❌ İptal", callback_data=f"urun:{urun_kod}")],
                ]),
            )
        except ValueError:
            await update.message.reply_text("Miktar sayısal olmalı. Örnek: `10` veya `10,5 12.12.2026 bakım`", parse_mode="Markdown")
        return

    await update.message.reply_text("İşlem yapmak için başlık seç:", reply_markup=ana_menu_klavye(urunler))


def main():
    if not BOT_TOKEN or not SHEET_ID:
        print("HATA: Railway Variables içinde BOT_TOKEN ve SHEET_ID eksik.", flush=True)
        return

    app = Application.builder().token(BOT_TOKEN).post_init(menu_ayarla).build()
    app.add_handler(CommandHandler("start", menu_goster))
    app.add_handler(CommandHandler("menu", menu_goster))
    app.add_handler(CallbackQueryHandler(buton_tiklandi))
    app.add_handler(MessageHandler(filters.PHOTO, foto_geldi))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, mesaj_geldi))

    print("Bot Kategori/Alt-Başlık + Toplu Excel + Drive (%45 kritik stok) modunda çalışıyor...", flush=True)
    app.run_polling()


if __name__ == "__main__":
    main()
