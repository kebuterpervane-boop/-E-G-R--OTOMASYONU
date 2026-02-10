import pdfplumber
import os
import re
import json
import sys
import logging
from logging.handlers import RotatingFileHandler
import tkinter as tk
from tkinter import messagebox, filedialog
from tkinter import ttk
import threading
from openpyxl import load_workbook
import win32com.client
from PyPDF2 import PdfMerger
import time
from datetime import datetime
import unicodedata
import pythoncom  # EKLENDİ: Thread hatasını çözmek için gerekli kütüphane
from PIL import Image, ImageChops, ImageOps
try:
    import win32process
except Exception:
    win32process = None

SAYFA_ADI = "GEREKLİ BİLGİLER"

# Renk Paleti (Karmarine Teması)
RENK_ANA = "#0D47A1"
RENK_ACIK = "#1976D2"
RENK_ARKAPLAN = "#F5F7FA"
RENK_YAZI = "#263238"
RENK_YESIL = "#2E7D32"
RENK_TURUNCU = "#EF6C00"
FONT_BASLIK = ("Segoe UI", 11, "bold")
FONT_NORMAL = ("Segoe UI", 10)

if getattr(sys, "frozen", False):
    APP_DIZINI = os.path.dirname(os.path.abspath(sys.executable))
else:
    APP_DIZINI = os.path.dirname(os.path.abspath(__file__))

LOG_DOSYASI = os.path.join(APP_DIZINI, "karmarine_oto.log")
LOGGER = logging.getLogger("karmarine_oto")
LOGGER.setLevel(logging.INFO)
if not LOGGER.handlers:
    file_handler = RotatingFileHandler(
        LOG_DOSYASI,
        maxBytes=1_000_000,
        backupCount=5,
        encoding="utf-8"
    )
    file_handler.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(message)s"))
    LOGGER.addHandler(file_handler)
    LOGGER.propagate = False

MOJIBAKE_TR_MAP = {
    "Ã‡": "Ç", "Ã–": "Ö", "Ãœ": "Ü", "Ä°": "İ", "Äž": "Ğ", "Åž": "Ş",
    "Ã§": "ç", "Ã¶": "ö", "Ã¼": "ü", "Ä±": "ı", "ÄŸ": "ğ", "ÅŸ": "ş",
    "Ý": "İ", "ý": "ı", "Þ": "Ş", "þ": "ş", "Ð": "Ğ", "ð": "ğ",
    "Â": "", "â€™": "'", "â€œ": '"', "â€": '"'
}

OGRENIM_SECENEKLERI = [
    "İLKOKUL",
    "ORTAOKUL",
    "LİSE",
    "ÖNLİSANS",
    "LİSANS",
    "YÜKSEK LİSANS",
    "DOKTORA"
]

class KarmarineOtomasyon:
    def __init__(self):
        self.veriler = {}
        self.sirali_liste = []
        self.sayfa_isimleri = []
        self.sablon_yolu = ""
        self.excel_klasoru = ""
        self.excel_sablonlari = {}
        self.excel_sablon_kaynaklari = {}
        self.kalici_excel_klasoru = os.path.join(APP_DIZINI, "excel_sablon_havuzu")
        self.belgeler_klasoru = ""
        self.firma_adi = ""
        self.drag_baslangic_index = None
        self.kaynak_ogeler = []
        self.liste_ara_var = None
        self.active_excel_pid = None
        self.fotograf_yolu = ""
        self.fotograf_hedef_secimi = "Sıralamadaki ilk [SAYFA]"
        self.fotograf_alan_ayari = "OTOMATIK"
        self.iptal_istegi = threading.Event()
        self.aktif_islem = None
        self.is_kuyrugu = []

    def excel_pid_al(self, excel_uygulamasi):
        if win32process is None:
            return None
        try:
            hwnd = excel_uygulamasi.Hwnd
            _, pid = win32process.GetWindowThreadProcessId(hwnd)
            return pid
        except Exception:
            LOGGER.exception("Excel PID alınamadı.")
            return None

    def exceli_zorla_kapat(self, pid=None):
        hedef_pid = pid if pid is not None else self.active_excel_pid
        if not hedef_pid:
            return
        try:
            os.system(f'taskkill /F /PID {int(hedef_pid)} /T >nul 2>&1')
            LOGGER.info("Excel process kapatıldı. pid=%s", hedef_pid)
            if self.active_excel_pid == hedef_pid:
                self.active_excel_pid = None
        except Exception:
            LOGGER.exception("Excel process kapatılamadı. pid=%s", hedef_pid)

    def benzersiz_dosya_yolu(self, hedef_yol):
        if not os.path.exists(hedef_yol):
            return hedef_yol

        klasor, ad = os.path.split(hedef_yol)
        kok, uzanti = os.path.splitext(ad)
        sayac = 2
        while True:
            aday = os.path.join(klasor, f"{kok}_v{sayac}{uzanti}")
            if not os.path.exists(aday):
                LOGGER.info("Dosya çakışması nedeniyle yeni isim üretildi: %s -> %s", hedef_yol, aday)
                return aday
            sayac += 1

    def kalici_excel_klasoru_hazirla(self):
        try:
            os.makedirs(self.kalici_excel_klasoru, exist_ok=True)
            return True
        except Exception:
            LOGGER.exception("Kalıcı excel klasörü oluşturulamadı: %s", self.kalici_excel_klasoru)
            return False

    def excel_dosyalarini_topla(self, klasor):
        if not klasor or not os.path.isdir(klasor):
            return []
        try:
            dosyalar = []
            for ad in os.listdir(klasor):
                tam = os.path.join(klasor, ad)
                if not os.path.isfile(tam):
                    continue
                low = ad.lower()
                if low.startswith("~$"):
                    continue
                if low.endswith(".xlsx") or low.endswith(".xls"):
                    dosyalar.append(tam)
            dosyalar.sort(key=lambda x: os.path.basename(x).lower())
            return dosyalar
        except Exception:
            LOGGER.exception("Excel dosyaları listelenemedi: %s", klasor)
            return []

    def excel_sablon_listesini_yenile(self, secili_yol=None, otomatik_sec=True):
        onceki_secim = ""
        if hasattr(self, "cmb_excel_sablon"):
            onceki_secim = self.cmb_excel_sablon.get().strip()

        etiket2yol = {}
        etiket2kaynak = {}

        def etiket_ekle(on_ek, dosya_yolu, kaynak):
            temel = os.path.splitext(os.path.basename(dosya_yolu))[0].strip() or os.path.basename(dosya_yolu)
            etiket = f"{on_ek}{temel}"
            idx = 2
            while etiket in etiket2yol:
                etiket = f"{on_ek}{temel} ({idx})"
                idx += 1
            etiket2yol[etiket] = dosya_yolu
            etiket2kaynak[etiket] = kaynak

        for yol in self.excel_dosyalarini_topla(self.kalici_excel_klasoru):
            etiket_ekle("", yol, "kalici")

        for yol in self.excel_dosyalarini_topla(self.excel_klasoru):
            etiket_ekle("📁 ", yol, "klasor")

        self.excel_sablonlari = etiket2yol
        self.excel_sablon_kaynaklari = etiket2kaynak

        if hasattr(self, "cmb_excel_sablon"):
            degerler = list(etiket2yol.keys())
            self.cmb_excel_sablon["values"] = degerler

            secilecek_etiket = ""
            if secili_yol:
                secili_abs = os.path.abspath(secili_yol)
                for etiket, yol in etiket2yol.items():
                    if os.path.abspath(yol) == secili_abs:
                        secilecek_etiket = etiket
                        break

            if not secilecek_etiket and onceki_secim in etiket2yol:
                secilecek_etiket = onceki_secim

            if not secilecek_etiket and otomatik_sec and degerler:
                secilecek_etiket = degerler[0]

            self.cmb_excel_sablon.set(secilecek_etiket)

        if hasattr(self, "lbl_excel"):
            if hasattr(self, "cmb_excel_sablon") and self.cmb_excel_sablon.get().strip():
                self.excel_sablon_secimi_degisti()
            elif not self.sablon_yolu or not os.path.isfile(self.sablon_yolu):
                self.sablon_yolu = ""
                self.lbl_excel.config(text="Henüz dosya seçilmedi", fg="#999", font=("Segoe UI", 9, "italic"))

    def excel_sablon_yukle(self):
        if not self.kalici_excel_klasoru_hazirla():
            messagebox.showerror("Hata", "Kalıcı Excel klasörü oluşturulamadı.")
            return

        dosya = filedialog.askopenfilename(
            title="Excel Şablonunu Yükle",
            filetypes=[("Excel Dosyaları", "*.xlsx;*.xls"), ("Tüm Dosyalar", "*.*")]
        )
        if not dosya:
            return

        kaynak = os.path.abspath(dosya)
        hedef = os.path.join(self.kalici_excel_klasoru, os.path.basename(kaynak))

        try:
            if os.path.exists(hedef):
                if not messagebox.askyesno("Üzerine Yaz?", f"'{os.path.basename(hedef)}' zaten var.\nÜzerine yazılsın mı?"):
                    return
            from shutil import copy2
            copy2(kaynak, hedef)
            LOGGER.info("Excel şablonu havuza yüklendi: %s", hedef)
            self.excel_sablon_listesini_yenile(secili_yol=hedef, otomatik_sec=True)
            messagebox.showinfo("Tamam", f"Şablon yüklendi:\n{os.path.basename(hedef)}")
        except Exception as e:
            LOGGER.exception("Excel şablonu yüklenemedi: %s", kaynak)
            messagebox.showerror("Hata", f"Şablon yüklenemedi:\n{e}")

    def secili_excel_sablonunu_sil(self):
        if not hasattr(self, "cmb_excel_sablon"):
            return
        etiket = self.cmb_excel_sablon.get().strip()
        if not etiket:
            messagebox.showwarning("Seçim Yok", "Önce silinecek bir şablon seçin.")
            return

        kaynak_turu = self.excel_sablon_kaynaklari.get(etiket, "")
        if kaynak_turu != "kalici":
            messagebox.showwarning("Silinemez", "Sadece uygulamaya yüklenen kalıcı şablonlar silinebilir.")
            return

        yol = self.excel_sablonlari.get(etiket, "")
        if not yol or not os.path.isfile(yol):
            messagebox.showwarning("Bulunamadı", "Seçili şablon dosyası bulunamadı.")
            self.excel_sablon_listesini_yenile(otomatik_sec=False)
            return

        if not messagebox.askyesno("Silinsin mi?", f"Şablon silinecek:\n{os.path.basename(yol)}"):
            return

        try:
            os.remove(yol)
            LOGGER.info("Kalıcı excel şablonu silindi: %s", yol)
            if os.path.abspath(self.sablon_yolu) == os.path.abspath(yol):
                self.sablon_yolu = ""
            self.excel_sablon_listesini_yenile(otomatik_sec=False)
            messagebox.showinfo("Silindi", "Şablon silindi.")
        except Exception as e:
            LOGGER.exception("Kalıcı excel şablonu silinemedi: %s", yol)
            messagebox.showerror("Hata", f"Şablon silinemedi:\n{e}")

    def sayfa_adi_norm(self, metin):
        if metin is None:
            return ""
        return re.sub(r"\s+", " ", str(metin)).strip().casefold()

    def eslesen_sayfa_adi_bul(self, aday_sayfa_adi, sayfa_listesi=None):
        if sayfa_listesi is None:
            sayfa_listesi = self.sayfa_isimleri
        if not sayfa_listesi:
            return None

        aday = str(aday_sayfa_adi)
        if aday in sayfa_listesi:
            return aday

        aday_strip = aday.strip()
        if aday_strip in sayfa_listesi:
            return aday_strip

        aday_norm = self.sayfa_adi_norm(aday)
        for mevcut in sayfa_listesi:
            if self.sayfa_adi_norm(mevcut) == aday_norm:
                return mevcut

        return None

    def veri_temizleyici(self, metin):
        if not metin: return ""
        metin = self.metin_turkce_duzelt(metin)
        metin = metin.replace("□:", ":").replace(":□", ":").replace("□", "")
        if not re.search(r'\d{2}[\./]\d{2}[\./]\d{4}', metin):
            metin = re.sub(r'\s*\(.*?\)', '', metin)
        
        izin_verilenler = "ABCÇDEFGĞHIİJKLMNOÖPRSŞTUÜVYZabcçdefgğhıijklmnoöprsştuüvyz0123456789 .,-/:;()_&'\"%+"
        temiz = "".join(c for c in metin if c in izin_verilenler or c == " ")
        temiz = temiz.replace(" :", ":").replace(":", ": ")
        return " ".join(temiz.split()).strip()

    def metin_turkce_duzelt(self, metin):
        if metin is None:
            return ""
        temiz = str(metin)
        for bozuk, dogru in MOJIBAKE_TR_MAP.items():
            temiz = temiz.replace(bozuk, dogru)
        return unicodedata.normalize("NFC", temiz)

    def ogrenim_normalize_et(self, metin):
        temiz = self.metin_turkce_duzelt(metin)
        temiz = re.sub(r"\s+", " ", temiz).strip()
        if not temiz:
            return ""

        ust = temiz.upper()
        ust = ust.replace("Ý", "İ").replace("İ", "İ")
        ust_ascii = (
            ust.replace("İ", "I").replace("Ş", "S").replace("Ğ", "G")
            .replace("Ü", "U").replace("Ö", "O").replace("Ç", "C")
        )

        esleme = {
            "ILKOKUL": "İLKOKUL",
            "ORTAOKUL": "ORTAOKUL",
            "LISE": "LİSE",
            "LYSE": "LİSE",
            "ONLISANS": "ÖNLİSANS",
            "ON LISANS": "ÖNLİSANS",
            "LYSANS": "LİSANS",
            "LISANS": "LİSANS",
            "YUKSEK LISANS": "YÜKSEK LİSANS",
            "DOKTORA": "DOKTORA"
        }
        return esleme.get(ust_ascii, ust)

    def ogrenim_alani_duzelt(self, event=None):
        if not hasattr(self, "e_ogr"):
            return
        mevcut = self.e_ogr.get()
        duzeltilmis = self.ogrenim_normalize_et(mevcut)
        if duzeltilmis != mevcut:
            self.e_ogr.delete(0, tk.END)
            self.e_ogr.insert(0, duzeltilmis)

    def arayuz_kilitle(self, kilitli_mi):
        state = "disabled" if kilitli_mi else "normal"
        self.btn_analiz.config(state=state)
        self.btn_baslat.config(state=state)
        self.btn_sifirla.config(state=state)
        self.btn_iptal.config(state="normal" if kilitli_mi else "disabled")
        self.btn_foto.config(state=state)
        if hasattr(self, "btn_kimlik_hazirla"):
            self.btn_kimlik_hazirla.config(state=state)
        if hasattr(self, "btn_excel_klasor"):
            self.btn_excel_klasor.config(state=state)
        if hasattr(self, "cmb_excel_sablon"):
            self.cmb_excel_sablon.config(state="disabled" if kilitli_mi else "readonly")
        if hasattr(self, "btn_sablon_yukle"):
            self.btn_sablon_yukle.config(state=state)
        if hasattr(self, "btn_sablon_sil"):
            self.btn_sablon_sil.config(state=state)
        if hasattr(self, "btn_next"):
            self.btn_next.config(state=state)
        if hasattr(self, "btn_kuyruk_temizle"):
            self.btn_kuyruk_temizle.config(state=state)
        if hasattr(self, "btn_kuyruktan_cikar"):
            self.btn_kuyruktan_cikar.config(state=state)
        if hasattr(self, "btn_kuyruk_kaydet"):
            self.btn_kuyruk_kaydet.config(state=state)
        if hasattr(self, "btn_kuyruk_yukle"):
            self.btn_kuyruk_yukle.config(state=state)
        if hasattr(self, "lb_kuyruk"):
            self.lb_kuyruk.config(state=state)
        self.cmb_foto_hedef.config(state="disabled" if kilitli_mi else "readonly")
        self.e_foto_alan.config(state=state)
        self.btn_ekle.config(state=state)
        self.btn_sil.config(state=state)
        self.btn_yukari.config(state=state)
        self.btn_asagi.config(state=state)
        self.btn_sira_kaydet.config(state=state)
        self.btn_sira_yukle.config(state=state)
        self.btn_onizle.config(state=state)
        self.btn_filtre_temizle.config(state=state)
        self.btn_temizle.config(state=state)
        self.e_liste_ara.config(state=state)
        self.txt_sozlesme.config(state=state)
        if kilitli_mi:
            self.pbar.start(10)
        else:
            self.pbar.stop()
            self.iptal_istegi.clear()
            self.aktif_islem = None

    def guncelle_durum(self, metin):
        if not hasattr(self, "root"):
            return
        self.root.after(0, lambda m=metin: self.lbl_durum.config(text=f"Durum: {m}"))

    def islem_iptal(self):
        if not hasattr(self, "root"):
            return
        if self.aktif_islem is None:
            self.guncelle_durum("Hazır")
            return
        self.iptal_istegi.set()
        LOGGER.info("Kullanıcı iptal talebi gönderdi. aktif_islem=%s", self.aktif_islem)
        self.guncelle_durum("İptal talebi alındı, işlem güvenli şekilde durduruluyor...")

    def iptal_istendi_mi(self):
        return self.iptal_istegi.is_set()

    def iptal_tamamla(self, mesaj):
        LOGGER.info("İşlem iptal edildi. mesaj=%s", mesaj)
        self.arayuz_kilitle(False)
        self.guncelle_durum(mesaj)

    def fotograf_sec(self):
        dosya = filedialog.askopenfilename(
            title="Personel Fotoğrafı Seç",
            filetypes=[
                ("Resim Dosyaları", "*.jpg;*.jpeg;*.png;*.bmp"),
                ("Tüm Dosyalar", "*.*")
            ]
        )
        if dosya:
            self.fotograf_yolu = os.path.abspath(dosya)
            dosya_adi = os.path.basename(self.fotograf_yolu)
            gosterilecek = dosya_adi if len(dosya_adi) <= 32 else (dosya_adi[:29] + "...")
            self.lbl_foto.config(text=f"✅ {gosterilecek}", fg=RENK_YESIL, font=("Segoe UI", 9, "bold"))
            LOGGER.info("Fotoğraf seçildi: %s", self.fotograf_yolu)

    def resim_beyaz_kenar_kirp(self, img):
        try:
            zemin = Image.new("RGB", img.size, (255, 255, 255))
            fark = ImageChops.difference(img, zemin)
            bbox = fark.getbbox()
            if bbox:
                return img.crop(bbox)
        except Exception:
            LOGGER.warning("Resim beyaz kenar kirpma atlandi.")
        return img

    def resim_oto_yon_duzelt(self, img, tur):
        try:
            img = ImageOps.exif_transpose(img)
        except Exception:
            pass
        return img

    def personel_fotograf_girdi_hazirla(self, foto_yolu):
        temp_path = None
        try:
            img = Image.open(foto_yolu).convert("RGB")
            img = self.resim_oto_yon_duzelt(img, "personel")
            img = self.resim_beyaz_kenar_kirp(img)

            temp_klasor = self.belgeler_klasoru if self.belgeler_klasoru and os.path.isdir(self.belgeler_klasoru) else os.path.dirname(os.path.abspath(foto_yolu))
            temp_path = os.path.join(temp_klasor, f"_tmp_personel_foto_{int(time.time() * 1000)}.jpg")
            img.save(temp_path, "JPEG", quality=95)
            return temp_path
        except Exception:
            LOGGER.warning("Personel fotoğrafı otomatik yön düzeltme atlandı: %s", foto_yolu)
            return foto_yolu

    def kimlik_pdf_hazirla(self):
        if not self.belgeler_klasoru:
            messagebox.showwarning("Klasör Yok", "Önce PDF klasörünü seçin.")
            return

        on_yol = filedialog.askopenfilename(
            title="Kimlik Ön Yüz Görseli Seç",
            filetypes=[("Resim Dosyaları", "*.jpg;*.jpeg;*.png;*.bmp"), ("Tüm Dosyalar", "*.*")]
        )
        if not on_yol:
            return

        arka_yol = filedialog.askopenfilename(
            title="Kimlik Arka Yüz Görseli Seç",
            filetypes=[("Resim Dosyaları", "*.jpg;*.jpeg;*.png;*.bmp"), ("Tüm Dosyalar", "*.*")]
        )
        if not arka_yol:
            return

        try:
            on_img = self.resim_oto_yon_duzelt(Image.open(on_yol).convert("RGB"), "personel")
            arka_img = self.resim_oto_yon_duzelt(Image.open(arka_yol).convert("RGB"), "personel")

            hedef_genislik = min(max(on_img.width, arka_img.width), 1800)
            if on_img.width != hedef_genislik:
                on_img = on_img.resize((hedef_genislik, int(on_img.height * hedef_genislik / on_img.width)), Image.LANCZOS)
            if arka_img.width != hedef_genislik:
                arka_img = arka_img.resize((hedef_genislik, int(arka_img.height * hedef_genislik / arka_img.width)), Image.LANCZOS)

            dis_bosluk = 40
            ara_bosluk = 30
            canvas_w = hedef_genislik + (2 * dis_bosluk)
            canvas_h = on_img.height + arka_img.height + (2 * dis_bosluk) + ara_bosluk
            sayfa = Image.new("RGB", (canvas_w, canvas_h), "white")
            sayfa.paste(on_img, (dis_bosluk, dis_bosluk))
            sayfa.paste(arka_img, (dis_bosluk, dis_bosluk + on_img.height + ara_bosluk))

            personel = (self.veriler.get("TAM_AD") or "PERSONEL").strip()
            isim = re.sub(r'[\\/*?:"<>|]', "", personel) or "PERSONEL"
            cikti = os.path.join(self.belgeler_klasoru, f"{isim}_KIMLIK_ON_ARKA.pdf")
            cikti = self.benzersiz_dosya_yolu(cikti)
            sayfa.save(cikti, "PDF", resolution=300.0)

            dosya_adi = os.path.basename(cikti)
            kaynak_etiketi = f"[DOSYA] {dosya_adi}"
            if kaynak_etiketi not in self.kaynak_ogeler:
                self.kaynak_ogeler.append(kaynak_etiketi)
                self.kaynak_listeyi_guncelle()

            if kaynak_etiketi not in self.sirali_liste:
                self.sirali_liste.append(kaynak_etiketi)
                self.sira_gorunumunu_guncelle()

            LOGGER.info("Kimlik tek sayfa PDF üretildi: %s", cikti)
            messagebox.showinfo("Hazır", f"Kimlik PDF hazırlandı:\n{dosya_adi}")
        except Exception as e:
            LOGGER.exception("Kimlik PDF hazırlanamadı.")
            messagebox.showerror("Hata", f"Kimlik PDF hazırlanırken hata oluştu:\n{e}")

    def fotograf_hedef_opsiyonlarini_guncelle(self, secimi_koru=True):
        if not hasattr(self, "cmb_foto_hedef"):
            return

        mevcut = self.cmb_foto_hedef.get()

        siradaki_sayfalar = []
        for item in self.sirali_liste:
            if item.startswith("[SAYFA] "):
                s_ad = item.replace("[SAYFA] ", "", 1)
                if s_ad not in siradaki_sayfalar:
                    siradaki_sayfalar.append(s_ad)

        values = ["Sıralamadaki ilk [SAYFA]", "Tüm [SAYFA] öğeleri"]
        if siradaki_sayfalar:
            values.extend([f"Seçili: {s}" for s in siradaki_sayfalar])
        elif self.sayfa_isimleri:
            values.extend([f"Seçili: {s}" for s in self.sayfa_isimleri])

        self.cmb_foto_hedef["values"] = values

        if secimi_koru and mevcut in values:
            yeni = mevcut
        else:
            yeni = values[0]

        self.fotograf_hedef_secimi = yeni
        self.cmb_foto_hedef.set(yeni)

    def fotograf_hedef_degisti(self, event=None):
        if hasattr(self, "cmb_foto_hedef"):
            self.fotograf_hedef_secimi = self.cmb_foto_hedef.get().strip() or "Sıralamadaki ilk [SAYFA]"

    def fotograf_alani_ayarini_al(self):
        if not hasattr(self, "e_foto_alan"):
            return self.fotograf_alan_ayari
        raw = self.e_foto_alan.get().strip().upper().replace(" ", "")
        if not raw:
            raw = "OTOMATIK"
        if raw in ("OTOMATIK", "AUTO"):
            self.fotograf_alan_ayari = "OTOMATIK"
            return "OTOMATIK"
        if re.fullmatch(r"[A-Z]{1,3}\d+:[A-Z]{1,3}\d+", raw):
            self.fotograf_alan_ayari = raw
            return raw
        return None

    def excelde_fotograf_alani_tespit_et(self, ws, varsayilan_aralik):
        try:
            # Hücre içinde tam/parsiyel eşleşmeleri dene.
            hucre = ws.Cells.Find(What="FOTOĞRAF", LookAt=2, MatchCase=False)
            if hucre is None:
                hucre = ws.Cells.Find(What="FOTOGRAF", LookAt=2, MatchCase=False)
            if hucre is None:
                hucre = ws.Cells.Find(What="FOTO", LookAt=2, MatchCase=False)
            if hucre is not None:
                if getattr(hucre, "MergeCells", False):
                    return hucre.MergeArea
                return hucre

            # Yazı shape/textbox içindeyse şekli yakala.
            for shp in ws.Shapes:
                shp_text = ""
                try:
                    shp_text = str(shp.TextFrame.Characters().Text or "")
                except Exception:
                    try:
                        shp_text = str(shp.TextFrame2.TextRange.Text or "")
                    except Exception:
                        shp_text = ""

                shp_norm = self.sayfa_adi_norm(shp_text).replace("ğ", "g")
                if "fotograf" in shp_norm or "fotoğraf" in shp_norm or "foto" in shp_norm:
                    return shp
        except Exception:
            LOGGER.warning("FOTOĞRAF alanı otomatik tespit edilemedi (sayfa=%s).", getattr(ws, "Name", "Bilinmiyor"))
        return ws.Range(varsayilan_aralik)

    def excel_form_fotograf_ekle(self, ws, foto_yolu, alan_ayari="OTOMATIK"):
        girdi_foto_yolu = self.personel_fotograf_girdi_hazirla(foto_yolu)
        try:
            varsayilan_aralik = "H9:N18"
            if alan_ayari == "OTOMATIK":
                alan = self.excelde_fotograf_alani_tespit_et(ws, varsayilan_aralik)
            else:
                try:
                    alan = ws.Range(alan_ayari)
                except Exception:
                    LOGGER.warning("Fotoğraf alan aralığı geçersiz (%s), varsayılan kullanılacak.", alan_ayari)
                    alan = ws.Range(varsayilan_aralik)

            pic = ws.Shapes.AddPicture(
                Filename=os.path.abspath(girdi_foto_yolu),
                LinkToFile=False,
                SaveWithDocument=True,
                Left=alan.Left,
                Top=alan.Top,
                Width=-1,
                Height=-1
            )

            try:
                pic.LockAspectRatio = True
            except Exception:
                pass

            orj_w = float(pic.Width)
            orj_h = float(pic.Height)
            hedef_w = float(alan.Width)
            hedef_h = float(alan.Height)

            if orj_w > 0 and orj_h > 0 and hedef_w > 0 and hedef_h > 0:
                oran = min(hedef_w / orj_w, hedef_h / orj_h)
                pic.Width = orj_w * oran
                pic.Height = orj_h * oran

            pic.Left = float(alan.Left) + (hedef_w - float(pic.Width)) / 2
            pic.Top = float(alan.Top) + (hedef_h - float(pic.Height)) / 2
            try:
                pic.PrintObject = True
            except Exception:
                pass
            try:
                # msoBringToFront = 0
                pic.ZOrder(0)
            except Exception:
                pass

            LOGGER.info("Fotoğraf Excel form alanına eklendi: %s (sayfa=%s, alan=%s)", foto_yolu, ws.Name, alan_ayari)
        except Exception:
            LOGGER.exception("Fotoğraf Excel form alanına eklenemedi: %s (sayfa=%s)", foto_yolu, getattr(ws, "Name", "Bilinmiyor"))
        finally:
            try:
                if girdi_foto_yolu != foto_yolu and os.path.exists(girdi_foto_yolu):
                    os.remove(girdi_foto_yolu)
            except Exception:
                LOGGER.warning("Geçici personel fotoğraf dosyası silinemedi: %s", girdi_foto_yolu)

    def formu_sifirla(self, kuyrugu_koru=False):
        if self.aktif_islem is not None:
            messagebox.showwarning("İşlem Devam Ediyor", "Önce devam eden işlemi iptal edin veya bitmesini bekleyin.")
            return

        self.veriler = {}
        self.sirali_liste = []
        self.sayfa_isimleri = []
        self.kaynak_ogeler = []
        self.firma_adi = ""
        self.sablon_yolu = ""
        self.excel_klasoru = ""
        self.excel_sablonlari = {}
        self.excel_sablon_kaynaklari = {}
        self.belgeler_klasoru = ""
        self.active_excel_pid = None
        self.fotograf_yolu = ""
        self.fotograf_hedef_secimi = "Sıralamadaki ilk [SAYFA]"
        self.fotograf_alan_ayari = "OTOMATIK"
        self.drag_baslangic_index = None
        if not kuyrugu_koru:
            self.is_kuyrugu = []

        self.e_tel.delete(0, tk.END)
        self.e_kan.delete(0, tk.END)
        self.e_ogr.set("")
        self.e_tarih.delete(0, tk.END)

        self.txt_sozlesme.config(state="normal")
        self.txt_sozlesme.delete("1.0", tk.END)
        self.txt_sozlesme.insert("1.0", "Analiz tuşuna bastığınızda sözleşme metni burada oluşturulacaktır...")

        self.lb.delete(0, tk.END)
        self.lb_sira.delete(0, tk.END)
        self.filtreyi_temizle()
        self.sira_gorunumunu_guncelle()

        self.lbl_excel.config(text="Henüz dosya seçilmedi", fg="#999", font=("Segoe UI", 9, "italic"))
        if hasattr(self, "cmb_excel_sablon"):
            self.cmb_excel_sablon.set("")
            self.cmb_excel_sablon["values"] = []
            self.excel_sablon_listesini_yenile(otomatik_sec=False)
        self.lbl_klasor.config(text="Henüz klasör seçilmedi", fg="#999", font=("Segoe UI", 9, "italic"))
        self.lbl_foto.config(text="Fotoğraf seçilmedi", fg="#999", font=("Segoe UI", 9, "italic"))
        self.e_foto_alan.delete(0, tk.END)
        self.e_foto_alan.insert(0, "OTOMATIK")
        self.fotograf_hedef_opsiyonlarini_guncelle(secimi_koru=False)
        self.kuyruk_ozeti_guncelle()

        self.guncelle_durum("Hazır - Form tamamen sıfırlandı.")
        LOGGER.info("Form sıfırlandı (excel/klasör dahil). kuyruk_korundu=%s", kuyrugu_koru)

    def kaynak_listeyi_guncelle(self):
        filtre = ""
        if self.liste_ara_var is not None:
            filtre = self.liste_ara_var.get().strip().lower()

        self.lb.delete(0, tk.END)
        for item in self.kaynak_ogeler:
            if not filtre or filtre in item.lower():
                self.lb.insert(tk.END, item)

    def filtreyi_temizle(self):
        if self.liste_ara_var is not None:
            self.liste_ara_var.set("")
        self.kaynak_listeyi_guncelle()

    def kan_grubu_normalize(self, kan_grubu):
        if not kan_grubu:
            return ""
        temiz = kan_grubu.strip().upper().replace(" ", "")
        if temiz.startswith("O"):
            temiz = "0" + temiz[1:]
        return temiz

    def manuel_girdileri_dogrula(self, tarih_manuel, telefon, kan_grubu):
        hatalar = []

        if not re.fullmatch(r"\d{2}\.\d{2}\.\d{4}", tarih_manuel or ""):
            hatalar.append("İşe Giriş Tarihi GG.AA.YYYY formatında olmalıdır.")
        else:
            try:
                datetime.strptime(tarih_manuel, "%d.%m.%Y")
            except ValueError:
                hatalar.append("İşe Giriş Tarihi geçerli bir takvim tarihi değil.")

        if telefon:
            if not re.fullmatch(r"[0-9+\-()\s]+", telefon):
                hatalar.append("Telefon alanında sadece rakam, boşluk, +, -, (, ) kullanılabilir.")
            rakamlar = re.sub(r"\D", "", telefon)
            if len(rakamlar) < 7:
                hatalar.append("Telefon numarası çok kısa görünüyor.")

        if kan_grubu:
            kan_norm = self.kan_grubu_normalize(kan_grubu)
            if not re.fullmatch(r"(0|A|B|AB)[+-]", kan_norm):
                hatalar.append("Kan grubu formatı geçersiz. Örn: 0+, A-, AB+")

        return hatalar

    def siralama_ozeti_metin(self):
        if not self.sirali_liste:
            return "Sıralama listesi boş."

        sayfa_sayisi = sum(1 for x in self.sirali_liste if x.startswith("[SAYFA] "))
        dosya_sayisi = sum(1 for x in self.sirali_liste if x.startswith("[DOSYA] "))

        satirlar = [
            f"Toplam öğe: {len(self.sirali_liste)}",
            f"Sayfa sayısı: {sayfa_sayisi}",
            f"Dosya sayısı: {dosya_sayisi}",
            "",
            "Birleştirme sırası:"
        ]
        for idx, item in enumerate(self.sirali_liste, start=1):
            satirlar.append(f"{idx:02d}. {item}")
        return "\n".join(satirlar)

    def sira_onizleme_ac(self):
        if not self.sirali_liste:
            messagebox.showwarning("Sıralama Boş", "Önizleme için önce sıralamaya öğe ekleyin.")
            return

        pencere = tk.Toplevel(self.root)
        pencere.title("Sıralama Önizleme")
        pencere.geometry("720x520")
        pencere.configure(bg=RENK_ARKAPLAN)
        pencere.transient(self.root)

        tk.Label(
            pencere,
            text="PDF Birleştirme Önizleme",
            bg=RENK_ARKAPLAN,
            fg=RENK_ANA,
            font=("Segoe UI", 12, "bold")
        ).pack(anchor="w", padx=15, pady=(12, 8))

        text_frame = tk.Frame(pencere, bg="white")
        text_frame.pack(fill="both", expand=True, padx=15, pady=(0, 15))

        scroll = ttk.Scrollbar(text_frame, orient="vertical")
        scroll.pack(side="right", fill="y")

        txt = tk.Text(text_frame, wrap="word", font=("Consolas", 10), yscrollcommand=scroll.set, relief="flat")
        txt.pack(side="left", fill="both", expand=True)
        scroll.config(command=txt.yview)

        txt.insert("1.0", self.siralama_ozeti_metin())
        txt.config(state="disabled")

    def siralamayi_kaydet(self):
        if not self.sirali_liste:
            messagebox.showwarning("Sıralama Boş", "Kaydetmek için önce sıralamaya öğe ekleyin.")
            return

        dosya = filedialog.asksaveasfilename(
            title="Sıralamayı JSON Olarak Kaydet",
            defaultextension=".json",
            filetypes=[("JSON Dosyası", "*.json")],
            initialfile="pdf_siralamasi.json"
        )
        if not dosya:
            return

        try:
            payload = {"version": 1, "sirali_liste": self.sirali_liste}
            with open(dosya, "w", encoding="utf-8") as f:
                json.dump(payload, f, ensure_ascii=False, indent=2)
            messagebox.showinfo("Kaydedildi", f"Sıralama kaydedildi:\n{dosya}")
        except Exception as e:
            messagebox.showerror("Kayıt Hatası", f"Sıralama kaydedilemedi:\n{e}")

    def siralamayi_yukle(self):
        dosya = filedialog.askopenfilename(
            title="Sıralama JSON Dosyası Seç",
            filetypes=[("JSON Dosyası", "*.json"), ("Tüm Dosyalar", "*.*")]
        )
        if not dosya:
            return

        try:
            with open(dosya, "r", encoding="utf-8") as f:
                veri = json.load(f)

            if isinstance(veri, dict):
                yuklenen = veri.get("sirali_liste", [])
            elif isinstance(veri, list):
                yuklenen = veri
            else:
                raise ValueError("Beklenmeyen JSON formatı")

            if not isinstance(yuklenen, list):
                raise ValueError("Sıralama listesi bulunamadı")

            temiz_liste = []
            for item in yuklenen:
                if isinstance(item, str) and (item.startswith("[SAYFA] ") or item.startswith("[DOSYA] ")):
                    temiz_liste.append(item)

            if not temiz_liste:
                raise ValueError("Geçerli sıralama öğesi bulunamadı")

            self.sirali_liste = temiz_liste
            self.sira_gorunumunu_guncelle()
            self.fotograf_hedef_opsiyonlarini_guncelle()
            messagebox.showinfo("Yüklendi", f"{len(temiz_liste)} öğe yüklendi.")
        except Exception as e:
            messagebox.showerror("Yükleme Hatası", f"Sıralama yüklenemedi:\n{e}")

    def sira_gorunumunu_guncelle(self):
        text_goster = " → ".join(self.sirali_liste)
        if len(text_goster) > 100:
            text_goster = "..." + text_goster[-100:]
        self.lbl_sira.config(text=f"Sıra: {text_goster}" if self.sirali_liste else "Aktif Sıralama: (Boş)")
        if not self.sirali_liste:
            self.drag_baslangic_index = None

        self.lb_sira.delete(0, tk.END)
        for idx, item in enumerate(self.sirali_liste, start=1):
            self.lb_sira.insert(tk.END, f"{idx:02d}. {item}")
        self.fotograf_hedef_opsiyonlarini_guncelle()

    def siralamayi_temizle(self):
        self.sirali_liste = []
        self.sira_gorunumunu_guncelle()
        messagebox.showinfo("Temizlendi", "Sıralama listesi temizlendi.")

    def listbox_cift_tikla(self, event):
        self.siraya_ekle()

    def panel(self):
        self.root = tk.Tk()
        self.root.title("KARMARINE - İşe Giriş Otomasyonu v1.0")
        self.root.geometry("1000x900")
        self.root.configure(bg=RENK_ARKAPLAN)
        self.root.minsize(800, 600)
        
        style = ttk.Style()
        style.theme_use('clam')
        style.configure("TEntry", padding=5, relief="flat", fieldbackground="white")
        style.configure("TProgressbar", thickness=10, background=RENK_ACIK)

        # Ana Canvas ve Scrollbar
        canvas_container = tk.Frame(self.root, bg=RENK_ARKAPLAN)
        canvas_container.pack(fill="both", expand=True)

        scrollbar = ttk.Scrollbar(canvas_container, orient="vertical")
        scrollbar.pack(side="right", fill="y")

        canvas = tk.Canvas(canvas_container, bg=RENK_ARKAPLAN, yscrollcommand=scrollbar.set, highlightthickness=0)
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.config(command=canvas.yview)

        main_frame = tk.Frame(canvas, bg=RENK_ARKAPLAN)
        canvas_window = canvas.create_window((0, 0), window=main_frame, anchor="nw")

        def configure_canvas(event):
            canvas.itemconfig(canvas_window, width=event.width)
        canvas.bind('<Configure>', configure_canvas)

        def on_mousewheel(event):
            canvas.yview_scroll(int(-1*(event.delta/120)), "units")
        canvas.bind_all("<MouseWheel>", on_mousewheel)

        def on_listbox_mousewheel(event, target_listbox):
            delta = event.delta
            if delta == 0:
                return "break"
            units = int(-1 * (delta / 120)) if abs(delta) >= 120 else (-1 if delta > 0 else 1)
            target_listbox.yview_scroll(units, "units")
            return "break"

        def on_frame_configure(event):
            canvas.configure(scrollregion=canvas.bbox("all"))
        main_frame.bind("<Configure>", on_frame_configure)

        content_frame = tk.Frame(main_frame, bg=RENK_ARKAPLAN)
        content_frame.pack(fill="both", expand=True, padx=30, pady=20)

        # HEADER
        header_frame = tk.Frame(content_frame, bg=RENK_ANA, height=60)
        header_frame.pack(fill="x", pady=(0, 20))
        tk.Label(header_frame, text="KARMARINE PERSONEL OTOMASYONU", 
                 font=("Segoe UI", 16, "bold"), bg=RENK_ANA, fg="white", pady=15).pack()

        # 1. DOSYA SEÇİMİ
        f_secim = tk.LabelFrame(content_frame, text="  1. ADIM: DOSYA YAPILANDIRMASI  ", 
                                font=FONT_BASLIK, bg=RENK_ARKAPLAN, fg=RENK_ANA, relief="groove", bd=2)
        f_secim.pack(fill="x", pady=10, ipady=5)
        f_secim.columnconfigure(1, weight=1)
        f_secim.columnconfigure(3, weight=1)

        btn_excel = tk.Button(f_secim, text="📂 Şablon Excel Seç", command=self.excel_sec, 
                              bg="#E0E0E0", fg=RENK_YAZI, font=FONT_NORMAL, relief="flat", width=20, cursor="hand2")
        btn_excel.grid(row=0, column=0, padx=15, pady=8, sticky="w")
        
        self.lbl_excel = tk.Label(f_secim, text="Henüz dosya seçilmedi", fg="#999", bg=RENK_ARKAPLAN, font=("Segoe UI", 9, "italic"))
        self.lbl_excel.grid(row=0, column=1, sticky="w", padx=10)

        self.btn_excel_klasor = tk.Button(
            f_secim,
            text="📁 Excel Klasörü Seç",
            command=self.excel_klasoru_sec,
            bg="#E0E0E0",
            fg=RENK_YAZI,
            font=FONT_NORMAL,
            relief="flat",
            width=20,
            cursor="hand2"
        )
        self.btn_excel_klasor.grid(row=0, column=2, padx=15, pady=8, sticky="e")

        self.cmb_excel_sablon = ttk.Combobox(f_secim, width=35, state="readonly")
        self.cmb_excel_sablon.grid(row=0, column=3, sticky="w", padx=0, pady=8)
        self.cmb_excel_sablon.bind("<<ComboboxSelected>>", self.excel_sablon_secimi_degisti)
        self.kalici_excel_klasoru_hazirla()
        self.excel_sablon_listesini_yenile(otomatik_sec=False)

        btn_klasor = tk.Button(f_secim, text="📂 PDF Klasörü Seç", command=self.klasor_sec, 
                               bg="#E0E0E0", fg=RENK_YAZI, font=FONT_NORMAL, relief="flat", width=20, cursor="hand2")
        btn_klasor.grid(row=1, column=0, padx=15, pady=8, sticky="w")
        
        self.lbl_klasor = tk.Label(f_secim, text="Henüz klasör seçilmedi", fg="#999", bg=RENK_ARKAPLAN, font=("Segoe UI", 9, "italic"))
        self.lbl_klasor.grid(row=1, column=1, sticky="w", padx=10)

        sablon_btn_frame = tk.Frame(f_secim, bg=RENK_ARKAPLAN)
        sablon_btn_frame.grid(row=1, column=2, columnspan=2, sticky="w", padx=15, pady=8)

        self.btn_sablon_yukle = tk.Button(
            sablon_btn_frame,
            text="⬆ Şablon Yükle",
            command=self.excel_sablon_yukle,
            bg="#546E7A",
            fg="white",
            font=("Segoe UI", 9),
            relief="flat",
            cursor="hand2"
        )
        self.btn_sablon_yukle.pack(side="left", padx=(0, 8))

        self.btn_sablon_sil = tk.Button(
            sablon_btn_frame,
            text="🗑 Seçiliyi Sil",
            command=self.secili_excel_sablonunu_sil,
            bg="#8D6E63",
            fg="white",
            font=("Segoe UI", 9),
            relief="flat",
            cursor="hand2"
        )
        self.btn_sablon_sil.pack(side="left")

        self.btn_analiz = tk.Button(f_secim, text="🔍 VERİLERİ ANALİZ ET", command=self.analiz_baslat, 
                                    bg=RENK_TURUNCU, fg="white", font=("Segoe UI", 10, "bold"), width=30, relief="flat", cursor="hand2")
        self.btn_analiz.grid(row=2, column=0, columnspan=4, pady=12)

        # 2. MANUEL GİRİŞLER
        f_bilgi = tk.LabelFrame(content_frame, text="  2. ADIM: MANUEL BİLGİ GİRİŞİ  ", 
                                font=FONT_BASLIK, bg=RENK_ARKAPLAN, fg=RENK_ANA, relief="groove", bd=2)
        f_bilgi.pack(fill="x", pady=10, ipady=5)
        
        opts = {'padx': 10, 'pady': 10}
        
        tk.Label(f_bilgi, text="Telefon:", bg=RENK_ARKAPLAN, font=FONT_NORMAL).grid(row=0, column=0, sticky="e", **opts)
        self.e_tel = ttk.Entry(f_bilgi, width=25); self.e_tel.grid(row=0, column=1, sticky="w")
        
        tk.Label(f_bilgi, text="Kan Grubu:", bg=RENK_ARKAPLAN, font=FONT_NORMAL).grid(row=0, column=2, sticky="e", **opts)
        self.e_kan = ttk.Entry(f_bilgi, width=25); self.e_kan.grid(row=0, column=3, sticky="w")
        
        tk.Label(f_bilgi, text="Öğrenim:", bg=RENK_ARKAPLAN, font=FONT_NORMAL).grid(row=1, column=0, sticky="e", **opts)
        self.e_ogr = ttk.Combobox(f_bilgi, width=23, values=OGRENIM_SECENEKLERI)
        self.e_ogr.grid(row=1, column=1, sticky="w")
        self.e_ogr.bind("<<ComboboxSelected>>", self.ogrenim_alani_duzelt)
        self.e_ogr.bind("<FocusOut>", self.ogrenim_alani_duzelt)

        tk.Label(f_bilgi, text="İşe Giriş Tarihi:", bg=RENK_ARKAPLAN, fg="red", font=("Segoe UI", 10, "bold")).grid(row=1, column=2, sticky="e", **opts)
        self.e_tarih = ttk.Entry(f_bilgi, width=25); 
        self.e_tarih.grid(row=1, column=3, sticky="w")
        
        tk.Label(f_bilgi, text="(GG.AA.YYYY)", bg=RENK_ARKAPLAN, fg="#999", font=("Segoe UI", 8)).grid(row=2, column=3, sticky="w", padx=10)

        self.btn_foto = tk.Button(
            f_bilgi,
            text="📷 Fotoğraf Seç",
            command=self.fotograf_sec,
            bg="#E0E0E0",
            fg=RENK_YAZI,
            font=FONT_NORMAL,
            relief="flat",
            width=20,
            cursor="hand2"
        )
        self.btn_foto.grid(row=2, column=0, padx=10, pady=(4, 8), sticky="e")

        self.btn_kimlik_hazirla = tk.Button(
            f_bilgi,
            text="🪪 Kimlik PDF Hazırla",
            command=self.kimlik_pdf_hazirla,
            bg="#CFD8DC",
            fg=RENK_YAZI,
            font=("Segoe UI", 9, "bold"),
            relief="flat",
            width=20,
            cursor="hand2"
        )
        self.btn_kimlik_hazirla.grid(row=3, column=0, padx=10, pady=(0, 8), sticky="e")

        self.lbl_foto = tk.Label(
            f_bilgi,
            text="Fotoğraf seçilmedi",
            fg="#999",
            bg=RENK_ARKAPLAN,
            font=("Segoe UI", 9, "italic")
        )
        self.lbl_foto.grid(row=2, column=1, sticky="w", padx=8)

        tk.Label(
            f_bilgi,
            text="Fotoğraf Hedef Sayfa:",
            bg=RENK_ARKAPLAN,
            font=FONT_NORMAL
        ).grid(row=2, column=2, sticky="e", padx=10, pady=(4, 8))

        self.cmb_foto_hedef = ttk.Combobox(f_bilgi, width=25, state="readonly")
        self.cmb_foto_hedef.grid(row=2, column=3, sticky="w", padx=0, pady=(4, 8))
        self.cmb_foto_hedef.bind("<<ComboboxSelected>>", self.fotograf_hedef_degisti)
        self.fotograf_hedef_opsiyonlarini_guncelle(secimi_koru=False)

        tk.Label(
            f_bilgi,
            text="Fotoğraf Alanı (OTOMATIK / H9:N18):",
            bg=RENK_ARKAPLAN,
            font=("Segoe UI", 9)
        ).grid(row=3, column=2, sticky="e", padx=10, pady=(0, 8))
        self.e_foto_alan = ttk.Entry(f_bilgi, width=25)
        self.e_foto_alan.grid(row=3, column=3, sticky="w", padx=0, pady=(0, 8))
        self.e_foto_alan.insert(0, "OTOMATIK")

        # 3. EDİTÖR
        f_sozlesme = tk.LabelFrame(content_frame, text="  3. ADIM: SÖZLEŞME METNİ ÖNİZLEME (Otomatik Oluşur -> Excel B15'e Gider)  ", 
                                   font=FONT_BASLIK, bg=RENK_ARKAPLAN, fg=RENK_ANA, relief="groove", bd=2)
        f_sozlesme.pack(fill="both", expand=False, pady=10)

        text_frame = tk.Frame(f_sozlesme, bg="white")
        text_frame.pack(padx=15, pady=10, fill="both")

        text_scrollbar = ttk.Scrollbar(text_frame, orient="vertical")
        text_scrollbar.pack(side="right", fill="y")

        self.txt_sozlesme = tk.Text(text_frame, height=6, width=100, font=("Consolas", 9), 
                                    bg="white", relief="flat", bd=1, wrap="word", 
                                    yscrollcommand=text_scrollbar.set)
        self.txt_sozlesme.pack(side="left", fill="both", expand=True)
        text_scrollbar.config(command=self.txt_sozlesme.yview)
        
        self.txt_sozlesme.insert("1.0", "Analiz tuşuna bastığınızda sözleşme metni burada oluşturulacaktır...")

        # 4. LİSTE
        f_liste = tk.LabelFrame(content_frame, text="  4. ADIM: PDF BİRLEŞTİRME SIRASI (Çift tıklayarak ekleyebilirsiniz)  ", 
                                font=FONT_BASLIK, bg=RENK_ARKAPLAN, fg=RENK_ANA, relief="groove", bd=2)
        f_liste.pack(fill="both", expand=True, pady=10)

        filtre_frame = tk.Frame(f_liste, bg=RENK_ARKAPLAN)
        filtre_frame.pack(fill="x", padx=15, pady=(10, 0))

        tk.Label(filtre_frame, text="Kaynak Listede Ara:", bg=RENK_ARKAPLAN, fg=RENK_YAZI, font=FONT_NORMAL).pack(side="left")
        self.liste_ara_var = tk.StringVar()
        self.e_liste_ara = ttk.Entry(filtre_frame, textvariable=self.liste_ara_var, width=36)
        self.e_liste_ara.pack(side="left", padx=(8, 6))
        self.e_liste_ara.bind("<KeyRelease>", lambda event: self.kaynak_listeyi_guncelle())

        self.btn_filtre_temizle = tk.Button(
            filtre_frame,
            text="Filtreyi Temizle",
            command=self.filtreyi_temizle,
            bg="#90A4AE",
            fg="white",
            font=("Segoe UI", 9),
            relief="flat",
            cursor="hand2"
        )
        self.btn_filtre_temizle.pack(side="left")

        list_frame = tk.Frame(f_liste, bg="white")
        list_frame.pack(fill="both", expand=True, padx=15, pady=10)

        list_scrollbar = ttk.Scrollbar(list_frame, orient="vertical")
        list_scrollbar.pack(side="right", fill="y")

        self.lb = tk.Listbox(list_frame, font=("Consolas", 10), height=5, bg="white", 
                             selectbackground=RENK_ACIK, relief="flat", 
                             yscrollcommand=list_scrollbar.set, activestyle="none", selectmode=tk.EXTENDED)
        self.lb.pack(side="left", fill="both", expand=True)
        list_scrollbar.config(command=self.lb.yview)
        
        self.lb.bind('<Double-Button-1>', self.listbox_cift_tikla)
        self.lb.bind("<MouseWheel>", lambda event: on_listbox_mousewheel(event, self.lb))

        sira_frame = tk.Frame(f_liste, bg="white")
        sira_frame.pack(fill="both", expand=True, padx=15, pady=(0, 10))

        sira_scrollbar = ttk.Scrollbar(sira_frame, orient="vertical")
        sira_scrollbar.pack(side="right", fill="y")

        self.lb_sira = tk.Listbox(
            sira_frame,
            font=("Consolas", 10),
            height=5,
            bg="white",
            selectbackground=RENK_ACIK,
            relief="flat",
            yscrollcommand=sira_scrollbar.set,
            activestyle="none"
        )
        self.lb_sira.pack(side="left", fill="both", expand=True)
        sira_scrollbar.config(command=self.lb_sira.yview)
        self.lb_sira.bind("<ButtonPress-1>", self.sira_drag_baslat)
        self.lb_sira.bind("<B1-Motion>", self.sira_drag_hareket)
        self.lb_sira.bind("<ButtonRelease-1>", self.sira_drag_bitir)
        self.lb_sira.bind("<MouseWheel>", lambda event: on_listbox_mousewheel(event, self.lb_sira))
        
        self.lbl_sira = tk.Label(content_frame, text="Aktif Sıralama: (Boş)", fg=RENK_ACIK, bg=RENK_ARKAPLAN, 
                                 font=("Segoe UI", 9), wraplength=900, justify="left")
        self.lbl_sira.pack(pady=2, anchor="w")

        btn_frame = tk.Frame(content_frame, bg=RENK_ARKAPLAN)
        btn_frame.pack(pady=5)

        self.btn_ekle = tk.Button(btn_frame, text="➕ Seçili Öğeyi Ekle", command=self.siraya_ekle, 
                                  bg=RENK_ACIK, fg="white", font=FONT_NORMAL, relief="flat", cursor="hand2")
        self.btn_ekle.pack(side="left", padx=5, ipadx=10)

        self.btn_sil = tk.Button(btn_frame, text="➖ Sıradan Çıkar", command=self.siradan_cikar, 
                                 bg="#8D6E63", fg="white", font=FONT_NORMAL, relief="flat", cursor="hand2")
        self.btn_sil.pack(side="left", padx=5, ipadx=10)

        self.btn_yukari = tk.Button(btn_frame, text="⬆ Yukarı", command=self.sirayi_yukari_al, 
                                    bg="#455A64", fg="white", font=FONT_NORMAL, relief="flat", cursor="hand2")
        self.btn_yukari.pack(side="left", padx=5, ipadx=10)

        self.btn_asagi = tk.Button(btn_frame, text="⬇ Aşağı", command=self.sirayi_asagi_al, 
                                   bg="#546E7A", fg="white", font=FONT_NORMAL, relief="flat", cursor="hand2")
        self.btn_asagi.pack(side="left", padx=5, ipadx=10)

        self.btn_sira_kaydet = tk.Button(btn_frame, text="💾 Sıra Kaydet", command=self.siralamayi_kaydet, 
                                         bg="#6D4C41", fg="white", font=FONT_NORMAL, relief="flat", cursor="hand2")
        self.btn_sira_kaydet.pack(side="left", padx=5, ipadx=10)

        self.btn_sira_yukle = tk.Button(btn_frame, text="📂 Sıra Yükle", command=self.siralamayi_yukle, 
                                        bg="#5D4037", fg="white", font=FONT_NORMAL, relief="flat", cursor="hand2")
        self.btn_sira_yukle.pack(side="left", padx=5, ipadx=10)

        self.btn_onizle = tk.Button(btn_frame, text="👁️ Önizleme", command=self.sira_onizleme_ac, 
                                    bg="#00897B", fg="white", font=FONT_NORMAL, relief="flat", cursor="hand2")
        self.btn_onizle.pack(side="left", padx=5, ipadx=10)

        self.btn_temizle = tk.Button(btn_frame, text="🗑️ Sıralamayı Temizle", command=self.siralamayi_temizle, 
                                     bg="#757575", fg="white", font=FONT_NORMAL, relief="flat", cursor="hand2")
        self.btn_temizle.pack(side="left", padx=5, ipadx=10)

        # ALT BUTON
        self.btn_baslat = tk.Button(content_frame, text="🚀 PDF OLUŞTUR VE İŞLEMİ BİTİR", command=self.islem_baslat, 
                                    bg=RENK_YESIL, fg="white", font=("Segoe UI", 12, "bold"), height=2, relief="flat", cursor="hand2")
        self.btn_baslat.pack(fill="x", pady=15)

        kuyruk_btn_frame = tk.Frame(content_frame, bg=RENK_ARKAPLAN)
        kuyruk_btn_frame.pack(fill="x", pady=(0, 8))

        self.btn_next = tk.Button(
            kuyruk_btn_frame,
            text="⏭ NEXT (Kuyruğa Ekle)",
            command=self.kuyruga_ekle_ve_sonraki,
            bg="#00695C",
            fg="white",
            font=("Segoe UI", 10, "bold"),
            relief="flat",
            cursor="hand2"
        )
        self.btn_next.pack(side="left", ipadx=10, padx=(0, 8))

        self.btn_kuyruk_temizle = tk.Button(
            kuyruk_btn_frame,
            text="🧹 Kuyruğu Temizle",
            command=self.kuyrugu_temizle,
            bg="#6D4C41",
            fg="white",
            font=("Segoe UI", 10),
            relief="flat",
            cursor="hand2"
        )
        self.btn_kuyruk_temizle.pack(side="left", ipadx=10)

        self.btn_kuyruktan_cikar = tk.Button(
            kuyruk_btn_frame,
            text="➖ Seçiliyi Çıkar",
            command=self.kuyruktan_seciliyi_cikar,
            bg="#455A64",
            fg="white",
            font=("Segoe UI", 10),
            relief="flat",
            cursor="hand2"
        )
        self.btn_kuyruktan_cikar.pack(side="left", ipadx=10, padx=(8, 0))

        self.btn_kuyruk_kaydet = tk.Button(
            kuyruk_btn_frame,
            text="💾 Kuyruk Kaydet",
            command=self.kuyrugu_kaydet,
            bg="#6D4C41",
            fg="white",
            font=("Segoe UI", 10),
            relief="flat",
            cursor="hand2"
        )
        self.btn_kuyruk_kaydet.pack(side="left", ipadx=10, padx=(8, 0))

        self.btn_kuyruk_yukle = tk.Button(
            kuyruk_btn_frame,
            text="📂 Kuyruk Yükle",
            command=self.kuyrugu_yukle,
            bg="#5D4037",
            fg="white",
            font=("Segoe UI", 10),
            relief="flat",
            cursor="hand2"
        )
        self.btn_kuyruk_yukle.pack(side="left", ipadx=10, padx=(8, 0))

        self.lbl_kuyruk = tk.Label(
            content_frame,
            text="Kuyruk: Boş",
            bg=RENK_ARKAPLAN,
            fg=RENK_ANA,
            font=("Segoe UI", 9, "bold"),
            anchor="w"
        )
        self.lbl_kuyruk.pack(fill="x", pady=(0, 8))

        kuyruk_liste_frame = tk.Frame(content_frame, bg="white")
        kuyruk_liste_frame.pack(fill="x", pady=(0, 8))
        kuyruk_scrollbar = ttk.Scrollbar(kuyruk_liste_frame, orient="vertical")
        kuyruk_scrollbar.pack(side="right", fill="y")
        self.lb_kuyruk = tk.Listbox(
            kuyruk_liste_frame,
            font=("Consolas", 9),
            height=4,
            bg="white",
            selectbackground=RENK_ACIK,
            relief="flat",
            yscrollcommand=kuyruk_scrollbar.set,
            activestyle="none",
            selectmode=tk.EXTENDED
        )
        self.lb_kuyruk.pack(side="left", fill="x", expand=True)
        kuyruk_scrollbar.config(command=self.lb_kuyruk.yview)
        self.lb_kuyruk.bind("<MouseWheel>", lambda event: on_listbox_mousewheel(event, self.lb_kuyruk))
        self.kuyruk_ozeti_guncelle()

        self.btn_sifirla = tk.Button(
            content_frame,
            text="🔄 SIFIRLA (YENİ PERSONEL)",
            command=self.formu_sifirla,
            bg="#1565C0",
            fg="white",
            font=("Segoe UI", 10, "bold"),
            height=1,
            relief="flat",
            cursor="hand2"
        )
        self.btn_sifirla.pack(fill="x", pady=(0, 8))

        self.btn_iptal = tk.Button(
            content_frame,
            text="⛔ İŞLEMİ İPTAL ET",
            command=self.islem_iptal,
            bg="#C62828",
            fg="white",
            font=("Segoe UI", 10, "bold"),
            height=1,
            relief="flat",
            cursor="hand2",
            state="disabled"
        )
        self.btn_iptal.pack(fill="x", pady=(0, 8))

        self.lbl_durum = tk.Label(
            content_frame,
            text="Durum: Hazır",
            bg=RENK_ARKAPLAN,
            fg=RENK_YAZI,
            font=("Segoe UI", 9, "italic"),
            anchor="w"
        )
        self.lbl_durum.pack(fill="x", pady=(0, 4))

        self.pbar = ttk.Progressbar(content_frame, mode='indeterminate')
        self.pbar.pack(fill="x", pady=(0, 20))

        footer = tk.Label(content_frame, text="Karmarine IT Departmanı © 2024", bg=RENK_ARKAPLAN, fg="#BDC3C7", font=("Segoe UI", 8))
        footer.pack(pady=10)

        self.root.mainloop()

    def excel_sec(self):
        dosya = filedialog.askopenfilename(title="Şablon Excel Seçimi", filetypes=[("Excel Dosyaları", "*.xlsx;*.xls")])
        if dosya:
            self.sablon_yolu = os.path.abspath(dosya)
            if hasattr(self, "cmb_excel_sablon"):
                self.cmb_excel_sablon.set("")
            self.lbl_excel.config(text=f"✅ {os.path.basename(dosya)}", fg=RENK_YESIL, font=("Segoe UI", 9, "bold"))

    def excel_klasoru_sec(self):
        klasor = filedialog.askdirectory(title="Excel Şablon Klasörü Seç")
        if not klasor:
            return
        self.excel_klasorunu_yukle(os.path.abspath(klasor))

    def excel_klasorunu_yukle(self, klasor):
        secilenler = self.excel_dosyalarini_topla(klasor)
        if not secilenler:
            messagebox.showwarning("Excel Yok", "Bu klasörde kullanılabilir Excel şablonu bulunamadı.")
            return

        self.excel_klasoru = klasor
        self.excel_sablon_listesini_yenile(secili_yol=secilenler[0], otomatik_sec=True)

    def excel_sablon_secimi_degisti(self, event=None):
        if not hasattr(self, "cmb_excel_sablon"):
            return
        secim = self.cmb_excel_sablon.get().strip()
        if not secim:
            self.sablon_yolu = ""
            return
        yol = self.excel_sablonlari.get(secim)
        if not yol:
            self.sablon_yolu = ""
            return
        self.sablon_yolu = os.path.abspath(yol)
        self.lbl_excel.config(text=f"✅ {os.path.basename(yol)}", fg=RENK_YESIL, font=("Segoe UI", 9, "bold"))

    def klasor_sec(self):
        klasor = filedialog.askdirectory(title="PDF Klasörü Seçimi")
        if klasor:
            self.belgeler_klasoru = os.path.abspath(klasor)
            gosterilecek = klasor if len(klasor) < 60 else "..." + klasor[-57:]
            self.lbl_klasor.config(text=f"✅ {gosterilecek}", fg=RENK_YESIL, font=("Segoe UI", 9, "bold"))

    def analiz_baslat(self):
        LOGGER.info("Analiz başlatıldı.")
        self.guncelle_durum("Analiz başlatılıyor...")
        t = threading.Thread(target=self.analiz_et, daemon=True)
        t.start()

    def analiz_et(self):
        if not self.sablon_yolu or not self.belgeler_klasoru:
            LOGGER.warning("Analiz başlatılamadı: eksik dosya/klasör seçimi.")
            self.aktif_islem = None
            self.guncelle_durum("Hazır")
            self.root.after(0, lambda: messagebox.showwarning("Eksik Dosya", "Lütfen önce Excel şablonunu ve PDF klasörünü seçiniz."))
            return

        self.iptal_istegi.clear()
        self.aktif_islem = "analiz"
        if self.iptal_istendi_mi():
            self.root.after(0, lambda: self.iptal_tamamla("Analiz iptal edildi."))
            return

        self.root.after(0, lambda: self.arayuz_kilitle(True))
        self.veriler = {} 
        self.firma_adi = ""
        self.root.after(0, lambda: self.lb_sira.delete(0, tk.END))
        self.kaynak_ogeler = []
        self.root.after(0, self.filtreyi_temizle)
        self.sirali_liste = []
        self.root.after(0, self.sira_gorunumunu_guncelle)

        # EXCEL'DEN FİRMA ADI VE SAYFA İSİMLERİNİ AL
        wb_temp = None
        try:
            self.guncelle_durum("Excel şablonu okunuyor...")
            wb_temp = load_workbook(self.sablon_yolu, read_only=True)
            self.sayfa_isimleri = wb_temp.sheetnames
            
            if SAYFA_ADI in wb_temp.sheetnames:
                ws_temp = wb_temp[SAYFA_ADI]
            else:
                ws_temp = wb_temp.active
            
            firma_cell = ws_temp['B5'].value
            if firma_cell:
                self.firma_adi = str(firma_cell).strip()
            
            wb_temp.close()
            
            for s in self.sayfa_isimleri:
                self.kaynak_ogeler.append(f"[SAYFA] {s}")
        except Exception as e:
            LOGGER.exception("Excel okunamadı.")
            self.guncelle_durum("Analiz başarısız.")
            self.root.after(0, lambda e=e: messagebox.showerror("Hata", f"Excel okunamadı: {e}"))
            self.root.after(0, lambda: self.arayuz_kilitle(False))
            return

        # PDF TARAMA
        dosyalar = [f for f in os.listdir(self.belgeler_klasoru) if f.lower().endswith('.pdf')]
        for dosya in dosyalar:
            self.kaynak_ogeler.append(f"[DOSYA] {dosya}")
        self.root.after(0, self.kaynak_listeyi_guncelle)

        toplam = len(dosyalar)
        for idx, dosya in enumerate(dosyalar, start=1):
            if self.iptal_istendi_mi():
                self.root.after(0, lambda: self.iptal_tamamla("Analiz kullanıcı tarafından iptal edildi."))
                return

            self.guncelle_durum(f"PDF taranıyor ({idx}/{toplam}): {dosya}")
            yol = os.path.join(self.belgeler_klasoru, dosya)
            try:
                with pdfplumber.open(yol) as pdf:
                    txt = "\n".join([p.extract_text() or "" for p in pdf.pages])
                txt_up = txt.upper()

                if "ADALET BAKANLIĞI" in txt_up:
                    if not self.veriler.get('TC'):
                        m_tc = re.search(r'KİMLİK NUMARASI\s*[:\s]+(\d{11})', txt_up)
                        if m_tc: self.veriler['TC'] = m_tc.group(1)
                        m_ad = re.search(r'AD, SOYAD\s*[:\s]+(.*?)\n', txt_up)
                        if m_ad: self.veriler['TAM_AD'] = m_ad.group(1).strip().replace(',', '')
                        m_baba = re.search(r'ANNE ADI\s*/\s*BABA ADI\s*[:\s]+.*?/\s*(.*?)\n', txt_up)
                        if m_baba: self.veriler['BABA'] = m_baba.group(1).strip()
                        m_dogum = re.search(r'DOĞUM YERİ\s*/\s*TARİHİ\s*[:\s]+(.*?)\n', txt_up)
                        if m_dogum: self.veriler['DOGUM'] = m_dogum.group(1).strip()

                elif "SOSYAL GÜVENLİK" in txt_up or "SİGORTALI" in txt_up or "BİLDİRGESİ" in txt_up:
                    m_meslek = re.search(r'(?:MESLEK ADI VE KODU|MESLEK ADI)\s*[:\s]+(.*)', txt_up)
                    if m_meslek:
                        m_ham = m_meslek.group(1).strip()
                        self.veriler['MESLEK_TAM'] = m_ham
                        kodsuz = re.sub(r'^\d+(\.\d+)?\s*-?\s*', '', m_ham).strip()
                        self.veriler['MESLEK_TEMIZ'] = re.sub(r'\s*\(.*?\)', '', kodsuz)

                elif "YERLEŞİM YERİ" in txt_up:
                    a_match = re.search(r'Adres\s+No\s+Adres\s+.*?(\d{10})\s+(.*?)(?=\s{3,}|AÇIKLAMALAR)', txt, re.DOTALL | re.IGNORECASE)
                    if a_match:
                        self.veriler['ADRES'] = ' '.join(a_match.group(2).split()).strip()

            except Exception as e:
                LOGGER.warning("PDF okuma hatası (%s): %s", dosya, e)

        # SÖZLEŞME METNİ OLUŞTUR
        def metin_olustur():
            if self.iptal_istendi_mi():
                self.iptal_tamamla("Analiz kullanıcı tarafından iptal edildi.")
                return

            self.guncelle_durum("Sözleşme metni hazırlanıyor...")
            isim = self.veriler.get('TAM_AD', 'AD_YOK')
            tarih_manuel = self.e_tarih.get().strip()
            if not tarih_manuel: 
                tarih_manuel = ".........."

            firma = self.firma_adi if self.firma_adi else "SARAL GROUP"

            sabit_metin = (
                f'İşbu Belirsiz Süreli İş Sözleşmesi (Bundan böyle "İş Sözleşmesi" olarak adlandırılacaktır) '
                f'yukarıda kimlik ve adresleri yazılı {firma} (Bundan böyle "İşveren" olarak adlandırılacaktır) '
                f've {isim} (Bundan böyle "İşçi" olarak adlandırılacaktır) arasında, '
                f'aşağıdaki 5 (beş) ana maddeden ibaret hüküm ve şartlar altında {tarih_manuel} tarihinde karşılıklı '
                f've birbirine uygun rızalarla 4857 sayılı İş Kanunu (Bundan böyle "Kanun" olarak adlandırılacaktır) '
                f'hükümlerine uygun olarak tanzim ve imza edilerek yürürlüğe girmiştir.'
            )
            
            self.txt_sozlesme.config(state="normal")
            self.txt_sozlesme.delete("1.0", tk.END)
            self.txt_sozlesme.insert("1.0", sabit_metin)
            
            self.arayuz_kilitle(False)
            if isim != "AD_YOK":
                LOGGER.info("Analiz tamamlandı. personel=%s firma=%s", isim, firma)
                self.guncelle_durum("Analiz tamamlandı. Sıralama için hazır.")
                messagebox.showinfo("Analiz Bitti", f"✅ Personel: {isim}\n✅ Firma: {firma}\n\n📌 Şimdi listeden PDF sıralamasını yapın!")
            else:
                LOGGER.warning("Analiz tamamlandı ancak personel adı bulunamadı.")
                self.guncelle_durum("Analiz tamamlandı (Ad Soyad bulunamadı).")
                messagebox.showwarning("Analiz Bitti", "⚠️ Belgeler tarandı fakat Ad Soyad verisi bulunamadı.")
        
        self.root.after(100, metin_olustur)

    def siraya_ekle(self):
        secili_indeksler = list(self.lb.curselection())
        if not secili_indeksler:
            try:
                aktif_idx = self.lb.index(tk.ACTIVE)
                if aktif_idx >= 0:
                    secili_indeksler = [aktif_idx]
            except Exception:
                secili_indeksler = []

        if not secili_indeksler:
            messagebox.showwarning("Seçim Yok", "Lütfen listeden en az bir öğe seçin.")
            return

        eklenen = 0
        zaten_var = 0
        for idx in secili_indeksler:
            oge = self.lb.get(idx)
            if oge and oge not in self.sirali_liste:
                self.sirali_liste.append(oge)
                eklenen += 1
            elif oge in self.sirali_liste:
                zaten_var += 1

        if eklenen > 0:
            self.sira_gorunumunu_guncelle()
            son_idx = len(self.sirali_liste) - 1
            self.lb_sira.selection_clear(0, tk.END)
            self.lb_sira.selection_set(son_idx)
            self.lb_sira.see(son_idx)

        if zaten_var > 0:
            messagebox.showinfo("Bilgi", f"{zaten_var} öğe zaten sıralamada olduğu için tekrar eklenmedi.")

    def siradan_cikar(self):
        secili = self.lb_sira.curselection()
        if not secili:
            messagebox.showwarning("Seçim Yok", "Lütfen önce sıradan çıkarılacak öğeyi seçin.")
            return
        idx = secili[0]
        self.sirali_liste.pop(idx)
        self.sira_gorunumunu_guncelle()
        if self.sirali_liste:
            yeni_idx = min(idx, len(self.sirali_liste) - 1)
            self.lb_sira.selection_set(yeni_idx)

    def sirayi_yukari_al(self):
        secili = self.lb_sira.curselection()
        if not secili:
            messagebox.showwarning("Seçim Yok", "Lütfen yukarı taşınacak öğeyi seçin.")
            return
        idx = secili[0]
        if idx == 0:
            return
        self.sirali_liste[idx - 1], self.sirali_liste[idx] = self.sirali_liste[idx], self.sirali_liste[idx - 1]
        self.sira_gorunumunu_guncelle()
        self.lb_sira.selection_set(idx - 1)
        self.lb_sira.see(idx - 1)

    def sirayi_asagi_al(self):
        secili = self.lb_sira.curselection()
        if not secili:
            messagebox.showwarning("Seçim Yok", "Lütfen aşağı taşınacak öğeyi seçin.")
            return
        idx = secili[0]
        if idx >= len(self.sirali_liste) - 1:
            return
        self.sirali_liste[idx + 1], self.sirali_liste[idx] = self.sirali_liste[idx], self.sirali_liste[idx + 1]
        self.sira_gorunumunu_guncelle()
        self.lb_sira.selection_set(idx + 1)
        self.lb_sira.see(idx + 1)

    def sira_drag_baslat(self, event):
        if not self.sirali_liste:
            self.drag_baslangic_index = None
            return
        idx = self.lb_sira.nearest(event.y)
        if idx < 0 or idx >= len(self.sirali_liste):
            self.drag_baslangic_index = None
            return
        self.drag_baslangic_index = idx
        self.lb_sira.selection_clear(0, tk.END)
        self.lb_sira.selection_set(idx)

    def sira_drag_hareket(self, event):
        if self.drag_baslangic_index is None:
            return
        hedef_idx = self.lb_sira.nearest(event.y)
        if hedef_idx < 0 or hedef_idx >= len(self.sirali_liste):
            return
        if hedef_idx == self.drag_baslangic_index:
            return

        tasinan = self.sirali_liste.pop(self.drag_baslangic_index)
        self.sirali_liste.insert(hedef_idx, tasinan)
        self.drag_baslangic_index = hedef_idx

        self.sira_gorunumunu_guncelle()
        self.lb_sira.selection_clear(0, tk.END)
        self.lb_sira.selection_set(hedef_idx)
        self.lb_sira.see(hedef_idx)

    def sira_drag_bitir(self, event):
        self.drag_baslangic_index = None

    def siralamayi_dogrula(self):
        hatalar = []
        for item in self.sirali_liste:
            if item.startswith("[DOSYA] "):
                dosya_adi = item.replace("[DOSYA] ", "", 1).strip()
                d_path = os.path.join(self.belgeler_klasoru, dosya_adi)
                if not os.path.isfile(d_path):
                    hatalar.append(f"Dosya bulunamadı: {dosya_adi}")
            elif item.startswith("[SAYFA] "):
                sayfa_adi = item.replace("[SAYFA] ", "", 1)
                eslesen = self.eslesen_sayfa_adi_bul(sayfa_adi)
                if self.sayfa_isimleri and eslesen is None:
                    hatalar.append(f"Sayfa bulunamadı: {sayfa_adi.strip()}")
        return hatalar

    def kuyruk_ozeti_guncelle(self):
        if not hasattr(self, "lbl_kuyruk"):
            return
        adet = len(self.is_kuyrugu)
        if hasattr(self, "lb_kuyruk"):
            self.lb_kuyruk.delete(0, tk.END)
        if adet == 0:
            self.lbl_kuyruk.config(text="Kuyruk: Boş")
            if hasattr(self, "lb_kuyruk"):
                self.lb_kuyruk.insert(tk.END, "(Kuyruk boş)")
            return
        adlar = [x.get("personel", "AD_YOK") for x in self.is_kuyrugu]
        gosterim = ", ".join(adlar[:3])
        if adet > 3:
            gosterim += f" ... (+{adet - 3})"
        self.lbl_kuyruk.config(text=f"Kuyruk: {adet} kişi | {gosterim}")
        if hasattr(self, "lb_kuyruk"):
            for idx, paket in enumerate(self.is_kuyrugu, start=1):
                kisi = paket.get("personel", "AD_YOK")
                tarih = paket.get("tarih_manuel", "")
                sablon_ad = os.path.splitext(os.path.basename(paket.get("sablon_yolu", "") or ""))[0]
                self.lb_kuyruk.insert(tk.END, f"{idx:02d}. [HAZIR] {kisi} | {tarih} | {sablon_ad}")

    def kuyruktan_seciliyi_cikar(self):
        if self.aktif_islem is not None:
            messagebox.showwarning("İşlem Devam Ediyor", "Önce devam eden işlemi iptal edin veya bitmesini bekleyin.")
            return
        if not hasattr(self, "lb_kuyruk"):
            return
        secili = list(self.lb_kuyruk.curselection())
        if not secili:
            messagebox.showwarning("Seçim Yok", "Kuyruktan çıkarılacak kişiyi seçin.")
            return

        secili = sorted(set(secili), reverse=True)
        cikarilan = 0
        for idx in secili:
            if 0 <= idx < len(self.is_kuyrugu):
                self.is_kuyrugu.pop(idx)
                cikarilan += 1

        self.kuyruk_ozeti_guncelle()
        if cikarilan > 0:
            self.guncelle_durum(f"Kuyruktan çıkarıldı: {cikarilan} kişi")

    def aktif_form_verisi_var_mi(self):
        tarih = self.e_tarih.get().strip()
        tel = self.e_tel.get().strip()
        kan = self.e_kan.get().strip()
        ogr = self.e_ogr.get().strip()
        metin = self.txt_sozlesme.get("1.0", tk.END).strip()
        metin_var = bool(metin and "Analiz tuşuna bastığınızda sözleşme metni" not in metin)
        return bool(
            tarih or tel or kan or ogr or self.fotograf_yolu or metin_var or
            (self.veriler.get("TAM_AD") if isinstance(self.veriler, dict) else "")
        )

    def mevcut_is_paketi_hazirla(self, hata_goster=True, zorunlu=False):
        aktif_veri_var = self.aktif_form_verisi_var_mi()
        if not aktif_veri_var and not zorunlu:
            return None

        if not self.sablon_yolu or not self.belgeler_klasoru:
            if hata_goster:
                messagebox.showerror("Hata", "Dosyalar eksik!")
            return None

        if not self.sirali_liste:
            if hata_goster:
                messagebox.showwarning("Sıralama Boş!", "PDF birleştirme sıralaması boş.")
            return None

        hatalar = self.siralamayi_dogrula()
        if hatalar:
            if hata_goster:
                gosterim = "\n".join(hatalar[:8])
                if len(hatalar) > 8:
                    gosterim += f"\n... ve {len(hatalar) - 8} hata daha"
                messagebox.showerror("Sıralama Doğrulama Hatası", f"İşlem başlatılamadı:\n\n{gosterim}")
            return None

        tarih_manuel = self.e_tarih.get().strip()
        if not tarih_manuel:
            if hata_goster:
                messagebox.showwarning("Eksik Bilgi", "Lütfen İşe Giriş Tarihini giriniz!")
            return None

        final_metin = self.txt_sozlesme.get("1.0", tk.END).strip()
        manuel_veriler = {
            'tel': self.metin_turkce_duzelt(self.e_tel.get()),
            'kan': self.kan_grubu_normalize(self.metin_turkce_duzelt(self.e_kan.get())),
            'ogr': self.ogrenim_normalize_et(self.e_ogr.get())
        }
        foto_alan = self.fotograf_alani_ayarini_al()
        if foto_alan is None:
            if hata_goster:
                messagebox.showwarning("Geçersiz Fotoğraf Alanı", "Fotoğraf alanı geçersiz.\nÖrnek: OTOMATIK veya H9:N18")
            return None

        giris_hatalari = self.manuel_girdileri_dogrula(
            tarih_manuel=tarih_manuel,
            telefon=manuel_veriler['tel'],
            kan_grubu=manuel_veriler['kan']
        )
        if giris_hatalari:
            if hata_goster:
                messagebox.showwarning("Geçersiz Girdi", "\n".join(giris_hatalari))
            return None

        veriler_kopya = dict(self.veriler or {})
        personel = veriler_kopya.get('TAM_AD', 'AD_YOK')
        return {
            "personel": personel,
            "final_metin": final_metin,
            "tarih_manuel": tarih_manuel,
            "manuel_veriler": manuel_veriler,
            "siralama": list(self.sirali_liste),
            "foto_yolu": self.fotograf_yolu,
            "foto_hedef": self.fotograf_hedef_secimi,
            "foto_alan": foto_alan,
            "veriler": veriler_kopya,
            "sablon_yolu": self.sablon_yolu,
            "belgeler_klasoru": self.belgeler_klasoru
        }

    def kuyruga_ekle_ve_sonraki(self):
        if self.aktif_islem is not None:
            messagebox.showwarning("İşlem Devam Ediyor", "Devam eden işlem varken kuyruğa ekleme yapılamaz.")
            return
        paket = self.mevcut_is_paketi_hazirla(hata_goster=True, zorunlu=True)
        if not paket:
            return
        self.is_kuyrugu.append(paket)
        self.kuyruk_ozeti_guncelle()
        LOGGER.info("İş kuyruğuna eklendi: %s (adet=%s)", paket.get("personel"), len(self.is_kuyrugu))
        self.formu_sifirla(kuyrugu_koru=True)
        self.guncelle_durum(f"Kuyruğa eklendi: {paket.get('personel', 'AD_YOK')}")

    def kuyrugu_temizle(self):
        if self.aktif_islem is not None:
            messagebox.showwarning("İşlem Devam Ediyor", "Önce devam eden işlemi iptal edin veya bitmesini bekleyin.")
            return
        if not self.is_kuyrugu:
            messagebox.showinfo("Kuyruk", "Kuyruk zaten boş.")
            return
        if not messagebox.askyesno("Kuyruk Temizle", f"{len(self.is_kuyrugu)} kişi kuyruktan silinsin mi?"):
            return
        self.is_kuyrugu = []
        self.kuyruk_ozeti_guncelle()
        self.guncelle_durum("Kuyruk temizlendi.")

    def kuyruk_paketi_gecerli_mi(self, paket):
        if not isinstance(paket, dict):
            return False
        zorunlu_alanlar = [
            "personel", "final_metin", "tarih_manuel", "manuel_veriler", "siralama",
            "foto_yolu", "foto_hedef", "foto_alan", "veriler", "sablon_yolu", "belgeler_klasoru"
        ]
        for alan in zorunlu_alanlar:
            if alan not in paket:
                return False
        if not isinstance(paket.get("manuel_veriler"), dict):
            return False
        if not isinstance(paket.get("siralama"), list):
            return False
        if not isinstance(paket.get("veriler"), dict):
            return False
        return True

    def kuyrugu_kaydet(self):
        if not self.is_kuyrugu:
            messagebox.showwarning("Kuyruk Boş", "Kaydedilecek kuyruk yok.")
            return

        hedef = filedialog.asksaveasfilename(
            title="Kuyruğu Kaydet",
            defaultextension=".json",
            filetypes=[("JSON", "*.json"), ("Tüm Dosyalar", "*.*")],
            initialfile="karmarine_kuyruk.json"
        )
        if not hedef:
            return

        veri = {
            "version": 1,
            "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "items": self.is_kuyrugu
        }
        try:
            with open(hedef, "w", encoding="utf-8") as f:
                json.dump(veri, f, ensure_ascii=False, indent=2)
            self.guncelle_durum(f"Kuyruk kaydedildi: {os.path.basename(hedef)}")
            LOGGER.info("Kuyruk kaydedildi: %s (adet=%s)", hedef, len(self.is_kuyrugu))
            messagebox.showinfo("Kaydedildi", f"Kuyruk kaydedildi.\nKayıt sayısı: {len(self.is_kuyrugu)}")
        except Exception as e:
            LOGGER.exception("Kuyruk kaydedilemedi: %s", hedef)
            messagebox.showerror("Hata", f"Kuyruk kaydedilemedi:\n{e}")

    def kuyrugu_yukle(self):
        if self.aktif_islem is not None:
            messagebox.showwarning("İşlem Devam Ediyor", "Önce devam eden işlemi iptal edin veya bitmesini bekleyin.")
            return

        kaynak = filedialog.askopenfilename(
            title="Kuyruk Yükle",
            filetypes=[("JSON", "*.json"), ("Tüm Dosyalar", "*.*")]
        )
        if not kaynak:
            return

        try:
            with open(kaynak, "r", encoding="utf-8") as f:
                veri = json.load(f)
        except Exception as e:
            LOGGER.exception("Kuyruk dosyası okunamadı: %s", kaynak)
            messagebox.showerror("Hata", f"Kuyruk dosyası okunamadı:\n{e}")
            return

        if isinstance(veri, dict):
            items = veri.get("items", [])
        elif isinstance(veri, list):
            items = veri
        else:
            items = []

        gecerli = []
        for p in items:
            if self.kuyruk_paketi_gecerli_mi(p):
                gecerli.append(p)

        if not gecerli:
            messagebox.showwarning("Geçersiz Dosya", "Yüklenecek geçerli kuyruk kaydı bulunamadı.")
            return

        self.is_kuyrugu = gecerli
        self.kuyruk_ozeti_guncelle()
        self.guncelle_durum(f"Kuyruk yüklendi: {len(gecerli)} kayıt")
        LOGGER.info("Kuyruk yüklendi: %s (adet=%s)", kaynak, len(gecerli))
        messagebox.showinfo("Yüklendi", f"Kuyruk yüklendi.\nKayıt sayısı: {len(gecerli)}")

    def islem_baslat(self):
        self.iptal_istegi.clear()
        self.guncelle_durum("PDF oluşturma hazırlığı yapılıyor...")

        t = threading.Thread(target=self.baslat, daemon=True)
        t.start()

    def baslat(self):
        def ana_islem():
            isler = [{"paket": p, "kaynak": "kuyruk"} for p in self.is_kuyrugu]

            if self.aktif_form_verisi_var_mi():
                dogrulanmis = self.mevcut_is_paketi_hazirla(hata_goster=True, zorunlu=True)
                if not dogrulanmis:
                    return
                isler.append({"paket": dogrulanmis, "kaynak": "aktif"})

            if not isler:
                LOGGER.warning("PDF oluşturma başlatılamadı: ne kuyrukta ne aktif formda iş var.")
                messagebox.showwarning(
                    "İş Yok",
                    "Kuyrukta iş yok ve aktif formdan üretilecek geçerli bir kayıt bulunamadı.\n\n"
                    "Önce NEXT ile kuyruğa ekleyin veya aktif formu doldurun."
                )
                return

            satirlar = []
            for idx, kayit in enumerate(isler, start=1):
                paket = kayit.get("paket", {})
                kisi = paket.get("personel", "AD_YOK")
                klasor = os.path.basename(paket.get("belgeler_klasoru", "") or "")
                satirlar.append(f"{idx:02d}. {kisi} ({klasor})")
            onizleme = "\n".join(satirlar[:20])
            if len(satirlar) > 20:
                onizleme += f"\n... ve {len(satirlar) - 20} kayıt daha"

            onay = messagebox.askyesno(
                "Toplu İşlem Onayı",
                f"Toplam {len(isler)} kişi için ayrı ayrı PDF üretilecek:\n\n{onizleme}\n\nDevam edilsin mi?"
            )
            if not onay:
                return

            self.aktif_islem = "pdf"
            self.arayuz_kilitle(True)
            self.guncelle_durum(f"Toplu PDF üretimi başlıyor... (0/{len(isler)})")
            LOGGER.info("Toplu PDF oluşturma başlatıldı. is_sayisi=%s", len(isler))
            threading.Thread(target=self.pdf_olustur_toplu, args=(isler,), daemon=True).start()
        
        self.root.after(0, ana_islem)

    def pdf_olustur_toplu(self, isler):
        ciktilar = []
        toplam = len(isler)
        hatalar = []
        kalan_kuyruk = []
        try:
            for idx, kayit in enumerate(isler, start=1):
                paket = kayit.get("paket", {})
                kaynak = kayit.get("kaynak", "kuyruk")
                if self.iptal_istendi_mi():
                    raise InterruptedError("Toplu işlem kullanıcı tarafından iptal edildi.")

                self.guncelle_durum(f"[{idx}/{toplam}] {paket.get('personel', 'AD_YOK')} için üretim hazırlanıyor...")
                try:
                    cikti = self.pdf_olustur(
                        paket["final_metin"],
                        paket["tarih_manuel"],
                        paket["manuel_veriler"],
                        paket["siralama"],
                        paket["foto_yolu"],
                        paket["foto_hedef"],
                        paket["foto_alan"],
                        calisma_baglami={
                            "veriler": paket.get("veriler", {}),
                            "sablon_yolu": paket.get("sablon_yolu", ""),
                            "belgeler_klasoru": paket.get("belgeler_klasoru", "")
                        },
                        toplu_index=idx,
                        toplu_toplam=toplam,
                        final_ui=False
                    )
                    if cikti:
                        ciktilar.append(cikti)
                except InterruptedError:
                    raise
                except Exception as e:
                    kisi = paket.get("personel", "AD_YOK")
                    hatalar.append(f"{kisi}: {e}")
                    LOGGER.exception("Toplu işlemde kişi hatası: %s", kisi)
                    if kaynak == "kuyruk":
                        kalan_kuyruk.append(paket)
                    continue

            def toplu_tamamla():
                self.arayuz_kilitle(False)
                self.is_kuyrugu = kalan_kuyruk
                self.kuyruk_ozeti_guncelle()
                self.guncelle_durum(f"Toplu işlem tamamlandı. Başarılı: {len(ciktilar)} | Hata: {len(hatalar)}")
                if ciktilar:
                    try:
                        os.startfile(os.path.dirname(ciktilar[-1]))
                    except Exception:
                        pass
                if hatalar:
                    ozet = "\n".join(hatalar[:10])
                    if len(hatalar) > 10:
                        ozet += f"\n... ve {len(hatalar) - 10} hata daha"
                    messagebox.showwarning(
                        "Toplu İşlem Tamamlandı (Hatalı Kayıtlar Var)",
                        f"✅ Başarılı: {len(ciktilar)}\n❌ Hatalı: {len(hatalar)}\n\n{ozet}\n\n"
                        f"Kalan kuyruk: {len(self.is_kuyrugu)} kişi"
                    )
                else:
                    messagebox.showinfo("Başarılı", f"✅ Toplu işlem tamamlandı.\nToplam çıktı: {len(ciktilar)}")
                LOGGER.info("Toplu PDF oluşturma tamamlandı. üretilen=%s hatalı=%s", len(ciktilar), len(hatalar))

            self.root.after(0, toplu_tamamla)

        except InterruptedError:
            self.root.after(0, lambda: self.iptal_tamamla("Toplu işlem kullanıcı tarafından iptal edildi."))
        except Exception as e:
            LOGGER.exception("Toplu PDF oluşturma sırasında kritik hata.")
            self.guncelle_durum("Toplu PDF oluşturma sırasında hata oluştu.")
            self.root.after(0, lambda e=e: (self.arayuz_kilitle(False), messagebox.showerror("Kritik Hata", f"Toplu işlem sırasında hata oluştu:\n{str(e)}")))

    def pdf_olustur(self, final_metin, tarih_manuel, manuel_veriler, siralama_kopyasi, foto_yolu_kopya, foto_hedef_kopya, foto_alan_kopya, calisma_baglami=None, toplu_index=None, toplu_toplam=None, final_ui=True):
        com_init = False
        excel_pid = None
        temp_pdfs = []
        p_yolu = None
        merger = None
        iptal_edildi = False
        baglam = calisma_baglami or {}
        veriler_kopya = baglam.get("veriler", self.veriler or {})
        sablon_yolu_kopya = baglam.get("sablon_yolu", self.sablon_yolu)
        belgeler_klasoru_kopya = baglam.get("belgeler_klasoru", self.belgeler_klasoru)
        durum_on_eki = ""
        if toplu_index is not None and toplu_toplam:
            durum_on_eki = f"[{toplu_index}/{toplu_toplam}] "
        try:
            if self.iptal_istendi_mi():
                if final_ui:
                    self.root.after(0, lambda: self.iptal_tamamla("PDF oluşturma iptal edildi."))
                    return
                raise InterruptedError("PDF oluşturma iptal edildi.")

            pythoncom.CoInitialize()  # EKLENDİ: HATA ÇÖZÜMÜ
            com_init = True
            wb = load_workbook(sablon_yolu_kopya)
            
            if SAYFA_ADI in wb.sheetnames:
                ws = wb[SAYFA_ADI]
            else:
                ws = wb.active

            personel = veriler_kopya.get('TAM_AD', 'AD_YOK')
            
            val_tel = manuel_veriler.get('tel')
            val_kan = manuel_veriler.get('kan')
            val_ogr = manuel_veriler.get('ogr')

            data_map = {
                'B2': personel,
                'B3': veriler_kopya.get('TC'),
                'B4': veriler_kopya.get('MESLEK_TEMIZ'),
                'B6': tarih_manuel,
                'B7': val_tel,
                'B8': val_kan,
                'B9': veriler_kopya.get('DOGUM'),
                'B10': val_ogr,
                'B11': veriler_kopya.get('MESLEK_TAM'),
                'B12': veriler_kopya.get('BABA'),
                'B13': veriler_kopya.get('ADRES')
            }

            for cell, val in data_map.items():
                if val:
                    ws[cell].number_format = '@'
                    ws[cell].value = self.veri_temizleyici(val)

            ws['B15'].number_format = '@'
            ws['B15'].value = final_metin
            ws.row_dimensions[15].height = 60

            isim_dosya = re.sub(r'[\\/*?:"<>|]', "", personel)
            p_yolu = os.path.join(belgeler_klasoru_kopya, f"PERSONEL_{isim_dosya}.xlsx")
            p_yolu = self.benzersiz_dosya_yolu(p_yolu)
            p_yolu = os.path.abspath(p_yolu)
            wb.save(p_yolu)
            wb.close()
            self.guncelle_durum(f"{durum_on_eki}Excel verileri kaydedildi, PDF üretimi başlıyor...")
            time.sleep(1)

            # PDF ÇEVİRME
            merger = PdfMerger()
            xl = win32com.client.DispatchEx("Excel.Application")
            xl.Visible = False
            xl.DisplayAlerts = False
            excel_pid = self.excel_pid_al(xl)
            if excel_pid:
                self.active_excel_pid = excel_pid
                LOGGER.info("Excel instance oluşturuldu. pid=%s", excel_pid)

            try:
                x_wb = xl.Workbooks.Open(p_yolu)
                wb_sayfa_isimleri = [sh.Name for sh in x_wb.Worksheets]

                if foto_yolu_kopya:
                    if os.path.isfile(foto_yolu_kopya):
                        siradaki_sayfalar = []
                        for item in siralama_kopyasi:
                            if item.startswith("[SAYFA] "):
                                ham_ad = item.replace("[SAYFA] ", "", 1)
                                if ham_ad not in siradaki_sayfalar:
                                    siradaki_sayfalar.append(ham_ad)

                        hedef_form_sayfalari = []
                        secim = (foto_hedef_kopya or "").strip()
                        if secim.startswith("Seçili: "):
                            hedef_ham = secim.replace("Seçili: ", "", 1)
                            eslesen = self.eslesen_sayfa_adi_bul(hedef_ham, wb_sayfa_isimleri)
                            if eslesen:
                                hedef_form_sayfalari = [eslesen]
                        elif secim == "Tüm [SAYFA] öğeleri":
                            for ham_ad in siradaki_sayfalar:
                                eslesen = self.eslesen_sayfa_adi_bul(ham_ad, wb_sayfa_isimleri)
                                if eslesen and eslesen not in hedef_form_sayfalari:
                                    hedef_form_sayfalari.append(eslesen)
                        else:
                            # Varsayılan: sıralamadaki ilk [SAYFA]
                            if siradaki_sayfalar:
                                eslesen = self.eslesen_sayfa_adi_bul(siradaki_sayfalar[0], wb_sayfa_isimleri)
                                if eslesen:
                                    hedef_form_sayfalari = [eslesen]

                        if not hedef_form_sayfalari:
                            varsayilan = self.eslesen_sayfa_adi_bul(SAYFA_ADI, wb_sayfa_isimleri) or wb_sayfa_isimleri[0]
                            hedef_form_sayfalari = [varsayilan]

                        for sayfa_adi in hedef_form_sayfalari:
                            ws_form = x_wb.Worksheets(sayfa_adi)
                            self.excel_form_fotograf_ekle(ws_form, foto_yolu_kopya, foto_alan_kopya)
                        self.guncelle_durum("Personel fotoğrafı forma yerleştirildi...")
                    else:
                        LOGGER.warning("Seçilen fotoğraf dosyası bulunamadı: %s", foto_yolu_kopya)

                for sh in x_wb.Worksheets:
                    try:
                        sh.Cells.Replace(What="□", Replacement="", LookAt=2)
                    except Exception as replace_hata:
                        LOGGER.warning("Hücre temizleme hatası (%s): %s", getattr(sh, "Name", "Bilinmiyor"), replace_hata)
                
                x_wb.RefreshAll()
                xl.Calculate()

                toplam = len(siralama_kopyasi)
                for i, item in enumerate(siralama_kopyasi, start=1):
                    if self.iptal_istendi_mi():
                        iptal_edildi = True
                        break

                    self.guncelle_durum(f"{durum_on_eki}PDF birleştiriliyor ({i}/{toplam})")
                    if "[SAYFA]" in item:
                        s_name_ham = item.replace("[SAYFA] ", "", 1)
                        s_name = self.eslesen_sayfa_adi_bul(s_name_ham, wb_sayfa_isimleri)
                        if s_name is None:
                            LOGGER.warning("Sıra öğesi için eşleşen sayfa bulunamadı: %s", s_name_ham)
                            continue
                        t_pdf = os.path.join(belgeler_klasoru_kopya, f"t_{i-1}.pdf")
                        try:
                            try:
                                ws_target = x_wb.Worksheets(s_name)
                            except Exception:
                                ws_target = x_wb.ActiveSheet
                            
                            ws_target.ExportAsFixedFormat(0, t_pdf)
                            merger.append(t_pdf)
                            temp_pdfs.append(t_pdf)
                        except Exception as export_hata:
                            LOGGER.warning("Sayfa PDF'e çevrilemedi (%s): %s", s_name, export_hata)
                    elif "[DOSYA]" in item:
                        d_path = os.path.join(belgeler_klasoru_kopya, item.replace("[DOSYA] ", ""))
                        merger.append(d_path)

                x_wb.Close(False)
            finally:
                xl.Quit()
                self.exceli_zorla_kapat(excel_pid)

            if iptal_edildi or self.iptal_istendi_mi():
                if merger is not None:
                    try:
                        merger.close()
                    except Exception:
                        pass
                    merger = None

                for t in temp_pdfs:
                    try:
                        os.remove(t)
                    except Exception:
                        pass

                if final_ui:
                    self.root.after(0, lambda: self.iptal_tamamla("PDF oluşturma kullanıcı tarafından iptal edildi."))
                    return
                raise InterruptedError("PDF oluşturma kullanıcı tarafından iptal edildi.")

            self.guncelle_durum(f"{durum_on_eki}Birleştirilmiş PDF kaydediliyor...")
            son_cikti = os.path.join(belgeler_klasoru_kopya, f"{isim_dosya}_SOZLESME.pdf")
            son_cikti = self.benzersiz_dosya_yolu(son_cikti)
            merger.write(son_cikti)
            merger.close()
            merger = None

            for t in temp_pdfs:
                try:
                    os.remove(t)
                except Exception as sil_hata:
                    LOGGER.warning("Geçici PDF silinemedi (%s): %s", t, sil_hata)

            if final_ui:
                def tamamla():
                    self.arayuz_kilitle(False)
                    self.guncelle_durum("PDF oluşturma tamamlandı.")
                    os.startfile(son_cikti)
                    messagebox.showinfo("Başarılı", "✅ İşlem Başarıyla Tamamlandı!\nDosya açılıyor...")
                    LOGGER.info("PDF oluşturma tamamlandı. çıktı=%s", son_cikti)
                 
                self.root.after(0, tamamla)
                return

            LOGGER.info("PDF oluşturma tamamlandı (toplu mod). çıktı=%s", son_cikti)
            return son_cikti

        except Exception as e:
            self.exceli_zorla_kapat(excel_pid)
            if merger is not None:
                try:
                    merger.close()
                except Exception:
                    pass
            for t in temp_pdfs:
                try:
                    os.remove(t)
                except Exception:
                    pass
            LOGGER.exception("PDF oluşturma sırasında kritik hata.")
            if final_ui:
                self.guncelle_durum("PDF oluşturma sırasında hata oluştu.")
                self.root.after(0, lambda e=e: (self.arayuz_kilitle(False), messagebox.showerror("Kritik Hata", f"İşlem sırasında hata oluştu:\n{str(e)}")))
                return
            raise
        finally:
            if p_yolu and (iptal_edildi or self.iptal_istendi_mi()):
                try:
                    if os.path.exists(p_yolu):
                        os.remove(p_yolu)
                        LOGGER.info("İptal sonrası geçici personel Excel dosyası silindi: %s", p_yolu)
                except Exception:
                    LOGGER.warning("İptal sonrası geçici personel Excel silinemedi: %s", p_yolu)
            if com_init:
                pythoncom.CoUninitialize()

if __name__ == "__main__":
    app = KarmarineOtomasyon()
    app.panel()

