import os
import sys
import ssl
import time
import base64
import threading
import subprocess
import re
import webbrowser
import urllib.request
import urllib.parse
import json
import tkinter as tk
from PIL import Image
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime
import pandas as pd
import customtkinter as ctk
from tkinter import filedialog, messagebox
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

# Programın Mevcut Sürümü
MEVCUT_SURUM = "4.8"
GITHUB_REPO = "muallimun/yok-tez-botu"

STANDART_SUTUNLAR = [
    "Tez No", "Tez Adı", "İngilizce Adı", "Yazar", "Yıl", "Tür", "Dil", "Konu",
    "Üniversite", "Enstitü", "Anabilim Dalı", "Bilim Dalı", "Danışman"
]

# PyInstaller İçin Gerekli Dosya Yolu Bulucu
def kaynak_yolu(relative_path):
    if hasattr(sys, 'frozen'):
        base_path = os.path.dirname(sys.executable)
    else:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

# Kusursuz Türkçe Arama İçin Dönüştürücü
def turkce_kucult(text):
    return str(text).replace("I", "ı").replace("İ", "i").lower()

# --- ESTETİK TOOLTIP (İpucu Baloncuğu) SINIFI ---
class ToolTip:
    def __init__(self, widget, text):
        self.widget = widget
        self.text = text
        self.tooltip_window = None
        self.id = None
        self.widget.bind("<Enter>", self.enter)
        self.widget.bind("<Leave>", self.leave)

    def enter(self, event=None):
        self.unschedule()
        self.id = self.widget.after(600, self.showtip)

    def leave(self, event=None):
        self.unschedule()
        self.hidetip()

    def unschedule(self):
        id_ = getattr(self, "id", None)
        if id_:
            self.widget.after_cancel(id_)
            self.id = None

    def showtip(self, event=None):
        if self.tooltip_window or not self.text:
            return
        try:
            x = self.widget.winfo_rootx() + 25
            y = self.widget.winfo_rooty() + 25
            self.tooltip_window = tw = tk.Toplevel(self.widget)
            tw.wm_overrideredirect(True)
            tw.wm_geometry(f"+{x}+{y}")
            tw.attributes("-topmost", True)

            label = tk.Label(
                tw, text=self.text, justify='left',
                background="#2C3E50", foreground="#ECF0F1", relief='solid', borderwidth=1,
                font=("Segoe UI", 11), padx=10, pady=8
            )
            label.pack(ipadx=1)
        except:
            pass

    def hidetip(self):
        tw = self.tooltip_window
        self.tooltip_window = None
        if tw:
            try:
                tw.destroy()
            except:
                pass

# Tema Ayarları
ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("blue")

class PremiumTezBot(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title(f"YÖK Tez Merkezi | Profesyonel Veri Kazıma ve Referans Aracı v{MEVCUT_SURUM}")
        self.geometry("1200x880")
        self.minsize(1050, 800)

        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        # Ortak Bayraklar
        self.durdur_istendi = False

        # TAB 1 Değişkenleri
        self.islem_devam_ediyor = False
        self.toplam_bulunan_tez = 0
        self.islenen_tez_sayisi = 0

        # TAB 2 Değişkenleri
        self.kurtarma_devam_ediyor = False
        self.kurtarma_df = None
        self.kurtarma_dosya_yolu = ""
        self.manuel_eklenen_sayi = 0
        self.kurtarilacak_tez_sayisi = 0
        self.kurtarilan_tez_sayisi = 0

        # TAB 3 Değişkenleri (Okuma Odası)
        self.okuma_df = None
        self.okuma_dosya_yolu = ""
        self.gosterilen_tezler = pd.DataFrame()
        self.secili_indexler = set()
        self.kart_widgetlari = []
        self.okuma_sayfa = 1
        self.okuma_sayfa_basina = 100
        self.univ_map = {}
        self._arama_job = None
        self.aktif_okuma_sira = None
        self.aktif_kopyala_metni = ""
        self.aktif_pdf_yolu = ""

        self.arayuzu_olustur()
        self.guncelleme_kontrolunu_baslat()

    def guncelleme_kontrolunu_baslat(self):
        threading.Thread(target=self._guncelleme_denetle, daemon=True).start()

    def _guncelleme_denetle(self):
        try:
            url = f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest"
            req = urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0'})
            with urllib.request.urlopen(req, timeout=5) as response:
                data = json.loads(response.read().decode())
                latest_tag = data.get("tag_name", "").replace("v", "")
                release_url = data.get("html_url", "")
                if self._versiyon_karsilastir(MEVCUT_SURUM, latest_tag):
                    self.after(2000, lambda: self._guncelleme_uyarisi_goster(latest_tag, release_url))
        except Exception:
            pass

    def _versiyon_karsilastir(self, mevcut, yeni):
        try:
            mevcut_parcalar = [int(x) for x in mevcut.split(".")]
            yeni_parcalar = [int(x) for x in yeni.split(".")]
            return yeni_parcalar > mevcut_parcalar
        except:
            return False

    def _guncelleme_uyarisi_goster(self, yeni_surum, url):
        cevap = messagebox.askyesno(
            "Yeni Sürüm Mevcut!",
            f"YÖK Tez Botu'nun yeni bir sürümü yayınlandı!\n\n"
            f"Mevcut Sürüm: v{MEVCUT_SURUM}\n"
            f"Yeni Sürüm: v{yeni_surum}\n\n"
            "Yeni özellikleri ve hata düzeltmelerini içeren bu güncellemeyi indirmek için indirme sayfasına gitmek ister misiniz?"
        )
        if cevap:
            webbrowser.open(url)

    def dosyayi_ac(self, dosya_yolu):
        try:
            if os.name == 'nt':
                os.startfile(dosya_yolu)
            elif sys.platform == 'darwin':
                subprocess.call(('open', dosya_yolu))
            else:
                subprocess.call(('xdg-open', dosya_yolu))
        except Exception as e:
            messagebox.showwarning("Uyarı", f"Dosya otomatik olarak açılamadı.\n{e}")

    def arayuzu_olustur(self):
        # ==================== KENAR ÇUBUĞU ====================
        self.sidebar = ctk.CTkFrame(self, width=280, corner_radius=0, fg_color="#1a1a24")
        self.sidebar.grid(row=0, column=0, sticky="nsew")
        self.sidebar.grid_rowconfigure(6, weight=1)

        self.logo_label = ctk.CTkLabel(self.sidebar, text="🎓 YÖK TEZ BOTU", font=ctk.CTkFont(size=22, weight="bold"))
        self.logo_label.grid(row=0, column=0, padx=15, pady=(20, 5))
        self.versiyon_label = ctk.CTkLabel(self.sidebar, text=f"Data Mining Edition v{MEVCUT_SURUM}", text_color="#AAB7B8", font=ctk.CTkFont(size=11))
        self.versiyon_label.grid(row=1, column=0, padx=15, pady=(0, 10))

        self.amac_frame = ctk.CTkFrame(self.sidebar, fg_color="#1F618D", corner_radius=8)
        self.amac_frame.grid(row=2, column=0, padx=10, pady=5, sticky="ew")
        amac_text = (
            "📌 KULLANIM AMACI\n\n"
            "Araştırmalarınızı Excel'e dönüştürür,\n"
            "açık erişimli tez PDF'lerini indirir,\n"
            "eksik listeleri onarır ve Zotero sunar."
        )
        ctk.CTkLabel(self.amac_frame, text=amac_text, justify="left", font=ctk.CTkFont(size=11), text_color="white").pack(padx=8, pady=8, anchor="w")

        self.uyari_frame = ctk.CTkFrame(self.sidebar, fg_color="#922B21", corner_radius=8)
        self.uyari_frame.grid(row=3, column=0, padx=10, pady=5, sticky="ew")
        uyari_text = (
            "⚠️ ÖNEMLİ UYARI\n\n"
            "İşlem başladıktan sonra Chrome\n"
            "penceresini KAPATMAYIN ve\n"
            "simge durumuna küçültmeyin!\n"
            "Arka planda açık bırakın."
        )
        ctk.CTkLabel(self.uyari_frame, text=uyari_text, justify="left", font=ctk.CTkFont(size=11, weight="bold"), text_color="white").pack(padx=8, pady=8, anchor="w")

        self.btn_tarayici = ctk.CTkButton(self.sidebar, text="🌐 1. Chrome'u Başlat (Zorunlu)", command=self.tarayiciyi_ac, height=40, fg_color="#2980B9", hover_color="#1A5276", font=ctk.CTkFont(weight="bold", size=13))
        self.btn_tarayici.grid(row=4, column=0, padx=10, pady=(10, 5), sticky="ew")
        ToolTip(self.btn_tarayici, "Selenium bağlantısı için Chrome'u hata ayıklama (9222) portuyla başlatır.")

        self.btn_genel_kilavuz = ctk.CTkButton(self.sidebar, text="📖 Adım Adım Kılavuz", command=self.genel_kilavuz_goster, height=40, fg_color="#2C3E50", hover_color="#1A5276", font=ctk.CTkFont(weight="bold", size=13))
        self.btn_genel_kilavuz.grid(row=5, column=0, padx=10, pady=(5, 5), sticky="ew")
        ToolTip(self.btn_genel_kilavuz, "Programı nasıl kullanacağınıza dair adım adım talimatları gösterir.")

        try:
            logo_path = kaynak_yolu("logo.png")
            logo_image = ctk.CTkImage(light_image=Image.open(logo_path), dark_image=Image.open(logo_path), size=(120, 38))
            self.logo_buton = ctk.CTkButton(self.sidebar, image=logo_image, text="", fg_color="transparent", hover_color="#2C3E50", width=120, command=lambda: webbrowser.open("https://www.muallimun.com"))
            self.logo_buton.grid(row=6, column=0, pady=(20, 5))
            self.logo_buton.configure(cursor="hand2")
            ToolTip(self.logo_buton, "Yazılımcının web sitesini ziyaret et.")
        except Exception:
            self.logo_hata = ctk.CTkLabel(self.sidebar, text="muallimun.com", font=ctk.CTkFont(underline=True), cursor="hand2")
            self.logo_hata.grid(row=6, column=0, pady=(20, 5))
            self.logo_hata.bind("<Button-1>", lambda e: webbrowser.open("https://www.muallimun.com"))

        self.lbl_sistem_durumu = ctk.CTkLabel(self.sidebar, text="Sistem: Beklemede", text_color="#2ECC71", font=ctk.CTkFont(weight="bold"))
        self.lbl_sistem_durumu.grid(row=7, column=0, padx=10, pady=10, sticky="s")

        self.btn_yasal = ctk.CTkButton(self.sidebar, text="⚖️ Yasal Uyarı ve Şartlar", command=self.yasal_uyari_goster, fg_color="transparent", text_color="#95A5A6", hover_color="#2C3E50", font=ctk.CTkFont(size=11, underline=True))
        self.btn_yasal.grid(row=8, column=0, pady=(0, 10), sticky="s")
        ToolTip(self.btn_yasal, "Kullanım koşullarını ve yasal metni okuyun.")

        # ==================== ANA EKRAN (SEKMELER) ====================
        self.main_view = ctk.CTkFrame(self, fg_color="transparent")
        self.main_view.grid(row=0, column=1, sticky="nsew", padx=15, pady=15)
        self.main_view.grid_columnconfigure(0, weight=1)
        self.main_view.grid_rowconfigure(0, weight=1)

        self.tabview = ctk.CTkTabview(
            self.main_view, corner_radius=10, fg_color="#181824",
            segmented_button_selected_color="#E67E22",
            segmented_button_selected_hover_color="#D35400",
            segmented_button_unselected_color="#2C3E50",
            text_color="#ECF0F1",
            command=self.sekme_degisti
        )
        self.tabview.grid(row=0, column=0, sticky="nsew")
        self.tabview._segmented_button.configure(font=ctk.CTkFont(size=14, weight="bold"))

        self.tab_1 = self.tabview.add("🔍 Genel Tarama")
        self.tab_2 = self.tabview.add("🛠️ Veri Kurtarma & Zenginleştirme")
        self.tab_3 = self.tabview.add("📖 Akademik Okuma Odası & Zotero")

        self.tab_1.grid_columnconfigure(0, weight=1)
        self.tab_1.grid_rowconfigure(2, weight=1)
        self.tab_2.grid_columnconfigure(0, weight=1)
        self.tab_2.grid_rowconfigure(4, weight=1)
        self.tab_3.grid_columnconfigure(0, weight=1)
        self.tab_3.grid_rowconfigure(1, weight=1)

        self.tab_1_olustur()
        self.tab_2_olustur()
        self.tab_3_olustur()

    def sekme_degisti(self):
        secili = self.tabview.get()
        if "Akademik Okuma Odası" in secili:
            self.sidebar.grid_remove()
        else:
            self.sidebar.grid(row=0, column=0, sticky="nsew")

    # ==================== TAB 1 (GENEL TARAMA MODÜLÜ) ====================
    def tab_1_olustur(self):
        self.settings_card = ctk.CTkFrame(self.tab_1, corner_radius=10, fg_color="#212130")
        self.settings_card.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        self.settings_card.grid_columnconfigure(0, weight=1)

        self.info_card = ctk.CTkFrame(self.settings_card, fg_color="#2C3E50", corner_radius=8)
        self.info_card.grid(row=0, column=0, padx=15, pady=10, sticky="ew")

        self.lbl_varsayilan_baslik = ctk.CTkLabel(self.info_card, text="✅ Varsayılan Kayıt Sütunları:", font=ctk.CTkFont(size=12, weight="bold"), text_color="#2ECC71")
        self.lbl_varsayilan_baslik.grid(row=0, column=0, padx=15, pady=(8, 0), sticky="w")
        self.lbl_varsayilan_metin = ctk.CTkLabel(self.info_card, text="Tez No, Tez Adı, İngilizce Adı, Yazar, Yıl, Tür, Dil, Konu, Üniversite, Enstitü, Anabilim Dalı, Bilim Dalı, Danışman.", font=ctk.CTkFont(size=11), text_color="#ECF0F1", justify="left")
        self.lbl_varsayilan_metin.grid(row=1, column=0, padx=15, pady=(2, 8), sticky="w")

        self.lbl_dikkat_baslik = ctk.CTkLabel(self.info_card, text="⚠️ Dikkat:", font=ctk.CTkFont(size=12, weight="bold"), text_color="#F1C40F")
        self.lbl_dikkat_baslik.grid(row=2, column=0, padx=15, pady=(2, 0), sticky="w")
        self.lbl_dikkat_metin = ctk.CTkLabel(self.info_card, text="Özet ve PDF indirme seçenekleri her tez için ek okuma/indirme yapacağından işlem süresini uzatır. İndirilemeyen PDF'ler Excel'de ayrıca raporlanır.", font=ctk.CTkFont(size=11), text_color="#ECF0F1", justify="left")
        self.lbl_dikkat_metin.grid(row=3, column=0, padx=15, pady=(2, 8), sticky="w")

        self.lbl_ayarlar = ctk.CTkLabel(self.settings_card, text="⚙️ Ekstra Veri ve PDF İndirme Ayarları (İsteğe Bağlı)", font=ctk.CTkFont(size=13, weight="bold"), text_color="#F39C12")
        self.lbl_ayarlar.grid(row=1, column=0, padx=20, pady=(2, 2), sticky="w")

        self.var_tr = ctk.BooleanVar(value=False)
        self.var_en = ctk.BooleanVar(value=False)
        self.var_pdf = ctk.BooleanVar(value=False)
        self.var_matris = ctk.BooleanVar(value=False)

        self.chk_frame = ctk.CTkFrame(self.settings_card, fg_color="transparent")
        self.chk_frame.grid(row=2, column=0, padx=20, pady=(0, 10), sticky="w")

        chk_tr = ctk.CTkCheckBox(self.chk_frame, text="Türkçe Özet", variable=self.var_tr)
        chk_tr.pack(side="left", padx=(0, 12))
        ToolTip(chk_tr, "Tezin Türkçe özetini çekmek için işaretleyin.")

        chk_en = ctk.CTkCheckBox(self.chk_frame, text="İngilizce Özet", variable=self.var_en)
        chk_en.pack(side="left", padx=(0, 12))
        ToolTip(chk_en, "Tezin İngilizce özetini çekmek için işaretleyin.")

        chk_pdf = ctk.CTkCheckBox(self.chk_frame, text="📥 Açık Erişimli PDF'leri İndir", variable=self.var_pdf, text_color="#2ECC71", font=ctk.CTkFont(weight="bold"))
        chk_pdf.pack(side="left", padx=(0, 12))
        ToolTip(chk_pdf, "Açık erişimli tezlerin PDF dosyalarını Excel'in yanındaki '_PDF' klasörüne indirir; kapalı veya indirilemeyen PDF'leri Excel'de raporlar.")

        chk_matris = ctk.CTkCheckBox(self.chk_frame, text="Literatür Matrisi (Şablon) Ekle", variable=self.var_matris, text_color="#3498DB", font=ctk.CTkFont(weight="bold"))
        chk_matris.pack(side="left")
        ToolTip(chk_matris, "Excel sonuna araştırmalarınızda not almanız için boş analiz sütunları ekler.")

        self.btn_frame_1 = ctk.CTkFrame(self.tab_1, fg_color="transparent")
        self.btn_frame_1.grid(row=1, column=0, sticky="ew", pady=(0, 10))
        self.btn_frame_1.grid_columnconfigure(0, weight=4)
        self.btn_frame_1.grid_columnconfigure(1, weight=1)

        self.btn_baslat = ctk.CTkButton(self.btn_frame_1, text="🚀 2. Verileri Çek ve Excel'e Kaydet", command=self.baslat_thread, height=45, font=ctk.CTkFont(size=14, weight="bold"), fg_color="#27AE60", hover_color="#1E8449")
        self.btn_baslat.grid(row=0, column=0, sticky="ew", padx=(0, 10))
        ToolTip(self.btn_baslat, "Tarama işlemini başlatır ve sonuçları bilgisayarınıza Excel olarak kaydeder.")

        self.btn_durdur = ctk.CTkButton(self.btn_frame_1, text="🛑 İşlemi Durdur", command=self.durdur_tab1, height=45, font=ctk.CTkFont(size=13, weight="bold"), fg_color="#C0392B", hover_color="#922B21", state="disabled")
        self.btn_durdur.grid(row=0, column=1, sticky="ew")
        ToolTip(self.btn_durdur, "Uzun süren işlemleri anında keser ve toplanan veriyi kurtararak kaydeder.")

        self.log_card = ctk.CTkFrame(self.tab_1, corner_radius=10, fg_color="#212130")
        self.log_card.grid(row=2, column=0, sticky="nsew")
        self.log_card.grid_columnconfigure(0, weight=1)
        self.log_card.grid_rowconfigure(2, weight=1)

        self.prog_header = ctk.CTkFrame(self.log_card, fg_color="transparent")
        self.prog_header.grid(row=0, column=0, sticky="ew", padx=15, pady=(8, 0))
        self.lbl_ilerleme_baslik = ctk.CTkLabel(self.prog_header, text="📊 İşlem Durumu", font=ctk.CTkFont(size=14, weight="bold"))
        self.lbl_ilerleme_baslik.pack(side="left")
        self.lbl_yuzde = ctk.CTkLabel(self.prog_header, text="Bekleniyor...", font=ctk.CTkFont(size=13, weight="bold"), text_color="#F1C40F")
        self.lbl_yuzde.pack(side="right")

        self.progress_bar = ctk.CTkProgressBar(self.log_card, height=12, fg_color="#2C3E50", progress_color="#27AE60")
        self.progress_bar.set(0.0)
        self.progress_bar.grid(row=1, column=0, sticky="ew", padx=15, pady=(5, 5))

        self.konsol = ctk.CTkTextbox(self.log_card, font=ctk.CTkFont(family="Consolas", size=12), fg_color="#111118", text_color="#2ECC71")
        self.konsol.grid(row=2, column=0, padx=15, pady=(5, 10), sticky="nsew")
        self.konsol.insert("0.0", "Sistem hazır. Lütfen Chrome'u başlatıp aramanızı yapın.\n")
        self.konsol.configure(state="disabled")

    # ==================== TAB 2 (KURTARMA, ZENGİNLEŞTİRME & TEZ NO İLE VERİ/PDF ÇEKME) ====================
    def tab_2_olustur(self):
        self.info_card_2 = ctk.CTkFrame(self.tab_2, corner_radius=8, fg_color="#1F618D")
        self.info_card_2.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        self.info_card_2.grid_columnconfigure(0, weight=1)

        info_text = (
            "💡 Excel dosyanızdaki eksik künye/özet/PDF dosyalarını tamamlayabilir VEYA doğrudan tekli/toplu Tez No girerek veri ve PDF çekebilirsiniz.\n"
            "❗ İşleme başlamadan önce sol paneldeki '1. Chrome'u Başlat' butonuna tıklayarak tarayıcıyı hazırda tutun."
        )
        lbl_info = ctk.CTkLabel(self.info_card_2, text=info_text, font=ctk.CTkFont(size=12), text_color="#ECF0F1", justify="left")
        lbl_info.grid(row=0, column=0, padx=15, pady=8, sticky="w")

        btn_yardim = ctk.CTkButton(self.info_card_2, text="ℹ️ Nasıl Çalışır?", width=115, height=32, command=self.kurtarma_kilavuzu_goster, fg_color="#1A5276", hover_color="#154360", font=ctk.CTkFont(weight="bold", size=12))
        btn_yardim.grid(row=0, column=1, padx=15, pady=8, sticky="e")
        ToolTip(btn_yardim, "Excel onarma, tekli/toplu Tez No ile veri çekme ve PDF indirme kılavuzunu açar.")

        # Veri Kaynağı Kartı (Excel Yükleme + Tekli/Toplu Tez No Girişi)
        self.file_card = ctk.CTkFrame(self.tab_2, corner_radius=10, fg_color="#212130")
        self.file_card.grid(row=1, column=0, sticky="ew", pady=(0, 8))
        self.file_card.grid_columnconfigure(3, weight=1)

        self.btn_excel_yukle = ctk.CTkButton(self.file_card, text="📂 Excel Dosyası Yükle", width=165, command=self.excel_yukle, fg_color="#8E44AD", hover_color="#732D91", font=ctk.CTkFont(weight="bold"))
        self.btn_excel_yukle.grid(row=0, column=0, padx=(15, 6), pady=(10, 5), sticky="w")
        ToolTip(self.btn_excel_yukle, "Eksik verileri olan veya sadece Tez No sütunu içeren Excel dosyanızı yükleyin.")

        self.btn_toplu_tezno = ctk.CTkButton(self.file_card, text="📋 Toplu Tez No Girişi", width=170, command=self.toplu_tez_no_penceresi_ac, fg_color="#2980B9", hover_color="#1A5276", font=ctk.CTkFont(weight="bold"))
        self.btn_toplu_tezno.grid(row=0, column=1, padx=6, pady=(10, 5), sticky="w")
        ToolTip(self.btn_toplu_tezno, "Alt alta veya karışık halde birden fazla Tez No yapıştırmak için geniş giriş penceresini açar.")

        self.btn_liste_sifirla = ctk.CTkButton(self.file_card, text="🗑️ Sıfırla", width=90, command=self.kurtarma_listesini_sifirla, fg_color="#566573", hover_color="#34495E", state="disabled")
        self.btn_liste_sifirla.grid(row=0, column=2, padx=6, pady=(10, 5), sticky="w")
        ToolTip(self.btn_liste_sifirla, "Yüklü Excel listesini ve eklenen Tez No kuyruğunu temizler.")

        self.lbl_excel_durum = ctk.CTkLabel(self.file_card, text="Henüz dosya yüklenmedi veya Tez No eklenmedi.", text_color="#BDC3C7", font=ctk.CTkFont(size=12))
        self.lbl_excel_durum.grid(row=0, column=3, padx=(10, 15), pady=(10, 5), sticky="w")

        self.hizli_ekle_frame = ctk.CTkFrame(self.file_card, fg_color="transparent")
        self.hizli_ekle_frame.grid(row=1, column=0, columnspan=4, sticky="ew", padx=15, pady=(2, 10))
        self.hizli_ekle_frame.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(self.hizli_ekle_frame, text="🔢 Hızlı Tez No Ekle:", font=ctk.CTkFont(size=12, weight="bold"), text_color="#F1C40F").grid(row=0, column=0, padx=(0, 10), sticky="w")

        self.entry_tez_no = ctk.CTkEntry(
            self.hizli_ekle_frame,
            placeholder_text="Tek tek veya virgül/boşluk ile çoklu Tez No yazıp Enter'a basın (Örn: 861668, 968177)..."
        )
        self.entry_tez_no.grid(row=0, column=1, padx=(0, 8), sticky="ew")
        self.entry_tez_no.bind("<Return>", self.hizli_tez_no_ekle)
        self.entry_tez_no.bind("<KeyRelease>", self._hizli_giris_buton_kontrol)
        ToolTip(self.entry_tez_no, "Tek bir Tez No veya virgül/boşlukla ayrılmış birden fazla Tez No girip Enter tuşuna basabilirsiniz.")

        self.btn_tez_no_ekle = ctk.CTkButton(self.hizli_ekle_frame, text="➕ Listeye Ekle", width=130, command=self.hizli_tez_no_ekle, fg_color="#27AE60", hover_color="#1E8449", font=ctk.CTkFont(weight="bold"))
        self.btn_tez_no_ekle.grid(row=0, column=2, sticky="e")
        ToolTip(self.btn_tez_no_ekle, "Kutudaki Tez No'ları tarama kuyruğuna ekler.")

        # Operasyon Modu Kartı
        self.ayar_card_2 = ctk.CTkFrame(self.tab_2, corner_radius=10, fg_color="#212130")
        self.ayar_card_2.grid(row=2, column=0, sticky="ew", pady=(0, 8))
        self.ayar_card_2.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(self.ayar_card_2, text="🛠️ Operasyon Modu (İstediğinizi Seçin)", font=ctk.CTkFont(size=13, weight="bold"), text_color="#F39C12").grid(row=0, column=0, padx=15, pady=(8, 2), sticky="w")

        self.var_mod_a = ctk.BooleanVar(value=True)
        self.chk_mod_a = ctk.CTkCheckBox(self.ayar_card_2, text="Mod A: Temel Künyesi (Tez Adı, İngilizce Adı, Yazar, Danışman, Üniversite vb.) eksik olanları tamamla.", variable=self.var_mod_a)
        self.chk_mod_a.grid(row=1, column=0, padx=15, pady=(2, 2), sticky="w")
        ToolTip(self.chk_mod_a, "Sadece Tez No girilen veya Tez Adı, Yazar, Üniversite gibi temel bilgileri eksik olan tezlerin tüm künyesini çeker.")

        self.var_mod_b_tr = ctk.BooleanVar(value=False)
        self.var_mod_b_en = ctk.BooleanVar(value=False)
        self.var_mod_b_pdf = ctk.BooleanVar(value=False)
        self.var_mod_b_matris = ctk.BooleanVar(value=False)

        mod_b_frame = ctk.CTkFrame(self.ayar_card_2, fg_color="transparent")
        mod_b_frame.grid(row=2, column=0, padx=15, pady=(2, 10), sticky="w")
        ctk.CTkLabel(mod_b_frame, text="Mod B (Zenginleştirme): Eksikleri tamamla: ").pack(side="left")

        chk_b_tr = ctk.CTkCheckBox(mod_b_frame, text="TR Özet", variable=self.var_mod_b_tr)
        chk_b_tr.pack(side="left", padx=8)
        ToolTip(chk_b_tr, "Sadece Türkçe özeti eksik/boş olan tezler için YÖK'ten özet çeker. Zaten varsa atlar.")

        chk_b_en = ctk.CTkCheckBox(mod_b_frame, text="EN Özet", variable=self.var_mod_b_en)
        chk_b_en.pack(side="left", padx=8)
        ToolTip(chk_b_en, "Sadece İngilizce özeti eksik/boş olan tezler için YÖK'ten özet çeker. Zaten varsa atlar.")

        chk_b_pdf = ctk.CTkCheckBox(mod_b_frame, text="📥 PDF İndir", variable=self.var_mod_b_pdf, text_color="#2ECC71", font=ctk.CTkFont(weight="bold"))
        chk_b_pdf.pack(side="left", padx=8)
        ToolTip(chk_b_pdf, "Listedeki tezlerin açık erişimli PDF dosyalarını indirir; kapalı veya indirilemeyen PDF'leri Excel'de raporlar.")

        chk_b_matris = ctk.CTkCheckBox(mod_b_frame, text="Literatür Matrisi (Şablon)", variable=self.var_mod_b_matris, text_color="#3498DB", font=ctk.CTkFont(weight="bold"))
        chk_b_matris.pack(side="left", padx=(8, 0))
        ToolTip(chk_b_matris, "Excel sonuna araştırmalarınızda not almanız için boş analiz sütunları ekler.")

        self.btn_frame_2 = ctk.CTkFrame(self.tab_2, fg_color="transparent")
        self.btn_frame_2.grid(row=3, column=0, sticky="ew", pady=(0, 8))
        self.btn_frame_2.grid_columnconfigure(0, weight=4)
        self.btn_frame_2.grid_columnconfigure(1, weight=1)

        self.btn_kurtar_baslat = ctk.CTkButton(self.btn_frame_2, text="⚡ 2. Verileri Çek / Güncelle ve Excel'e Kaydet", command=self.kurtarma_baslat_thread, height=45, font=ctk.CTkFont(size=14, weight="bold"), fg_color="#D35400", hover_color="#A04000", state="disabled")
        self.btn_kurtar_baslat.grid(row=0, column=0, sticky="ew", padx=(0, 10))
        ToolTip(self.btn_kurtar_baslat, "Kuyruktaki Tez No'ları, eksik künyeleri ve seçiliyse PDF dosyalarını YÖK'ten çekerek yeni bir Excel oluşturur.")

        self.btn_kurtar_durdur = ctk.CTkButton(self.btn_frame_2, text="🛑 İşlemi Durdur", command=self.durdur_tab2, height=45, font=ctk.CTkFont(size=13, weight="bold"), fg_color="#C0392B", hover_color="#922B21", state="disabled")
        self.btn_kurtar_durdur.grid(row=0, column=1, sticky="ew")
        ToolTip(self.btn_kurtar_durdur, "İşlemi yarıda keser ve o ana kadar çekilen verileri kaydeder.")

        # Konsol
        self.log_card_2 = ctk.CTkFrame(self.tab_2, corner_radius=10, fg_color="#212130")
        self.log_card_2.grid(row=4, column=0, sticky="nsew")
        self.log_card_2.grid_columnconfigure(0, weight=1)
        self.log_card_2.grid_rowconfigure(2, weight=1)

        self.prog_header_2 = ctk.CTkFrame(self.log_card_2, fg_color="transparent")
        self.prog_header_2.grid(row=0, column=0, sticky="ew", padx=15, pady=(8, 0))
        self.lbl_ilerleme_baslik_2 = ctk.CTkLabel(self.prog_header_2, text="📊 İşlem Durumu", font=ctk.CTkFont(size=14, weight="bold"))
        self.lbl_ilerleme_baslik_2.pack(side="left")
        self.lbl_yuzde_2 = ctk.CTkLabel(self.prog_header_2, text="Hazır", font=ctk.CTkFont(size=13, weight="bold"), text_color="#F1C40F")
        self.lbl_yuzde_2.pack(side="right")

        self.progress_bar_2 = ctk.CTkProgressBar(self.log_card_2, height=12, fg_color="#2C3E50", progress_color="#D35400")
        self.progress_bar_2.set(0.0)
        self.progress_bar_2.grid(row=1, column=0, sticky="ew", padx=15, pady=(5, 5))

        self.konsol_2 = ctk.CTkTextbox(self.log_card_2, font=ctk.CTkFont(family="Consolas", size=12), fg_color="#111118", text_color="#F39C12")
        self.konsol_2.grid(row=2, column=0, padx=15, pady=(5, 10), sticky="nsew")
        self.konsol_2.insert("0.0", "Hazır. Excel dosyası yükleyebilir veya doğrudan tekli/toplu Tez No ekleyebilirsiniz.\n")
        self.konsol_2.configure(state="disabled")

    # ==================== TAB 3 (AKADEMİK OKUMA ODASI & ZOTERO) ====================
    def tab_3_olustur(self):
        self.top_bar_3 = ctk.CTkFrame(self.tab_3, corner_radius=10, fg_color="#212130")
        self.top_bar_3.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        self.top_bar_3.grid_columnconfigure(2, weight=1)

        self.btn_okuma_yukle = ctk.CTkButton(self.top_bar_3, text="📂 Veritabanı Yükle", width=140, command=self.okuma_excel_yukle, fg_color="#8E44AD", hover_color="#732D91", font=ctk.CTkFont(weight="bold"))
        self.btn_okuma_yukle.grid(row=0, column=0, padx=10, pady=10)
        ToolTip(self.btn_okuma_yukle, "Okumak veya Zotero'ya aktarmak istediğiniz Excel dosyasını seçin.")

        self.cmb_kriter = ctk.CTkComboBox(self.top_bar_3, values=["Tümü", "Tez Adı", "Yazar", "Danışman", "Konu"], state="readonly", width=110)
        self.cmb_kriter.grid(row=0, column=1, padx=5, pady=10)
        self.cmb_kriter.set("Tümü")
        ToolTip(self.cmb_kriter, "Arama yapılacak sütunu seçin.")

        self.arama_kutu = ctk.CTkEntry(self.top_bar_3, placeholder_text="Arama metnini girin ve 'Ara' butonuna basın...", state="disabled")
        self.arama_kutu.grid(row=0, column=2, padx=(5, 0), pady=10, sticky="ew")
        self.arama_kutu.bind("<Return>", self.okuma_filtrele)
        self.arama_kutu.bind("<Button-1>", lambda e: self.arama_kutusunu_temizle())
        ToolTip(self.arama_kutu, "Hızlı kelime araması. Tıkladığınızda önceki arama otomatik temizlenir.")

        self.btn_arama_temizle = ctk.CTkButton(self.top_bar_3, text="✖", width=28, fg_color="#C0392B", hover_color="#922B21", command=self.arama_kutusunu_temizle, state="disabled")
        self.btn_arama_temizle.grid(row=0, column=3, padx=(2, 5), pady=10)
        ToolTip(self.btn_arama_temizle, "Arama kutusunu temizler.")

        self.btn_ara = ctk.CTkButton(self.top_bar_3, text="🔍 Ara", width=60, command=self.okuma_filtrele, state="disabled", fg_color="#2980B9", hover_color="#1A5276")
        self.btn_ara.grid(row=0, column=4, padx=5, pady=10)
        ToolTip(self.btn_ara, "Aramayı hemen başlatmak için tıklayın.")

        self.cmb_univ = ctk.CTkComboBox(self.top_bar_3, values=["Tüm Üniversiteler"], state="disabled", width=220, command=self.okuma_filtrele)
        self.cmb_univ.grid(row=0, column=5, padx=5, pady=10)
        self.cmb_univ.bind("<KeyRelease>", self.univ_canli_arama)
        ToolTip(self.cmb_univ, "Sadece belirli bir üniversitenin tezlerini görmek için klavyeden yazarak veya listeden seçin.")

        self.btn_rapor = ctk.CTkButton(self.top_bar_3, text="📊 Veri Raporu", width=110, command=self.bibliyometrik_rapor_goster, fg_color="#F39C12", hover_color="#D68910", state="disabled", font=ctk.CTkFont(weight="bold"))
        self.btn_rapor.grid(row=0, column=6, padx=10, pady=10)
        ToolTip(self.btn_rapor, "Listedeki tezlerin genel istatistiklerini (Tür, Üniversite, Yıl, PDF durumu vb.) mini bir raporda gösterir.")

        self.lbl_aktif_dosya = ctk.CTkLabel(self.top_bar_3, text="Açık Dosya: Yok", text_color="#2ECC71", font=ctk.CTkFont(weight="bold", size=12))
        self.lbl_aktif_dosya.grid(row=0, column=7, padx=15, pady=10, sticky="e")
        ToolTip(self.lbl_aktif_dosya, "Şu an aktif olarak incelenen Excel dosyası.")

        # 2. Ana Alan (PanedWindow)
        self.paned_window = tk.PanedWindow(self.tab_3, orient=tk.HORIZONTAL, bg="#1a1a24", bd=0, sashwidth=6, sashrelief="flat")
        self.paned_window.grid(row=1, column=0, sticky="nsew", pady=(0, 5))

        self.sol_panel = ctk.CTkFrame(self.paned_window, fg_color="#1a1a24", corner_radius=8)
        self.sag_panel = ctk.CTkFrame(self.paned_window, fg_color="#181824", corner_radius=8)

        self.paned_window.add(self.sol_panel, minsize=400, stretch="always")
        self.paned_window.add(self.sag_panel, minsize=350, stretch="always")

        # --- Sol Panel İçeriği ---
        self.sol_ust_frame = ctk.CTkFrame(self.sol_panel, fg_color="transparent", height=30)
        self.sol_ust_frame.pack(fill="x", padx=10, pady=5)
        self.lbl_liste_bilgi = ctk.CTkLabel(self.sol_ust_frame, text="Veritabanı Bekleniyor...", text_color="#BDC3C7", font=ctk.CTkFont(size=12, weight="bold"))
        self.lbl_liste_bilgi.pack(side="left")

        self.liste_frame = ctk.CTkScrollableFrame(self.sol_panel, fg_color="transparent")
        self.liste_frame.pack(fill="both", expand=True, padx=2, pady=2)

        self.sol_alt_frame = ctk.CTkFrame(self.sol_panel, fg_color="#212130", corner_radius=5)
        self.sol_alt_frame.pack(fill="x", padx=10, pady=10)

        btn_tum = ctk.CTkButton(self.sol_alt_frame, text="☑️ Tümünü Seç", width=100, fg_color="#2980B9", hover_color="#1A5276", command=self.okuma_tumunu_sec, font=ctk.CTkFont(weight="bold"))
        btn_tum.pack(side="left", padx=5, pady=5)
        ToolTip(btn_tum, "Görünen listedeki tüm tezleri Zotero veya Excel aktarımı için işaretler.")

        btn_tem = ctk.CTkButton(self.sol_alt_frame, text="☒ Temizle", width=100, fg_color="#7F8C8D", hover_color="#606B6B", command=self.okuma_secimi_kaldir, font=ctk.CTkFont(weight="bold"))
        btn_tem.pack(side="right", padx=5, pady=5)
        ToolTip(btn_tem, "Tüm seçimleri (işaretleri) kaldırır.")

        # --- Sağ Panel İçeriği ---
        self.sag_panel.grid_rowconfigure(2, weight=1)
        self.sag_panel.grid_columnconfigure(0, weight=1)

        self.detay_baslik_frame = ctk.CTkFrame(self.sag_panel, fg_color="transparent")
        self.detay_baslik_frame.grid(row=0, column=0, sticky="ew", padx=15, pady=(10, 0))
        self.detay_baslik_frame.grid_columnconfigure(0, weight=1)

        self.nav_buton_frame = ctk.CTkFrame(self.detay_baslik_frame, fg_color="transparent")
        self.nav_buton_frame.grid(row=0, column=1, sticky="e", padx=(5, 0))

        self.btn_pdf_ac = ctk.CTkButton(self.nav_buton_frame, text="📄 PDF", width=65, height=35, fg_color="#566573", hover_color="#1E8449", command=self.aktif_pdf_ac, state="disabled", font=ctk.CTkFont(size=12, weight="bold"))
        self.btn_pdf_ac.pack(side="left", padx=2)
        ToolTip(self.btn_pdf_ac, "İndirilmiş yerel PDF dosyası mevcutsa doğrudan açar.")

        self.btn_kopyala = ctk.CTkButton(self.nav_buton_frame, text="📋", width=35, height=35, command=self.kopyala_tez, state="disabled")
        self.btn_kopyala.pack(side="left", padx=2)
        ToolTip(self.btn_kopyala, "Tez künyesini panoya kopyalar.")

        self.btn_onceki = ctk.CTkButton(self.nav_buton_frame, text="▲", width=35, height=35, command=self.onceki_tez, state="disabled")
        self.btn_onceki.pack(side="left", padx=2)
        ToolTip(self.btn_onceki, "Listedeki bir önceki teze geçer.")

        self.btn_sonraki = ctk.CTkButton(self.nav_buton_frame, text="▼", width=35, height=35, command=self.sonraki_tez, state="disabled")
        self.btn_sonraki.pack(side="left", padx=2)
        ToolTip(self.btn_sonraki, "Listedeki bir sonraki teze geçer.")

        self.lbl_tez_adi_etiket = ctk.CTkLabel(self.detay_baslik_frame, text="📖 TEZ ADI:", font=ctk.CTkFont(size=14, weight="bold"), text_color="#F1C40F", anchor="w")
        self.lbl_tez_adi_etiket.grid(row=1, column=0, sticky="w", pady=(0, 2))

        self.detay_baslik = ctk.CTkTextbox(self.detay_baslik_frame, height=75, font=ctk.CTkFont(size=16, weight="bold"), fg_color="transparent", text_color="#E2E8F0", wrap="word", spacing1=2, spacing3=2)
        self.detay_baslik.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(2, 0))
        self.detay_baslik.insert("0.0", "Detayları görmek için soldaki listeden bir teze tıklayın.")
        self.detay_baslik.configure(state="disabled")

        self.kunye_frame = ctk.CTkFrame(self.sag_panel, fg_color="transparent")
        self.kunye_frame.grid(row=1, column=0, sticky="ew", padx=15, pady=(0, 5))

        self.lbl_kunye_tezno_konu = ctk.CTkLabel(self.kunye_frame, text="🔖 Tez No: -   |   📌 Konu: -", font=ctk.CTkFont(size=13, weight="bold"), text_color="#E74C3C", justify="left", wraplength=700)
        self.lbl_kunye_tezno_konu.pack(anchor="w", pady=(0, 1))

        self.lbl_kunye_yazar_danisman = ctk.CTkLabel(self.kunye_frame, text="👨‍🎓 Yazar: -   |   👨‍🏫 Danışman: -", font=ctk.CTkFont(size=13, weight="bold"), text_color="#3498DB", justify="left", wraplength=700)
        self.lbl_kunye_yazar_danisman.pack(anchor="w", pady=(0, 1))

        self.lbl_kunye_univ = ctk.CTkLabel(self.kunye_frame, text="🏫 Üniversite: -", font=ctk.CTkFont(size=13), text_color="#E67E22", justify="left", wraplength=700)
        self.lbl_kunye_univ.pack(anchor="w", pady=(0, 1))

        self.lbl_kunye_yil_tur = ctk.CTkLabel(self.kunye_frame, text="📅 Yıl: - | 🎓 Tür: - | 🌐 Dil: -", font=ctk.CTkFont(size=13), text_color="#9B59B6", justify="left", wraplength=700)
        self.lbl_kunye_yil_tur.pack(anchor="w", pady=(0, 1))

        self.ozet_frame = ctk.CTkFrame(self.sag_panel, fg_color="transparent")
        self.ozet_frame.grid(row=2, column=0, sticky="nsew", padx=15, pady=(5, 10))
        self.ozet_frame.grid_columnconfigure(0, weight=2)
        self.ozet_frame.grid_columnconfigure(1, weight=1)
        self.ozet_frame.grid_rowconfigure(1, weight=1)

        ctk.CTkLabel(self.ozet_frame, text="🇹🇷 Türkçe Özet", font=ctk.CTkFont(size=13, weight="bold"), text_color="#BDC3C7").grid(row=0, column=0, sticky="w", padx=5)
        self.txt_tr_ozet = ctk.CTkTextbox(self.ozet_frame, font=ctk.CTkFont(size=13, family="Segoe UI"), fg_color="#111118", text_color="#ECF0F1", wrap="word", spacing1=4, spacing2=4, spacing3=4)
        self.txt_tr_ozet.grid(row=1, column=0, sticky="nsew", padx=(0, 5))
        self.txt_tr_ozet.configure(state="disabled")

        ctk.CTkLabel(self.ozet_frame, text="🇬🇧 İngilizce Özet", font=ctk.CTkFont(size=13, weight="bold"), text_color="#BDC3C7").grid(row=0, column=1, sticky="w", padx=5)
        self.txt_en_ozet = ctk.CTkTextbox(self.ozet_frame, font=ctk.CTkFont(size=13, family="Segoe UI"), fg_color="#111118", text_color="#ECF0F1", wrap="word", spacing1=4, spacing2=4, spacing3=4)
        self.txt_en_ozet.grid(row=1, column=1, sticky="nsew", padx=(5, 0))
        self.txt_en_ozet.configure(state="disabled")

        self.bottom_bar_3 = ctk.CTkFrame(self.tab_3, corner_radius=10, fg_color="#212130")
        self.bottom_bar_3.grid(row=3, column=0, sticky="ew", pady=(5, 0))
        self.bottom_bar_3.grid_columnconfigure(0, weight=1)
        self.bottom_bar_3.grid_columnconfigure(1, weight=1)

        self.btn_export_bib = ctk.CTkButton(self.bottom_bar_3, text="📚 Seçili Tezleri Zotero/Mendeley'e Aktar (.bib)", command=self.bibtex_aktar, height=45, fg_color="#E67E22", hover_color="#D35400", state="disabled", font=ctk.CTkFont(size=13, weight="bold"))
        self.btn_export_bib.grid(row=0, column=0, padx=15, pady=10, sticky="ew")
        ToolTip(self.btn_export_bib, "Sadece 'tik' attığınız tezleri Zotero ve Mendeley'in anladığı BibTeX dosyasına dönüştürür.")

        self.btn_export_excel = ctk.CTkButton(self.bottom_bar_3, text="📂 Seçili Tezlerden Yeni Premium Alt-Excel Oluştur", command=self.secili_excel_aktar, height=45, fg_color="#27AE60", hover_color="#1E8449", state="disabled", font=ctk.CTkFont(size=13, weight="bold"))
        self.btn_export_excel.grid(row=0, column=1, padx=15, pady=10, sticky="ew")
        ToolTip(self.btn_export_excel, "Sadece işaretlediğiniz tezleri içeren, şık biçimlendirmelere sahip temiz bir Excel listesi oluşturur.")

        self.after(200, lambda: self.paned_window.sash_place(0, 750, 0))

    # ==================== TAB 3 (OKUMA ODASI) FONKSİYONLARI ====================
    def okuma_excel_yukle(self):
        dosya = filedialog.askopenfilename(filetypes=[("Excel Dosyası", "*.xlsx *.xls")])
        if not dosya:
            return

        try:
            self.okuma_df = pd.read_excel(dosya, dtype=str)
            self.okuma_df = self.okuma_df.fillna("")
            self.okuma_dosya_yolu = dosya

            rename_map = {}
            for col in self.okuma_df.columns:
                col_str = str(col)
                if "Unnamed: 13" in col_str:
                    rename_map[col] = "Türkçe Özet"
                elif "Unnamed: 14" in col_str:
                    rename_map[col] = "İngilizce Özet"
                elif "Unnamed: 15" in col_str:
                    rename_map[col] = "Bot İşlem Geçmişi"

            if rename_map:
                self.okuma_df.rename(columns=rename_map, inplace=True)

            if "Üniversite" in self.okuma_df.columns:
                univler = sorted(list(set([str(u).strip() for u in self.okuma_df["Üniversite"].unique() if str(u).strip() != ""])))
                self.univ_map = {"Tüm Üniversiteler": "Tüm Üniversiteler"}
                kisalar = ["Tüm Üniversiteler"]
                for u in univler:
                    kisa = u[:60] + "..." if len(u) > 60 else u
                    self.univ_map[kisa] = u
                    kisalar.append(kisa)
                self.cmb_univ.configure(values=kisalar, command=self.okuma_filtrele)

            self.arama_kutu.configure(state="normal")
            self.btn_arama_temizle.configure(state="normal")
            self.cmb_kriter.configure(state="normal")
            self.cmb_univ.configure(state="normal")
            self.btn_ara.configure(state="normal")
            self.btn_export_bib.configure(state="normal")
            self.btn_export_excel.configure(state="normal")
            self.btn_rapor.configure(state="normal")

            dosya_adi = os.path.basename(dosya)
            self.lbl_aktif_dosya.configure(text=f"Açık Dosya: {dosya_adi}")

            self.secili_indexler.clear()
            self.okuma_sayfa = 1
            self.okuma_filtrele()
            self.btn_okuma_yukle.configure(text=f"📂 Yüklendi ({len(self.okuma_df)} Kayıt)")

        except Exception as e:
            messagebox.showerror("Okuma Hatası", f"Dosya açılamadı:\n{e}")

    def _satir_icin_yerel_pdf_bul(self, row):
        baz_dizin = os.path.dirname(self.okuma_dosya_yolu) if self.okuma_dosya_yolu else ""
        pdf_kayit = str(row.get("PDF Dosyası", "")).strip()
        if pdf_kayit and pdf_kayit.lower() not in ["", "yok", "nan", "-"]:
            if os.path.isabs(pdf_kayit) and os.path.isfile(pdf_kayit):
                return pdf_kayit
            if baz_dizin:
                aday = os.path.normpath(os.path.join(baz_dizin, pdf_kayit))
                if os.path.isfile(aday):
                    return aday

        tez_no = self._tez_no_temizle(row.get("Tez No", ""))
        if tez_no and self.okuma_dosya_yolu:
            varsayilan_klasor = os.path.splitext(self.okuma_dosya_yolu)[0] + "_PDF"
            mevcut_ad = self._klasorde_mevcut_pdf_bul(varsayilan_klasor, tez_no)
            if mevcut_ad:
                return os.path.join(varsayilan_klasor, mevcut_ad)
        return ""


    def aktif_pdf_ac(self):
        if self.aktif_pdf_yolu and os.path.isfile(self.aktif_pdf_yolu):
            self.dosyayi_ac(self.aktif_pdf_yolu)
        else:
            messagebox.showwarning("PDF Bulunamadı", "Bu teze ait yerel PDF dosyası bulunamadı.")

    def arama_kutusunu_temizle(self):
        self.arama_kutu.configure(state="normal")
        self.arama_kutu.delete(0, "end")
        self.okuma_filtrele()

    def univ_canli_arama(self, event):
        arama_metni = turkce_kucult(self.cmb_univ.get()).strip()
        if not arama_metni:
            self.cmb_univ.configure(values=list(self.univ_map.keys()))
            return
        filtrelenmis = []
        for k in self.univ_map.keys():
            if arama_metni in turkce_kucult(k):
                filtrelenmis.append(k)
        if "Tüm Üniversiteler" not in filtrelenmis:
            filtrelenmis.insert(0, "Tüm Üniversiteler")
        self.cmb_univ.configure(values=filtrelenmis)

    def okuma_filtrele(self, event=None):
        if self.okuma_df is None:
            return

        arama_metni = turkce_kucult(self.arama_kutu.get().strip())
        secili_univ_kisa = self.cmb_univ.get()
        secili_univ = self.univ_map.get(secili_univ_kisa, "Tüm Üniversiteler")
        kriter = self.cmb_kriter.get()

        df = self.okuma_df
        if secili_univ != "Tüm Üniversiteler" and "Üniversite" in df.columns:
            df = df[df["Üniversite"].astype(str).str.contains(secili_univ, na=False, case=False, regex=False)]

        if arama_metni:
            if kriter == "Tümü":
                cols = [c for c in ['Tez Adı', 'Yazar', 'Danışman', 'Konu', 'Türkçe Özet', 'İngilizce Özet'] if c in df.columns]
                if cols:
                    combined = df[cols].fillna('').astype(str).agg(' '.join, axis=1).apply(turkce_kucult)
                    mask = combined.str.contains(arama_metni, regex=False)
                    df = df[mask]
            else:
                if kriter in df.columns:
                    mask = df[kriter].fillna('').astype(str).apply(turkce_kucult).str.contains(arama_metni, regex=False)
                    df = df[mask]

        self.gosterilen_tezler = df
        self.lbl_liste_bilgi.configure(text=f"Listelenen Kayıt: {len(df)}")
        self.okuma_sayfa = 1
        self.okuma_listeyi_ciz()

        try:
            self.liste_frame._parent_canvas.yview_moveto(0.0)
        except Exception:
            pass

    def okuma_listeyi_ciz(self):
        for widget in self.liste_frame.winfo_children():
            widget.destroy()
        self.kart_widgetlari.clear()

        if self.gosterilen_tezler is None or self.gosterilen_tezler.empty:
            ctk.CTkLabel(self.liste_frame, text="Aramanıza uygun sonuç bulunamadı.", text_color="#BDC3C7").pack(pady=20)
            return

        baslangic = (self.okuma_sayfa - 1) * self.okuma_sayfa_basina
        bitis = baslangic + self.okuma_sayfa_basina
        sayfa_verileri = self.gosterilen_tezler.iloc[baslangic:bitis]

        for sira_offset, (index, row) in enumerate(sayfa_verileri.iterrows()):
            gercek_sira = baslangic + sira_offset

            kart = ctk.CTkFrame(self.liste_frame, fg_color="#2A2D3E", corner_radius=6, border_width=1, border_color="#3C405B")
            kart.pack(fill="x", pady=4, padx=2)
            kart.grid_columnconfigure(1, weight=1)

            var = ctk.BooleanVar(value=index in self.secili_indexler)
            chk = ctk.CTkCheckBox(kart, text="", variable=var, width=20, checkbox_width=18, checkbox_height=18, command=lambda i=index, v=var: self.secim_degisti(i, v))
            chk.grid(row=0, column=0, rowspan=3, padx=(10, 5), pady=10, sticky="n")
            self.kart_widgetlari.append((index, var))

            baslik = str(row.get("Tez Adı", "İsimsiz Tez")).strip() or "İsimsiz Tez"
            yil = row.get("Yıl", "-")
            yazar = str(row.get("Yazar", "-")).strip()
            dan = str(row.get("Danışman", "-")).strip()
            univ = str(row.get("Üniversite", "-")).strip()

            lbl_b = ctk.CTkLabel(kart, text=baslik, font=ctk.CTkFont(size=13, weight="bold"), text_color="#F1C40F", anchor="w", justify="left")
            lbl_b.grid(row=0, column=1, sticky="w", padx=5, pady=(8, 0))

            alt_metin = f"👤 {yazar[:30]}  |  🎓 {dan[:30]}\n🏫 {univ[:40]}  |  📅 {yil}"
            lbl_a = ctk.CTkLabel(kart, text=alt_metin, font=ctk.CTkFont(size=11), text_color="#BDC3C7", anchor="w", justify="left")
            lbl_a.grid(row=1, column=1, sticky="w", padx=5, pady=(4, 8))

            def update_wrap(e, l_b=lbl_b, l_a=lbl_a):
                w = e.width - 45
                if w > 50:
                    l_b.configure(wraplength=w)
                    l_a.configure(wraplength=w)
            kart.bind("<Configure>", update_wrap)

            tooltip_metin = f"📌 Başlık: {baslik}\n\n👨‍🎓 Yazar: {yazar}\n👨‍🏫 Danışman: {dan}\n🏫 Üniversite: {univ}\n📅 Yıl: {yil}"
            if "PDF Durumu" in row and str(row.get("PDF Durumu", "")).strip():
                tooltip_metin += f"\n📥 PDF: {str(row.get('PDF Durumu')).strip()}"
            ToolTip(kart, text=tooltip_metin)

            lbl_b.bind("<Button-1>", lambda e, r=row, s=gercek_sira: self.tezi_okumaya_ac(r, s))
            lbl_a.bind("<Button-1>", lambda e, r=row, s=gercek_sira: self.tezi_okumaya_ac(r, s))
            kart.bind("<Button-1>", lambda e, r=row, s=gercek_sira: self.tezi_okumaya_ac(r, s))

        toplam_sayfa = max(1, (len(self.gosterilen_tezler) - 1) // self.okuma_sayfa_basina + 1)
        if toplam_sayfa > 1:
            nav_frame = ctk.CTkFrame(self.liste_frame, fg_color="transparent")
            nav_frame.pack(fill="x", pady=10)
            if self.okuma_sayfa > 1:
                ctk.CTkButton(nav_frame, text="◀ Önceki 100", width=90, command=self.okuma_onceki_sayfa, fg_color="#34495E").pack(side="left", padx=10)
            ctk.CTkLabel(nav_frame, text=f"Sayfa {self.okuma_sayfa} / {toplam_sayfa}", text_color="#7F8C8D").pack(side="left", expand=True)
            if self.okuma_sayfa < toplam_sayfa:
                ctk.CTkButton(nav_frame, text="Sonraki 100 ▶", width=90, command=self.okuma_sonraki_sayfa, fg_color="#34495E").pack(side="right", padx=10)

        self.secim_buton_guncelle()

    def okuma_onceki_sayfa(self):
        if self.okuma_sayfa > 1:
            self.okuma_sayfa -= 1
            self.okuma_listeyi_ciz()
            try:
                self.liste_frame._parent_canvas.yview_moveto(0.0)
            except Exception:
                pass

    def okuma_sonraki_sayfa(self):
        self.okuma_sayfa += 1
        self.okuma_listeyi_ciz()
        try:
            self.liste_frame._parent_canvas.yview_moveto(0.0)
        except Exception:
            pass

    def onceki_tez(self):
        if getattr(self, 'aktif_okuma_sira', None) is not None and self.aktif_okuma_sira > 0:
            yeni_sira = self.aktif_okuma_sira - 1
            row = self.gosterilen_tezler.iloc[yeni_sira]
            self.tezi_okumaya_ac(row, yeni_sira)

    def sonraki_tez(self):
        if getattr(self, 'aktif_okuma_sira', None) is not None and self.aktif_okuma_sira < len(self.gosterilen_tezler) - 1:
            yeni_sira = self.aktif_okuma_sira + 1
            row = self.gosterilen_tezler.iloc[yeni_sira]
            self.tezi_okumaya_ac(row, yeni_sira)

    def kopyala_tez(self):
        if not self.aktif_kopyala_metni:
            return
        self.clipboard_clear()
        self.clipboard_append(self.aktif_kopyala_metni)
        self.update()
        messagebox.showinfo("Başarılı", "Tez bilgileri panoya kopyalandı!")

    def secim_degisti(self, index, var):
        if index != -1:
            if var.get():
                self.secili_indexler.add(index)
            else:
                self.secili_indexler.discard(index)
        self.secim_buton_guncelle()

    def okuma_tumunu_sec(self):
        if self.gosterilen_tezler is None or self.gosterilen_tezler.empty:
            return
        for index in self.gosterilen_tezler.index:
            self.secili_indexler.add(index)
        for idx, var in self.kart_widgetlari:
            var.set(True)
        self.secim_buton_guncelle()

    def okuma_secimi_kaldir(self):
        self.secili_indexler.clear()
        for idx, var in self.kart_widgetlari:
            var.set(False)
        self.secim_buton_guncelle()

    def secim_buton_guncelle(self):
        sayi = len(self.secili_indexler)
        self.btn_export_bib.configure(text=f"📚 Seçili [{sayi}] Tezi Zotero/Mendeley'e Aktar (.bib)")
        self.btn_export_excel.configure(text=f"📂 Seçili [{sayi}] Tezden Yeni Premium Alt-Excel Oluştur")

    def tezi_okumaya_ac(self, row, sira=None):
        self.aktif_okuma_sira = sira

        self.btn_kopyala.configure(state="normal")
        if sira is not None:
            self.btn_onceki.configure(state="normal" if sira > 0 else "disabled")
            self.btn_sonraki.configure(state="normal" if sira < len(self.gosterilen_tezler) - 1 else "disabled")

        self.aktif_pdf_yolu = self._satir_icin_yerel_pdf_bul(row)
        if self.aktif_pdf_yolu:
            self.btn_pdf_ac.configure(state="normal", fg_color="#27AE60")
        else:
            self.btn_pdf_ac.configure(state="disabled", fg_color="#566573")

        baslik = str(row.get("Tez Adı", "İsimsiz Tez")).strip() or "İsimsiz Tez"
        self.detay_baslik.configure(state="normal")
        self.detay_baslik.delete("0.0", "end")
        self.detay_baslik.insert("0.0", baslik)
        self.detay_baslik.configure(state="disabled")

        yazar = str(row.get('Yazar', '-')).strip()
        dan = str(row.get('Danışman', '-')).strip()
        yil = str(row.get('Yıl', '-')).strip()
        tur = str(row.get('Tür', '-')).strip()
        dil = str(row.get('Dil', '-')).strip()
        univ = str(row.get('Üniversite', '-')).strip()
        enst = str(row.get('Enstitü', '-')).strip()
        tez_no = str(row.get('Tez No', '-')).strip()
        konu = str(row.get('Konu', '-')).strip()

        self.lbl_kunye_tezno_konu.configure(text=f"🔖 Tez No: {tez_no}   |   📌 Konu: {konu}")
        self.lbl_kunye_yazar_danisman.configure(text=f"👨‍🎓 Yazar: {yazar}   |   👨‍🏫 Danışman: {dan}")
        self.lbl_kunye_univ.configure(text=f"🏫 Üniversite: {univ} - {enst}")
        self.lbl_kunye_yil_tur.configure(text=f"📅 Yıl: {yil}  |  🎓 Tür: {tur}  |  🌐 Dil: {dil}")

        self.aktif_kopyala_metni = (
            f"Tez No: {tez_no}\nBaşlık: {baslik}\n"
            f"Yazar: {yazar}\nDanışman: {dan}\n"
            f"Üniversite: {univ} - {enst}\nYıl: {yil} | Tür: {tur} | Dil: {dil}\n"
            f"Konu: {konu}"
        )

        def update_txt(widget, text):
            widget.configure(state="normal")
            widget.delete("0.0", "end")
            widget.insert("0.0", text if text and text != "nan" else "Mevcut değil.")
            widget.configure(state="disabled")

        tr_ozet = str(row.get("Türkçe Özet", "")).strip()
        en_ozet = str(row.get("İngilizce Özet", "")).strip()

        update_txt(self.txt_tr_ozet, tr_ozet)
        update_txt(self.txt_en_ozet, en_ozet)

    def bibtex_aktar(self):
        if not self.secili_indexler:
            messagebox.showwarning("Uyarı", "Lütfen listeden en az bir tez seçin (Checkboxları işaretleyin).")
            return

        kayit_yeri = filedialog.asksaveasfilename(
            defaultextension=".bib",
            initialfile=f"Zotero_Referanslari_{datetime.now().strftime('%Y%m%d_%H%M')}.bib",
            filetypes=[("BibTeX Dosyası", "*.bib")],
            title="BibTeX Olarak Kaydet"
        )
        if not kayit_yeri:
            return

        try:
            with open(kayit_yeri, "w", encoding="utf-8") as f:
                for index in self.secili_indexler:
                    row = self.okuma_df.loc[index]
                    tez_no = str(row.get("Tez No", "")).strip()
                    if tez_no == "nan" or not tez_no:
                        continue

                    yazar = str(row.get("Yazar", "")).replace("nan", "")
                    baslik = str(row.get("Tez Adı", "")).replace("nan", "")
                    yil = str(row.get("Yıl", "")).replace("nan", "")
                    tur = str(row.get("Tür", "")).replace("nan", "")

                    entry_type = "phdthesis" if "Doktora" in tur else "mastersthesis"
                    yazar_parcalar = yazar.split()
                    soyisim = "".join([c for c in yazar_parcalar[-1] if c.isalpha()]).lower() if yazar_parcalar else "yazar"
                    if not soyisim:
                        soyisim = "yazar"

                    bibtex_str = f"@{entry_type}{{{soyisim}{yil}{tez_no},\n"
                    if yazar:
                        bibtex_str += f"  author       = {{{yazar}}},\n"
                    if baslik:
                        bibtex_str += f"  title        = {{{baslik}}},\n"

                    okul_bilgisi = []
                    univ = str(row.get("Üniversite", "")).replace("nan", "")
                    enst = str(row.get("Enstitü", "")).replace("nan", "")
                    if univ:
                        okul_bilgisi.append(univ)
                    if enst:
                        okul_bilgisi.append(enst)

                    if okul_bilgisi:
                        bibtex_str += f"  school       = {{{', '.join(okul_bilgisi)}}},\n"
                    if yil:
                        bibtex_str += f"  year         = {{{yil}}},\n"
                    if tur:
                        bibtex_str += f"  type         = {{{tur}}},\n"
                    bibtex_str += f"  note         = {{Tez No: {tez_no}}}\n"
                    bibtex_str += "}\n\n"
                    f.write(bibtex_str)

            messagebox.showinfo("Başarılı", f"Seçili tezler Zotero/Mendeley için BibTeX olarak başarıyla kaydedildi:\n\n{kayit_yeri}")
        except Exception as e:
            messagebox.showerror("Hata", f"BibTeX dosyası oluşturulamadı:\n{e}")

    def secili_excel_aktar(self):
        if not self.secili_indexler:
            messagebox.showwarning("Uyarı", "Lütfen sol listeden en az bir tez seçin (Checkboxları işaretleyin).")
            return

        kayit_yeri = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            initialfile=f"Premium_Alt_Liste_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
            filetypes=[("Excel Dosyası", "*.xlsx")],
            title="Yeni Alt Excel Listesi Oluştur"
        )
        if not kayit_yeri:
            return

        try:
            secili_df = self.okuma_df.loc[list(self.secili_indexler)].copy()
            for col in secili_df.columns:
                secili_df[col] = secili_df[col].apply(lambda x: ILLEGAL_CHARACTERS_RE.sub('', str(x)) if pd.notnull(x) else x)

            with pd.ExcelWriter(kayit_yeri, engine='openpyxl') as writer:
                secili_df.to_excel(writer, index=False, sheet_name='Seçili Tezler')
                worksheet = writer.sheets['Seçili Tezler']

                header_fill = PatternFill(start_color="2980B9", end_color="2980B9", fill_type="solid")
                header_font = Font(color="FFFFFF", bold=True)
                thin_border = Border(
                    left=Side(style='thin', color='DDDDDD'),
                    right=Side(style='thin', color='DDDDDD'),
                    top=Side(style='thin', color='DDDDDD'),
                    bottom=Side(style='thin', color='DDDDDD')
                )

                for col_num, col_name in enumerate(secili_df.columns, 1):
                    cell = worksheet.cell(row=1, column=col_num)
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    cell.border = thin_border

                for col_num, col in enumerate(secili_df.columns, 1):
                    col_letter = get_column_letter(col_num)
                    if col in ['Tez Adı', 'İngilizce Adı', 'Konu', 'Üniversite', 'Enstitü', 'Danışman']:
                        worksheet.column_dimensions[col_letter].width = 40
                    elif col in ['Türkçe Özet', 'İngilizce Özet']:
                        worksheet.column_dimensions[col_letter].width = 60
                    elif col in ['Tez No', 'Yıl', 'Tür', 'Dil']:
                        worksheet.column_dimensions[col_letter].width = 15
                    elif col == 'PDF Durumu':
                        worksheet.column_dimensions[col_letter].width = 28
                    elif col == 'PDF Dosyası':
                        worksheet.column_dimensions[col_letter].width = 38
                    else:
                        worksheet.column_dimensions[col_letter].width = 25

                for row in worksheet.iter_rows(min_row=2, max_row=len(secili_df) + 1):
                    for cell in row:
                        cell.alignment = Alignment(vertical="top", wrap_text=True)
                        cell.border = thin_border

                if "PDF Dosyası" in secili_df.columns and self.okuma_dosya_yolu:
                    pdf_col_idx = secili_df.columns.get_loc("PDF Dosyası") + 1
                    eski_dizin = os.path.dirname(self.okuma_dosya_yolu)
                    yeni_dizin = os.path.dirname(kayit_yeri)
                    for r_idx, (_, s_row) in enumerate(secili_df.iterrows(), start=2):
                        p_val = str(s_row.get("PDF Dosyası", "")).strip()
                        if p_val and p_val.lower() not in ["", "yok", "nan", "-"]:
                            tam_p = p_val if os.path.isabs(p_val) else os.path.normpath(os.path.join(eski_dizin, p_val))
                            if os.path.isfile(tam_p):
                                try:
                                    rel_p = os.path.relpath(tam_p, yeni_dizin).replace("\\", "/")
                                except ValueError:
                                    rel_p = tam_p
                                c = worksheet.cell(row=r_idx, column=pdf_col_idx)
                                c.value = rel_p
                                c.hyperlink = rel_p
                                c.font = Font(color="0563C1", underline="single")

            if messagebox.askyesno("İşlem Tamamlandı", f"Sadece seçtiğiniz {len(secili_df)} tezi içeren premium Excel dosyası oluşturuldu:\n\n{kayit_yeri}\n\nDosyayı şimdi açmak ister misiniz?"):
                self.dosyayi_ac(kayit_yeri)

        except Exception as e:
            messagebox.showerror("Hata", f"Excel dosyası oluşturulamadı:\n{e}")

    def bibliyometrik_rapor_goster(self):
        if self.okuma_df is None or self.okuma_df.empty:
            return

        rapor_penceresi = ctk.CTkToplevel(self)
        rapor_penceresi.title("📊 Mini Bibliyometrik Rapor")
        rapor_penceresi.geometry("600x580")
        rapor_penceresi.resizable(False, False)
        rapor_penceresi.attributes('-topmost', 'true')

        ctk.CTkLabel(rapor_penceresi, text="📊 Veritabanı Analiz Raporu", font=ctk.CTkFont(size=20, weight="bold"), text_color="#F39C12").pack(pady=(20, 15))

        df = self.okuma_df
        toplam_tez = len(df)

        tur_sayilari = df["Tür"].value_counts() if "Tür" in df.columns else pd.Series()
        yl_sayisi = tur_sayilari.get("Yüksek Lisans", 0)
        dr_sayisi = tur_sayilari.get("Doktora", 0)
        diger_sayisi = toplam_tez - (yl_sayisi + dr_sayisi)

        univ_sayilari = df["Üniversite"].value_counts().head(5) if "Üniversite" in df.columns else pd.Series()
        yil_sayilari = df["Yıl"].value_counts().head(5) if "Yıl" in df.columns else pd.Series()

        rapor_metni = "📈 GENEL İSTATİSTİKLER\n"
        rapor_metni += f"Toplam Tez Sayısı: {toplam_tez}\n"
        rapor_metni += f"Yüksek Lisans: {yl_sayisi}  |  Doktora: {dr_sayisi}  |  Diğer: {diger_sayisi}\n\n"

        if "PDF Durumu" in df.columns:
            durum_serisi = df["PDF Durumu"].astype(str).str.strip()
            indirilen = sum(durum_serisi.str.startswith(("İndirildi", "Mevcut")))
            kapali = sum(durum_serisi.str.startswith("Erişime Kapalı"))
            hatali = sum(durum_serisi.str.startswith(("İndirilemedi", "Bulunamadı")))
            rapor_metni += "📥 PDF İNDİRME DURUMU\n"
            rapor_metni += f"İndirilen / Mevcut: {indirilen}  |  Erişime Kapalı: {kapali}  |  İndirilemeyen: {hatali}\n\n"

        rapor_metni += "🏫 EN ÇOK YAYIN YAPAN ÜNİVERSİTELER (Top 5)\n"
        for univ, sayi in univ_sayilari.items():
            if str(univ).strip() and str(univ).lower() != "nan":
                rapor_metni += f"• {univ}: {sayi} Tez\n"

        rapor_metni += "\n📅 EN YOĞUN YILLAR (Top 5)\n"
        for yil, sayi in yil_sayilari.items():
            if str(yil).strip() and str(yil).lower() != "nan":
                rapor_metni += f"• {yil}: {sayi} Tez\n"

        textbox = ctk.CTkTextbox(rapor_penceresi, font=ctk.CTkFont(size=14), fg_color="#181824", text_color="#ECF0F1", wrap="word")
        textbox.pack(padx=20, pady=10, fill="both", expand=True)
        textbox.insert("0.0", rapor_metni)
        textbox.configure(state="disabled")

        ctk.CTkButton(rapor_penceresi, text="Kapat", width=120, command=rapor_penceresi.destroy, fg_color="#7F8C8D").pack(pady=(10, 20))

    # ==================== YARDIMCI PENCERELER ====================
    def genel_kilavuz_goster(self):
        yardim_penceresi = ctk.CTkToplevel(self)
        yardim_penceresi.title("📖 Adım Adım Kılavuz")
        yardim_penceresi.geometry("520x590")
        yardim_penceresi.resizable(False, False)
        yardim_penceresi.attributes('-topmost', 'true')

        baslik = ctk.CTkLabel(yardim_penceresi, text="📖 Nasıl Kullanılır?", font=ctk.CTkFont(size=20, weight="bold"), text_color="#3498DB")
        baslik.pack(pady=(20, 10))

        metin = (
            "Bu bot, YÖK Ulusal Tez Merkezi üzerinden akademik aramalarınızı, PDF arşivlemenizi ve kaynakça aktarımlarınızı hızla tamamlamanız için tasarlanmıştır.\n\n"
            "1. Sol paneldeki '1. Chrome'u Başlat' butonuna tıklayarak özel tarayıcıyı açın.\n\n"
            "2. Genel Tarama yapacaksanız açılan Chrome penceresinde YÖK Tez Merkezinde aramanızı yapıp sonuçların 2000 veya altında olduğundan emin olun.\n\n"
            "3. Sadece belirli Tez Numaralarına ait verileri/PDF'leri çekecekseniz 2. Sekmedeki 'Hızlı Tez No Ekle' veya 'Toplu Tez No Girişi' alanını kullanın.\n\n"
            "4. Açık erişimli tezlerin tam metin PDF'lerini de indirmek istiyorsanız 'PDF İndir' kutucuğunu işaretleyin. İndirilemeyen veya kapalı PDF'ler Excel'de 'PDF Raporu' sekmesinde listelenir.\n\n"
            "5. Chrome penceresini ASLA KAPATMADAN bota dönüp işlemi başlatın.\n\n"
            "6. Oluşan Excel dosyasını Okuma Odasında açarak özetleri okuyabilir, '📄 PDF' butonuyla tam metni açabilir ve Zotero'ya aktarabilirsiniz."
        )

        textbox = ctk.CTkTextbox(yardim_penceresi, font=ctk.CTkFont(size=13), fg_color="#181824", text_color="#ECF0F1", wrap="word")
        textbox.pack(padx=20, pady=10, fill="both", expand=True)
        textbox.insert("0.0", metin)
        textbox.configure(state="disabled")

        ctk.CTkButton(yardim_penceresi, text="👍 Anladım", width=180, height=40, font=ctk.CTkFont(weight="bold"), command=yardim_penceresi.destroy, fg_color="#27AE60", hover_color="#1E8449").pack(pady=(10, 20))

    def kurtarma_kilavuzu_goster(self):
        yardim_penceresi = ctk.CTkToplevel(self)
        yardim_penceresi.title("ℹ️ Veri Kurtarma, Tez No ile Çekim ve PDF İndirme Kılavuzu")
        yardim_penceresi.geometry("700x610")
        yardim_penceresi.resizable(False, False)
        yardim_penceresi.attributes('-topmost', 'true')

        baslik = ctk.CTkLabel(yardim_penceresi, text="🛠️ Bu Modül Nasıl Çalışır?", font=ctk.CTkFont(size=20, weight="bold"), text_color="#F39C12")
        baslik.pack(pady=(20, 10))

        metin = (
            "Bu modül hem mevcut Excel dosyalarınızı onarmak hem de doğrudan Tez No girerek künye, özet ve tam metin PDF çekmek için kullanılır.\n\n"
            "1️⃣ Doğrudan Tekli veya Toplu Tez No ile Çekim:\n"
            "'Hızlı Tez No Ekle' kutusuna numaraları tek tek (veya virgülle ayırarak) yazıp Enter'a basabilir ya da 'Toplu Tez No Girişi' butonuyla yüzlerce numarayı alt alta yapıştırabilirsiniz.\n\n"
            "2️⃣ Excel Dosyası Yükleyerek Onarma:\n"
            "İçinde yalnızca 'Tez No' sütunu bulunan bir Excel yükleseniz dahi; bot Tez Adı, İngilizce Adı, Yazar, Danışman, Üniversite, Yıl ve Konu dahil tüm 13 künye sütununu otomatik tamamlar.\n\n"
            "3️⃣ İsteğe Bağlı PDF İndirme ve Raporlama:\n"
            "Mod B'deki '📥 PDF İndir' kutucuğu işaretlendiğinde, açık erişimli PDF'ler yeni Excel dosyanızın yanındaki '_PDF' klasörüne indirilir. Yazar kısıtlaması olan veya indirilemeyen tezler Excel'deki 'PDF Durumu' sütununa ve ikinci sayfadaki 'PDF Raporu' sekmesine detaylı olarak kaydedilir."
        )

        textbox = ctk.CTkTextbox(yardim_penceresi, font=ctk.CTkFont(size=13), fg_color="#181824", text_color="#ECF0F1", wrap="word")
        textbox.pack(padx=20, pady=10, fill="both", expand=True)
        textbox.insert("0.0", metin)
        textbox.configure(state="disabled")

        ctk.CTkButton(yardim_penceresi, text="👍 Anladım", width=180, height=40, font=ctk.CTkFont(weight="bold"), command=yardim_penceresi.destroy, fg_color="#27AE60", hover_color="#1E8449").pack(pady=(10, 20))

    def yasal_uyari_goster(self):
        uyari_metni = (
            "YASAL SORUMLULUK REDDİ:\n\n"
            "Bu yazılım, akademik araştırmacılara kolaylık sağlamak amacıyla geliştirilmiş ücretsiz bir otomasyon aracıdır.\n"
            "Kullanım ve verilerin (KVKK ve Telif) güvenliği tamamen son kullanıcıya aittir."
        )
        messagebox.showinfo("⚖️ Yasal Uyarı", uyari_metni)

    def log_yaz(self, mesaj, sekme=1):
        hedef_konsol = self.konsol if sekme == 1 else self.konsol_2
        hedef_konsol.configure(state="normal")
        saat = datetime.now().strftime("%H:%M:%S")
        hedef_konsol.insert("end", f"[{saat}] {mesaj}\n")
        hedef_konsol.see("end")
        hedef_konsol.configure(state="disabled")

    def tarayiciyi_ac(self):
        try:
            olasi_yollar = [
                r"C:\Program Files\Google\Chrome\Application\chrome.exe",
                r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
                os.path.join(os.environ.get('LOCALAPPDATA', ''), r"Google\Chrome\Application\chrome.exe")
            ]
            chrome_path = None
            for yol in olasi_yollar:
                if os.path.exists(yol):
                    chrome_path = yol
                    break

            if not chrome_path:
                messagebox.showerror("Hata", "Google Chrome bulunamadı!\nLütfen Chrome'un bilgisayarınızda standart konuma kurulu olduğundan emin olun.")
                return

            user_data_dir = os.path.join(os.environ.get('LOCALAPPDATA', ''), "yok_tez_bot_chrome_profile")
            url = "https://tez.yok.gov.tr/UlusalTezMerkezi/tarama.jsp"
            subprocess.Popen(f'"{chrome_path}" --remote-debugging-port=9222 --disable-backgrounding-occluded-windows --disable-renderer-backgrounding --disable-features=CalculateNativeWinOcclusion --user-data-dir="{user_data_dir}" "{url}"', shell=True)
            self.lbl_sistem_durumu.configure(text="Chrome Hazır", text_color="#F1C40F")
            self.log_yaz("🌐 Chrome başarıyla başlatıldı. Arama yapabilirsiniz.", 1)
            self.log_yaz("🌐 Chrome arka planda Tez No sorgulama ve PDF indirme işlemine hazır.", 2)
        except Exception as e:
            messagebox.showerror("Hata", f"Tarayıcı başlatılırken beklenmeyen bir hata oluştu:\n{e}")

    def pane_bekle_ve_oku(self, kart, buton_metni):
        try:
            buton = kart.find_element(By.XPATH, f".//button[contains(text(), '{buton_metni}')]")
            self.driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", buton)
            time.sleep(0.3)
            if "active" not in buton.get_attribute("class"):
                self.driver.execute_script("arguments[0].click();", buton)

            bekleme = 0
            while bekleme < 6.0:
                time.sleep(0.5)
                paneller = kart.find_elements(By.CSS_SELECTOR, "div.sub-content[style*='display: block']")
                if paneller and len(paneller[-1].get_attribute("innerText").strip()) > 5:
                    return paneller[-1].get_attribute("innerText").strip()
                bekleme += 0.5
            return ""
        except:
            return ""

    # ==================== PDF YAKALAMA, İNDİRME VE EXCEL RAPORLAMA MOTORU ====================
    def _dosya_adi_temizle(self, metin, maks_uzunluk=40):
        temiz = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '', str(metin or "")).strip()
        temiz = re.sub(r'\s+', '_', temiz).strip('._ ')
        return temiz[:maks_uzunluk].strip('._ ')

    def _pdf_gecerli_mi(self, dosya_yolu):
        try:
            if not dosya_yolu or not os.path.isfile(dosya_yolu) or os.path.getsize(dosya_yolu) < 1024:
                return False
            with open(dosya_yolu, "rb") as f:
                bas = f.read(1024)
            return b"%PDF" in bas
        except Exception:
            return False

    def _klasorde_mevcut_pdf_bul(self, klasor_yolu, tez_no):
        if not klasor_yolu or not tez_no or not os.path.isdir(klasor_yolu):
            return ""
        try:
            onek = f"{tez_no}_"
            tam_ad = f"{tez_no}.pdf"
            for ad in os.listdir(klasor_yolu):
                if not ad.lower().endswith(".pdf"):
                    continue
                if ad == tam_ad or ad.startswith(onek):
                    if self._pdf_gecerli_mi(os.path.join(klasor_yolu, ad)):
                        return ad
        except Exception:
            pass
        return ""

    def _karttan_pdf_bilgisi_al(self, kart):
        def _link_bul():
            linkler = kart.find_elements(
                By.CSS_SELECTOR,
                "div.pdf-container a[href], a[href*='TezGoster'], a[href*='.pdf']"
            )
            for lnk in linkler:
                href = (lnk.get_attribute("href") or "").strip()
                if href and ("TezGoster" in href or ".pdf" in href.lower()):
                    return urllib.parse.urljoin("https://tez.yok.gov.tr/UlusalTezMerkezi/", href)
            return None

        try:
            hazir_url = _link_bul()
            if hazir_url:
                return hazir_url, "ACIK"
        except Exception:
            pass

        tetik_durum = "none"
        try:
            hedef_alanlar = kart.find_elements(By.CSS_SELECTOR, "div.inline-pdf-area, .lazy-pdf")
            if hedef_alanlar:
                tetik_durum = self.driver.execute_script(
                    '''
                    const el = arguments[0];
                    if (typeof loadPdfContent === 'function') {
                        if (!el.dataset.botPdfTriggered) {
                            el.dataset.botPdfTriggered = '1';
                            loadPdfContent(el);
                        }
                        return 'called';
                    }
                    return 'missing';
                    ''',
                    hedef_alanlar[0]
                )
        except Exception:
            tetik_durum = "err"

        if tetik_durum != "called":
            try:
                self.driver.switch_to.window(self.driver.current_window_handle)
                self.driver.execute_cdp_cmd("Page.bringToFront", {})
                pdf_kapsayici = kart.find_elements(By.CSS_SELECTOR, "div.pdf-container, div.inline-pdf-area")
                hedef_elem = pdf_kapsayici[0] if pdf_kapsayici else kart
                self.driver.execute_script(
                    "arguments[0].scrollIntoView({block: 'center', inline: 'nearest'}); window.dispatchEvent(new Event('scroll')); window.dispatchEvent(new Event('resize'));",
                    hedef_elem
                )
            except Exception:
                pass

        bekleme = 0.0
        while bekleme < 8.0:
            if self.durdur_istendi:
                return None, "İşlem Durduruldu"
            try:
                url = _link_bul()
                if url:
                    return url, "ACIK"

                izinli_ikon = kart.find_elements(By.CSS_SELECTOR, "img[src*='pdfizinli']")
                alanlar = kart.find_elements(By.CSS_SELECTOR, "div.inline-pdf-area, div.pdf-container")
                if alanlar:
                    alan_metni = turkce_kucult((alanlar[0].get_attribute("textContent") or "").strip())
                    if bekleme >= 2.0 and ("yükleniyor" not in alan_metni) and not izinli_ikon:
                        time.sleep(0.25)
                        url2 = _link_bul()
                        if url2:
                            return url2, "ACIK"
                        return None, "Erişime Kapalı / PDF Yok"
                elif bekleme >= 2.0 and not izinli_ikon:
                    return None, "Erişime Kapalı / PDF Yok"
            except Exception:
                pass
            time.sleep(0.35)
            bekleme += 0.35

        return None, f"PDF Alanı Zaman Aşımı (fn={tetik_durum})"

    def _pdf_indir(self, pdf_url, hedef_klasor, tez_no, yazar="", yil=""):
        """
        1) Klasörde aynı Tez No ile geçerli PDF varsa atlar.
        2) Chrome oturum çerezleriyle doğrudan diske akışlı (streaming) indirir ve %PDF imzasını doğrular.
        3) Olası TLS/oturum engellerinde tarayıcı içi fetch yedek kanalını devreye sokar.
        """
        os.makedirs(hedef_klasor, exist_ok=True)

        mevcut_dosya = self._klasorde_mevcut_pdf_bul(hedef_klasor, tez_no)
        if mevcut_dosya:
            return "Mevcut (Atlandı)", mevcut_dosya

        temiz_yazar = self._dosya_adi_temizle(yazar, 38)
        temiz_yil = "".join(filter(str.isdigit, str(yil or "")))[:4]
        parcalar = [str(tez_no)]
        if temiz_yazar:
            parcalar.append(temiz_yazar)
        if temiz_yil:
            parcalar.append(temiz_yil)
        dosya_adi = "_".join(parcalar) + ".pdf"

        tam_yol = os.path.join(hedef_klasor, dosya_adi)
        gecici_yol = tam_yol + ".part"
        son_hata = "Sunucu Yanıt Vermedi"

        # AŞAMA 1: Chrome Çerezleri ile Akışlı (Streaming) Python İndirmesi
        try:
            cerezler = self.driver.get_cookies()
            cerez_str = "; ".join([f"{c['name']}={c['value']}" for c in cerezler if c.get('name') and c.get('value')])
            user_agent = self.driver.execute_script("return navigator.userAgent;") or "Mozilla/5.0"
            referer = self.driver.current_url or "https://tez.yok.gov.tr/UlusalTezMerkezi/tezSorguSonucYeni.jsp"

            headers = {
                "User-Agent": user_agent,
                "Accept": "application/pdf,application/octet-stream,*/*",
                "Referer": referer
            }
            if cerez_str:
                headers["Cookie"] = cerez_str

            req = urllib.request.Request(pdf_url, headers=headers)
            try:
                resp_ctx = urllib.request.urlopen(req, timeout=45)
            except ssl.SSLError:
                resp_ctx = urllib.request.urlopen(req, timeout=45, context=ssl._create_unverified_context())

            with resp_ctx as response:
                ilk_parca = response.read(65536)
                if b"%PDF" in ilk_parca[:1024]:
                    with open(gecici_yol, "wb") as f:
                        f.write(ilk_parca)
                        while True:
                            if self.durdur_istendi:
                                raise InterruptedError("Kullanıcı Durdurdu")
                            parca = response.read(65536)
                            if not parca:
                                break
                            f.write(parca)
                    os.replace(gecici_yol, tam_yol)
                    return "İndirildi", dosya_adi
                else:
                    son_hata = "Geçersiz PDF Yanıtı"
        except InterruptedError:
            if os.path.exists(gecici_yol):
                try:
                    os.remove(gecici_yol)
                except Exception:
                    pass
            return "İndirilemedi (İşlem Durduruldu)", ""
        except urllib.error.HTTPError as he:
            son_hata = f"HTTP {he.code}"
        except Exception:
            son_hata = "Bağlantı Zaman Aşımı"
        finally:
            if os.path.exists(gecici_yol):
                try:
                    os.remove(gecici_yol)
                except Exception:
                    pass

        if self.durdur_istendi:
            return "İndirilemedi (İşlem Durduruldu)", ""

        # AŞAMA 2: Tarayıcı İçi Doğrudan Fetch Yedek Kanalı
        try:
            self.driver.set_script_timeout(60)
            js_fetch = """
            const url = arguments[0];
            const callback = arguments[arguments.length - 1];
            fetch(url, { credentials: 'include' })
              .then(async (res) => {
                if (!res.ok) {
                  callback({ ok: false, error: 'HTTP ' + res.status });
                  return;
                }
                const blob = await res.blob();
                if (blob.size > 90 * 1024 * 1024) {
                  callback({ ok: false, error: 'Dosya Boyutu Çok Büyük' });
                  return;
                }
                const reader = new FileReader();
                reader.onloadend = () => {
                  const resStr = reader.result || '';
                  const idx = resStr.indexOf(',');
                  callback({ ok: true, b64: idx >= 0 ? resStr.slice(idx + 1) : '' });
                };
                reader.onerror = () => callback({ ok: false, error: 'Okuma Hatası' });
                reader.readAsDataURL(blob);
              })
              .catch((err) => callback({ ok: false, error: 'Ağ Hatası' }));
            """
            yanit = self.driver.execute_async_script(js_fetch, pdf_url)
            if isinstance(yanit, dict) and yanit.get("ok") and yanit.get("b64"):
                ham_veri = base64.b64decode(yanit["b64"])
                if b"%PDF" in ham_veri[:1024] and len(ham_veri) >= 1024:
                    with open(gecici_yol, "wb") as f:
                        f.write(ham_veri)
                    os.replace(gecici_yol, tam_yol)
                    return "İndirildi", dosya_adi
                else:
                    son_hata = "PDF Erişim Engeli / Doğrulama"
            elif isinstance(yanit, dict) and yanit.get("error"):
                son_hata = yanit.get("error")
        except Exception:
            pass
        finally:
            if os.path.exists(gecici_yol):
                try:
                    os.remove(gecici_yol)
                except Exception:
                    pass

        return f"İndirilemedi ({son_hata})", ""

    def _pdf_ozet_metni_uret(self, df):
        if "PDF Durumu" not in df.columns:
            return ""
        durumlar = df["PDF Durumu"].astype(str).str.strip()
        indirilen = int(sum(durumlar.str.startswith("İndirildi")))
        mevcut = int(sum(durumlar.str.startswith("Mevcut")))
        kapali = int(sum(durumlar.str.startswith("Erişime Kapalı")))
        hatali = int(sum(durumlar.str.startswith(("İndirilemedi", "Bulunamadı"))))
        return f"📥 PDF Özeti -> İndirilen: {indirilen} | Mevcut: {mevcut} | Erişime Kapalı/Yok: {kapali} | İndirilemeyen: {hatali}"

    def _excel_kaydet_ve_formatla(self, df, kayit_yeri, pdf_raporu_ekle=False, pdf_klasoru=""):
        """
        1. Sayfa ('Veriler'): Tüm tez veritabanı, tıklanabilir yerel PDF kısayolları ve renkli PDF durumları.
        2. Sayfa ('PDF Raporu'): PDF indirme aktifse genel özet ve indirilemeyen/bulunamayan tezlerin tam listesi.
        """
        temiz_df = df.copy()
        for col in temiz_df.columns:
            temiz_df[col] = temiz_df[col].apply(lambda x: ILLEGAL_CHARACTERS_RE.sub('', str(x)) if pd.notnull(x) else x)

        with pd.ExcelWriter(kayit_yeri, engine='openpyxl') as writer:
            temiz_df.to_excel(writer, index=False, sheet_name='Veriler')
            ws = writer.sheets['Veriler']

            header_fill = PatternFill(start_color="1F618D", end_color="1F618D", fill_type="solid")
            header_font = Font(color="FFFFFF", bold=True)
            for col_num, col_name in enumerate(temiz_df.columns, 1):
                h_cell = ws.cell(row=1, column=col_num)
                h_cell.fill = header_fill
                h_cell.font = header_font
                h_cell.alignment = Alignment(horizontal="center", vertical="center")

                col_letter = get_column_letter(col_num)
                if col_name in ['Tez Adı', 'İngilizce Adı', 'Konu', 'Üniversite', 'Enstitü', 'Danışman']:
                    ws.column_dimensions[col_letter].width = 38
                elif col_name in ['Türkçe Özet', 'İngilizce Özet']:
                    ws.column_dimensions[col_letter].width = 55
                elif col_name in ['Tez No', 'Yıl', 'Tür', 'Dil']:
                    ws.column_dimensions[col_letter].width = 15
                elif col_name == 'PDF Durumu':
                    ws.column_dimensions[col_letter].width = 28
                elif col_name == 'PDF Dosyası':
                    ws.column_dimensions[col_letter].width = 38
                else:
                    ws.column_dimensions[col_letter].width = 25

            if "Bot İşlem Geçmişi" in temiz_df.columns:
                col_idx = temiz_df.columns.get_loc("Bot İşlem Geçmişi") + 1
                italic_font = Font(italic=True, color="555555")
                for r in range(2, len(temiz_df) + 2):
                    cell = ws.cell(row=r, column=col_idx)
                    if cell.value:
                        cell.font = italic_font

            if "PDF Durumu" in temiz_df.columns:
                d_idx = temiz_df.columns.get_loc("PDF Durumu") + 1
                yesil_font = Font(color="1E8449", bold=True)
                turuncu_font = Font(color="B9770E", bold=True)
                kirmizi_font = Font(color="C0392B", bold=True)
                for r in range(2, len(temiz_df) + 2):
                    c = ws.cell(row=r, column=d_idx)
                    val = str(c.value or "").strip()
                    if val.startswith(("İndirildi", "Mevcut")):
                        c.font = yesil_font
                    elif val.startswith("Erişime Kapalı"):
                        c.font = turuncu_font
                    elif val.startswith(("İndirilemedi", "Bulunamadı")):
                        c.font = kirmizi_font

            if "PDF Dosyası" in temiz_df.columns:
                p_idx = temiz_df.columns.get_loc("PDF Dosyası") + 1
                kayit_dizini = os.path.dirname(kayit_yeri)
                link_font = Font(color="0563C1", underline="single")
                for r in range(2, len(temiz_df) + 2):
                    c = ws.cell(row=r, column=p_idx)
                    val = str(c.value or "").strip()
                    if val and val.lower() not in ["", "yok", "nan", "-"]:
                        tam_dosya = val if os.path.isabs(val) else os.path.normpath(os.path.join(kayit_dizini, val))
                        if os.path.isfile(tam_dosya):
                            try:
                                rel_link = os.path.relpath(tam_dosya, kayit_dizini).replace("\\", "/")
                            except ValueError:
                                rel_link = tam_dosya
                            c.value = rel_link
                            c.hyperlink = rel_link
                            c.font = link_font

            # 2. SAYFA: PDF İNDİRME VE EKSİK PDF RAPORU
            if pdf_raporu_ekle and "PDF Durumu" in temiz_df.columns:
                durumlar = temiz_df["PDF Durumu"].astype(str).str.strip()
                indirilen = int(sum(durumlar.str.startswith("İndirildi")))
                mevcut = int(sum(durumlar.str.startswith("Mevcut")))
                kapali = int(sum(durumlar.str.startswith("Erişime Kapalı")))
                hatali = int(sum(durumlar.str.startswith(("İndirilemedi", "Bulunamadı"))))

                ozet_verisi = pd.DataFrame([
                    {"Rapor Kalemi": "Toplam İncelenen Tez", "Adet / Bilgi": str(len(temiz_df))},
                    {"Rapor Kalemi": "Yeni İndirilen PDF", "Adet / Bilgi": str(indirilen)},
                    {"Rapor Kalemi": "Klasörde Mevcut Olan PDF", "Adet / Bilgi": str(mevcut)},
                    {"Rapor Kalemi": "Erişime Kapalı / Tam Metin PDF Yok", "Adet / Bilgi": str(kapali)},
                    {"Rapor Kalemi": "Hata veya Kayıt Yokluğu Nedeniyle İndirilemeyen", "Adet / Bilgi": str(hatali)},
                    {"Rapor Kalemi": "PDF Arşiv Klasörü", "Adet / Bilgi": pdf_klasoru or "-"},
                ])
                ozet_verisi.to_excel(writer, index=False, sheet_name='PDF Raporu', startrow=0)
                ws_rapor = writer.sheets['PDF Raporu']

                rapor_baslik_fill = PatternFill(start_color="D35400", end_color="D35400", fill_type="solid")
                for col_num in range(1, 3):
                    hc = ws_rapor.cell(row=1, column=col_num)
                    hc.fill = rapor_baslik_fill
                    hc.font = header_font

                eksik_maske = ~durumlar.str.startswith(("İndirildi", "Mevcut")) & (durumlar != "")
                rapor_sutunlari = [c for c in ["Tez No", "Tez Adı", "Yazar", "Yıl", "Tür", "Üniversite", "PDF Durumu"] if c in temiz_df.columns]
                eksik_df = temiz_df.loc[eksik_maske, rapor_sutunlari].copy()

                baslangic_satiri = len(ozet_verisi) + 3
                alt_baslik = ws_rapor.cell(row=baslangic_satiri, column=1)
                alt_baslik.value = "BULUNAMAYAN VEYA İNDİRİLEMEYEN PDF LİSTESİ"
                alt_baslik.font = Font(bold=True, color="C0392B", size=12)

                if not eksik_df.empty:
                    eksik_df.to_excel(writer, index=False, sheet_name='PDF Raporu', startrow=baslangic_satiri)
                    tablo_ust_satir = baslangic_satiri + 1
                    kirmizi_fill = PatternFill(start_color="922B21", end_color="922B21", fill_type="solid")
                    for col_num in range(1, len(rapor_sutunlari) + 1):
                        hc = ws_rapor.cell(row=tablo_ust_satir, column=col_num)
                        hc.fill = kirmizi_fill
                        hc.font = header_font
                else:
                    bilgi_hucre = ws_rapor.cell(row=baslangic_satiri + 1, column=1)
                    bilgi_hucre.value = "Listedeki tüm tezlerin PDF dosyaları eksiksiz olarak indirildi."
                    bilgi_hucre.font = Font(color="1E8449", bold=True)

                ws_rapor.column_dimensions["A"].width = 32
                ws_rapor.column_dimensions["B"].width = 48
                ws_rapor.column_dimensions["C"].width = 28
                ws_rapor.column_dimensions["D"].width = 12
                ws_rapor.column_dimensions["E"].width = 18
                ws_rapor.column_dimensions["F"].width = 35
                ws_rapor.column_dimensions["G"].width = 32

    def arayuz_sifirla(self, mesaj, basarili=False, sekme=1, acilacak_dosya=None):
        renk = "#2ECC71" if basarili else "#E74C3C"
        self.lbl_sistem_durumu.configure(text="Sistem: Beklemede", text_color=renk)
        self.log_yaz(mesaj, sekme)

        if sekme == 1:
            self.islem_devam_ediyor = False
            self.btn_baslat.configure(state="normal", text="🚀 2. Verileri Çek ve Excel'e Kaydet")
            self.btn_durdur.configure(state="disabled", text="🛑 İşlemi Durdur")
            self.btn_tarayici.configure(state="normal")
        else:
            self.kurtarma_devam_ediyor = False
            veri_var = (self.kurtarma_df is not None and not self.kurtarma_df.empty)
            self.btn_kurtar_baslat.configure(
                state="normal" if veri_var else "disabled",
                text="⚡ 2. Verileri Çek / Güncelle ve Excel'e Kaydet"
            )
            self.btn_kurtar_durdur.configure(state="disabled", text="🛑 İşlemi Durdur")
            self.btn_tarayici.configure(state="normal")
            self.btn_excel_yukle.configure(state="normal")
            self.btn_toplu_tezno.configure(state="normal")
            self.btn_liste_sifirla.configure(state="normal" if veri_var else "disabled")
            self.entry_tez_no.configure(state="normal")
            self.btn_tez_no_ekle.configure(state="normal")

        if basarili and acilacak_dosya:
            if messagebox.askyesno("İşlem Tamamlandı", f"{mesaj}\n\nOluşturulan Excel dosyasını şimdi açmak ister misiniz?"):
                self.dosyayi_ac(acilacak_dosya)
        elif basarili:
            messagebox.showinfo("İşlem Tamamlandı", mesaj)
        else:
            messagebox.showwarning("Uyarı", mesaj)

    def durdur_tab1(self):
        self.durdur_istendi = True
        self.btn_durdur.configure(state="disabled", text="Durduruluyor...")
        self.log_yaz("🛑 Kullanıcı işlemi durdurdu! Bekleyen veriler kaydediliyor...", 1)

    def durdur_tab2(self):
        self.durdur_istendi = True
        self.btn_kurtar_durdur.configure(state="disabled", text="Durduruluyor...")
        self.log_yaz("🛑 Kullanıcı işlemi durdurdu! Çekilen veriler kaydediliyor...", 2)

    # ==================== TAB 1 MOTORU ====================
    def ilerleme_guncelle(self):
        if self.toplam_bulunan_tez > 0:
            oran = min(self.islenen_tez_sayisi / self.toplam_bulunan_tez, 1.0)
            self.progress_bar.set(oran)
            self.lbl_yuzde.configure(text=f"{self.islenen_tez_sayisi} / {self.toplam_bulunan_tez} Kayıt (%{int(oran * 100)})")

    def baslat_thread(self):
        if self.islem_devam_ediyor:
            return
        kayit_yeri = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            initialfile=f"YOK_Tez_Veritabani_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
            filetypes=[("Excel Dosyası", "*.xlsx")],
            title="Veritabanının Kaydedileceği Excel Dosyası"
        )
        if not kayit_yeri:
            return

        self.durdur_istendi = False
        self.islem_devam_ediyor = True
        self.btn_baslat.configure(state="disabled", text="⏳ İşlem Devam Ediyor... Lütfen Bekleyin")
        self.btn_durdur.configure(state="normal", text="🛑 İşlemi Durdur")
        self.btn_tarayici.configure(state="disabled")
        self.lbl_sistem_durumu.configure(text="Sistem: Çalışıyor...", text_color="#E67E22")
        self.islenen_tez_sayisi = 0
        self.toplam_bulunan_tez = 0
        self.progress_bar.set(0)
        self.lbl_yuzde.configure(text="Sistem Analiz Ediliyor...")
        self.log_yaz("⚠️ DİKKAT: Veri çekme işlemi başlatıldı! Lütfen tarayıcı penceresine DOKUNMAYIN.", 1)

        threading.Thread(target=self.veri_cek, args=(kayit_yeri,), daemon=True).start()

    def _gorunur_kartlari_getir(self):
        tum_kartlar = self.driver.find_elements(By.CSS_SELECTOR, "div.result-card")
        if not tum_kartlar:
            return []
        gorunur = []
        for k in tum_kartlar:
            try:
                if k.is_displayed() and k.get_attribute("textContent").strip():
                    gorunur.append(k)
            except Exception:
                pass
        return gorunur if gorunur else tum_kartlar

    def veri_cek(self, kayit_yeri):
        try:
            options = webdriver.ChromeOptions()
            options.add_experimental_option("debuggerAddress", "127.0.0.1:9222")
            self.driver = webdriver.Chrome(options=options)
        except:
            self.after(0, self.arayuz_sifirla, "Hata: Chrome'a bağlanılamadı. Açık mı?", False, 1)
            return

        pdf_indir_aktif = bool(self.var_pdf.get())
        pdf_klasor_adi = os.path.splitext(os.path.basename(kayit_yeri))[0] + "_PDF"
        pdf_klasor_yolu = os.path.join(os.path.dirname(kayit_yeri), pdf_klasor_adi)
        if pdf_indir_aktif:
            os.makedirs(pdf_klasor_yolu, exist_ok=True)
            self.after(0, self.log_yaz, f"📁 PDF arşiv klasörü hazırlandı: {pdf_klasor_yolu}", 1)

        tum_tezler = []
        gorulen_anahtarlar = set()
        sayfa_sayaci = 1

        try:
            bilgi_metni = self.driver.find_element(By.XPATH, "//*[contains(text(), 'kayıt bulundu')]").text
            rakamlar = re.findall(r'([\d\.]+)\s*kayıt', bilgi_metni)
            if rakamlar:
                self.toplam_bulunan_tez = int(rakamlar[0].replace('.', ''))
                self.after(0, self.log_yaz, f"🔍 Sistem {self.toplam_bulunan_tez} adet hedef kayıt tespit etti.", 1)
                self.after(0, self.ilerleme_guncelle)
        except:
            pass

        while True:
            if self.durdur_istendi:
                break

            self.after(0, self.log_yaz, f"\n--- 📄 {sayfa_sayaci}. Sayfa Taranıyor ---", 1)
            time.sleep(2.5)

            kartlar = self._gorunur_kartlari_getir()
            if not kartlar:
                self.after(0, self.log_yaz, "Sayfada tez bulunamadı veya son sayfaya gelindi.", 1)
                break

            sayfada_yeni_kayit = 0
            for i in range(len(kartlar)):
                if not self.islem_devam_ediyor or self.durdur_istendi:
                    break
                try:
                    guncel_kartlar = self._gorunur_kartlari_getir()
                    if i >= len(guncel_kartlar):
                        break
                    kart = guncel_kartlar[i]

                    tez_adi, ingilizce_adi, tez_no = "", "", "Yok"
                    try:
                        text_group = kart.find_element(By.CSS_SELECTOR, "div.text-group")
                        basliklar = [b.strip() for b in text_group.get_attribute("textContent").strip().split('\n') if b.strip()]
                        if len(basliklar) > 0:
                            tez_adi = basliklar[0]
                        if len(basliklar) > 1:
                            ingilizce_adi = basliklar[1]
                    except:
                        pass

                    try:
                        tum_metin = kart.get_attribute("textContent")
                        if "Tez No:" in tum_metin:
                            tez_no_kismi = tum_metin.split("Tez No:")[1].strip().split()[0]
                            tez_no = "".join(filter(str.isdigit, tez_no_kismi)) or "Yok"
                    except:
                        pass

                    tekil_anahtar = f"{tez_no}|{tez_adi}"
                    if tez_no != "Yok" and tekil_anahtar in gorulen_anahtarlar:
                        continue

                    self.pane_bekle_ve_oku(kart, "Tez Künye")

                    yazar, yil, tur, dil, konu, yer_bilgisi, danisman = "", "", "", "", "", "", ""
                    try:
                        bilgiler = kart.find_elements(By.CSS_SELECTOR, "div.sub-content[style*='display: block'] div.card-info")
                        if not bilgiler:
                            bilgiler = kart.find_elements(By.CSS_SELECTOR, "div.card-info")
                        for bilgi in bilgiler:
                            metin = bilgi.get_attribute("textContent").strip()
                            if metin.startswith("Yazar:"):
                                yazar = metin.replace("Yazar:", "").strip()
                            elif metin.startswith("Yıl:"):
                                yil = metin.replace("Yıl:", "").strip()
                            elif metin.startswith("Tür:"):
                                tur = metin.replace("Tür:", "").strip()
                            elif metin.startswith("Dil:"):
                                dil = metin.replace("Dil:", "").strip()
                            elif metin.startswith("Konu:"):
                                konu = metin.replace("Konu:", "").strip()
                            elif metin.startswith("Yer Bilgisi:"):
                                yer_bilgisi = metin.replace("Yer Bilgisi:", "").strip()
                            elif metin.startswith("Danışman:"):
                                danisman = metin.replace("Danışman:", "").strip()
                    except:
                        pass

                    univ, enst, anabilim, bilim = "", "", "", ""
                    if yer_bilgisi:
                        parcalar = [p.strip() for p in yer_bilgisi.split('/')]
                        if len(parcalar) > 0:
                            univ = parcalar[0]
                        if len(parcalar) > 1:
                            enst = parcalar[1]
                        if len(parcalar) > 2:
                            anabilim = parcalar[2]
                        if len(parcalar) > 3:
                            bilim = parcalar[3]

                    veri = {
                        "Tez No": tez_no, "Tez Adı": tez_adi, "İngilizce Adı": ingilizce_adi,
                        "Yazar": yazar, "Yıl": yil, "Tür": tur, "Dil": dil, "Konu": konu,
                        "Üniversite": univ, "Enstitü": enst, "Anabilim Dalı": anabilim, "Bilim Dalı": bilim,
                        "Danışman": danisman
                    }
                    if self.var_tr.get():
                        veri["Türkçe Özet"] = self.pane_bekle_ve_oku(kart, "Türkçe özet")
                    if self.var_en.get():
                        veri["İngilizce Özet"] = self.pane_bekle_ve_oku(kart, "İngilizce özet")

                    pdf_log_notu = ""
                    if pdf_indir_aktif:
                        pdf_url, pdf_not = self._karttan_pdf_bilgisi_al(kart)
                        if pdf_url:
                            durum, dosya_adi = self._pdf_indir(pdf_url, pdf_klasor_yolu, tez_no, yazar, yil)
                            veri["PDF Durumu"] = durum
                            veri["PDF Dosyası"] = f"{pdf_klasor_adi}/{dosya_adi}" if dosya_adi else "Yok"
                        else:
                            if "Zaman Aşımı" in pdf_not or "Durduruldu" in pdf_not:
                                veri["PDF Durumu"] = f"İndirilemedi ({pdf_not})"
                            else:
                                veri["PDF Durumu"] = "Erişime Kapalı / PDF Yok"
                            veri["PDF Dosyası"] = "Yok"
                        pdf_log_notu = f" | PDF: {veri['PDF Durumu']}"

                    if yazar or tez_adi:
                        gorulen_anahtarlar.add(tekil_anahtar)
                        tum_tezler.append(veri)
                        sayfada_yeni_kayit += 1
                        self.islenen_tez_sayisi += 1
                        self.after(0, self.ilerleme_guncelle)
                        self.after(0, self.log_yaz, f"[+] {yazar or tez_adi[:35]} (Tez No: {tez_no}){pdf_log_notu}", 1)

                    time.sleep(1.0)
                except:
                    continue

            if self.durdur_istendi or sayfada_yeni_kayit == 0:
                break

            try:
                sayfa_btn = self.driver.find_elements(By.XPATH, f"//a[normalize-space()='{sayfa_sayaci + 1}']")
                ok_btn = self.driver.find_elements(By.XPATH, "//a[contains(text(), '»')]")
                if sayfa_btn:
                    self.driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", sayfa_btn[0])
                    time.sleep(0.5)
                    self.driver.execute_script("arguments[0].click();", sayfa_btn[0])
                    sayfa_sayaci += 1
                elif ok_btn and not ("disabled" in (ok_btn[0].get_attribute("class") or "") or ok_btn[0].get_attribute("disabled")):
                    self.driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", ok_btn[0])
                    time.sleep(0.5)
                    self.driver.execute_script("arguments[0].click();", ok_btn[0])
                    sayfa_sayaci += 1
                else:
                    break
            except:
                break

        # ZIRHLI KAYDETME VE PDF RAPORU
        if tum_tezler:
            if self.durdur_istendi:
                self.after(0, self.log_yaz, "💾 İşlem kesildi. Toplanan veriler diske yazılıyor, lütfen bekleyin...", 1)
            else:
                self.after(0, self.log_yaz, "💾 Veriler temizleniyor ve diske yazılıyor, lütfen bekleyin...", 1)

            df = pd.DataFrame(tum_tezler)

            if getattr(self, "var_matris", None) and self.var_matris.get():
                for m_col in ["Araştırmanın Amacı", "Kullanılan Yöntem", "Temel Bulgular", "Özgün Değer (Farkı)"]:
                    df[m_col] = ""

            if pdf_indir_aktif:
                ozet_satiri = self._pdf_ozet_metni_uret(df)
                if ozet_satiri:
                    self.after(0, self.log_yaz, ozet_satiri, 1)

            try:
                self._excel_kaydet_ve_formatla(df, kayit_yeri, pdf_raporu_ekle=pdf_indir_aktif, pdf_klasoru=pdf_klasor_yolu)
                ek_pdf_bilgi = f"\n{self._pdf_ozet_metni_uret(df)}" if pdf_indir_aktif else ""
                mesaj_basari = (
                    f"İŞLEM DURDURULDU! Toplanan {len(tum_tezler)} tez '{kayit_yeri}' konumuna kurtarıldı.{ek_pdf_bilgi}"
                    if self.durdur_istendi
                    else f"BÜYÜK BAŞARI! {len(tum_tezler)} tez '{kayit_yeri}' konumuna kaydedildi.{ek_pdf_bilgi}"
                )
                self.after(0, self.arayuz_sifirla, mesaj_basari, True, 1, kayit_yeri)
            except Exception as e:
                try:
                    for col in df.columns:
                        df[col] = df[col].apply(lambda x: ILLEGAL_CHARACTERS_RE.sub('', str(x)) if pd.notnull(x) else x)
                    kurtarma_yeri = kayit_yeri.replace(".xlsx", "_KURTARMA.csv")
                    df.to_csv(kurtarma_yeri, index=False, sep=";", encoding="utf-8-sig")
                    hata_mesaji = f"Excel hatası oluştu ancak veriler KURTARILDI!\n\nVerileriniz CSV formatında kaydedildi:\n{kurtarma_yeri}\n\nHata detayı: {e}"
                    self.after(0, self.arayuz_sifirla, hata_mesaji, True, 1)
                except Exception as e2:
                    self.after(0, self.arayuz_sifirla, f"Kritik Kayıt Hatası! Veriler diske yazılamadı: {e2}", False, 1)
        else:
            self.after(0, self.arayuz_sifirla, "İşlem bitti ancak kaydedilecek veri toplanamadı.", False, 1)

    # ==================== TAB 2: TEZ NO AYIKLAMA, EKLEME VE MOTOR FONKSİYONLARI ====================
    def _tez_no_temizle(self, deger):
        if pd.isna(deger):
            return ""
        metin = str(deger).strip()
        if not metin or metin.lower() in ["nan", "none", "yok"]:
            return ""
        metin = re.sub(r'\.0+$', '', metin)
        rakamlar = "".join(filter(str.isdigit, metin))
        if not rakamlar or int(rakamlar) == 0:
            return ""
        return rakamlar

    def _metinden_tez_nolarini_ayikla(self, metin):
        if not metin or not str(metin).strip():
            return []
        temiz_metin = re.sub(r'(?m)^\s*\d{1,3}[\.\)]\s+', '', str(metin))
        adaylar = re.findall(r'\d+', temiz_metin)
        sonuc = []
        gorulen = set()
        for aday in adaylar:
            no = aday.lstrip("0")
            if not no or len(no) > 9:
                continue
            if no not in gorulen:
                gorulen.add(no)
                sonuc.append(no)
        return sonuc

    def _hizli_giris_buton_kontrol(self, event=None):
        if self.kurtarma_devam_ediyor:
            return
        veri_var = (self.kurtarma_df is not None and not self.kurtarma_df.empty)
        kutuda_no_var = len(self._metinden_tez_nolarini_ayikla(self.entry_tez_no.get())) > 0
        self.btn_kurtar_baslat.configure(state="normal" if (veri_var or kutuda_no_var) else "disabled")

    def _kurtarma_durum_etiketi_guncelle(self):
        if self.kurtarma_df is None or self.kurtarma_df.empty:
            self.lbl_excel_durum.configure(text="Henüz dosya yüklenmedi veya Tez No eklenmedi.", text_color="#BDC3C7")
            self.btn_kurtar_baslat.configure(state="disabled")
            self.btn_liste_sifirla.configure(state="disabled")
            return

        toplam = len(self.kurtarma_df)
        if self.kurtarma_dosya_yolu and self.manuel_eklenen_sayi > 0:
            etiket = f"Aktif: {os.path.basename(self.kurtarma_dosya_yolu)} + {self.manuel_eklenen_sayi} Manuel ({toplam} Kayıt)"
        elif self.kurtarma_dosya_yolu:
            etiket = f"Yüklendi: {os.path.basename(self.kurtarma_dosya_yolu)} ({toplam} Kayıt)"
        else:
            etiket = f"Aktif Liste: Manuel Tez No Kuyruğu ({toplam} Kayıt)"

        self.lbl_excel_durum.configure(text=etiket, text_color="#2ECC71")
        self.btn_kurtar_baslat.configure(state="normal")
        self.btn_liste_sifirla.configure(state="normal")

    def _tez_nolarini_listeye_ekle(self, nolar):
        if not nolar:
            return 0, 0

        if self.kurtarma_df is None:
            self.kurtarma_df = pd.DataFrame(columns=STANDART_SUTUNLAR)

        if "Tez No" not in self.kurtarma_df.columns:
            self.kurtarma_df.insert(0, "Tez No", "")

        mevcut_nolar = set(
            self._tez_no_temizle(x)
            for x in self.kurtarma_df["Tez No"].tolist()
            if self._tez_no_temizle(x)
        )

        eklenenler = []
        mukerrer_sayisi = 0
        yeni_satirlar = []

        for no in nolar:
            temiz_no = self._tez_no_temizle(no)
            if not temiz_no:
                continue
            if temiz_no in mevcut_nolar:
                mukerrer_sayisi += 1
                continue
            mevcut_nolar.add(temiz_no)
            eklenenler.append(temiz_no)
            satir = {col: "" for col in self.kurtarma_df.columns}
            satir["Tez No"] = temiz_no
            yeni_satirlar.append(satir)

        if yeni_satirlar:
            yeni_df = pd.DataFrame(yeni_satirlar)
            self.kurtarma_df = pd.concat([self.kurtarma_df, yeni_df], ignore_index=True).fillna("")
            self.manuel_eklenen_sayi += len(eklenenler)

        self._kurtarma_durum_etiketi_guncelle()

        if eklenenler:
            if len(eklenenler) <= 8:
                ozet = ", ".join(eklenenler)
            else:
                ozet = f"{', '.join(eklenenler[:5])} ... {eklenenler[-1]}"
            ek_not = f" ({mukerrer_sayisi} mükerrer atlandı)" if mukerrer_sayisi else ""
            self.log_yaz(f"➕ {len(eklenenler)} yeni Tez No kuyruğa eklendi: [{ozet}]{ek_not} | Toplam: {len(self.kurtarma_df)}", 2)
        elif mukerrer_sayisi:
            self.log_yaz(f"ℹ️ Girilen {mukerrer_sayisi} adet Tez No zaten listede mevcut olduğu için tekrar eklenmedi.", 2)

        return len(eklenenler), mukerrer_sayisi

    def hizli_tez_no_ekle(self, event=None):
        if self.kurtarma_devam_ediyor:
            return
        girilen = self.entry_tez_no.get().strip()
        if not girilen:
            return

        nolar = self._metinden_tez_nolarini_ayikla(girilen)
        if not nolar:
            messagebox.showwarning("Geçersiz Giriş", "Girilen metinde geçerli bir sayısal Tez No bulunamadı.")
            return

        self._tez_nolarini_listeye_ekle(nolar)
        self.entry_tez_no.delete(0, "end")
        self.entry_tez_no.focus_set()

    def toplu_tez_no_penceresi_ac(self):
        if self.kurtarma_devam_ediyor:
            return

        pencere = ctk.CTkToplevel(self)
        pencere.title("📋 Toplu Tez No Girişi")
        pencere.geometry("580x500")
        pencere.resizable(False, False)
        pencere.attributes('-topmost', 'true')

        ctk.CTkLabel(pencere, text="📋 Toplu Tez No Yapıştır / Ekle", font=ctk.CTkFont(size=19, weight="bold"), text_color="#3498DB").pack(pady=(18, 6))

        aciklama = (
            "Her satıra bir Tez No yazabilir veya virgül, boşluk, noktalı virgül ile ayrılmış\n"
            "çok sayıda Tez No'yu (Word, PDF veya Excel'den kopyalayarak) aşağıya yapıştırabilirsiniz."
        )
        ctk.CTkLabel(pencere, text=aciklama, font=ctk.CTkFont(size=12), text_color="#BDC3C7", justify="center").pack(pady=(0, 10))

        txt_toplu = ctk.CTkTextbox(pencere, font=ctk.CTkFont(family="Consolas", size=13), fg_color="#111118", text_color="#ECF0F1", wrap="word")
        txt_toplu.pack(padx=20, pady=6, fill="both", expand=True)
        txt_toplu.focus_set()

        lbl_sayac = ctk.CTkLabel(pencere, text="Tespit Edilen Geçerli Tez No: 0 Adet", font=ctk.CTkFont(size=12, weight="bold"), text_color="#F1C40F")
        lbl_sayac.pack(pady=(4, 6))

        def sayaci_guncelle(event=None):
            nolar = self._metinden_tez_nolarini_ayikla(txt_toplu.get("0.0", "end"))
            lbl_sayac.configure(text=f"Tespit Edilen Geçerli Tez No: {len(nolar)} Adet")

        txt_toplu.bind("<KeyRelease>", sayaci_guncelle)

        alt_bar = ctk.CTkFrame(pencere, fg_color="transparent")
        alt_bar.pack(fill="x", padx=20, pady=(4, 18))

        def kutuyu_temizle():
            txt_toplu.delete("0.0", "end")
            sayaci_guncelle()

        def listeye_aktar():
            nolar = self._metinden_tez_nolarini_ayikla(txt_toplu.get("0.0", "end"))
            if not nolar:
                messagebox.showwarning("Uyarı", "Lütfen en az bir geçerli Tez No girin veya yapıştırın.", parent=pencere)
                return
            self._tez_nolarini_listeye_ekle(nolar)
            pencere.destroy()

        ctk.CTkButton(alt_bar, text="🧹 Kutuyu Temizle", width=130, fg_color="#566573", hover_color="#34495E", command=kutuyu_temizle).pack(side="left")
        ctk.CTkButton(alt_bar, text="İptal", width=90, fg_color="#7F8C8D", hover_color="#606B6B", command=pencere.destroy).pack(side="right", padx=(8, 0))
        ctk.CTkButton(alt_bar, text="➕ Listeye Aktar", width=160, fg_color="#27AE60", hover_color="#1E8449", font=ctk.CTkFont(weight="bold"), command=listeye_aktar).pack(side="right")

    def kurtarma_listesini_sifirla(self):
        if self.kurtarma_devam_ediyor:
            return
        if self.kurtarma_df is not None and not self.kurtarma_df.empty:
            if not messagebox.askyesno("Listeyi Sıfırla", f"Mevcut listedeki {len(self.kurtarma_df)} tez kaydını temizlemek istediğinize emin misiniz?"):
                return
        self.kurtarma_df = None
        self.kurtarma_dosya_yolu = ""
        self.manuel_eklenen_sayi = 0
        self.entry_tez_no.delete(0, "end")
        self.progress_bar_2.set(0.0)
        self.lbl_yuzde_2.configure(text="Hazır")
        self._kurtarma_durum_etiketi_guncelle()
        self.log_yaz("🗑️ Aktif liste ve Tez No kuyruğu sıfırlandı.", 2)

    def excel_yukle(self):
        dosya = filedialog.askopenfilename(filetypes=[("Excel Dosyası", "*.xlsx *.xls")])
        if not dosya:
            return

        try:
            df = pd.read_excel(dosya, dtype=str).fillna("")
            df.columns = [str(c).strip() for c in df.columns]

            if "Tez No" not in df.columns:
                for col in list(df.columns):
                    norm = turkce_kucult(col).replace("_", " ").replace(".", "").strip()
                    if norm in ["tez no", "tezno", "tez numarası", "tez numarasi"]:
                        df.rename(columns={col: "Tez No"}, inplace=True)
                        break

            if "Tez No" not in df.columns:
                messagebox.showerror("Hata", "Yüklenen Excel dosyasında 'Tez No' isimli bir sütun bulunamadı.\nLütfen en azından 'Tez No' sütunu içeren bir Excel dosyası seçin.")
                return

            df["Tez No"] = df["Tez No"].apply(lambda x: self._tez_no_temizle(x) or str(x).strip())

            if self.kurtarma_df is not None and not self.kurtarma_df.empty:
                secim = messagebox.askyesnocancel(
                    "Mevcut Liste Bulundu",
                    f"Listede halihazırda {len(self.kurtarma_df)} kayıt bulunuyor.\n\n"
                    "• EVET: Yüklenen Excel'i mevcut listeyle birleştir.\n"
                    "• HAYIR: Mevcut listeyi silip sadece bu Excel dosyasını yükle.\n"
                    "• İPTAL: İşlemden vazgeç."
                )
                if secim is None:
                    return
                elif secim is True:
                    mevcut_nolar = set(
                        self._tez_no_temizle(x)
                        for x in self.kurtarma_df["Tez No"].tolist()
                        if self._tez_no_temizle(x)
                    )
                    eklenecek_satirlar = [
                        row for _, row in df.iterrows()
                        if self._tez_no_temizle(row.get("Tez No", "")) not in mevcut_nolar
                    ]
                    if eklenecek_satirlar:
                        ek_df = pd.DataFrame(eklenecek_satirlar)
                        self.kurtarma_df = pd.concat([self.kurtarma_df, ek_df], ignore_index=True).fillna("")
                    self.kurtarma_dosya_yolu = dosya
                    self._kurtarma_durum_etiketi_guncelle()
                    self.log_yaz(f"📂 '{os.path.basename(dosya)}' mevcut listeyle birleştirildi. Toplam kayıt: {len(self.kurtarma_df)}", 2)
                    return

            self.kurtarma_df = df
            self.kurtarma_dosya_yolu = dosya
            self.manuel_eklenen_sayi = 0
            self._kurtarma_durum_etiketi_guncelle()

            self.log_yaz(f"📂 Dosya hafızaya alındı. Toplam {len(df)} tez kaydı mevcut. Analiz ve veri çekimi için 'Başlat' butonuna basabilirsiniz.", 2)
        except Exception as e:
            messagebox.showerror("Okuma Hatası", f"Dosya okunamadı:\n{e}")

    def ilerleme_guncelle_2(self):
        if self.kurtarilacak_tez_sayisi > 0:
            oran = min(self.kurtarilan_tez_sayisi / self.kurtarilacak_tez_sayisi, 1.0)
            self.progress_bar_2.set(oran)
            self.lbl_yuzde_2.configure(text=f"{self.kurtarilan_tez_sayisi} / {self.kurtarilacak_tez_sayisi} Kayıt (%{int(oran * 100)})")

    def kurtarma_baslat_thread(self):
        if self.kurtarma_devam_ediyor:
            return

        bekleyen_giris = self.entry_tez_no.get().strip()
        if bekleyen_giris:
            nolar = self._metinden_tez_nolarini_ayikla(bekleyen_giris)
            if nolar:
                self._tez_nolarini_listeye_ekle(nolar)
                self.entry_tez_no.delete(0, "end")

        if getattr(self, "kurtarma_df", None) is None or self.kurtarma_df.empty:
            messagebox.showwarning("Uyarı", "Lütfen önce bir Excel dosyası yükleyin veya en az bir Tez No ekleyin.")
            return

        if not (self.var_mod_a.get() or self.var_mod_b_tr.get() or self.var_mod_b_en.get() or self.var_mod_b_pdf.get()):
            messagebox.showwarning("Mod Seçilmedi", "Lütfen en az bir operasyon modu (Mod A veya Mod B: TR Özet / EN Özet / PDF İndir) işaretleyin.")
            return

        varsayilan_ad = (
            f"YOK_TezNo_Veritabani_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
            if not self.kurtarma_dosya_yolu
            else f"ZENGINLESTIRILMIS_VERI_{datetime.now().strftime('%H%M')}.xlsx"
        )
        kayit_yeri = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            initialfile=varsayilan_ad,
            filetypes=[("Excel Dosyası", "*.xlsx")],
            title="Yeni Veritabanını Kaydet"
        )
        if not kayit_yeri:
            return

        self.durdur_istendi = False
        self.kurtarma_devam_ediyor = True
        self.btn_kurtar_baslat.configure(state="disabled", text="⏳ Veriler YÖK'ten Çekiliyor...")
        self.btn_kurtar_durdur.configure(state="normal", text="🛑 İşlemi Durdur")
        self.btn_tarayici.configure(state="disabled")
        self.btn_excel_yukle.configure(state="disabled")
        self.btn_toplu_tezno.configure(state="disabled")
        self.btn_liste_sifirla.configure(state="disabled")
        self.entry_tez_no.configure(state="disabled")
        self.btn_tez_no_ekle.configure(state="disabled")
        self.lbl_sistem_durumu.configure(text="Sistem: Çalışıyor...", text_color="#E67E22")

        self.kurtarilan_tez_sayisi = 0
        self.kurtarilacak_tez_sayisi = 0
        self.progress_bar_2.set(0)

        threading.Thread(target=self.veri_kurtar_ve_zenginlestir, args=(kayit_yeri,), daemon=True).start()

    def veri_kurtar_ve_zenginlestir(self, kayit_yeri):
        try:
            options = webdriver.ChromeOptions()
            options.add_experimental_option("debuggerAddress", "127.0.0.1:9222")
            self.driver = webdriver.Chrome(options=options)
        except:
            self.after(0, self.arayuz_sifirla, "Hata: Chrome'a bağlanılamadı. Lütfen sol panelden '1. Chrome'u Başlat' butonuna tıklayın.", False, 2)
            return

        df = self.kurtarma_df.copy().fillna("")
        pdf_indir_aktif = bool(self.var_mod_b_pdf.get())
        pdf_klasor_adi = os.path.splitext(os.path.basename(kayit_yeri))[0] + "_PDF"
        pdf_klasor_yolu = os.path.join(os.path.dirname(kayit_yeri), pdf_klasor_adi)
        if pdf_indir_aktif:
            os.makedirs(pdf_klasor_yolu, exist_ok=True)
            self.after(0, self.log_yaz, f"📁 PDF arşiv klasörü hazırlandı: {pdf_klasor_yolu}", 2)

        if self.var_mod_a.get():
            for s_col in STANDART_SUTUNLAR:
                if s_col not in df.columns:
                    df[s_col] = ""

        if self.var_mod_b_tr.get() and "Türkçe Özet" not in df.columns:
            df["Türkçe Özet"] = ""
        if self.var_mod_b_en.get() and "İngilizce Özet" not in df.columns:
            df["İngilizce Özet"] = ""
        if pdf_indir_aktif:
            if "PDF Durumu" not in df.columns:
                df["PDF Durumu"] = ""
            if "PDF Dosyası" not in df.columns:
                df["PDF Dosyası"] = ""
        if getattr(self, "var_mod_b_matris", None) and self.var_mod_b_matris.get():
            for m_col in ["Araştırmanın Amacı", "Kullanılan Yöntem", "Temel Bulgular", "Özgün Değer (Farkı)"]:
                if m_col not in df.columns:
                    df[m_col] = ""
        if "Bot İşlem Geçmişi" not in df.columns:
            df["Bot İşlem Geçmişi"] = ""

        sirali_sutunlar = [c for c in STANDART_SUTUNLAR if c in df.columns]
        for ek_col in ["Türkçe Özet", "İngilizce Özet", "PDF Durumu", "PDF Dosyası"]:
            if ek_col in df.columns and ek_col not in sirali_sutunlar:
                sirali_sutunlar.append(ek_col)
        for c in df.columns:
            if c not in sirali_sutunlar and c != "Bot İşlem Geçmişi":
                sirali_sutunlar.append(c)
        if "Bot İşlem Geçmişi" in df.columns:
            sirali_sutunlar.append("Bot İşlem Geçmişi")
        df = df[sirali_sutunlar]

        islem_listesi = []
        bos_ifadeler = {"", "nan", "none", "mevcut değil.", "isimsiz tez"}
        eski_dizin = os.path.dirname(self.kurtarma_dosya_yolu) if self.kurtarma_dosya_yolu else ""
        yeni_dizin = os.path.dirname(kayit_yeri)
        yerel_pdf_eslesti = False

        for index, row in df.iterrows():
            tez_no = self._tez_no_temizle(row.get("Tez No", ""))
            if not tez_no:
                continue
            df.at[index, "Tez No"] = tez_no

            kunye_eksik = False
            tr_eksik = False
            en_eksik = False
            pdf_eksik = False

            if self.var_mod_a.get():
                gecmis_var = "veri onarımı yapıldı" in str(row.get("Bot İşlem Geçmişi", "")).lower()
                kontrol_alanlari = ["Tez Adı", "Yazar"] if gecmis_var else ["Tez Adı", "Yazar", "Yıl", "Tür", "Üniversite", "Danışman"]
                for alan in kontrol_alanlari:
                    val = str(row.get(alan, "")).strip().lower()
                    if val in bos_ifadeler:
                        kunye_eksik = True
                        break

            if self.var_mod_b_tr.get():
                tr_val = str(row.get("Türkçe Özet", "")).strip().lower()
                if tr_val in bos_ifadeler:
                    tr_eksik = True

            if self.var_mod_b_en.get():
                en_val = str(row.get("İngilizce Özet", "")).strip().lower()
                if en_val in bos_ifadeler:
                    en_eksik = True

            if pdf_indir_aktif:
                mevcut_pdf_yolu = ""
                kayitli_yol = str(row.get("PDF Dosyası", "")).strip()
                if kayitli_yol and kayitli_yol.lower() not in ["", "yok", "nan", "-"]:
                    aday1 = kayitli_yol if os.path.isabs(kayitli_yol) else os.path.normpath(os.path.join(eski_dizin or yeni_dizin, kayitli_yol))
                    if self._pdf_gecerli_mi(aday1):
                        mevcut_pdf_yolu = aday1

                if not mevcut_pdf_yolu:
                    klasordeki = self._klasorde_mevcut_pdf_bul(pdf_klasor_yolu, tez_no)
                    if klasordeki:
                        mevcut_pdf_yolu = os.path.join(pdf_klasor_yolu, klasordeki)

                if mevcut_pdf_yolu:
                    try:
                        rel_p = os.path.relpath(mevcut_pdf_yolu, yeni_dizin).replace("\\", "/")
                    except ValueError:
                        rel_p = mevcut_pdf_yolu
                    df.at[index, "PDF Durumu"] = "Mevcut (Atlandı)"
                    df.at[index, "PDF Dosyası"] = rel_p
                    yerel_pdf_eslesti = True
                else:
                    mevcut_durum = str(row.get("PDF Durumu", "")).strip()
                    if not mevcut_durum.startswith("Erişime Kapalı"):
                        pdf_eksik = True

            if kunye_eksik or tr_eksik or en_eksik or pdf_eksik:
                islem_listesi.append((index, tez_no, kunye_eksik, tr_eksik, en_eksik, pdf_eksik))

        self.kurtarilacak_tez_sayisi = len(islem_listesi)
        if self.kurtarilacak_tez_sayisi == 0:
            if yerel_pdf_eslesti:
                self._excel_kaydet_ve_formatla(df, kayit_yeri, pdf_raporu_ekle=pdf_indir_aktif, pdf_klasoru=pdf_klasor_yolu)
                self.after(0, self.arayuz_sifirla, f"Analiz Bitti. Tüm veriler ve PDF dosyaları klasörde mevcut olduğu için Excel raporu güncellendi:\n{kayit_yeri}", True, 2, kayit_yeri)
            else:
                self.after(0, self.arayuz_sifirla, "Analiz Bitti. Seçtiğiniz modlara göre listede eksik veya doldurulacak bir veri bulunamadı.", True, 2)
            return

        self.after(0, self.log_yaz, f"🚀 Analiz tamamlandı. Toplam {self.kurtarilacak_tez_sayisi} tez için YÖK'e bağlanılıyor...", 2)
        self.after(0, self.ilerleme_guncelle_2)

        guncel_tarih = datetime.now().strftime("%d.%m.%Y %H:%M")

        for (index, tez_no, kunye_eksik, tr_eksik, en_eksik, pdf_eksik) in islem_listesi:
            if not self.kurtarma_devam_ediyor or self.durdur_istendi:
                break

            try:
                self.driver.get("https://tez.yok.gov.tr/UlusalTezMerkezi/tarama.jsp")
                WebDriverWait(self.driver, 15).until(EC.presence_of_element_located((By.XPATH, "//input[@type='text']")))
                time.sleep(1.5)

                arama_kutusu = None
                try:
                    arama_kutusu = self.driver.find_element(By.XPATH, "//label[contains(text(), 'Tez No')]/following-sibling::input | //input[contains(@placeholder, 'Tez No')] | //input[@name='tezNo']")
                except:
                    inputs = self.driver.find_elements(By.XPATH, "//input[@type='text']")
                    if len(inputs) > 5:
                        arama_kutusu = inputs[5]
                    elif len(inputs) >= 2:
                        arama_kutusu = inputs[-2]

                if not arama_kutusu:
                    if pdf_eksik:
                        df.at[index, "PDF Durumu"] = "İndirilemedi (Arama Kutusu Hatası)"
                        df.at[index, "PDF Dosyası"] = "Yok"
                    self.after(0, self.log_yaz, f"[x] Hata ({tez_no}): Tez No kutusu bulunamadı.", 2)
                    self.kurtarilan_tez_sayisi += 1
                    self.after(0, self.ilerleme_guncelle_2)
                    continue

                self.driver.execute_script(f"arguments[0].value = '{tez_no}';", arama_kutusu)
                time.sleep(0.5)

                try:
                    form_element = self.driver.find_element(By.ID, "detayliAramaForm")
                    self.driver.execute_script("arguments[0].submit();", form_element)
                except Exception:
                    try:
                        bul_butonlari = self.driver.find_elements(By.XPATH, "//div[@class='filter-grid']//button[normalize-space()='Bul' or normalize-space()='Ara'] | //form[@id='detayliAramaForm']//button[@type='submit' or normalize-space()='Bul']")
                        if bul_butonlari:
                            hedef_buton = bul_butonlari[-1]
                        else:
                            bul_butonlari = self.driver.find_elements(By.XPATH, "//button[normalize-space()='Bul' or normalize-space()='Ara']")
                            hedef_buton = bul_butonlari[-1] if bul_butonlari else None
                        if hedef_buton:
                            self.driver.execute_script("arguments[0].click();", hedef_buton)
                    except:
                        pass

                time.sleep(3.5)

                kartlar = self._gorunur_kartlari_getir()
                if not kartlar:
                    time.sleep(3)
                    kartlar = self._gorunur_kartlari_getir()

                if not kartlar:
                    sonuc_bulunamadi = self.driver.find_elements(By.XPATH, "//*[contains(text(), 'Sonuç bulunamadı')]")
                    if sonuc_bulunamadi:
                        if pdf_eksik:
                            df.at[index, "PDF Durumu"] = "Bulunamadı (YÖK'te Kayıt Yok)"
                            df.at[index, "PDF Dosyası"] = "Yok"
                        self.after(0, self.log_yaz, f"[-] Sonuç Yok (Sistemde Bulunamadı): {tez_no}", 2)
                    else:
                        if pdf_eksik:
                            df.at[index, "PDF Durumu"] = "İndirilemedi (Sonuç Kartı Yüklenemedi)"
                            df.at[index, "PDF Dosyası"] = "Yok"
                        self.after(0, self.log_yaz, f"[-] Bulunamadı: {tez_no}", 2)
                    self.kurtarilan_tez_sayisi += 1
                    self.after(0, self.ilerleme_guncelle_2)
                    continue

                kart = kartlar[0]
                islem_gecmisi_eklendi = False

                # Kart başlığından Tez Adı ve İngilizce Adı bilgisini oku
                tez_adi, ingilizce_adi = "", ""
                try:
                    text_group = kart.find_element(By.CSS_SELECTOR, "div.text-group")
                    basliklar = [b.strip() for b in text_group.get_attribute("textContent").strip().split('\n') if b.strip()]
                    if len(basliklar) > 0:
                        tez_adi = basliklar[0]
                    if len(basliklar) > 1:
                        ingilizce_adi = basliklar[1]
                except:
                    pass

                if "Tez Adı" in df.columns and tez_adi:
                    mevcut_ad = str(df.at[index, "Tez Adı"]).strip().lower()
                    if self.var_mod_a.get() or mevcut_ad in bos_ifadeler:
                        df.at[index, "Tez Adı"] = tez_adi
                        islem_gecmisi_eklendi = True

                if "İngilizce Adı" in df.columns and ingilizce_adi:
                    mevcut_en_ad = str(df.at[index, "İngilizce Adı"]).strip().lower()
                    if self.var_mod_a.get() or mevcut_en_ad in bos_ifadeler:
                        df.at[index, "İngilizce Adı"] = ingilizce_adi
                        islem_gecmisi_eklendi = True

                if self.var_mod_a.get() and kunye_eksik:
                    self.pane_bekle_ve_oku(kart, "Tez Künye")
                    bilgiler = kart.find_elements(By.CSS_SELECTOR, "div.sub-content[style*='display: block'] div.card-info")
                    if not bilgiler:
                        bilgiler = kart.find_elements(By.CSS_SELECTOR, "div.card-info")

                    yazar, yil, tur, dil, konu, yer, dan = "", "", "", "", "", "", ""
                    for bilgi in bilgiler:
                        metin = bilgi.get_attribute("textContent").strip()
                        if metin.startswith("Yazar:"):
                            yazar = metin.replace("Yazar:", "").strip()
                        elif metin.startswith("Yıl:"):
                            yil = metin.replace("Yıl:", "").strip()
                        elif metin.startswith("Tür:"):
                            tur = metin.replace("Tür:", "").strip()
                        elif metin.startswith("Dil:"):
                            dil = metin.replace("Dil:", "").strip()
                        elif metin.startswith("Konu:"):
                            konu = metin.replace("Konu:", "").strip()
                        elif metin.startswith("Yer Bilgisi:"):
                            yer = metin.replace("Yer Bilgisi:", "").strip()
                        elif metin.startswith("Danışman:"):
                            dan = metin.replace("Danışman:", "").strip()

                    if yazar:
                        df.at[index, "Yazar"] = yazar
                    if yil:
                        df.at[index, "Yıl"] = yil
                    if tur:
                        df.at[index, "Tür"] = tur
                    if dil:
                        df.at[index, "Dil"] = dil
                    if konu:
                        df.at[index, "Konu"] = konu
                    if dan:
                        df.at[index, "Danışman"] = dan

                    if yer:
                        parcalar = [p.strip() for p in yer.split('/')]
                        if len(parcalar) > 0:
                            df.at[index, "Üniversite"] = parcalar[0]
                        if len(parcalar) > 1:
                            df.at[index, "Enstitü"] = parcalar[1]
                        if len(parcalar) > 2:
                            df.at[index, "Anabilim Dalı"] = parcalar[2]
                        if len(parcalar) > 3:
                            df.at[index, "Bilim Dalı"] = parcalar[3]
                    islem_gecmisi_eklendi = True

                if self.var_mod_b_tr.get() and tr_eksik:
                    cekilen_tr = self.pane_bekle_ve_oku(kart, "Türkçe özet")
                    if cekilen_tr:
                        df.at[index, "Türkçe Özet"] = cekilen_tr
                        islem_gecmisi_eklendi = True

                if self.var_mod_b_en.get() and en_eksik:
                    cekilen_en = self.pane_bekle_ve_oku(kart, "İngilizce özet")
                    if cekilen_en:
                        df.at[index, "İngilizce Özet"] = cekilen_en
                        islem_gecmisi_eklendi = True

                pdf_log_notu = ""
                if pdf_indir_aktif and pdf_eksik:
                    pdf_url, pdf_not = self._karttan_pdf_bilgisi_al(kart)
                    aktif_yazar = str(df.at[index, "Yazar"]).strip() if "Yazar" in df.columns else ""
                    aktif_yil = str(df.at[index, "Yıl"]).strip() if "Yıl" in df.columns else ""
                    if pdf_url:
                        durum, dosya_adi = self._pdf_indir(pdf_url, pdf_klasor_yolu, tez_no, aktif_yazar, aktif_yil)
                        df.at[index, "PDF Durumu"] = durum
                        df.at[index, "PDF Dosyası"] = f"{pdf_klasor_adi}/{dosya_adi}" if dosya_adi else "Yok"
                    else:
                        if "Zaman Aşımı" in pdf_not or "Durduruldu" in pdf_not:
                            df.at[index, "PDF Durumu"] = f"İndirilemedi ({pdf_not})"
                        else:
                            df.at[index, "PDF Durumu"] = "Erişime Kapalı / PDF Yok"
                        df.at[index, "PDF Dosyası"] = "Yok"
                    pdf_log_notu = f" | PDF: {df.at[index, 'PDF Durumu']}"
                    islem_gecmisi_eklendi = True

                if islem_gecmisi_eklendi:
                    df.at[index, "Bot İşlem Geçmişi"] = f"*Veri onarımı yapıldı. - [{guncel_tarih}]"

                gosterilecek_baslik = tez_adi or (str(df.at[index, "Tez Adı"]).strip() if "Tez Adı" in df.columns else "")
                kisa_baslik = f" | {gosterilecek_baslik[:42]}..." if len(gosterilecek_baslik) > 42 else (f" | {gosterilecek_baslik}" if gosterilecek_baslik else "")
                self.after(0, self.log_yaz, f"[+] Tamamlandı: {tez_no}{kisa_baslik}{pdf_log_notu}", 2)

            except Exception:
                if pdf_indir_aktif and pdf_eksik:
                    df.at[index, "PDF Durumu"] = "İndirilemedi (Sistem Yanıt Vermedi)"
                    df.at[index, "PDF Dosyası"] = "Yok"
                self.after(0, self.log_yaz, f"[x] Hata ({tez_no}): Sistem yanıt vermedi.", 2)

            self.kurtarilan_tez_sayisi += 1
            self.after(0, self.ilerleme_guncelle_2)
            time.sleep(1.8)

        if self.durdur_istendi:
            self.after(0, self.log_yaz, "💾 İşlem kesildi. Çekilen veriler Excel'e yazılıyor...", 2)
        else:
            self.after(0, self.log_yaz, "💾 Tüm işlemler bitti. Yeni Excel dosyası oluşturuluyor...", 2)

        if pdf_indir_aktif:
            ozet_satiri = self._pdf_ozet_metni_uret(df)
            if ozet_satiri:
                self.after(0, self.log_yaz, ozet_satiri, 2)

        try:
            self._excel_kaydet_ve_formatla(df, kayit_yeri, pdf_raporu_ekle=pdf_indir_aktif, pdf_klasoru=pdf_klasor_yolu)
            ek_pdf_bilgi = f"\n{self._pdf_ozet_metni_uret(df)}" if pdf_indir_aktif else ""
            mesaj_basari = (
                f"İŞLEM DURDURULDU! O anki güncellenmiş dosya şuraya kaydedildi:\n{kayit_yeri}{ek_pdf_bilgi}"
                if self.durdur_istendi
                else f"BÜYÜK BAŞARI! {len(df)} kayıtlık güncel veritabanı şuraya kaydedildi:\n{kayit_yeri}{ek_pdf_bilgi}"
            )
            self.after(0, self.arayuz_sifirla, mesaj_basari, True, 2, kayit_yeri)
        except Exception:
            try:
                for col in df.columns:
                    df[col] = df[col].apply(lambda x: ILLEGAL_CHARACTERS_RE.sub('', str(x)) if pd.notnull(x) else x)
                kurtarma_yeri = kayit_yeri.replace(".xlsx", "_ACIL_KURTARMA.csv")
                df.to_csv(kurtarma_yeri, index=False, sep=";", encoding="utf-8-sig")
                self.after(0, self.arayuz_sifirla, f"Excel kaydetme hatası! Veriler CSV olarak şu konuma kurtarıldı:\n{kurtarma_yeri}", True, 2)
            except:
                self.after(0, self.arayuz_sifirla, "Kritik Hata: Veriler diske yazılamadı.", False, 2)

if __name__ == "__main__":
    app = PremiumTezBot()
    app.mainloop()




