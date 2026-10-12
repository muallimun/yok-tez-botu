# 🎓 YÖK Tez Botu Premium (Web Scraping & Academic Reading Suite)

YÖK Ulusal Tez Merkezi'ndeki açık erişimli akademik tez künyelerini otomatik olarak tarayan, onaran, Zotero/Mendeley uyumlu `.bib` formatına dönüştüren ve "Akademik Okuma Odası" ile araştırmalarınıza konfor katan profesyonel bir Python otomasyon aracıdır.

Bu araç, literatür taraması aşamasında olan yüksek lisans ve doktora öğrencileri ile akademisyenlerin manuel veri toplama ve düzenleme yükünü ortadan kaldırmak için geliştirilmiştir.

## ✨ Öne Çıkan Özellikler (v4.6)
* **Kapsamlı Veri Çekimi:** Tez No, Tez Adı, İngilizce Adı, Yazar, Yıl, Tür, Dil, Konu, Üniversite, Enstitü, Anabilim Dalı, Bilim Dalı ve Danışman bilgileri.
* **Akademik Okuma Odası:** Yüklediğiniz veritabanı dosyalarını şık bir e-posta istemcisi düzeninde inceleme, satır aralarında hızlı navigasyon (▲/▼) ve tek tıkla künye kopyalama.
* **Gelişmiş Filtreleme ve Canlı Arama:** Türkçe karakter uyumlu (`I, i, ş, ğ, ö, ü`) akıllı arama motoru ve "Ara" butonu/Enter tetiklemeli optimize edilmiş filtreleme altyapısı.
* **Zotero & Mendeley Entegrasyonu:** İşaretlenen tezleri doğrudan BibTeX (`.bib`) formatına dönüştürme.
* **Premium Excel Raporlama:** Başlıkların renklendirildiği, hücre genişliklerinin optimize edildiği ve matris/geçmiş denetim izi barındıran profesyonel Excel çıktıları ve otomatik dosya açma onayı.
* **Modern Arayüz:** CustomTkinter ile tasarlanmış koyu tema (dark mode) arayüz, akıllı kaydırma çubuğu sıfırlama ve her bileşende aktif ToolTip (İpucu Baloncuğu) desteği.

## 🛠️ Kullanılan Teknolojiler
* **Python 3.x**
* **Arayüz (GUI):** CustomTkinter[cite: 8]
* **Web Otomasyonu:** Selenium WebDriver (Chrome Debugging Port)[cite: 8]
* **Veri İşleme & Raporlama:** Pandas, Regex (`re`), Openpyxl[cite: 8]
* **Görsel İşleme:** Pillow[cite: 8]

## 🚀 Kurulum ve Çalıştırma

Geliştirici ortamında çalıştırmak için:
1. Depoyu klonlayın: `git clone https://github.com/muallimun/yok-tez-botu.git`
2. Gerekli kütüphaneleri yükleyin: `pip install -r requirements.txt`[cite: 7]
3. Chrome tarayıcınızı hata ayıklama moduyla (debugging port) başlatın.
4. Uygulamayı çalıştırın: `python yok_tez_bot.py`

*Not: Son kullanıcılar için paketlenmiş `.exe` kurulum dosyası [muallimun.net](https://www.muallimun.com) üzerinden edinilebilir.*[cite: 7]

## ⚖️ Yasal Uyarı ve Sorumluluk Reddi
Bu yazılım, araştırmacılara kolaylık sağlamak amacıyla geliştirilmiş **ücretsiz ve açık kaynaklı** bir otomasyon aracıdır[cite: 7]. 
Programın kullanımından, YÖK sunucularında oluşturulan anlık trafikten ve çekilen verilerin (KVKK ve Telif Hakları kapsamında) saklanmasından tamamen son kullanıcı sorumludur[cite: 7].

---
**Geliştirici & Yayıncı:** muallimun.net[cite: 7]