# 🎓 YÖK Tez Botu Premium (Web Scraping, PDF Archiving & Academic Reading Suite)

YÖK Ulusal Tez Merkezi'ndeki açık erişimli akademik tez künyelerini otomatik olarak tarayan, açık erişimli tam metin PDF dosyalarını arşivleyen, eksik Excel listelerini onaran, Zotero/Mendeley uyumlu `.bib` formatına dönüştüren ve "Akademik Okuma Odası" ile araştırmalarınıza konfor katan profesyonel bir Python otomasyon aracıdır.

Bu araç, literatür taraması aşamasında olan yüksek lisans ve doktora öğrencileri ile akademisyenlerin manuel veri toplama, PDF indirme ve kaynakça düzenleme yükünü ortadan kaldırmak için geliştirilmiştir.

## ✨ Öne Çıkan Özellikler (v4.8)
* **Kapsamlı Veri Çekimi:** Tez No, Tez Adı, İngilizce Adı, Yazar, Yıl, Tür, Dil, Konu, Üniversite, Enstitü, Anabilim Dalı, Bilim Dalı ve Danışman bilgileri ile isteğe bağlı Türkçe/İngilizce özetler.
* **İsteğe Bağlı Açık Erişimli PDF İndirme & Arşivleme:** Hem Genel Tarama hem de Veri Kurtarma sekmelerinde açık erişimli tezlerin PDF dosyalarını Chrome oturum çerezleriyle doğrudan `<ExcelAdı>_PDF` klasörüne (`TezNo_Yazar_Yil.pdf` düzeninde) indirir; klasörde zaten mevcut olan sağlam PDF'leri atlar.
* **Excel'de İki Sayfalı PDF Raporlama:** Ana `Veriler` sayfasına renkli `PDF Durumu` ve tıklanabilir yerel dosya bağlantısı içeren `PDF Dosyası` sütunlarını ekler; ikinci sayfa olarak oluşturulan `PDF Raporu` sekmesinde genel istatistikleri ve bulunamayan/erişime kapalı/indirilemeyen tezlerin tam listesini sunar.
* **Tekli ve Toplu Tez No ile Doğrudan Veri Çekme:** Excel dosyası hazırlamadan doğrudan arayüz üzerinden tek tek, virgülle ayrılmış veya toplu yapıştırılmış yüzlerce Tez No için künye, özet ve PDF verilerini sıfırdan çeker.
* **Veri Kurtarma & Zenginleştirme (Mod A & Mod B):** Sadece Tez No içeren veya künyesi (Tez Adı, İngilizce Adı, Yazar, Danışman vb.) eksik kalmış eski Excel listelerini YÖK'ten nokta atışı tamamlar; eksik TR/EN özetleri ve Literatür Matrisi şablonunu ekler.
* **Akademik Okuma Odası & Zotero Entegrasyonu:** Yüklenen veritabanı dosyalarını e-posta istemcisi düzeninde inceleme, `▲/▼` hızlı navigasyon, tek tıkla künye kopyalama, yerel PDF mevcutsa doğrudan **`📄 PDF`** butonuyla açma ve seçili tezleri BibTeX (`.bib`) veya Premium Alt-Excel olarak dışa aktarma.
* **Gelişmiş Filtreleme & Mini Bibliyometrik Rapor:** Türkçe karakter uyumlu (`I, i, ş, ğ, ö, ü`) akıllı arama motoru, üniversite bazlı filtreleme ve tür/üniversite/yıl/PDF istatistiklerini özetleyen analiz raporu.
* **Modern Arayüz:** CustomTkinter ile tasarlanmış koyu tema arayüz, otomatik sürüm güncelleme kontrolü ve her bileşende aktif ToolTip (ipucu baloncuğu) desteği.

## 🛠️ Kullanılan Teknolojiler
* **Python 3.x**
* **Arayüz (GUI):** CustomTkinter
* **Web Otomasyonu:** Selenium WebDriver (Chrome Debugging Port `9222`)
* **Veri İşleme & Raporlama:** Pandas, Regex (`re`), Openpyxl
* **Görsel İşleme:** Pillow

## 🚀 Kurulum ve Çalıştırma

Geliştirici ortamında çalıştırmak için:
1. Depoyu klonlayın: `git clone https://github.com/muallimun/yok-tez-botu.git`
2. Gerekli kütüphaneleri yükleyin: `pip install -r requirements.txt`
3. Uygulamayı çalıştırın: `python yok_tez_bot.py`
4. Sol paneldeki **1. Chrome'u Başlat (Zorunlu)** butonuyla hata ayıklama portlu tarayıcıyı açarak tarama veya Tez No sorgulama işlemini başlatın.

*Not: Windows PC için kurulum gerektiren (`Setup`) ve taşınabilir (`Portable`) sürümler [GitHub Releases](https://github.com/muallimun/yok-tez-botu/releases/latest) ve [muallimun.com/tez_yok_bot](https://www.muallimun.com/tez_yok_bot/) üzerinden ücretsiz olarak indirilebilir.*

## ⚖️ Yasal Uyarı ve Sorumluluk Reddi
Bu yazılım, araştırmacılara kolaylık sağlamak amacıyla geliştirilmiş **ücretsiz ve açık kaynaklı** bir otomasyon aracıdır.
Programın kullanımından, YÖK sunucularında oluşturulan anlık trafikten ve çekilen verilerin/dosyaların (KVKK ve Telif Hakları kapsamında) saklanmasından tamamen son kullanıcı sorumludur.

---
**Geliştirici & Yayıncı:** [muallimun.net](https://www.muallimun.net)
