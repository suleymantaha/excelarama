# PRD: UserForm Arayüzü ve Erişim

**Proje Kodu:** EXL-SRCH-001 • **Aşama:** UI • **Versiyon:** 1.1 • **Tarih:** 12.11.2025 • **Durum:** Nihai

## 1. Fonksiyonel Gereksinimler
- FR-1.1: Excel içinden erişim (düğme ve kısayol). v1.1: Form başlatan makro düğmesi ve klavye kısayolu; v1.2: Ribbon XML.
- FR-1.2–1.4: UserForm açılışı, arama kutusu, Ara ve Temizle/Kapat butonları.
- Sonuç listesi alanı: çok sütunlu gösterim, satır başında seçim göstergesi.
- Başlık seçim paneli: dinamik başlık checkbox’ları ve “Tüm Başlıkları Seç”.
- Satır seçimi: satır checkbox’ları ve “Tümünü Seç/Bırak”.
- Aktarım tetikleyicisi: “Seçilenleri Aktar”.

## 2. Teknik Spesifikasyonlar
- Form: `frmSearch` (MSForms). Boyutlandırma ve responsive yerleşim (Frame’ler).
- Satır seçim kontrolü: önerilen `MSForms.ListView` (`Checkboxes=True`, `View=lvwReport`). Alternatif: `ListBox MultiSelect` + ayrı seçim sütunu simülasyonu.
- Başlık seçim paneli: `Frame` içinde dinamik `CheckBox` kontrolleri, dikey kaydırma.
- Durum etiketi: arama süreci ve sonuç sayısı gösterimi.
- Erişim: `Sub ShowSearchForm()` makrosu; kısayol ataması.

## 3. Kullanıcı Senaryoları
- Arayüzden arama başlatma, sonuçlara göz atma, başlık ve satır seçimi, aktarım başlatma.

## 4. Kabul Kriterleri
- Form sorunsuz açılır, kontroller düzgün hizalanır ve erişilebilir.
- Başlık ve satır seçimleri tutarlı ve geri bildirimi net.

## 5. Zaman Çizelgesi
| İş | Süre |
|---|---|
| Form iskeleti ve yerleşim | 0.5 gün |
| Dinamik başlık paneli | 0.5 gün |
| Satır seçim ListView entegrasyonu | 0.5 gün |
| Erişim makrosu ve kısayol | 0.5 gün |

