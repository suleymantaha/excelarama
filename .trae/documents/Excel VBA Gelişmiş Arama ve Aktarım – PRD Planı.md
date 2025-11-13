## Proje Aşamaları ve PRD Yapısı
1. UserForm Arayüzü ve Erişim
- Ana giriş: `Gelişmiş Arama` düğmesi ve kısayol.
- Arama kutusu, seçenekler (metin/sayısal, eşleşme türü), durum etiketi.
- Sonuç listesi ve seçim kontrolleri: satır checkbox’ları, başlık checkbox’ları, “Tümünü Seç/Bırak”.
- Eylemler: “Ara”, “Temizle/Kapat”, “Seçilenleri Aktar”.

2. Arama Motoru (Workbook Taraması)
- Tüm görünür sayfalarda arama; büyük/küçük harf duyarsız.
- Kısmi eşleşme: `Contains`, opsiyonel `Başında/Whole Cell` ve wildcard.
- Metin ve sayısal veri desteği; formül sonuçları (`Value2`) baz alınır.
- Performans: `UsedRange.Value2` dizi okuma, `ScreenUpdating/Calculation` optimizasyonu.

3. Sonuçların Listelemesi ve Dinamik Başlıklar
- Satır bazında sonuç gösterimi (sayfa adı, hücre adresi dahil).
- Başlık katalogu: tüm eşleşmelerden başlıkların birleştirilmiş kanonik listesi.
- Başlık bazlı checkbox’lar (varsayılan hepsi seçili). “Tüm Başlıkları Seç” ana anahtar.

4. Satır Seçimi ve Sütun Bazlı Aktarım
- Satır checkbox’larıyla seçim; “Tümünü Seç/Bırak”.
- `Application.InputBox(Type:=8)` ile hedef hücre seçimi.
- Önce seçili başlıkları yatay yaz; sonra her seçili satır için yalnızca seçili başlıkların değerlerini doğru sütunlara yaz.
- Eksik başlık-değer eşleşmelerinde boş bırak.

5. Hata Yönetimi ve UX
- Boş sonuç, hedef hücre yok, satır/sütun seçilmedi uyarıları.
- Sayfa koruması, hatalı veri türleri ve beklenmeyen hatalar için anlaşılır mesajlar.

6. Ribbon/Dağıtım ve Güvenlik
- v1.1: form düğmesi ve kısayol; v1.2: Ribbon XML entegrasyonu.
- Makro güvenlik rehberi, imzalama ve kurulum talimatları.

7. Test ve Kabul Kriterleri
- Performans, doğruluk, kullanılabilirlik, hata senaryoları ve kenar durum testleri.

8. Sürümleme ve Değişiklik Yönetimi
- Versiyon geçmişi, PRD ile Excel işlev eşleştirmeleri, değişiklik log’ları.

## Teknik Spesifikasyonlar
- Veri Modeli
  - `ResultItem`: `SheetName`, `Address`, `RowIndex`, `Values (Dictionary<Header, Variant>)`.
  - `HeaderCatalog`: `Collection/List` (kanonik sırayla benzersiz başlıklar).
  - `SelectionState`: seçili satır ID’leri ve seçili başlık seti.
- Başlık Tespiti
  - Öncelik: `ListObjects` varsa tablo sütun adları; yoksa `UsedRange` ilk anlamlı satır.
  - Başlık normalizasyonu: kırpma, büyük/küçük, özel karakter.
- Arama Algoritması
  - Sayfa döngüsü: yalnız görünür sayfalar.
  - Okuma: `UsedRange.Value2` → satır/kolon içi `InStr` (vbTextCompare) veya sayısal eşleşme.
  - Bir satırda birden fazla hücre eşleşse bile satırı bir kez ekle.
- Aktarım Algoritması
  - Hedef: `Range` başlangıcı.
  - Seçili başlıkları yaz; başlık-sütun index sözlüğü oluştur.
  - Her `ResultItem` için seçili başlıkların değerlerini ilgili sütunlara yerleştir.
- UI Bileşenleri
  - Satır checkbox’ları: `MSForms.ListView` (Checkboxes=True) veya alternatif `ListBox + MultiSelect` (kabul: ticari olarak ListView önerilir).
  - Başlık checkbox’ları: dinamik `CheckBox` kontrolleri bir `Frame` içinde, kaydırma destekli.
- Performans İyileştirmeleri
  - `ScreenUpdating=False`, `Calculation=Manual`, `EnableEvents=False` blokları.
  - Dizi üzerinde tarama; string karşılaştırmada `vbTextCompare`.
  - Büyük çalışma kitaplarında sayfa bazlı erken çıkış ve sonuç sayısı limiti (opsiyonel “Daha Fazla Yükle”).

## Kullanıcı Senaryoları
- Senaryo-1: Basit metin arama ve aktarım
  - Kullanıcı “Ali” arar; 200 sonuçtan 15 satırı seçer; yalnızca `Ad, Soyad, Departman` başlıkları seçili; hedef hücre seçer ve aktarır.
- Senaryo-2: Sayısal arama ve kısmi eşleşme
  - Kullanıcı `123` arar; `Ürün Kodu` 9123/12345 eşleşir; seçili kolonlar: `Ürün Kodu, Stok, Depo`.
- Senaryo-3: Farklı sayfa şemaları
  - Farklı başlık setleri olan sayfalardan gelen sonuçlar; kanonik başlık listesi ile eksik değerler boş yazılır.
- Senaryo-4: Hata durumları
  - Hiç sonuç yok; hedef hücre seçilmedi; sütun/satır seçilmedi; sayfa korumalı.

## Kabul Kriterleri
- Doğruluk
  - `Contains` ve `Whole Cell` modları doğru çalışır; metin/sayısal ayrımı doğru.
  - Başlık eşlemesi hatasız; eksik başlıklarda boş bırakılır.
- Performans
  - 10+ sayfa ve ≥50.000 satır aramayı 15 sn içinde tamamlar (donanım koşullarına not düşülür).
- Kullanılabilirlik
  - Kullanıcı eğitim almadan temel akışları tamamlar; hatalar anlaşılır.
- Aktarım
  - Seçili başlıklar yatay; seçili satırlar dikey ve doğru sütun karşılıklarıyla yazılır.

## Zaman Çizelgesi (Tahmini)
- M1 (Gün 1–2): Arayüz iskeleti, veri modeli, başlık tespiti.
- M2 (Gün 3–4): Arama motoru (dizi tarama), sonuç listesi, seçim kontrolleri.
- M3 (Gün 5): Aktarım algoritması, hata yönetimi.
- M4 (Gün 6): Performans optimizasyonları, büyük dosya testleri.
- M5 (Gün 7): Testler ve kabul, dokümantasyon, v1.1 teslim.

## Master PRD ve İlerleme Takibi
- Genel görünüm: aşama/milestone listesi (Gantt), bağımlılıklar (UI → Arama → Listeleme → Aktarım → Test).
- İlerleme: yüzde bazında durum, son güncelleme tarihi.
- Engeller: kontrol kütüphaneleri (ListView), korumalı sayfalar, büyük `UsedRange` bellek kullanımı.
- Risk analizi ve çözüm önerileri: alternatif kontroller, sayfa bazlı sınırlar, sonuç paginasyonu.
- Sonraki adımlar: v1.2 Ribbon, gelişmiş arama modları (wildcards, çoklu kriter), rapor şablonları.
- Versiyon geçmişi: değişiklik log’ları, sorumlu kişiler.

## Dokümantasyon Standartları
- Markdown: başlık seviyeleri, tablolar, kod blokları.
- Git: `main` + `feature/*` + `release/*` branch stratejisi; korumalı `main`.
- Merge kuralları: PR inceleme, squash merge, sürüm etiketleri.
- Commit mesajları: `JIRA-XXXX: Kısa açıklama` + kapsamlı gövde.
- Standart PRD şablonu: başlık, versiyon, tarih, yazar.

## Excel ile PRD Eşleştirme
- Özellik eşlemesi: her VBA modül/işlev için PRD referans ID.
- Değişiklik log’ları: revizyon gerekçesi ve etki analizi.
- Test senaryoları: Test Case ID/sonuç raporları bağlantıları.

## Mevcut PRD Analizi ve İyileştirmeler
- Liste kutusu checkbox’ları: MSForms `ListBox` yerel checkbox desteklemez; `ListView` veya alternatif gereklidir.
- Başlık birlikteliği: farklı sayfa başlıklarını bir listede birleştirme gereksinimi eklenmeli (kanonik başlık modeli + boş değer stratejisi).
- Başlık tespiti: `ListObject` öncelikli, yoksa ilk anlamlı satır kuralı PRD’ye eklenmeli.
- Sayısal arama kuralı: metin “123” ile sayı 123 eşleşme davranışı netleştirilmeli (varsayılan: `CStr(Value)` üzerinde `Contains`).
- Performans hedefi: donanım varsayımları ve sınır koşulları PRD’ye not edilmeli; büyük dosyada paginasyon opsiyonu eklenmeli.
- Çoklu eşleşmeler: bir satırda birden çok hücre eşleşirse satır tek kez listelenir kuralı.
- Hedef yazım: “Sheet” ve “Cell” meta sütunları opsiyonel eklenebilir.
- Hata metinleri: standartlaştırılmış mesajlar PRD’ye eklenmeli.

## Riskler ve Azaltım
- Kontrol bağımlılıkları: ListView dağıtımında COM bileşeni gereksinimi; alternatif plan (MultiSelect ListBox + ayrı seçim). 
- Büyük veri: bellek ve hız; sayfa bazlı sınır, paginasyon, sonuç limiti.
- Şema tutarsızlığı: başlık uyuşmazlığı; kanonik model ve boş değer yazımı.
- Makro güvenliği: imzalama ve kullanıcı eğitim materyali.

## Sonraki Adımlar
- PRD v1.1 güncellemelerini hazırlama (başlık tespiti, kanonik başlık modeli, seçim kontrolü feasibility notları, sayısal arama kuralı, performans notları).
- Master PRD iskeletini oluşturma (Gantt, bağımlılıklar, ilerleme alanları, riskler).
- Test planı ve kabul kriterlerini dokümana ekleme.
- Uygulama taslağını (modül/forma isimlendirmeleri, veri yapıları) PRD Teknik Spesifikasyon bölümüne ekleme.