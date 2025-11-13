# PRD: Sonuçların Listelemesi ve Dinamik Başlıklar

**Proje Kodu:** EXL-SRCH-001 • **Aşama:** Results • **Versiyon:** 1.1 • **Tarih:** 12.11.2025 • **Durum:** Nihai

## 1. Fonksiyonel Gereksinimler
- FR-3.1–3.3: Çok sütunlu liste; satırın tamamı; sayfa ve hücre bilgisi sütunları.
- FR-3.4: Dinamik başlıklar (kanonik başlık listesi).
- FR-3.5: “Toplam X sonuç” mesajı.
- FR-3.6–3.7: Başlık checkbox’ları ve “Tüm Başlıkları Seç”.

## 2. Teknik Spesifikasyonlar
- `HeaderCatalog`: benzersiz başlıkların birleşimi, sıralı.
- Kanonik eşleme: her `ResultItem.Values` sözlüğü başlık adına göre okunur; eksik değerler boş.
- UI bağlama: ListView sütunları + meta sütunlar (`Sheet`, `Cell`). Başlık paneli dinamik.
- Büyük sonuç setlerinde opsiyonel paginasyon.

## 3. Kullanıcı Senaryoları
- Farklı sayfa şemalarının birleşik görünümü; başlık seçimi.

## 4. Kabul Kriterleri
- Başlıkların doğru üretimi ve seçimleri aktarımda doğru yansır.

## 5. Zaman Çizelgesi
| İş | Süre |
|---|---|
| Başlık katalogu ve eşleme | 0.5 gün |
| UI bağlama ve sayfalama | 0.5 gün |

