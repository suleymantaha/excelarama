# PRD: Arama Motoru (Workbook Taraması)

**Proje Kodu:** EXL-SRCH-001 • **Aşama:** Search • **Versiyon:** 1.1 • **Tarih:** 12.11.2025 • **Durum:** Nihai

## 1. Fonksiyonel Gereksinimler
- FR-2.1: Tüm görünür sayfalar (VeryHidden dahil değil) taranır.
- FR-2.2: Case-insensitive arama.
- FR-2.3: Kısmi eşleşme (`Contains`), opsiyonel modlar: `Başında`, `Whole Cell`, wildcard (`*`, `?`).
- FR-2.4: Metin ve sayısal veri. Formül sonuçları (`Value2`).
- Bir satırda birden çok hücre eşleşse dahi tek satır sonucu üretilir.

## 2. Teknik Spesifikasyonlar
- Başlık tespiti: Önce `ListObjects` sütun adları; yoksa `UsedRange` ilk anlamlı satır.
- Okuma: `UsedRange.Value2` → Variant dizi; dizi üzerinde `InStr` (vbTextCompare) ve sayısal karşılaştırma.
- Eşleşme kaydı: `ResultItem` oluşturma ve `HeaderCatalog` güncelleme.
- Performans: `ScreenUpdating=False`, `Calculation=Manual`, `EnableEvents=False`, dizi tarama, erken çıkış.

## 3. Kullanıcı Senaryoları
- Metin arama (“Ali”), sayısal arama (123), wildcard (“ALI*”).

## 4. Kabul Kriterleri
- Doğru eşleşme modları; metin/sayısal uyumluluğu.
- 50.000+ satırda ≤15 sn hedefi (donanım dipnotu).

## 5. Zaman Çizelgesi
| İş | Süre |
|---|---|
| Başlık tespit katmanı | 0.5 gün |
| Dizi tarama ve modlar | 1 gün |
| Performans optimizasyonu | 0.5 gün |

