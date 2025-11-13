# PRD: Test Planı ve Kabul Kriterleri

**Proje Kodu:** EXL-SRCH-001 • **Aşama:** QA • **Versiyon:** 1.1 • **Tarih:** 12.11.2025 • **Durum:** Nihai

## 1. Test Kapsamı
- Doğruluk: metin/sayısal, modlar, başlık eşlemesi, tek satır sonuç.
- Performans: ≥50.000 satırda ≤15 sn.
- Kullanılabilirlik: akış tamamlama, hata mesajları.
- Aktarım: başlık yatay, satır değerleri doğru sütunlara.

## 2. Test Senaryoları (Örnek)
- TC-001: Basit metin arama ve aktarım.
- TC-002: Sayısal kısmi eşleşme.
- TC-003: Farklı sayfa şemaları ile aktarım.
- TC-004: Hedef hücre seçilmedi.
- TC-005: Sütun/satır seçilmedi hatası.
- TC-006: Korumalı sayfa.

## 3. Kabul Kriterleri
- Tüm kritik TC’ler PASS; performans hedefi sağlanır.

## 4. Zaman Çizelgesi
| İş | Süre |
|---|---|
| Test vakaları yazımı | 0.5 gün |
| Çalıştırma ve raporlama | 0.5 gün |

