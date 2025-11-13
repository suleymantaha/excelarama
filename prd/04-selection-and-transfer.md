# PRD: Satır Seçimi ve Sütun Bazlı Aktarım

**Proje Kodu:** EXL-SRCH-001 • **Aşama:** Transfer • **Versiyon:** 1.1 • **Tarih:** 12.11.2025 • **Durum:** Nihai

## 1. Fonksiyonel Gereksinimler
- FR-4.1–4.3: Satır seçim checkbox’ları ve toplu seçim; “Seçilenleri Aktar”.
- FR-4.4: Hedef başlangıç hücresi seçimi (InputBox Type 8).
- FR-4.5: Aktarım sırası: önce seçili başlıklar yatay; sonra her seçili satır için yalnızca seçili başlıkların değerleri ilgili sütuna.
- FR-4.6: Başarı mesajı.

## 2. Teknik Spesifikasyonlar
- Hedef aralık: `Range` başlangıcı; `Header → ColumnIndex` haritalaması.
- Yazım: meta başlıklar opsiyonel (`Sheet`, `Cell`); eksik değerlerde boş yazılır.
- Performans: toplu yazım (`Value2` blokları), olaylar kapalı.

## 3. Kullanıcı Senaryoları
- Başlık ve satır seçimi sonrası aktarım; eksik başlıkların boş kalması.

## 4. Kabul Kriterleri
- Sütun-satır eşleşmesi hatasız; doğru sırada yazım.

## 5. Zaman Çizelgesi
| İş | Süre |
|---|---|
| Hedef seçimi ve haritalama | 0.5 gün |
| Yazım ve mesajlar | 0.5 gün |

