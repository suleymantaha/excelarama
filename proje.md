Elbette, işte projenin tüm gereksinimlerini içeren, istenen son güncellemenin entegre edildiği, temiz ve nihai Ürün Gereksinim Dokümanı (PRD).

---

### **Ürün Gereksinim Dokümanı (PRD): Gelişmiş Excel VBA Arama ve Veri Aktarım Aracı**

**Proje Kodu:** EXL-SRCH-001
**Versiyon:** 1.1
**Tarih:** 12.11.2025
**Hazırlayan:** (Adınız/Departmanınız)
**Durum:** Nihai

---

**Değişiklik Geçmişi**
*   **v1.1 (12.11.2025):** Fonksiyonel gereksinimlere, bulunan sonuçlardan sadece seçilen sütunların (başlıklara göre) hedefe aktarılması özelliği eklendi. İlgili bölümler güncellendi.
*   **v1.0 (12.11.2025):** İlk doküman oluşturuldu.

---

### **1. Giriş ve Proje Özeti**

**1.1. Problem Tanımı**
Microsoft Excel'de büyük ve çok sayfalı çalışma kitapları ile çalışan kullanıcılar, standart `CTRL+F` (Bul) fonksiyonunun yetersizlikleriyle sıkça karşılaşmaktadır. Standart arama, sonuçları listeleyemez, bulunan satırların tamamını organize bir şekilde sunamaz ve seçilen verileri toplu olarak başka bir konuma aktarma yeteneğine sahip değildir. Bu durum, veri bulma, analiz etme ve raporlama süreçlerinde ciddi zaman kaybına ve manuel hata yapma riskine yol açmaktadır.

**1.2. Çözüm Vizyonu**
Bu proje, Excel'e entegre edilecek, VBA tabanlı bir "Gelişmiş Arama ve Veri Aktarım Aracı" geliştirmeyi amaçlamaktadır. Bu araç, kullanıcıların tüm çalışma kitabı genelinde hem metinsel hem de sayısal verileri anında aramasına, bulunan sonuçları anlamlı bir arayüzde (dinamik başlıklarla birlikte) görüntülemesine ve bu sonuçlardan **hem istedikleri satırları hem de istedikleri sütunları seçerek** verileri tek bir tıklama ile istedikleri bir hedefe kolayca aktarmasına olanak tanıyacaktır. Bu araç, veri yoğun çalışan personelin verimliliğini ve raporlama esnekliğini dramatik bir şekilde artıracaktır.

**1.3. Projenin Kapsamı**
Proje, bir Excel VBA UserForm (Kullanıcı Formu) arayüzünün tasarlanmasını, geliştirilmesini ve mevcut bir Excel çalışma kitabına entegre edilmesini kapsar. Geliştirme, arama mantığı, sonuç listeleme, dinamik başlık oluşturma, satır ve sütun seçimi ile veriyi hedef hücreye yazdırma fonksiyonlarını içerecektir.

---

### **2. Hedefler ve Başarı Metrikleri**

**2.1. Proje Hedefleri**
*   **Hız ve Verimlilik:** Tüm çalışma kitabındaki arama süresini standart yöntemlere göre en az %70 oranında azaltmak.
*   **Kullanıcı Deneyimi:** Karmaşık olmayan, sezgisel ve kullanıcı dostu bir arayüz sunarak kullanıcıların aracı hiçbir eğitim almadan kullanabilmesini sağlamak.
*   **Hata Azaltma:** Manuel veri kopyalama-yapıştırma işlemlerini ortadan kaldırarak insan kaynaklı hata oranını sıfıra indirmek.
*   **Esneklik:** Hem metinsel (kısmi eşleşme) hem de sayısal verileri arayabilme ve **çıktı olarak hangi sütunların aktarılacağını seçebilme** yeteneği sunmak.

**2.2. Başarı Metrikleri**
*   **Görev Tamamlama Süresi:** Bir kullanıcının belirli 5 farklı veriyi arayıp, bulup, sadece istediği 3 sütunu seçerek yeni bir sayfaya aktarma süresinin ölçülmesi.
*   **Kullanıcı Memnuniyeti Anketi:** Proje tesliminden sonra kullanıcılardan alınacak geri bildirimlerde 5 üzerinden en az 4.5 puan ortalaması hedeflenmesi.
*   **Kabul Oranı:** Hedeflenen kullanıcı grubunun en az %90'ının aracı aktif olarak kullanmaya başlaması.

---

### **3. Hedef Kitle (Kullanıcı Profilleri)**

*   **Veri Analistleri:** Günlük olarak büyük veri setlerini analiz eden, raporlar için belirli verileri ayıklaması gereken profesyoneller.
*   **Muhasebe ve Finans Uzmanları:** Faturalar, hesap özetleri ve finansal tablolarda belirli kayıtları hızla bulması ve özel raporlar oluşturması gereken çalışanlar.
*   **İnsan Kaynakları Uzmanları:** Personel listelerinden belirli çalışanları bulup sadece isim, soyisim ve departman gibi belirli bilgileri dışa aktarması gereken profesyoneller.
*   **Stok ve Lojistik Yöneticileri:** Binlerce satırlık envanter listelerinde belirli ürünleri bulup sadece ürün kodu, stok miktarı ve depo konumu gibi bilgileri çekmek isteyen kişiler.

---

### **4. Fonksiyonel Gereksinimler (Ne Yapacak?)**

**FR-1: Arama Arayüzü**
*   **FR-1.1:** Kullanıcının arama işlemini başlatabileceği bir ana kontrol düğmesi (örn: "Gelişmiş Arama") Excel şeridinde (Ribbon) veya bir kısayol tuşu ile erişilebilir olmalıdır.
*   **FR-1.2:** Bu düğmeye tıklandığında, üzerinde arama kutusu ve diğer kontrollerin yer aldığı bir Kullanıcı Formu (UserForm) açılmalıdır.
*   **FR-1.3:** Form üzerinde "Aranacak Değer" girilebilecek bir metin kutusu (TextBox) bulunmalıdır.
*   **FR-1.4:** "Ara" ve "Temizle/Kapat" butonları bulunmalıdır.

**FR-2: Arama Motoru ve Mantığı**
*   **FR-2.1:** Arama işlemi, aktif olan Excel çalışma kitabındaki **tüm sayfaları** (gizli olmayan) kapsamalıdır.
*   **FR-2.2:** Arama, büyük/küçük harfe duyarsız (case-insensitive) olmalıdır.
*   **FR-2.3:** Arama, kısmi eşleşmeyi desteklemelidir. Metin kutusuna girilen değerin, hücre içeriğinin herhangi bir yerinde geçmesi yeterlidir (Contains).
*   **FR-2.4:** Arama, hem metinsel (String) hem de sayısal (Numeric) veriler üzerinde çalışabilmelidir.

**FR-3: Sonuçların Görüntülenmesi ve Sütun Seçimi**
*   **FR-3.1:** Arama sonuçları, Kullanıcı Formu üzerindeki çok sütunlu bir liste kutusunda (ListBox) gösterilmelidir.
*   **FR-3.2:** Bir eşleşme bulunduğunda, o hücrenin bulunduğu **satırın tamamı** liste kutusuna eklenmelidir.
*   **FR-3.3:** Bulunan sonucun hangi sayfada ve hangi hücrede olduğu bilgisi de ayrı bir sütunda gösterilmelidir.
*   **FR-3.4:** Arama sonuçları listesinin üzerinde, bulunan verinin ait olduğu sütun başlıkları **dinamik olarak** oluşturulmalıdır.
*   **FR-3.5:** Arama tamamlandığında form üzerinde "Toplam X adet sonuç bulundu." gibi bir bilgilendirme metni gösterilmelidir.
*   **FR-3.6:** Liste kutusunun üzerinde dinamik olarak oluşturulan her bir başlığın yanında, o sütunu aktarıma dahil etmek için bir **onay kutusu (Checkbox)** bulunmalıdır. Başlangıçta tüm başlıklar seçili olarak gelmelidir.
*   **FR-3.7:** Tüm başlıkları (sütunları) tek seferde seçmek veya seçimi kaldırmak için genel bir "Tüm Başlıkları Seç" onay kutusu bulunmalıdır.

**FR-4: Sonuç Satırlarının Seçimi ve Sütun Bazlı Aktarım**
*   **FR-4.1:** Liste kutusundaki her bir sonuç satırının başında, kullanıcının o satırı seçmesini sağlayan bir onay kutusu (Checkbox) bulunmalıdır.
*   **FR-4.2:** Tüm sonuçları tek seferde seçmek/seçimi kaldırmak için bir "Tümünü Seç/Bırak" butonu veya onay kutusu olmalıdır.
*   **FR-4.3:** Form üzerinde "Seçilenleri Aktar" isimli bir buton bulunmalıdır.
*   **FR-4.4:** Bu butona basıldığında, program kullanıcıdan verilerin aktarılacağı başlangıç hücresini seçmesini istemelidir.
*   **FR-4.5:** Hedef hücre seçildikten sonra, aşağıdaki mantıkla veri aktarımı yapılmalıdır:
    1.  Öncelikle, FR-3.6'da kullanıcının seçmiş olduğu **sütun başlıkları**, hedef hücreden başlayarak yatay olarak yazdırılmalıdır.
    2.  Ardından, FR-4.1'de onay kutusu ile seçilmiş olan her bir satır için, **sadece seçili olan başlıklara denk gelen hücrelerdeki veriler** alınmalı ve ilgili başlığın altına, doğru sırada yazdırılmalıdır.
*   **FR-4.6:** Aktarım işlemi tamamlandığında "Veriler başarıyla aktarıldı." gibi bir onay mesajı gösterilmelidir.

---

### **5. Fonksiyonel Olmayan Gereksinimler (Nasıl Çalışacak?)**

*   **Performans:** 10'dan fazla sayfaya ve toplam 50.000'den fazla satıra sahip bir çalışma kitabında yapılan arama işleminin 15 saniye içinde sonuç vermesi hedeflenmektedir.
*   **Kullanılabilirlik:** Arayüz, temel Excel bilgisine sahip bir kullanıcı tarafından kolayca anlaşılır ve kullanılabilir olmalıdır. Tüm butonlar ve alanlar net bir şekilde etiketlenmelidir.
*   **Güvenilirlik ve Hata Yönetimi:**
    *   Arama sonucunda hiçbir veri bulunamazsa, "Aranan kritere uygun sonuç bulunamadı." mesajı gösterilmelidir.
    *   Kullanıcı, hedef hücre seçmeden aktarma yapmaya çalışırsa, "Lütfen verilerin aktarılacağı bir başlangıç hücresi seçin." şeklinde uyarılmalıdır.
    *   Kullanıcı, aktarım için hiçbir satır seçmemişse, "Lütfen aktarmak için en az bir sonuç satırı seçin." şeklinde uyarılmalıdır.
    *   Kullanıcı, aktarım için hiçbir sütun başlığı seçmemişse, "Lütfen aktarmak için en az bir sütun başlığı seçin." şeklinde uyarılmalıdır.
    *   Beklenmedik bir hata oluşması durumunda (örn: sayfa koruması), kullanıcıya anlaşılır bir hata mesajı gösterilmelidir.
*   **Uyumluluk:** Araç, Microsoft Excel 2016 ve üzeri tüm versiyonlarda (hem 32-bit hem 64-bit) sorunsuz çalışmalıdır.

---

### **6. Kapsam Dışı Bırakılanlar (Versiyon 1.1 için)**

*   Arama kriterlerinin kaydedilmesi ve tekrar kullanılması.
*   Birden fazla çalışma kitabında aynı anda arama yapma.
*   Regex (Regular Expression) gibi gelişmiş arama desenlerinin desteklenmesi.
*   Sonuçların arayüzde filtrelenmesi veya sıralanması.
*   Gizli sayfalarda arama yapma.

---

### **7. Gelecekteki Geliştirmeler (Versiyon 2.0 ve Sonrası İçin Fikirler)**

*   Aramayı sadece belirli sütunlarla kısıtlama seçeneği.
*   Sonuçları yeni bir Excel sayfasına otomatik olarak rapor formatında aktarma.
*   Tarih aralıklarına göre veya birden fazla kritere göre arama yapabilme.
*   Arama sonuçlarını yazdırma veya PDF olarak kaydetme fonksiyonu.