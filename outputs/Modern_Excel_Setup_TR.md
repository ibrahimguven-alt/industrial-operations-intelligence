# Industrial Operations Intelligence — güncel masaüstü Excel

## Güncelleme kapsamı

Mevcut `.xlsx` dosyası baştan oluşturulmadı. Aynı 11 sayfa, gerçek veri, tahmin ayrımları ve 30 ürünlük matematiksel model korundu. Önceki dosya zaten güncel Excel fonksiyonlarını içeriyordu; Excel 2010'a özgü bir dosya değildi.

Bu sürümde dashboard'daki Top 5 listesi tarih, ABC-XYZ ve ürün seçimine göre yeniden sıralanır. Yalnızca pozitif net satışa sahip stok ürünleri listelenir; finansal toplamlar ise iadeleri ve hizmet kalemlerini korur. Liste `FILTER` ve `SORT` formülleriyle çalışır. Bütün ürünlerde veya dar bir filtrede beşten az uygun ürün varsa kalan satırlar boş görünür.

Yeni operasyon göstergeleri:

- **Unit fill rate:** iki dönemde karşılanan adet / toplam talep. Siparişlerin eksiksiz karşılanma oranı veya olasılıksal hizmet seviyesi değildir.
- **Budget used:** aktif modelin satın alma maliyeti / bütçe.
- **Capacity used:** teslimat anlarındaki en yüksek stok hacmi / depo kapasitesi.
- **Saving:** varsayımlar kayıtlı çözümle eşleşiyor ve kararlar uygulanabilir ise gösterilir. Aksi durumda `Re-solve` yazar. Yeni varsayımlarda adil bir tasarruf hesabı için başlangıç politikasını da yeniden hesaplamak gerekir.

Son iki gösterge ve stok maliyetleri simülasyondur. Dosyanın güncellemesi güncel ticari veri sağlamaz: kaynak dönem 2010–2011, para birimi GBP'dir.

## 1. Dosyayı aç ve temel kontrolü yap

1. ZIP paketini indirip tamamını bir klasöre çıkar. Excel dosyasını ZIP içinden açma.
2. `outputs/Industrial_Operations_Intelligence.xlsx` dosyasını masaüstü Excel ile aç.
3. Düzenleme engellenmişse, dosyanın bu projeye ait olduğunu kontrol ederek **Düzenlemeyi Etkinleştir** seçeneğini kullan.
4. **Formüller → Hesaplama Seçenekleri → Otomatik** seç. `Ctrl+Alt+F9` ile tam hesaplama yaptır.
5. `09_EXECUTIVE_DASHBOARD` sayfasına geç. Varsayılan net satış **£9.748.131,07**, sipariş sayısı **19.960** olmalı. Excel bölge ayarına göre ayırıcılar farklı görünebilir.
6. B5 ve E5 hücrelerini 2 yap: yalnızca Ocak 2011 seçilir ve Top 5 sıralaması değişir. H5 ile sınıf, K5 ile ürün seç. Başlangıç ayını bitiş ayından büyük yapma.
7. `08_SCENARIOS!B4` hücresinde 1, 2 ve 3 değerlerini dene. Orijinal koşullardaki maliyet azalması sırasıyla yaklaşık **%12,43**, **%6,74**, **%2,75** olmalı.
8. `06_INVENTORY!B5` değerini geçici olarak %60 yap. Dashboard tasarruf kartında `Re-solve` görünmeli. Sonra %55'e geri döndür.
9. Kaydet, kapat ve yeniden aç. Onarım uyarısı, `#AD?`, `#TAŞMA!`, `#DEĞER!` veya bozuk grafik varsa hatanın ekran görüntüsünü ve **Dosya → Hesap → Excel Hakkında** bölümündeki sürümü paylaş.

Bu oturumda masaüstü Excel çalıştırılmadı. Aşağıdaki yerel entegrasyonlar yapılmış veya doğrulanmış sayılmaz.

## 2. Power Query ile gerçek sorguları oluştur

Tam veri dosyasının paketten çıkarıldığı konumu bul: `data/Online Retail.xlsx`. Bu kaynak dosyasını değiştirme. Örnek hedef klasör `C:\IOI\data\Online Retail.xlsx` olabilir; gerçek konumunu sorguya yazmalısın.

1. **Veri → Veri Al → Diğer Kaynaklardan → Boş Sorgu** aç. Menü adı sürüme göre biraz değişebilir.
2. **Gelişmiş Düzenleyici** içinde `outputs/PowerQuery_Clean.m` dosyasının tamamını yapıştır.
3. `SourcePath` satırını bilgisayarındaki kaynak dosyanın gerçek konumuna göre değiştir. Sorgunun adını **CleanBundle** yap.
4. CleanBundle bir kayıt döndürür: `Audit`, `Accepted`, `DimProduct`. Bu sorguyu yalnızca bağlantı olarak tut.
5. Ayrı boş sorgular oluştur ve gelişmiş düzenleyicilerine sırasıyla aşağıdaki kodları ekle:

```powerquery
let Source = CleanBundle[Accepted] in Source
```

Sorgu adı **FactTransactions** olsun. Diğer iki sorgunun kaynakları `CleanBundle[Audit]` ve `CleanBundle[DimProduct]`, adları **AuditTransactions** ve **DimProduct** olsun.

6. FactTransactions ve DimProduct için **Kapat ve Yükle → Kapat ve Yükle... → Yalnızca Bağlantı Oluştur** ve **Bu verileri Veri Modeline ekle** seç. AuditTransactions'ı bağlantı olarak tut; bütün denetim satırlarını sayfaya kopyalama.
7. Kaynak aralığını kapsayan tarih boyutunu aşağıdaki sorguyla oluştur. Adı **DimDate**, yükleme şekli bağlantı + veri modeli olsun:

```powerquery
let
  Dates = List.Dates(#date(2010,12,1),374,#duration(1,0,0,0)),
  T = Table.FromList(Dates,Splitter.SplitByNothing(),{"Date"}),
  Typed = Table.TransformColumnTypes(T,{{"Date",type date}}),
  Month = Table.AddColumn(Typed,"MonthStart",each Date.StartOfMonth([Date]),type date)
in Month
```

Sorgu yenilemesi mevcut Python'dan üretilmiş tahmin ve optimizasyon sonuçlarını otomatik güncellemez. Yeni veriyle tam analiz yenilemesi için `src/analyze.py` çalıştırılmalı, çalışma kitabı yeniden üretilmeli ve bu güncelleme `src/upgrade_modern_excel.mjs` ile uygulanmalıdır. Yerel sorgular ve sonradan eklenen pivotlar yeniden üretim sırasında korunmuş sayılmaz; entegre Excel dosyasının ayrı bir çalışma kopyasını sakla.

## 3. Power Pivot ilişkileri ve DAX

Power Pivot sekmesi varsa **Yönet → Diyagram Görünümü** aç. Yoksa **Dosya → Seçenekler → Eklentiler → Yönet: COM Eklentileri → Git** altında Microsoft Power Pivot'u kontrol et. Kurulu lisansında seçenek yoksa bu bölümü kurulmuş kabul etme.

İlişkiler:

| Bir tarafı | Çok tarafı |
|---|---|
| DimProduct[StockCode] | FactTransactions[StockCode] |
| DimDate[Date] | FactTransactions[Date] |

DimProduct anahtarı tekil, iki Date alanı tarih tipinde olmalı. Ay boyutunda MonthStart kullanmak farklı yılların aynı ayını birleştirmeyi önler. Tarih tablosunu uygun Date sütunuyla işaretle.

`outputs/Measures.dax` dosyasındaki ölçüleri tek tek hesaplama alanına ekle. Dosyadaki `:=` ifadesi ölçü adı ile formül ayrımıdır; **Yeni Ölçü** penceresinde adı ve `=` ile başlayan formülü ayrı gir. Excel dil/bölge ayarı formül ayırıcılarının değiştirilmesini gerektirebilir.

Yerel kabul hedefleri, filtresiz bağlamda:

| Ölçü | Beklenen |
|---|---:|
| Gross Revenue | £10.642.110,804 |
| Return Credits | £893.979,73 |
| Net Revenue | £9.748.131,074 |
| Order Count | 19.960 |

Kuruş gösteriminde yuvarlama beklenir. Satın alma maliyeti kaynakta olmadığı için gerçek kâr ölçüsü ekleme. M kodu ve DAX bu ortamda Excel motorunda çalıştırılmadı; kaynak temizliğiyle eşleştiğini yerel olarak kontrol et.

## 4. Gerçek PivotTable, PivotChart ve slicer

1. **Ekle → PivotTable → Bu çalışma kitabının Veri Modelini kullan** seç. Mevcut 11 sayfayı koruyarak yeni bir **12_NATIVE_ANALYTICS** sayfasına yerleştir.
2. Satırlar: `DimDate[MonthStart]`. Değerler: Net Revenue, Gross Revenue, Return Credits, Order Count ve Net AOV.
3. PivotTable seçiliyken **PivotTable Analizi → PivotChart** ile gerçek pivot grafiği ekle.
4. **Dilimleyici Ekle** ile DimProduct[StockCode] ve FactTransactions[Country], **Zaman Çizelgesi Ekle** ile DimDate[Date] ekle. Ülke, kaynak verideki gerçek alanı kullanır; kaynakta ürün kategorisi bulunmaz.
5. Birden fazla pivot oluşturursan dilimleyicinin **Rapor Bağlantıları** bölümünde ortak veri modelinden gelen pivotlara bağla.

Dilimleyiciler mevcut formül dashboard'unu kendiliğinden filtrelemez. Mevcut dashboard B5/E5/H5/K5 hücreleriyle çalışır; yeni pivot görünümü kendi dilimleyicileriyle çalışır. İkisini aynı filtreymiş gibi sunma. İleri entegrasyonda CUBE formülleriyle bağlantı kurulabilir; yerel doğrulama gerektirir.

## 5. Excel Solver

**Dosya → Seçenekler → Eklentiler → Yönet: Excel Eklentileri → Git → Solver Eklentisi** seç. Ardından Veri sekmesinde Solver'ı aç. Karar değişkenleri 150 hücredir.

| Ayar | Değer |
|---|---|
| Amaç hücresi | 07_OPTIMIZATION!B6, en küçük |
| Değişken hücreler | I11:M40 |
| Stok dengesi | R11:S40 = 0 |
| Bütçe | B80 <= B5 |
| Birinci dönem teslimat kapasitesi | B81 <= D5 |
| İkinci dönem teslimat kapasitesi | B82 <= D5 |
| Sipariş tamsayısı | I11:I40 = int |
| Negatif olmama | I11:M40 >= 0 |
| Kayıp talep üst sınırları | L11:L40 <= D11:D40; M11:M40 <= E11:E40 |
| Yöntem | Simplex LP ve tamsayı kısıtları |

Önce çalışma kopyası kaydet. Solver I11:M40 formüllerinin üzerine sonuç değerleri yazar. Daha sonra senaryo değiştirmenin kayıtlı çözümü yüklemesi için formül bağlantılarını geri kurmak gerekir; `Load_Solution.ts` dosyası bunun içindir. Office Scripts sekmesi lisansında yoksa temiz dosyadan aynı karar aralığını formülleriyle kopyala veya çalışma kopyanı yeniden aç.

Orijinal varsayımlarda Solver amaç değerini kayıtlı SciPy çözümüyle £0,01 toleransla karşılaştır. Aynı amaç değerine sahip farklı sipariş dağılımı olabilir. Bütçe, kapasite, stok dengesi, tamsayı ve negatif olmama kısıtlarını ayrıca kontrol et. Yeni varsayımlarda başlangıç politikasını da aynı koşullarda yeniden hesapla.

## 6. Yerel doğrulama kaydı

Her işlemi yaptıktan sonra tarih, Excel sürümü, beklenen/gerçek sonuç ve hata varsa açıklamasını Validation_Report.md dosyasına ekle. En az: aç/kaydet/yeniden aç; 6 grafik; Top 5 filtre değişimi; üç senaryo; varsayım değişiminde Re-solve; Power Query temizleme sayıları; DAX toplamları; Solver maliyeti ve kısıtları.

Kurulum rehberi bir uygulama planıdır. Native bileşenlerin henüz kurulmuş veya yerel Excel'de test edilmiş olduğunun kanıtı değildir.
