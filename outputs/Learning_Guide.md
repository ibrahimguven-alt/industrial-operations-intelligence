# Öğrenme ve savunma rehberi

## Önce sistemi çalıştır
Excel 365'te dosyayı aç, otomatik hesaplamayı etkinleştir. 09 sayfasında başlangıç/son ayını 2/2 yap: Ocak 2011 sonuçlarını gör. Sonra 1/13'e dön. Product seçimini değiştir: net satış ve talep grafiğini izle. Order/AOV tüm ürünler için yalnızca tarihe göre hesaplanır; etiketleri oku. Class'ı AX yap, sonra All'a dön. 08 sayfasında B4'ü 1,2,3 yap: 07 maliyet, stok dengesi ve kapasite hesabını incele. 06'da maliyet oranını değiştir: maliyetler değişirken neden eski çözümün artık optimum olduğunu söyleyemediğini açıklayabilmelisin. Başlangıç değerine geri dön.

## 1. Veri mühendisliği
InvoiceNo işlem/fatura kimliğidir; StockCode ürün anahtarıdır. Quantity negatifse kredi/iade işareti olabilir. C önekini silmek, iptal analizi yapmayı engeller. Satış için GrossGBP ile ReturnsGBP'yi ayrı topla ve NetGBP=gross-credits kontrolünü bağımsız yap. CustomerID boş diye bütün satırı atmak finansal toplamı bozar. Açıklamaları ürün kimliği sayma: aynı kod farklı açıklamalarla görünebilir.

Mükerrer satırda tüm orijinal alanlar aynı olsa bile gerçek iki işlem ihtimali vardır. Bu proje ilkini tutan açık bir varsayım kullanır. Duyarlılık sonucu bu seçimin finansal etkisini gösterir. 10.000 sınırı yalnız stok planlama kapsamını değiştirir; brüt satıştan saklanmaz. Kaynakta hiç işlem olmayan günü sıfır kabul ederiz fakat stok tükenmiş olabileceği için bu gerçek potansiyel talep değildir.

## 2. Power Query'yi gerçekten entegre et
Veri > Veri Al > Diğer Kaynaklardan > Boş Sorgu > Gelişmiş Düzenleyici. PowerQuery_Clean.m içeriğini yapıştır ve SourcePath'i kendi orijinal XLSX dosyana yönlendir. Sorguya CleanBundle adını ver. Sonuç Record içinden Accepted ve Audit için referans sorgular oluştur. FactTransactions=CleanBundle[Accepted], Audit=CleanBundle[Audit]. Önce satır sayısı ve brüt/net toplamlarını Python raporuyla karşılaştır. Sorguyu yalnız bağlantı + Veri Modeline ekle olarak yükle; büyük veriyi tekrar tekrar sayfalara koyma.

Power Query bir ETL katmanıdır: veri tipi, filtre, anahtar normalizasyonu, tekrar kontrolü ve hesaplanan kolon. M diliyle sorgu kodunu sürümleyebilirsin. Python'daki analiz pipeline'ı ve M aynı temizleme niyetini taşır; M kodu bu ortamda yürütülmediği için eşleşme masaüstünde test edilmelidir. PQ kurulması tahmin modellerini otomatik yeniden eğitmez.

## 3. Excel formüllerini oku
Tablo structured reference örneği: SUMIFS(SalesSource[SelectedNetGBP],SalesSource[Class],"AX"). Kolon ismi açık olduğu için A1 referansından daha okunaklıdır. SUMIFS filtreye uyan tüm satırları toplar; XLOOKUP tek eşleşen kimliğe ait sınıfı bulur. Tekrarlı anahtar varsa XLOOKUP toplama yerine geçmez.

INDEX/MATCH, seçilmiş ürün için günlük paneldeki doğru sütunu bulur. AVERAGE geçmiş 7 veya 28 günle tahmin kurar. SES bir önceki tahmin seviyesini ve bir önceki gerçek gözlemi kullanır. Formülde `$` sabit referansı gösterir: `$D$5` alpha tüm günler için sabittir. SUMPRODUCT eşit uzunlukta maliyet ve miktar vektörlerini çarpar/toplar. LET tekrar kullanılan bir ifadeyi isimlendirir. FILTER belirli koşula uyan satırları dinamik olarak döker; döküm alanını boş bırakmalısın. Modern fonksiyonların dosyadaki son çalışma durumu Validation_Report'dadır; uyumsuz sürümlerde tablo filtresi veya basit bütçe farkı formülü alternatifidir.

## 4. Power Pivot ve DAX
FactTransactions çok satırlı olgu tablosu. DimProduct her StockCode için tek satır; DimDate her tarih için tek satır. Tarih kolonunu fatura zamanının gün kısmından üret. İlişki boyuttan olguya 1:N olmalı. Her boyut anahtarının benzersizliğini test et. Boş CustomerID için Unknown üyeyi kullan; kaynakta değer uydurma.

DAX measure filtre bağlamında hesaplanır: slicer seçimi, pivot satırları ve tarih ilişkisi ölçümün hangi kayıtları göreceğini belirler. SUMX satır bağlamıyla her satırda Quantity×UnitPrice hesaplayabilir. CALCULATE filtre bağlamını değiştirir. DISTINCTCOUNT gerçek benzersiz fatura sayısını korur; ürün bazındaki ayrı sayıları toplamak aynı faturayı iki kez sayabilir. DIVIDE payda sıfırken BLANK döndürür. Measures.dax içindeki measure'ları Power Pivot > Hesaplama Alanı'na ekle. Net Revenue ve Return Credits ilişkisini farklı filtrelerde kontrol et. Bu dosyada DAX tanımları mevcut modelde kurulu değildir.

## 5. ABC-XYZ ve Pareto
ABC değer yoğunluğunu, XYZ değişkenliği inceler. A birimin çok satılması değil, planlama brüt gelirine büyük katkı yapmasıdır. CV=standart sapma/ortalama; ortalama sıfırken oran tanımsızdır. Proje bu ürünleri NN olarak kapsam dışı işaretler. Haftaları eksiksiz tamamlarsan satış olmayan haftalar SD'ye girer. 80/95 ve .5/1 eşikleri evrensel yasa değildir; operasyon için ayarlanmalıdır. Eşiği geçen ürünü önceki kümülatif paya göre sınıflandırdığımızı açıklayabilmelisin.

## 6. Tahmin deneyini savun
Training ürünü seçmek/modeli başlatmak içindir. Validation yöntem/alpha seçmek içindir. Test son değerlendirmedir. Test hatasını görüp yöntemi değiştirirsen test artık bağımsız olmaz. Bu deney rolling one-day-ahead: her tahminde geçmiş gerçek satış kullanılabilir. 84 gün tek seferde tahmin edildiğini söyleme.

MA7 hızlı tepki verir, MA28 gürültüyü azaltır ama trendi gecikmeli izler. SES alpha büyüdükçe yeni bilgiye daha hızlı tepki verir. SeasonalNaive7 aynı haftanın günü etkisine basit bir referanstır. Bir yıl veri yıllık mevsimsellik tahmini için zayıftır. Croston pozitif talep boyutu ile iki talep arasındaki aralığı ayrı yumuşatır; SBA yaklaşık yanlılık düzeltmesi uygular. Aralıklı talepte tek başına MAE stok hizmet seviyesini açıklamaz.

MAE birim talep cinsinden ortalama sapmadır. RMSE büyük hataları daha çok cezalandırır. WAPE tüm mutlak hatanın tüm gerçek talebe oranıdır. Sıfır günler problem çıkarmaz fakat toplam gerçek talep sıfırsa WAPE tanımsızdır. MAPE sıfır ve çok küçük talep günlerinde güvenilmez olabilir; bu nedenle kullanılmadı. Raporun forecast_metrics.csv dosyasından bir ürün seçip 84 test gününün MAE'sini kendin hesapla.

## 7. Stok politikası
EOQ sipariş sabit maliyeti ile yıllık taşıma maliyetini dengeler. Güvenlik stoğu talep/tedarik belirsizliğini tamponlar. ROP, tedarik boyunca ortalama talep + güvenlik stoğudur. Ortalama sipariş döngüsü stoğu EOQ/2 yaklaşımıdır. Talep ile tedarik bağımsız değilse, günlük talep otokorelasyonluysa veya dağılım çok çarpıksa mevcut SS formülü yaklaşık kalır. D gerçek yıllık talep değil, son 28 günlük plan tahmininin 365 gün yıllıklaştırılmasıdır. Fiyat gerçek, maliyet oranı simülasyondur. Turnover_model teorik talep/ortalama stoktur; gözlenmiş devir hızı değildir.

## 8. Solver ile gerçek matematiksel model
q satın alınan miktar. e dönem sonu stok. u kayıp satış. Stok denklemi: dönem sonu = başlangıç + gelen sipariş - talep + kayıp satış. Kayıp satışın artı olması şaşırtmasın: karşılanmayan talep fiziksel stoktan düşmez. 0≤u≤talep şartı, negatif satış olmamasını sağlar.

Amaç satın alma + dönem sonu stok taşıma + kayıp satış cezasıdır. Bütçe maliyet×siparişi sınırlar; kapasite hacim×depo tepe stoğunu sınırlar. Sadece dönem sonu stoğunu sınırlarsan teslim anında depo taşabilir. q tam sayı, diğer değişkenler sürekli: 150 değişkenli MIP. Pozitif maliyetler ve doğrusal kısıtlar sayesinde gerçek SciPy/HiGHS çözümü üretildi. Solver_Integration.md adreslerini Excel Solver'a aynen gir. Önce mevcut çözümün kısıtlarını kontrol et, sonra çöz; sonuç SciPy ile tolerans içinde eşleşmeli. Aynı optimum maliyete sahip alternatif q vektörleri olabilir.

Baseline hedef siparişlerini herkes için aynı oranda küçültür. Optimizasyon sınırlı kaynağı SKU maliyeti/ceza/hacim dengesine göre tahsis eder. Bu yüzden her zaman daha çok birim satmak yerine daha düşük ekonomik kayıp üretebilir. Gecikmeli senaryoda teslim tepe stok zamanı değiştiği için maliyet ve kayıp birim sayısı aynı yönde gitmek zorunda değildir. Optimizasyon deneyinde SKU başına dönemlik bir birim artık-talep stres tabanı vardır (MAX(1,...)); tahmini sıfır olan üründe de bu bir birim yalnızca simülasyon varsayımıdır. Tahmin/EOQ sıfırı korur. Tam sıfır talep senaryosu için Python ve Excel'den aynı tabanı kaldırıp bütçe/kapasiteyi yeniden hesaplayarak iki politikayı tekrar çözmelisin.

## 9. Sunarken sınırları açıkla
Dosya AI yardımıyla üretildi. Gerçek kâr/gerçek tasarruf iddiası yok. Power Query/DAX/Solver kodları ve entegrasyon adımları vardır; masaüstünde kurulup çalıştırılmadan bunları gömülü özellik diye sunma. Formül kontrolü, dosya yapısı testi ve bağımsız Python doğrulaması desktop Excel testi yerine geçmez. Yerel kabul testinden sonra Validation_Report'a tarih/sürüm ve sonuç ekle.

## İş görüşmesinde 15 soru ve cevap
1. **Brüt ve net satış neden farklı?** Pozitif ücretli satırlar brüt, negatif hareketlerin mutlak değeri kredi/iade; net aradaki farktır.
2. **Neden eksik CustomerID satırlarını silmedin?** Kimlik eksikliği finansal hareketi geçersiz yapmaz; müşteri analizi kısıtını ayrı tutarım.
3. **Mükerrer kaydın gerçek işlem olmadığı kesin mi?** Hayır. İlkini tutma varsayımının net gelir etkisini ayrı duyarlılık hesabıyla raporlarım.
4. **ABC ve XYZ neyi ölçüyor?** ABC gelir payını, XYZ sıfır haftalar dahil haftalık CV'yi ölçer. Eşikler ayarlanabilir.
5. **Tahmin veri sızıntısını nasıl önledin?** Ürün seçimi training, yöntem seçimi validation, raporlanmış değerlendirme ayrı test döneminde; tahminler sadece önceki gözlemlere bakar.
6. **84 günlük test 84-adım tahmin mi?** Hayır. Her gün gerçek geçmişin güncellendiği bir günlük rolling backtesttir.
7. **WAPE niçin MAPE yerine?** Sıfır günlük talepte bölme sorununu azaltır; toplam talep sıfırsa yine tanımsızdır ve NA gösterilir.
8. **Croston neden var?** Aralıklı talepte pozitif büyüklük ve geliş aralığını ayrı yumuşatır. SBA yaklaşık yanlılık düzeltmesidir.
9. **EOQ varsayımları neler?** Sabit talep hızı, sabit maliyet, stok tükenmemesi ve basit çevrim yaklaşımı. Bu modelde maliyetler simülasyondur.
10. **Güvenlik stoğu nasıl hesaplanıyor?** z×sqrt(L×günlük varyans+günlük ortalama²×tedarik varyansı), bağımsızlık ve normal yaklaşımı altında.
11. **Optimizasyon değişkenlerin neler?** 30 tam sayı sipariş, 60 dönem sonu stok ve 60 kayıp satış, toplam150.
12. **Depo kısıtı neden dönem sonu değil?** Stok talep karşılanmadan önce teslim anında zirve yapar; tepe stok hacmini sınırlamak fiziksel uygulanabilirliği korur.
13. **DAX ile Excel formülünün farkı?** Excel hücre/range hesabıdır; DAX ilişkisel modelin filtre bağlamında measure hesaplar. DISTINCTCOUNT bağlam değiştikçe benzersiz faturaları doğru sayar.
14. **%12,43 gerçek şirket tasarrufu mu?** Hayır. Normal senaryoda aynı bütçe/kapasite altında simüle edilmiş maliyetlerin baseline'a göre azalmasıdır.
15. **Girdi değişince neden optimum güncellenmiyor?** Formüller çözüm maliyetini/kısıtını yeniden değerlendirir; optimizasyon ayrı hesaplama sürecidir. Solver veya Python ile tekrar çözmeliyim.
