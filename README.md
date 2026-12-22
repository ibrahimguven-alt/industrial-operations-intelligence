# Industrial Operations Intelligence

**Excel ve Python ile talep tahmini, stok planlama ve ikmal optimizasyonu**

[Excel çalışma kitabı](outputs/Industrial_Operations_Intelligence.xlsx) · [Kurulum rehberi](outputs/Modern_Excel_Setup_TR.md) · [Teknik rapor](outputs/Technical_Documentation.md) · [Doğrulama](outputs/Validation_Report.md)

![Excel yönetim panosu](outputs/09_EXECUTIVE_DASHBOARD.png)

## Karar problemi

30 ürün için iki döneme ait siparişleri, satın alma bütçesi ve depo kapasitesi altında planladım. Geçmiş satışlar UCI Online Retail veri setinden geliyor. Başlangıç stokları, maliyetler, cezalar ve operasyonel kısıtlar simülasyon varsayımları.

- 541.909 işlem satırından 534.129'u analize dahil edildi. İade ve iptaller ayrı izlendi.
- ABC–XYZ sınıflandırması, hareketli ortalama, üstel düzeltme ve Croston SBA gibi talep tahmin yöntemleri kullanıldı.
- Excel'de ekonomik sipariş miktarı, emniyet stoğu ve yeniden sipariş noktası hesapları incelenebilir. İkmal modeli Python'da SciPy/HiGHS ile çözüldü.

| Senaryo | Referans maliyet | Model maliyeti | Azalma |
| --- | ---: | ---: | ---: |
| Normal talep | £94,787.24 | £83,005.40 | %12,43 |
| Yüksek talep | £175,555.57 | £163,729.86 | %6,74 |
| Tedarik gecikmesi | £92,069.73 | £89,534.97 | %2,75 |

Bunlar simülasyon çıktıları. Karşılanamayan talep her senaryoda sürüyor. Normal talepte model 14.346 birimi karşılayamadı. Gerçek bir işletmede elde edilmiş tasarruf iddiası taşımıyor.

## Kullanım

1. Hazır çalışma kitabını indirip dinamik dizileri destekleyen güncel bir Excel sürümünde açın. [Veri sözlüğü](outputs/Data_Dictionary.csv) ölçütleri açıklıyor. Power Query, DAX ve Solver dosyaları isteğe bağlı kurulum içindir.
2. Analizi yeniden çalıştırmak için [UCI veri setini](https://archive.ics.uci.edu/dataset/352/online+retail) indirip çalışma kitabını `data/Online Retail.xlsx` olarak kaydedin. Ham işlem satırları ve müşteri kimlikleri bu depoya dahil edilmedi.
3. Sanal ortamda `python -m pip install -r requirements.txt` ve `python src/analyze.py` komutlarını çalıştırın. Girdi veya kısıt değiştiğinde optimizasyonu yeniden çözün. Excel içindeki kayıtlı çözüm kendiliğinden güncellenmez.
4. Excel'i koddan yeniden oluşturmak için ayrıca özgün çalışma ortamındaki `@oai/artifact-tool` gerekir. Hazır dosyayı kullanmak için bu bağımlılık gerekmez. [Öğrenme rehberi](outputs/Learning_Guide.md) ve [örnek kontroller](src/validate.py) inceleme için sunulmuştur.

## Kaynak

Chen, D. (2015). [Online Retail](https://doi.org/10.24432/C5BW33). UCI Machine Learning Repository. [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/). Veriler temizlenmiş, özetlenmiş ve modellenmiştir.

Yapay zekâ desteğiyle geliştirilmiştir. İbrahim Güven · [Portfolyo](https://ibrahimguven.vercel.app/)
