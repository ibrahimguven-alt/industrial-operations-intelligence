"""Write technical deliverables and a seven-page portfolio PDF from verified analysis."""
from pathlib import Path
import json,csv,textwrap
import sys
from reportlab.pdfgen import canvas
from reportlab.lib.colors import HexColor
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

R=Path(__file__).resolve().parents[1];O=R/'outputs';d=json.loads((O/'analysis.json').read_text());a=d['audit']
def write(name,txt): (O/name).write_text('\n'.join(line[4:] if line.startswith('    ') else line for line in txt.splitlines()).strip()+'\n',encoding='utf-8')
scenario_table='\n'.join(f"| {x['name']} | £{x['baseline']['total']:,.2f} | £{x['optimized']['total']:,.2f} | {x['saving']:.2%} | {x['optimized']['unmet']:,.0f} |" for x in d['scenarios'])
write('Technical_Documentation.md',f'''
    # INDUSTRIAL OPERATIONS INTELLIGENCE
    Data-Driven Supply Chain, Inventory & Operations Optimization

    ## 1. Scope and provenance
    This is an AI-assisted, reproducible industrial engineering portfolio project. Historical UCI transaction data support observed revenue and sales-demand proxies. All purchasing economics and inventory states are simulations. There is no evidence of an implemented business intervention or realized saving.

    Source: Chen, D. (2015), Online Retail, UCI Machine Learning Repository, https://doi.org/10.24432/C5BW33. Download: https://archive.ics.uci.edu/static/public/352/online+retail.zip. License: CC BY 4.0. Original file SHA256: `{a['source_sha256']}`. Source dates: 2010-12-01 through 2011-12-09. Sterling/GBP is the source currency; no FX conversion is applied. Source worksheet contains 541,909 rows and eight original fields.

    ## 2. Architecture and workbook ownership
    Raw `data/Online Retail.xlsx` is preserved. `data/transactions_audited.csv.gz` preserves every source row with SourceRow and cleaning flags. The financial view includes accepted paid positive and negative movements. The planning view is restricted separately. `outputs/analysis.json` is the reproducible bridge into the workbook; CSV backtests retain every prediction and evaluation split. Excel does not duplicate the 541,909-row source. It holds {a['products']:,} SKU/month summaries, 13 monthly financial totals, SKU planning summaries and a 364-day, 30-SKU demand panel.

    `00_README` describes use and limits. `01_DATA` owns financial SKU/month evidence. `02_DATA_MODEL` owns the selected daily demand panel and the model diagram. `03_SALES_ANALYSIS` owns financial date summaries. `04_ABC_XYZ` owns planning classes and policy rules. `05_DEMAND_FORECAST` owns saved forecast evaluation plus the live selected-SKU demonstration. `06_INVENTORY` owns economic assumptions and policy formulas. `07_OPTIMIZATION` owns the active objective and constraint calculations. `08_SCENARIOS` owns the scenario selector, scenario inputs and clearly labeled saved solutions. `09_EXECUTIVE_DASHBOARD` owns the month/product/class controls. `10_VALIDATION` observes inputs and builds; nothing feeds back from the audit tab.

    ## 3. Cleaning rules and audit trail
    Cleaning status uses an explicit first-match precedence: exact duplicate, nonpositive price, zero quantity, cancellation with positive quantity, accepted. Original duplicates are detected over all eight original fields, before text normalization; the first occurrence is retained. A duplicate may reflect a genuine repeated line, so deduplication is an assumption, not proof of invalidity. Including the omitted paid duplicates increases net revenue by £{a['duplicate_net_sensitivity_gbp']:,.2f}; this sensitivity is reported instead of hidden.

    * {a['exact_duplicates']:,} exact duplicates excluded from the main accepted view.
    * 2,512 other nonpositive-price rows excluded from paid financial metrics; source rows remain in the audit. These include stock corrections and unusable zero/negative price records.
    * {a['accepted_rows']:,} paid rows accepted, including {a['accepted_negative_rows']:,} negative quantity credits/cancellations. C-prefixed invoices are a source cancellation marker. Without matched original invoices, they are called returns/credits rather than asserting physical return or resale availability.
    * {a['missing_customer_rows']:,} original missing CustomerID values are retained for revenue; they cannot support identified-customer metrics. Missing Description ({a['missing_description_rows']:,} rows) is preserved; display names use the most frequent nonmissing accepted description per SKU. This is a presentation map, not product-code merging.
    * StockCode is trimmed/uppercased. The regex `\\d{{5}}[A-Z]{{0,2}}` defines the planning merchandise scope. Special codes (postage, charges, discounts) remain in financial metrics. No inferred product categories exist; ABC-XYZ is an analytical class.
    * {a['description_conflict_skus']:,} accepted SKUs have multiple descriptions. Source codes remain distinct. No fuzzy merging is used.
    * Extreme abs(Quantity)>10,000 is a documented planning-only flag. All accepted extreme paid movements remain in finance. One extreme positive line lies in the full-week planning window and is omitted only from the demand-planning panel. This avoids a single wholesale/error-like event dominating a small SKU planning model. It is not a verified fraud/error classification.

    Dates are source-local naive timestamps, not timezone conversions. Real financial data retain the partial Dec 2010 and Dec 2011 periods. Planning uses 2010-12-06 through 2011-12-04 inclusive, exactly 52 complete weeks and 364 calendar days. Days without recorded sales are explicit zero observations. They are not known stockouts or proof of zero latent demand.

    ## 4. Financial measures
    LineRevenue = Quantity × UnitPrice. GrossRevenue = sum of positive line values. Credits = absolute sum of negative line values. NetRevenue = GrossRevenue - Credits. Accepted totals: gross £{a['gross_gbp']:,.2f}, credits £{a['returns_gbp']:,.2f}, net £{a['net_gbp']:,.2f}. Paid sale invoice count: {a['orders']:,}. AOV = net revenue / distinct positive-sale invoices, deliberately named as net sales per sale invoice. Credits are not extra orders. An invoice is verified to occur in one monthly bucket, so monthly distinct invoice counts sum without duplication.

    Observed COGS, profit, on-hand stock, stockouts and observed inventory turnover do not exist. MarginProxy = 1 - simulated cost / historical selling price. It is not realized profitability. Return-related receipt inventories are not inferred because return disposition is absent.

    ## 5. ABC-XYZ
    Planning gross revenue ranks 3,775 merchandise SKUs descending, excluding the planning-only anomaly rule. The SKU crossing a boundary stays in the group which its prior cumulative share qualifies for: A if prior share <80%, B if <95%, otherwise C. This avoids the first very large item being dropped from A. Ties follow source ranking deterministically. XYZ uses sample weekly SD / weekly mean across all 52 weeks including zeros. X if CV≤0.5, Y if CV≤1, otherwise Z. No planning sales gives N/NN, excluded from the nine merchandise classes. Epsilon tests and threshold changes are validated. These classifications are descriptive full-period analytics; forecast selection never uses future ABC classes.

    AX continuous review, AY/AZ frequent review and uncertainty buffers, BX/BY periodic review, BZ/CZ small lots and intermittent-demand review, CX/CY economical periodic orders. The class matrix is a policy starting point, not an optimization constraint. The worksheet's Pareto order is fixed by observed planning revenue. Do not sort the rank calculation table by another field; use table filters.

    ## 6. Forecast design
    All 30 forecast SKUs are selected only from the first 224 days, using training gross sales value and ≥90 training days with positive sales. This eligibility condition avoids cherry-picking products by later performance. Training 2010-12-06 to 2011-07-17; validation 2011-07-18 to 2011-09-11; test 2011-09-12 to 2011-12-04. The reported results are rolling one-day-ahead forecasts: the previous day's actual becomes available before the next prediction. They are NOT a single 84-day-ahead forecast.

    Candidates: MA7 and MA28; simple exponential smoothing with alpha 0.1, 0.3, 0.5; 7-day seasonal naive; Croston SBA alpha=0.1. MA uses only the prior k observations. SES predicts using prior level, then updates level=alpha×observed+(1-alpha)×level. Seasonal naive uses y[t-7], correctly respecting day-of-week. Only one year is available, so annual seasonal fitting is not justified. Croston maintains nonzero-demand size and intervals, with the SBA correction (1-alpha/2); initialization waits until the first nonzero observation. All candidates are compared; method and alpha are frozen using validation MAE, before reading test loss.

    MAE=mean(abs(y-p)); RMSE=sqrt(mean((y-p)^2)); WAPE=sum(abs(y-p))/sum(y). If test demand sum is zero, WAPE is unavailable, not zero. Zeros enter all metrics and smoothing. Intermittence is not filled with positive values. Recorded sales may be censored by unknown stock availability, which is a material forecast limitation. Backtest CSV provides all per-day predictions. Saved chosen methods: {a['methods_selected']}.

    The future daily planning rate is generated after evaluation, using all observed history up to 2011-12-04. MA averages its final window; SES uses the last updated level; 7-day naive averages the last full week for the 28-day aggregate horizon; Croston uses its final updated state. These are conditional point estimates, not predictive intervals. Method selection remains validation-based. Excel's selected-SKU live grid illustrates MA7/MA28/SES/seasonal-naive; changing the demonstration alpha does not silently change saved cross-SKU evaluation or the pipeline forecast. To refresh those, rerun analyze.py.

    ## 7. Inventory assumptions and formulas
    All simulated inputs are amber. Cost=0.55×historical weighted selling price. Annual holding rate=25%; fixed ordering cost=£25; service z=1.645 (~95% one-sided cycle service under normal assumptions); mean lead=7 calendar days; lead SD=2 days; initial stock=rounded 7 days of predicted sales; cube=0.002-0.005 m3/unit by deterministic SKU index, not measured physical sizes. Shortage penalty=2×selling price. Budget and capacity are 72% of the normal unconstrained coverage requirement, deliberately creating scarcity. These are engineering experiment settings, not estimated supplier data.

    Dannual=365×predicted daily sales. Hannual=unit cost×holding rate. EOQ=sqrt(2×Dannual×fixed order cost/Hannual). Safety stock=z×sqrt(L×sigma_daily²+mu_daily²×sigma_L²). ROP=forecast_daily×L+safety stock. Modeled average stock=EOQ/2+safety stock. Turnover_model=Dannual/average stock. AnnualCarry=average stock×Hannual. Cycle stock and carrying cost are theoretical policy outputs, not measured inventory.

    Safety-stock formula assumes independent stationary daily demand, independent demand/lead time, no autocorrelation and normal approximation. The forecast rate is used for mean lead demand; historical daily mean/SD estimate the uncertainty terms. Seasonal/intermittent classes can violate these assumptions. EOQ ignores minimum order quantity, integer packs, tiered prices and lost sales; it is a benchmark alongside the constrained model, not a complete policy.

    ## 8. Mathematical optimization
    30 SKUs, t=1,2, each period 14 calendar days. q_i≥0 integer order quantity; e_it≥0 end inventory; u_it≥0 lost sales, with u_it≤d_it. 150 decision cells (30 q + 60 e + 60 u). A single order per SKU arrives at the beginning of period a. Normal/high demand use a=1; supplier delay uses a=2. This is a coarse operational timing experiment; it is not the inventory worksheet's continuous seven-day lead time. Initial inventory covers roughly seven forecast days. Period demand is positive-half-up rounded daily forecast×14, followed by the scenario multiplier and rounding. The optimization experiment has a one-unit-per-SKU-period residual-demand stress floor (`MAX(1,...)`), including a SKU whose point forecast is zero. This floor is a simulated robustness assumption, not observed demand and not a modification to the forecast/EOQ output. For an exact-zero-demand experiment remove this floor consistently in analyze.py and Excel demand formulas, recompute budget/capacity, and re-solve both policies. No zero-demand accuracy metric is replaced with a positive observation.

    Minimize: Σ_i c_i q_i + Σ_it h_i e_it + Σ_it p_i u_it.
    h_i=c_i×0.25×14/365 is a period-end holding cost proxy. It is charged at both period ends; within-period average inventory is not integrated. Order setup cost from EOQ is not in this linear objective because no binary order indicator is modeled.

    Balance: e_i1-u_i1-I0_i-1[a=1]q_i+d_i1=0. For t=2: e_i2-u_i2-e_i1-1[a=2]q_i+d_i2=0. Budget Σc_iq_i≤B. Peak warehouse capacity before serving each period's demand: Σv_i(I0_i+1[a=1]q_i)≤V; Σv_i(e_i1+1[a=2]q_i)≤V. Nonnegative variables, integer q, u≤d. Cube is peak receipt inventory, not only ending inventory. Unfulfilled demand is lost; it does not carry to the next period. Positive penalty prevents artificial inventory retention, and u≤d explicitly disallows negative service.

    SciPy milp/HiGHS solves the actual mixed integer model; all three solves meet bounds/balances/budget/capacity within 1e-6. Independent chronological inventory evaluation reconstructs objective components from q. Native Excel Solver uses Minimize B6 by changing I11:M40, balance R:S=0, budget and peak constraints, I integer, nonnegative variables and L≤D/M≤E. Use Simplex LP with integer constraints. The native add-in configuration is supplied in Solver_Integration.md and is NOT claimed tested here.

    ## 9. Fair baseline and scenarios
    Baseline target q=max(0,2×period demand+3 days buffer-I0). A common fill factor=min(1,budget/raw purchase,available peak cube/raw order cube) is applied, then orders are floored. Available cube uses the same arrival timing and beginning inventory as the optimization. Both policies therefore obey identical scenario constraints. The baseline is transparent uniform allocation, not a claim about an actual retailer's policy. Snapshot baseline orders are stored; changing assumptions requires refreshing baseline and optimized orders together.

    | Scenario | Baseline total | Optimized total | Modeled saving | Optimized unmet units |
    |---|---:|---:|---:|---:|
    {scenario_table}

    Normal multiplier=1, High=1.35, Delay=1 with arrival period2. Budget/capacity unchanged in these experiments. Since priorities depend on SKU economics and capacity at arrival, unmet units need not track cost monotonically. Supplier delay increases optimized total cost relative to normal, but can reduce physical lost-unit counts because later replenishment has different peak-capacity headroom. This illustrates why both costs and service must be reported.

    ## 10. Excel capabilities and controls
    Genuine Table objects, structured SUMIFS, XLOOKUP where supported, INDEX/MATCH, recurrence formulas, data validation, conditional formatting and range-backed editable charts are authored. Dashboard date control uses integer month indices; product choices cover the 30 planning SKUs plus All. Class filters use the live ABC-XYZ lookup. Net revenue and sales chart use all chosen filters. Order count, AOV, gross and credits use date only; their labels explicitly preserve this denominator scope. Inventory and scenario outputs are planning experiments, not date-filtered historic stocks.

    The active scenario selector loads saved decisions via real Excel formulas. Changing a cost/budget/capacity/stock/penalty driver recalculates objective and feasibility but does NOT execute an optimizer. Input-match and constraint flags warn when a re-solve is required. Scenario comparison is a saved solve; edit inputs then rerun the pipeline (or native Solver for the active model). Saved comparison values do not auto-refresh. Final modern formula evaluation and fallback decisions are recorded in workbook_tests.json and Validation_Report.md. SKU-to-class links are resolved by source key during generation and stored as direct row references to avoid millions of lookup dependencies. Source-rank and working-model tables have fixed row order: use table filters, not arbitrary sorts. Rebuild after adding/reordering SKUs. XLOOKUP is used in the 30-SKU forecast-to-inventory join.

    Power Query mashup containers, Power Pivot model/DAX measures, PivotTables/PivotCharts/slicers, Solver add-in records, VBA and native What-If Data Tables are not embedded. Code and precise desktop setup are provided as final integration deliverables. This avoids fake native features. The existing dropdown/filter dashboard and active scenario formulas are a working alternative. Office Script loads supplied scenario solutions or restores formula links; it is delivered as code, not a pre-installed automation. Native integration requires Windows Excel Microsoft 365 with the relevant add-ins. Mac/Web support varies.

    ## 11. Reproduction and limitations
    Required analysis packages: pandas, numpy, scipy, openpyxl (read only), reportlab. Run `python src/analyze.py`; the workbook builder uses `@oai/artifact-tool` and Node. Set `IOI_PROJECT_ROOT` to the extracted project directory and install/provide the supported artifact runtime; run `node --max-old-space-size=6500 src/build_workbook.mjs`. The artifact dependency is environment-owned and is not distributed with this repository. The Python analysis is independently reproducible without the Excel authoring package. Run `python src/validate.py`, then `python src/document.py`. PDF generation requires the workbook dashboard PNG produced by the builder.

    Forecasts, scenario solves and full data summaries are pipeline snapshots; editable inventory formulas and dashboard controls recalculate in Excel. For new transaction files, re-run the pipeline. Power Query integration can load native model tables, but does not silently replace or reproduce the whole Python forecasting pipeline. Opening/recalculating in desktop Excel, native Solver execution and integration execution remain required local acceptance tests. An error-free cached XLSX is not evidence of those native tests. No customer-identifying analysis is published; CustomerID stays only in original/audit data, not dashboard/exported summaries.
    ''')
write('Portfolio_README.md',f'''
    # Industrial Operations Intelligence
    **Data-Driven Supply Chain, Inventory & Operations Optimization**

    An AI-assisted industrial engineering decision support project using 541,909 real UCI Online Retail transactions. The editable Excel workbook separates observed GBP sales from simulated inventory economics and makes assumptions and constraints inspectable.

    ## What the project does
    * Traceable cleaning with retained credits/returns and a duplicate sensitivity analysis.
    * ABC-XYZ segmentation over 52 complete weeks.
    * Leakage-controlled rolling demand backtests: moving averages, SES, weekly seasonal naive and Croston SBA.
    * Formula-based EOQ, safety stock and reorder point estimates.
    * A solved 30-SKU, two-period replenishment MIP under purchase budget and peak warehouse capacity limits.
    * Three fair baseline-versus-optimized simulations and an interactive Excel dashboard.

    ## Measured simulation results
    | Scenario | Baseline cost | Optimized cost | Reduction | Optimized unmet units |
    |---|---:|---:|---:|---:|
    {scenario_table}

    These are modeled cost reductions under explicitly simulated costs, stocks, capacity and penalties. They are not realized commercial savings. Historical net sales in the accepted view are £{a['net_gbp']:,.2f} across {a['orders']:,} positive-sale invoices.

    ## Deliverables
    `outputs/Industrial_Operations_Intelligence.xlsx`, technical documentation, dictionary, validation report, seven-page presentation and learning guide. `src/` contains reproducible analysis and workbook authoring. `data/` contains the original source and row-level audit/backtest files. Integration files provide Power Query M, DAX, Solver setup and an Office Script.

    ## Genuine features / integration boundary
    Excel Tables, structured formulas, validations, conditional formatting and native editable charts are authored. Power Query, Power Pivot/DAX, pivots/slicers and Solver add-in configuration are supplied for desktop integration; they are not embedded or claimed tested. Saved optimal decisions come from SciPy/HiGHS; input changes require a new solve. Read Validation_Report.md before evaluating acceptance.

    ## Reproduce
    1. Obtain UCI source (included, CC BY 4.0): https://archive.ics.uci.edu/dataset/352/online+retail.
    2. With pandas/numpy/scipy/openpyxl installed, run `python src/analyze.py`.
    3. Workbook authoring uses the environment-provided `@oai/artifact-tool` package. Set `IOI_PROJECT_ROOT` and run the Node builder when that runtime is available.
    4. Run `python src/validate.py` and review the workbook in desktop Excel. Integration steps are separate.

    ## Attribution and authorship
    Chen, D. (2015). Online Retail [Dataset]. UCI Machine Learning Repository. https://doi.org/10.24432/C5BW33. CC BY 4.0. Analysis and deliverables were developed with AI assistance. Portfolio owner should validate local Excel behavior and be able to explain the model, assumptions and code before claiming independent mastery.

    ## Limitations
    Sales proxy may be censored by stockouts; actual stock, COGS and lead times are absent. Only one year is available. A duplicate line is not proven invalid. The top-30 selection favors established high-value products. Simulated economic parameters drive allocation results. Native Excel execution remains a local integration test.
    ''')
write('Learning_Guide.md','''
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
    ''')

dictionary=[
 ('InvoiceNo','source','text','invoice','Invoice key; C prefix indicates cancellation','UCI'),('StockCode','source','text','SKU','Product key; do not merge by Description','UCI'),('Description','source','text','line','May be missing/conflicting; display map uses modal accepted text','UCI'),('Quantity','source','integer','units','Positive sale; negative credit/cancellation','UCI'),('InvoiceDate','source','datetime','source-local','Naive source time; no timezone conversion','UCI'),('UnitPrice','source','decimal','GBP/unit','Paid view requires >0','UCI'),('CustomerID','source','nullable identifier','customer','Missing values retained for revenue','UCI'),('Country','source','text','country','Trimmed upper-case label','UCI'),
 ('SourceRow','audit','integer','row','Original XLSX row index, header row1','derived'),('AuditStatus','audit','category','row','First-match exclusion or accepted','derived'),('ExactDuplicate','audit','boolean','row','All original8 fields equal; retain first','assumption'),('IsCancellation','audit','boolean','row','InvoiceNo starts with C','derived'),('IsStockItem','audit','boolean','SKU','Regex merchandise scope; not validated catalog taxonomy','assumption'),('ExtremeQuantity','audit','boolean','row','Absolute quantity >10000; financial retained, planning excluded','assumption'),('RevenueGBP','derived','decimal','GBP','Quantity×UnitPrice, signed','derived'),('GrossGBP','derived','decimal','GBP','Positive paid line revenue sum','derived'),('ReturnsGBP','derived','decimal','GBP','Absolute negative paid line revenue sum','derived'),('NetGBP','derived','decimal','GBP','Gross minus credits','derived'),('Orders','derived','integer','invoices','Distinct positive-sale invoices; product counts not additive','derived'),('AOV_GBP','derived','decimal','GBP/invoice','Net revenue / positive-sale invoice count','derived'),
 ('PlanGrossGBP','planning','decimal','GBP','Paid merchandise gross in complete weeks minus extreme rule','derived'),('WeeklyMean','planning','decimal','units/week','52-week mean with explicit zeros','derived'),('WeeklyStd','planning','decimal','units/week','Sample SD (ddof1)','derived'),('CV','planning','decimal','ratio','WeeklyStd/WeeklyMean; NN outside scope','derived'),('ABC','planning','category','SKU','Prior cumulative revenue share80/95 thresholds','assumption'),('XYZ','planning','category','SKU','CV .5/1 thresholds','assumption'),('DailyForecast','forecast','decimal','units/day','Final observed-history selected-method planning rate','model'),('TestMAE','forecast','decimal','units/day','Mean absolute error over84 held-out days','model'),('TestRMSE','forecast','decimal','units/day','Square root of mean squared error','model'),('TestWAPE','forecast','decimal','ratio','Absolute error sum / actual demand sum; NA if zero','model'),('CostGBP','simulation','decimal','GBP/unit','Weighted selling price × cost ratio .55','simulated'),('LeadMean','simulation','decimal','days','Mean7days; inventory only, separate coarse arrival period','simulated'),('LeadStd','simulation','decimal','days','Lead SD2days; independent uncertainty assumption','simulated'),('InitialStock','simulation','integer','units','Rounded 7 days forecast; editable','simulated'),('Cube_m3','simulation','decimal','m3/unit','Deterministic .002-.005, unmeasured','simulated'),('EOQ','policy','decimal','units/order','sqrt(2DS/H), theoretical','model'),('SafetyStock','policy','decimal','units','Independent daily and lead-time variance buffer','model'),('ROP','policy','decimal','units','Forecast lead demand + safety stock','model'),('Turnover_Model','policy','decimal','turns/year','Annualized forecast / modeled average stock; not observed','model'),('AnnualCarryGBP','policy','decimal','GBP/year','Modeled average stock×unit cost×annual holding rate','model'),('MarginProxy','simulation','decimal','ratio','1-simulated cost/selling price; not actual profitability','simulated'),
 ('Order_q','decision','integer','units','Single replenishment purchase quantity','optimized'),('End1_End2','decision','continuous','units','End-of-period physical inventory','optimized'),('Lost1_Lost2','decision','continuous','units','Lost sales, bounded0 to demand; not backlog','optimized'),('BudgetGBP','simulation','decimal','GBP','72% of normal purchase requirement','simulated'),('Capacity_m3','simulation','decimal','m3','72% of normal peak inventory requirement','simulated'),('Hold14GBP','simulation','decimal','GBP/unit/period','Cost×annual rate×14/365; end inventory proxy','simulated'),('PenaltyGBP','simulation','decimal','GBP/unit','2×selling price for lost sales','simulated'),('Saving','model','decimal','ratio','(BaselineCost-OptimizedCost)/BaselineCost under same scenario','model')
]
dictionary.extend([
 ('Demand1_Demand2','simulation','integer','units/14days','Positive-half-up base rate×14, then scenario factor; one-unit residual-demand stress floor, not observed demand','simulated'),
 ('Month','derived','text','YYYY-MM','Calendar bucket; first/last source months partial','derived'),
 ('SelectedNetGBP','derived','decimal','GBP','Sum of SKU month columns in dashboard-selected inclusive month interval','derived'),
 ('RevenueShare','planning','decimal','ratio','Planning SKU gross / all planning gross','derived'),
 ('PriorCumulative','planning','decimal','ratio','Share of preceding ranked merchandise SKUs; determines ABC boundary crossing','derived'),
 ('ZeroWeekShare','planning','decimal','ratio','Share of52 complete weeks with no recorded positive demand','derived'),
 ('Split','forecast','category','day','Train224 days / validation56 / test84, chronological','derived'),
 ('DailyStd_DailyMean','planning','decimal','units/day','364-calendar-day sample SD and mean, including explicit no-sale zeros','derived'),
 ('InDateRange','derived','integer','flag','Monthly1/0 dashboard date inclusion; all-product invoice count scope','derived'),
 ('Health','policy','category','SKU','Simulated initial stock compared with modeled ROP','model'),
 ('Baseline_q','simulation','integer','units','Saved uniform-fill allocation under common budget and receipt capacity','simulated'),
 ('Balance1_Balance2','audit','decimal','units','End-start-receipts-lost+demand; must be zero','derived'),
 ('Peak1_Peak2','model','decimal','m3','Receipt-time physical warehouse volume before period demand','model')
])
with (O/'Data_Dictionary.csv').open('w',newline='',encoding='utf-8-sig') as f:
    w=csv.writer(f);w.writerow(['Field','Layer','Type','Unit','Definition','Provenance']);w.writerows(dictionary)

write('Solver_Integration.md','''
    # Native Excel integration and local acceptance

    ## Solver
    1. Windows Excel 365 > File > Options > Add-ins > Excel Add-ins > Go > Solver. Enable automatic workbook calculation. Save a working copy before Solver overwrites formula-linked decisions.
    2. Select scenario in `08_SCENARIOS!B4` (1/2/3). Original inputs are supplied in amber. Formula-linked decision cells load the corresponding certified SciPy solution.
    3. Data > Solver. Objective `07_OPTIMIZATION!$B$6`, Min. Changing cells `$I$11:$M$40` (150 cells).
    4. Constraints: `$R$11:$S$40=0`; `SUM($N$11:$N$40) <= $B$5`; `SUM($T$11:$T$40) <= $D$5`; `SUM($U$11:$U$40) <= $D$5`; `$I$11:$I$40=int`; `$I$11:$M$40>=0`; `$L$11:$L$40 <= $D$11:$D$40`; `$M$11:$M$40 <= $E$11:$E$40`.
    5. Solver's constraint dialog needs scalar cells, not typed SUM formulas. The delivered model includes live helper cells B80=SUM(N11:N40), B81=SUM(T11:T40), B82=SUM(U11:U40). Constrain B80<=B5 and B81/B82<=D5.
    6. Simplex LP, assume linear model, nonnegative variables; use integer precision and tight tolerance. The engine solves an LP with integer restrictions. Existing decision cells contain formulas; Solver replaces them with values. Restore with Load_Solution.ts before switching saved scenarios, or keep a clean copy.
    7. Under original inputs, compare objective with `08_SCENARIOS!H11:H13`, tolerance£0.01. Alternate optimum allocations are permissible. Check all residuals, nonnegativity, integer quantities, lost≤demand, budget and capacity. Save Solver setup with the workbook after local verification. This environment did not execute the native add-in.
    8. After any assumption change, re-solve both baseline (uniform allocation policy in Python) and optimized policy for a fair comparison. Existing comparison rows are snapshots. Do not report a new saving from an infeasible or stale baseline.

    ## Power Query and Power Pivot
    Create blank query CleanBundle, paste PowerQuery_Clean.m, replace SourcePath. Then create queries using `= CleanBundle[Accepted]`, `= CleanBundle[Audit]` and `= CleanBundle[DimProduct]`. FactTransactions and dimensions: connection-only plus Add to Data Model. DimDate must contain all days in the source span; add a Date-only column to FactTransactions. Relate DimProduct[StockCode]1:N FactTransactions[StockCode], DimDate[Date]1:N FactTransactions[Date]. Optional Customer dimension uses an explicit Unknown key for missing IDs. Do not infer an actual customer identity.

    Add Measures.dax to the Power Pivot calculation area. Validate measures against supplied accepted revenue and invoices before proceeding. Create native PivotTable from Data Model on a new integration sheet: rows DimDate[Month], values Gross Revenue, Return Credits, Net Revenue, Order Count, Net AOV. Insert PivotChart and genuine slicers for product/date/country. Connect slicers to relevant pivots through Report Connections. Product-level order counts must use DISTINCTCOUNT, not summed per-product counts. A slicer connected to a pivot does not automatically filter the existing formula dashboard; either use the pivot dashboard or CUBE formulas after local testing.

    ## Local tests to finish
    Open/save/reopen without repair dialog; calculate full workbook. Modern FILTER/LET/XLOOKUP in Excel365; validate outputs vs supplied report. Move selector through all3 scenarios before and after restoring formula links. Edit a cost/stock/budget input and verify stale/feasible flags. Check chart ranges and scope labels. Run PQ, refresh after one source change, verify exact cleaning parity. Check DAX totals in several filter contexts. Run Solver and compare objective/constraints. Record Excel version, date, checks and any differences in Validation_Report.md. No native feature should be marked tested until those actions succeed.
    ''')

write('Measures.dax','''
    // Paste individually as measures into Power Pivot. FactTransactions must be the accepted paid view.
    Gross Revenue := CALCULATE(SUM(FactTransactions[RevenueGBP]), FactTransactions[Quantity] > 0)
    Return Credits := -CALCULATE(SUM(FactTransactions[RevenueGBP]), FactTransactions[Quantity] < 0)
    Net Revenue := SUM(FactTransactions[RevenueGBP])
    Order Count := CALCULATE(DISTINCTCOUNT(FactTransactions[InvoiceNo]), FactTransactions[Quantity] > 0)
    Net AOV := DIVIDE([Net Revenue], [Order Count])
    Credit Rate := DIVIDE([Return Credits], [Gross Revenue])
    Units Sold := CALCULATE(SUM(FactTransactions[Quantity]), FactTransactions[Quantity] > 0)
    Returned Units := -CALCULATE(SUM(FactTransactions[Quantity]), FactTransactions[Quantity] < 0)
    // No actual profit or inventory-turnover measure is claimed: source cost and stock are absent.
    ''')
write('PowerQuery_Clean.m','''
    // CleanBundle query: returned record owns auditable and accepted views.
    // SOURCEPATH is a user-edited local path. M execution remains a desktop acceptance test.
    let
      SourcePath = "C:\\IOI\\data\\Online Retail.xlsx",
      Source = Excel.Workbook(File.Contents(SourcePath), null, true),
      Raw = Table.PromoteHeaders(Source{0}[Data], [PromoteAllScalars=true]),
      Typed = Table.TransformColumnTypes(Raw,{{"InvoiceNo",type text},{"StockCode",type text},{"Description",type text},{"Quantity",Int64.Type},{"InvoiceDate",type datetime},{"UnitPrice",type number},{"CustomerID",type text},{"Country",type text}},"en-GB"),
      Indexed = Table.AddIndexColumn(Typed,"SourceRow",2,1,Int64.Type),
      OriginalKeys = {"InvoiceNo","StockCode","Description","Quantity","InvoiceDate","UnitPrice","CustomerID","Country"},
      FirstRows = Table.Group(Indexed,OriginalKeys,{{"FirstRow",each List.Min([SourceRow]),Int64.Type}}),
      Joined = Table.NestedJoin(Indexed,OriginalKeys,FirstRows,OriginalKeys,"First",JoinKind.LeftOuter),
      Expanded = Table.ExpandTableColumn(Joined,"First",{"FirstRow"},{"FirstRow"}),
      Dup = Table.AddColumn(Expanded,"ExactDuplicate",each [SourceRow] <> [FirstRow],type logical),
      Normalized = Table.TransformColumns(Dup,{{"InvoiceNo",each if _=null then null else Text.Upper(Text.Trim(_)),type text},{"StockCode",each if _=null then null else Text.Upper(Text.Trim(_)),type text},{"Country",each if _=null then null else Text.Upper(Text.Trim(_)),type text},{"Description",each if _=null then null else Text.Trim(_),type text}}),
      Cancel = Table.AddColumn(Normalized,"IsCancellation",each [InvoiceNo]<>null and Text.StartsWith([InvoiceNo],"C"),type logical),
      Merchandise = Table.AddColumn(Cancel,"IsStockItem",each let c=[StockCode],digits=if c=null then "" else Text.Start(c,5),tail=if c=null then "" else if Text.Length(c)>=5 then Text.Range(c,5) else "" in c<>null and Text.Length(c)>=5 and Text.Length(c)<=7 and Text.Length(Text.Select(digits,{"0".."9"}))=5 and Text.Select(tail,{"A".."Z"})=tail,type logical),
      Extreme = Table.AddColumn(Merchandise,"ExtremeQuantity",each Number.Abs([Quantity])>10000,type logical),
      MissingC = Table.AddColumn(Extreme,"MissingCustomer",each [CustomerID]=null,type logical),
      MissingD = Table.AddColumn(MissingC,"MissingDescription",each [Description]=null,type logical),
      Status = Table.AddColumn(MissingD,"AuditStatus",each if [ExactDuplicate] then "exact_duplicate" else if [UnitPrice]<=0 then "nonpositive_price" else if [Quantity]=0 then "zero_quantity" else if [IsCancellation] and [Quantity]>0 then "cancellation_positive_quantity" else "accepted",type text),
      Revenue = Table.AddColumn(Status,"RevenueGBP",each [Quantity]*[UnitPrice],type number),
      DateOnly = Table.AddColumn(Revenue,"Date",each Date.From([InvoiceDate]),type date),
      Audit = Table.RemoveColumns(DateOnly,{"FirstRow"}),
      Accepted = Table.SelectRows(Audit,each [AuditStatus]="accepted"),
      ProductKeys = Table.Distinct(Table.SelectColumns(Accepted,{"StockCode"}))
    in [Audit=Audit,Accepted=Accepted,DimProduct=ProductKeys]
    ''')
write('Load_Solution.ts','''
    /** Run in Excel Automate. Restores decision links; does NOT call an optimizer. */
    function main(workbook: ExcelScript.Workbook) {
      const sh = workbook.getWorksheet("07_OPTIMIZATION");
      const formulas: string[][] = [];
      for (let i = 0; i < 30; i++) {
        formulas.push(["C", "D", "E", "F", "G"].map(c =>
          `=INDEX('08_SCENARIOS'!$${c}$20:$${c}$109,('08_SCENARIOS'!$B$4-1)*30+${i+1})`));
      }
      sh.getRange("I11:M40").setFormulas(formulas);
      workbook.getApplication().calculate(ExcelScript.CalculationType.full);
      console.log("Restored saved-scenario decision links. Input changes still require a new optimization solve.");
    }
    ''')

if '--docs-only' in sys.argv:
    print('Technical, dictionary, learning and integration documents written')
    sys.exit(0)
# PDF: seven designed portrait pages. Real metrics come only from analysis.json.
font='/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf';bold='/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf'
pdfmetrics.registerFont(TTFont('IOI',font));pdfmetrics.registerFont(TTFont('IOIB',bold))
W,H=612,765;c=canvas.Canvas(str(O/'LinkedIn_Project_Presentation.pdf'),pagesize=(W,H));c.setTitle('Industrial Operations Intelligence');c.setAuthor('Industrial Engineering Portfolio - AI-assisted')
navy='#101E31';white='#ECF3FC';teal='#19C4BA';gray='#A9BDD5'
def text(x,y,t,size=12,color=white,b=False):c.setFillColor(HexColor(color));c.setFont('IOIB' if b else 'IOI',size);c.drawString(x,y,t)
def para(txt,x,y,width=520,size=12,color=gray,leading=19):
    lines=[]
    for word in txt.split():
        if not lines or pdfmetrics.stringWidth(lines[-1]+' '+word,'IOI',size)>width:lines.append(word)
        else:lines[-1]+=' '+word
    for line in lines:text(x,y,line,size,color);y-=leading
    return y
def page(n,kicker,title,subtitle=''):
    c.setFillColor(HexColor(navy));c.rect(0,0,W,H,fill=1,stroke=0)
    text(42,721,'IOI  /  INDUSTRIAL ENGINEERING',10,teal,True);text(42,677,kicker.upper(),11,teal,True)
    y=para(title,42,640,size=30,color=white,leading=39)
    if subtitle:y=para(subtitle,42,y-14,size=12)
    c.setStrokeColor(HexColor('#2B415B'));c.line(42,53,570,53);text(42,31,'UCI Online Retail | GBP | AI-assisted engineering project',8,gray);text(541,31,f'{n:02d}/07',8,gray)
    return y-28
def panel(x,y,w,h):c.setFillColor(HexColor('#1A304B'));c.roundRect(x,y,w,h,8,fill=1,stroke=0)
def bullet(txt,y):text(43,y,'+',15,teal,True);return para(txt,64,y,width=498)-14
def metric(x,y,big,label,w=164):panel(x,y-75,w,90);text(x+14,y-7,big,22,white,True);para(label,x+14,y-33,width=w-26,size=10,leading=15)

y=page(1,'Decision support system','INDUSTRIAL OPERATIONS\nINTELLIGENCE'.replace('\n',' '),'Data-Driven Supply Chain, Inventory & Operations Optimization')
metric(42,454,'541,909','real transaction rows');metric(224,454,'30 SKUs','constrained replenishment model');metric(406,454,'3 cases','fair baseline comparisons')
y=bullet('Traceable sales data, demand forecasts and inventory decisions in an editable Excel workbook.',326)
y=bullet('A real mixed integer model solved with SciPy/HiGHS. Excel formulas expose the objective and every constraint.',y)
y=bullet('Simulated economics remain separate from observed revenue. Results are reproducible and limitations explicit.',y)
text(42,108,'NORMAL SCENARIO MODELED COST REDUCTION',10,teal,True);text(42,73,f"{d['scenarios'][0]['saving']:.2%}",30,white,True);c.showPage()

y=page(2,'Executive view','Interactive Excel dashboard','Month, product and ABC-XYZ controls. Formula-linked charts and planning KPIs.')
im=O/'09_EXECUTIVE_DASHBOARD.png'
if not im.exists():raise FileNotFoundError('Real dashboard render required before PDF generation')
ir=ImageReader(str(im));iw,ih=ir.getSize();dw=528;dh=dw*ih/iw
max_height=min(420,y-125)
if dh>max_height:dh=max_height;dw=dh*iw/ih
c.drawImage(ir,42+(528-dw)/2,y-dh,width=dw,height=dh,mask='auto');
para('Sales KPIs preserve their filter scope. Scenario costs are labeled saved simulations; input changes require a new solve.',42,83,size=10,leading=15);c.showPage()

y=page(3,'Source and audit','Real transactions. Visible cleaning.','Returns and credits are preserved. Every original row has an audit status.')
metric(42,475,f"£{a['gross_gbp']/1e6:.2f}m",'accepted gross sales');metric(224,475,f"£{a['returns_gbp']/1e6:.3f}m",'returns / credits');metric(406,475,f"£{a['net_gbp']/1e6:.2f}m",'accepted net revenue')
y=bullet(f"{a['accepted_rows']:,} paid rows retained, including {a['accepted_negative_rows']:,} negative movements.",345)
y=bullet(f"{a['exact_duplicates']:,} exact repeats removed under a stated deduplication assumption. Net sensitivity: £{a['duplicate_net_sensitivity_gbp']:,.2f}.",y)
y=bullet('Missing customer identity does not remove financial activity. Service codes remain in revenue, separate from merchandise planning.',y)
y=bullet('52 complete weeks support ABC-XYZ. Partial weeks and an extreme-volume rule affect planning only.',y)
para('Source: Chen (2015), UCI Online Retail. DOI 10.24432/C5BW33. CC BY 4.0.',42,86,size=10,leading=15);c.showPage()

y=page(4,'Demand modeling','Backtest before choosing a method.','Training-selected SKUs; validation-selected methods; separate held-out test.')
for x,num,lab in [(42,'224 days','training'),(224,'56 days','validation'),(406,'84 days','test')]:metric(x,485,num,lab)
y=bullet('Moving averages (7 / 28 days), exponential smoothing, weekly seasonal naive and Croston SBA.',353)
y=bullet('Rolling one-day-ahead predictions use only prior observations. MAE, RMSE and WAPE are reported.',y)
y=bullet('Explicit zero-sales days preserve intermittent patterns. Unknown stockouts limit interpretation of latent demand.',y)
text(42,190,'VALIDATION-SELECTED METHOD COUNTS',10,teal,True)
method=', '.join(f'{k}: {v}' for k,v in a['methods_selected'].items());para(method,42,164,size=12)
para('One year does not support a credible annual seasonal model. No multi-step accuracy claim is made.',42,85,size=10,leading=15);c.showPage()

y=page(5,'Inventory policies','Translate forecasts into stock rules.','EOQ, safety stock and reorder point calculations are inspectable Excel formulas.')
for yy,lab,formula in [(475,'EOQ','sqrt(2 × annual demand × order cost / annual holding)'),(373,'SAFETY STOCK','z × sqrt(L × demand variance + mean² × lead variance)'),(271,'REORDER POINT','forecast daily demand × mean lead time + safety stock')]:
    panel(42,yy-57,528,84);text(58,yy,lab,11,teal,True);para(formula,58,yy-25,width=490,size=12)
para('Cost ratio 55%, annual holding 25%, mean lead 7 days and lead SD 2 days are simulated. Cube and opening stock are simulated. Turnover and margin are modeled proxies.',42,162,size=12)
para('Assumptions: independent demand/lead uncertainty, stationary daily variance and normal approximation.',42,85,size=10,leading=15);c.showPage()

y=page(6,'Operations research','150 variables. Real constraints.','A two-period, 30-SKU mixed integer replenishment model.')
panel(42,455,528,94);text(58,515,'MINIMIZE',11,teal,True);para('Purchase cost + end-inventory holding cost + lost-sales penalty',58,486,width=490,size=16,color=white,leading=24)
y=bullet('30 integer order quantities, 60 ending stocks and 60 lost-sales variables.',422)
y=bullet('Stock balance in both periods. Nonnegative variables. Lost sales bounded by demand.',y)
y=bullet('Common purchasing budget and receipt-time peak warehouse capacity for both policies.',y)
y=bullet('Independent inventory simulation reconstructs objective components and verifies feasibility.',y)
para('SciPy/HiGHS solves all three cases. Native Excel Solver setup is supplied for local execution; the add-in was not executed in this environment.',42,111,size=11);c.showPage()

y=page(7,'Results and boundaries','Compare under the same conditions.','Uniform-fill baseline vs optimized allocation. All reported savings are simulations.')
text(42,493,'SCENARIO',10,teal,True);text(238,493,'BASELINE',10,teal,True);text(354,493,'OPTIMIZED',10,teal,True);text(481,493,'SAVING',10,teal,True)
for i,x in enumerate(d['scenarios']):
    yy=456-i*56;panel(42,yy-18,528,43);text(54,yy,x['name'],11,white,True);text(238,yy,f"£{x['baseline']['total']:,.0f}",12);text(354,yy,f"£{x['optimized']['total']:,.0f}",12);text(483,yy,f"{x['saving']:.2%}",12,teal,True)
y=bullet('Editable workbook, row-level audit, forecast backtests, source code and learning guide are included.',265)
y=bullet('Power Query, DAX and Solver integration code is supplied. These native features are not embedded or claimed tested.',y)
y=bullet('Desktop Excel acceptance is still required. No observed profit, real stock or realized commercial savings are claimed.',y)
para('Portfolio skills demonstrated: data reconciliation, temporal evaluation, inventory theory, mathematical modeling and transparent decision support.',42,94,size=11);c.showPage()
c.save();print('Documentation and 7-page PDF written')
