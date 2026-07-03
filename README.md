💳 Basit Kredi Risk Skoru Hesaplama (Excel + VBA)

Kaggle üzerinden alınan bir kredi risk veri seti kullanılarak geliştirilmiş, çoklu doğrusal regresyon tabanlı bir kredi risk skorlama modeli. Model, Excel'in Veri Çözümleme eklentisiyle üretilmiş ve sonuçları bir VBA UserForm arayüzü aracılığıyla şube çalışanının kullanımına sunulmuştur. Kullanıcı yaş, aylık gelir ve talep edilen borç miktarını girer; sistem anlık olarak temerrüt (ödeyememe) riskini hesaplayıp krediyi onaylar ya da reddeder.


📁 Dosya: KrediRiskSkoruHesaplama.xlsm (Excel Macro-Enabled Workbook)




📌 İçindekiler


Veri Hazırlama ve Temizlik
Çoklu Doğrusal Regresyon Modellemesi
VBA UserForm Arayüzü ve Karar Mekanizması
Dağıtım ve Kaydetme
Nasıl Kullanılır?
Sınırlamalar ve Geliştirme Fikirleri



📊 1. Veri Hazırlama ve Temizlik Aşaması


Ham Veri Analizi: Kaggle'dan alınan 32.581 satırlık kredi risk veri seti (credit_risk_dataset) incelendi. Faiz oranı (loan_int_rate) gibi bazı sayısal sütunlarda, Excel'in otomatik tarih/ay dönüştürme davranışından kaynaklanan hatalı format sorunları (Ara.42 gibi — Excel'in "12.42" değerini "Aralık.42" tarihine çevirmesi) tespit edildi.
Değişken Seçimi: Model mimarisine sadık kalınarak hata barındıran veya modelle doğrudan ilgisi olmayan sütunlar elendi. Finansal model için en kritik 3 bağımsız değişken (X) ve 1 bağımlı değişken (Y) bir araya getirildi:


DeğişkenExcel SütunuAçıklamaY (Bağımlı)loan_statusKredi Durumu → 1 = Riskli / Temerrüt, 0 = DüzenliX₁person_ageBaşvuru sahibinin yaşıX₂person_incomeYıllık gelirX₃loan_amntTalep edilen kredi (borç) miktarı


📈 2. Çoklu Doğrusal Regresyon Modellemesi


Büyük Veri Gücü: Modelin istatistiksel olarak güvenilir ve anlamlı olması için örneklem ilk 100 satırla sınırlı tutulmadı; veri setinin tamamı olan 32.581 satır regresyon analizine dahil edildi.
Excel Veri Çözümleme Eklentisi: Excel'in Data Analysis → Regression aracı aktif edilerek model çalıştırıldı. Sonuçlar Sheet2 sayfasındaki SUMMARY OUTPUT tablosuna otomatik olarak yazıldı.
Model İstatistikleri:


MetrikDeğerGözlem Sayısı (n)32.581Multiple R0,2078R Kare0,0432Anlamlılık (F)≈ 0 → %99,9 güven düzeyinde anlamlı


Not: R² değerinin düşük olması (~%4,3) beklenen bir durumdur; çünkü model kasıtlı olarak yalnızca 3 basit ve yorumlanabilir değişkenle sınırlandırılmıştır. Amaç, karmaşık bir kara kutu değil, şube çalışanının anlayabileceği şeffaf ve açıklanabilir bir karar aracı üretmektir.




Katsayıların (β) Çıkarılması: Regresyon sonucunda elde edilen ağırlıklar, beklenen finansal mantıkla tam uyumlu çıktı:


KatsayıDeğişkenDeğerYorumβ₀ (Sabit)Intercept0,19813Modelin taban risk seviyesiβ₁person_age+0,00018Yaş arttıkça risk çok küçük bir oranda artıyorβ₂person_income−0,00000124Gelir arttıkça ödememe riski düşüyor (negatif etki)β₃loan_amnt+0,0000101Talep edilen borç arttıkça risk artıyor

Elde edilen doğrusal olasılık modeli:

Risk Skoru = β0 + (β1 × Yaş) + (β2 × Yıllık Gelir) + (β3 × Borç Miktarı)


💻 3. VBA UserForm Arayüzü ve Karar Mekanizması


Arayüz Tasarımı: Şube çalışanının kolayca veri girebileceği, sade ve dinamik bir Excel UserForm (UserForm1) tasarlandı. Form 3 giriş alanı (yaş, aylık gelir, borç) ve 1 sonuç etiketinden oluşuyor; bir komut butonuna (CommandButton1) basıldığında hesaplama tetikleniyor.
Akıllı Kod Mimarisi — Butonun arkasındaki VBA'da uygulanan kritik çözümler:

Veri Doğrulama (Girdi Kontrolü):

Alanlardan herhangi biri boş bırakılırsa işlem durdurulur ve kullanıcı uyarılır.
Girilen değerler sayısal değilse (IsNumeric kontrolü) işlem iptal edilir; harf/karakter girişine izin verilmez.



Ölçek Dengesi (Aylık → Yıllık Dönüşüm): Kullanıcı forma aylık gelir girerken, regresyon modeli veri setindeki yıllık gelir üzerine kurulu olduğu için, kod içinde girilen değer otomatik olarak 12 ile çarpılarak yıllık bazda modele uygun hale getirilir. Bu adım atlanırsa model ciddi biçimde sapardı.
Sınır Kontrolü (Boundary Control): Doğrusal olasılık modellerinin bilinen bir zayıflığı, uç değerlerde olasılığın matematiksel olarak %0'ın altına veya %100'ün üzerine çıkabilmesidir. Kod, hesaplanan risk skorunu 0 ile 1 arasına sabitler:

Risk < 0 ise → %0.00
Risk > 1 ise → %100.00



Görsel Karar Mekanizması: Belirlenen %35 risk eşiği (threshold) referans alınarak sistem anında karar verir:

Risk < %35 → 🟢 "KREDİ ONAYLANDI" (yeşil arka plan)
Risk ≥ %35 → 🔴 "KREDİ REDDEDİLDİ" (kırmızı arka plan)


Sonuç etiketinde hesaplanan risk yüzdesi de (%12.45 formatında) kullanıcıya gösterilir.



Katsayıların Dinamik Okunması: VBA kodu, regresyon katsayılarını sabit (hardcoded) olarak değil, Sheet2 sayfasındaki hücrelerden (B17:B20) dinamik olarak okur. Bu sayede veri seti güncellenip regresyon yeniden çalıştırıldığında, form kodunda hiçbir değişiklik yapmaya gerek kalmadan model otomatik olarak güncellenmiş olur.



💾 4. Dağıtım ve Kaydetme (Deployment)

Makroların ve UserForm arayüzünün kaybolmaması için dosya, Excel Macro-Enabled Workbook (.xlsm) formatında kaydedildi. Standart .xlsx formatı VBA kodlarını desteklemediğinden ve sessizce silebileceğinden, dağıtım için bu format tercih edilmiştir.


🚀 Nasıl Kullanılır?


KrediRiskSkoruHesaplama.xlsm dosyasını indirin.
Excel'de açtığınızda görünen güvenlik uyarısında "İçeriği Etkinleştir" (Enable Content) seçeneğine tıklayın (makroların çalışması için gereklidir).
Sheet1 sayfasındaki butona tıklayarak (veya Alt+F8 ile UserForm1'i açarak) formu başlatın.
Formdaki 3 alanı doldurun:

Yaş
Aylık Gelir
Talep Edilen Borç Miktarı



Hesapla butonuna basın. Sonuç anında risk yüzdesi ve onay/red kararıyla birlikte ekranda görünecektir.



⚠️ Sınırlamalar ve Geliştirme Fikirleri


Doğrusal Olasılık Modeli (LPM) kullanıldığı için R² değeri görece düşüktür; ileride Lojistik Regresyon (logistic regression) ile model doğruluğu artırılabilir.
Şu an yalnızca 3 değişken kullanılıyor; kredi geçmişi, istihdam süresi (person_emp_length) veya ev sahipliği durumu gibi değişkenler modele eklenerek başarı oranı artırılabilir.
%35'lik risk eşiği sabit olarak koda yazılmıştır; bankanın risk iştahına göre bu değer parametrik hale getirilebilir.



🛠️ Kullanılan Araçlar


Microsoft Excel (Veri Çözümleme / Analysis ToolPak eklentisi)
VBA (Visual Basic for Applications)
Veri seti: Credit Risk Dataset – Kaggle
