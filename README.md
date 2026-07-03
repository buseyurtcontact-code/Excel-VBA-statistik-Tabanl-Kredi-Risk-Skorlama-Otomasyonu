TASLAK: 
Bu proje, bir bankanın kredi başvuru ve değerlendirme süreçlerini simüle eden, arka planında istatistiksel modelleme (regresyon katsayıları) barındıran ve ön yüzünde Excel VBA (Makro) ile geliştirilmiş dinamik bir karar destek aracıdır.Projenin temel amacı; karmaşık veri analizlerini şube çalışanlarının veya risk analistlerinin tek tuşla kullanabileceği, pratik ve kullanıcı dostu bir arayüze (UserForm) dönüştürmektir.🛠️ Kullanılan Teknolojiler ve YöntemlerExcel & Excel Formülleri: Ham verilerin saklanması, veri temizliği ve ön işleme.Excel Veri Analiz Araçları (Data Analysis): Geçmiş müşteri verileri üzerinden doğrusal/lojistik regresyon analizi ve katsayı tespiti.VBA (Visual Basic for Applications): Kullanıcı arayüzü (UserForm) tasarımı, karar mekanizması algoritmaları ve otomatik raporlama döngüleri.📂 Proje Mimarisi ve Veri YapısıProje tek bir Excel makro dosyası (.xlsm) içerisinde üç temel katmandan oluşur:1. Veri Katmanı (Veri Sayfası)Modelin eğitilmesi ve katsayıların çıkarılması için kullanılan 100 satırlık örnek müşteri veri seti.Müşteri ID: Benzersiz tanımlayıcı.Yaş: Müşterinin yaşı.Aylık Gelir: Müşterinin belgelenebilir net geliri.Mevcut Borç: Müşterinin diğer finansal kurumlardaki toplam borcu.Kredi Durumu: Geçmişte krediyi düzgün ödeyip ödemediği bilgisi (Kriter değişken).2. Analitik Katman (Model_Katsayilari Sayfası)Excel Regresyon aracı ile çalıştırılan analiz sonucu elde edilen istatistiksel ağırlıklar. Makro, skor hesaplarken bu sayfadaki matematiksel katsayıları referans alır.3. Arayüz Katmanı (VBA UserForm)Kullanıcının teknik kodları görmeden veri girişi yapabileceği şık ve interaktif ekran.💻 Algoritma ve Çalışma MantığıKullanıcı arayüz üzerinden yeni bir müşterinin bilgilerini girip "Skorla ve Değerlendir" butonuna bastığında arka planda şu adımlar gerçekleşir:Veri Doğrulama: Girilen değerlerin sayısal olup olmadığı ve boş bırakılıp bırakılmadığı kontrol edilir.Skor Hesaplama: İstatistiksel modelden gelen katsayılar kullanılarak müşterinin risk skoru dinamik olarak hesaplanır:$$\text{Kredi Skoru} = (\text{Gelir} \times \beta_1) - (\text{Borç} \times \beta_2) + (\text{Yaş} \times \beta_3)$$Karar Mekanizması:Skor $\ge$ Eşik Değer (Örn: 50): Sistem yeşil renkli "KREDİ ONAYLANDI" uyarısı verir.Skor $<$ Eşik Değer: Sistem kırmızı renkli "KREDİ REDDEDİLDİ" uyarısı verir ve risk nedenini belirtir.# Excel-VBA-statistik-Tabanl-Kredi-Risk-Skorlama-Otomasyonu


Yaş kutusu için: txtYas

Gelir kutusu için: txtGelir

Borç kutusu için: txtBorc

Hesaplama butonu için: btnHesapla

Sonuç ekranı için: lblSonuc

