Private Sub CommandButton1_Click()
    ' ==========================================
    ' 1. DEĞİŞKEN TANIMLAMALARI (HAFIZA YÖNETİMİ)
    ' ==========================================
    Dim wsKatsayi As Worksheet     ' Regresyon çıktılarının olduğu Excel sayfasını tutacak değişken
    Dim b0 As Double               ' Regresyon modelinin sabit terimi (Intercept - Kesişim)
    Dim b1 As Double               ' Müşteri yaşının ağırlık katsayısı (person_age)
    Dim b2 As Double               ' Yıllık gelirin ağırlık katsayısı (person_income)
    Dim b3 As Double               ' Mevcut borç miktarının ağırlık katsayısı (loan_amnt)
    
    Dim yas As Double              ' Kullanıcının arayüze gireceği yaş değeri
    Dim gelir As Double            ' Kullanıcının arayüze gireceği aylık gelir değeri
    Dim yillikGelir As Double      ' Regresyon modeline uyum sağlaması için hesaplanacak yıllık gelir
    Dim borc As Double             ' Kullanıcının arayüze gireceği mevcut borç miktarı
    
    Dim riskSkoru As Double        ' Regresyon formülünden çıkacak nihai ödememe risk olasılığı (%)
    Dim esikDeger As Double        ' Bankanın onay/red sınırını belirleyen baraj risk oranı
    
    ' Regresyon analizi sonucunda açılan ve katsayıları içeren sayfayı tanımlıyoruz
    Set wsKatsayi = ThisWorkbook.Sheets("Sheet2")
    
    ' ==========================================
    ' 2. VERİ DOĞRULAMA KATMANI (CRISIS MANAGEMENT)
    ' ==========================================
    ' Kontrol A: Arayüzdeki 3 metin kutusundan (TextBox) herhangi biri boş bırakılmış mı?
    If Me.TextBox1.Text = "" Or Me.TextBox2.Text = "" Or Me.TextBox3.Text = "" Then
        MsgBox "Lütfen tüm alanları doldurunuz!", vbExclamation, "Eksik Veri Girdisi"
        Exit Sub ' Boşluk varsa işlemi iptal et ve döngüden çık
    End If
    
    ' Kontrol B: Girilen değerlerin içinde harf veya geçersiz karakter var mı? (Sayısal kontrolü)
    If Not IsNumeric(Me.TextBox1.Text) Or Not IsNumeric(Me.TextBox2.Text) Or Not IsNumeric(Me.TextBox3.Text) Then
        MsgBox "Lütfen sadece sayısal değerler giriniz!", vbCritical, "Hatalı Veri Girdisi"
        Exit Sub ' Sayısal değilse işlemi iptal et ve döngüden çık
    End If
    
    ' ==========================================
    ' 3. GİRDİLERİ VE KATSAYILARI AKTARMA
    ' ==========================================
    ' Arayüzden gelen metin formatındaki verileri sayısal (Double) formata çevirerek hafızaya alıyoruz
    yas = CDbl(Me.TextBox1.Text)
    gelir = CDbl(Me.TextBox2.Text)
    borc = CDbl(Me.TextBox3.Text)
    
    ' Kaggle veri setinde gelir yıllık bazdaydı; şube çalışanı ise forma aylık girer.
    ' İstatistiki modelin sapmaması için aylık geliri 12 ile çarparak yıllık modele uygun hale getiriyoruz.
    yillikGelir = gelir * 12
    
    ' Excel'in ürettiği Regresyon tablosundan (Sheet2) sihirli katsayıları dinamik olarak çekiyoruz
    b0 = wsKatsayi.Range("B17").Value ' Intercept (Sabit Sayı) -> Örn: 0.1981
    b1 = wsKatsayi.Range("B18").Value ' Yaş katsayısı         -> Örn: 0.00018
    b2 = wsKatsayi.Range("B19").Value ' Gelir katsayısı        -> Örn: -0.0000012
    b3 = wsKatsayi.Range("B20").Value ' Borç katsayısı         -> Örn: 0.0000101
    
    ' ==========================================
    ' 4. İSTATİSTİKSEL MODEL SKOR HESAPLAMA
    ' ==========================================
    riskSkoru = b0 + (yas * b1) + (yillikGelir * b2) + (borc * b3)
    
    ' --- YENİ EKLENEN SINIR KONTROLÜ ---
    ' Olasılığın eksiye düşmesini engelliyoruz (Uç gelirlerde koruma sağlar)
    If riskSkoru < 0 Then riskSkoru = 0
    ' Olasılığın %100'ü aşmasını engelliyoruz
    If riskSkoru > 1 Then riskSkoru = 1
    ' -----------------------------------

    ' ==========================================
    ' 5. KARAR MEKANİZMASI VE ARAYÜZ RENKLENDİRME
    ' ==========================================
    esikDeger = 0.35
    
    ' Eğer hesaplanan risk olasılığı bankanın baraj değerinden küçükse: KREDİ ONAYLANIR
    If riskSkoru < esikDeger Then
        ' Sonuç kutusunun metnini güncelle ve risk yüzdesini formatla (Örn: %12.45)
        Me.Label4.Caption = "KREDİ ONAYLANDI" & vbCrLf & "Risk Olasılığı: %" & Format(riskSkoru * 100, "0.00")
        Me.Label4.BackColor = RGB(46, 204, 113) ' Arka planı şık bir yeşil yap (Onay rengi)
        Me.Label4.ForeColor = vbWhite            ' Yazı rengini beyaz yap (Okunabilirlik için)
        
    ' Eğer risk olasılığı %35 veya daha yüksekse: KREDİ REDDEDİLDİ
    Else
        ' Sonuç kutusunun metnini risk uyarısıyla birlikte güncelle
        Me.Label4.Caption = "KREDİ REDDEDİLDİ" & vbCrLf & "Risk Olasılığı: %" & Format(riskSkoru * 100, "0.00")
        Me.Label4.BackColor = RGB(231, 76, 60)  ' Arka planı şık bir kırmızı yap (Red rengi)
        Me.Label4.ForeColor = vbWhite            ' Yazı rengini beyaz yap
    End If
End Sub
