# 💳 Credit Risk Scoring Tool / Kredi Risk Skoru Hesaplama (Excel + VBA)

> 🌐 **Language / Dil Options:**  
> [ 🇬🇧 English Section ](#-english-version) | [ 🇹🇷 Türkçe Bölümüne Git ](#-türkçe-versiyon)

---

## 🇬🇧 English Version

🚧 **Development Status:** This project is under active development. The current version serves as a functional prototype; planned enhancements including logistic regression transition, additional feature engineering, and dynamic thresholding will be integrated over time.

This project implements a Multiple Linear Regression-based credit risk scoring model built upon Kaggle's Credit Risk Dataset. The regression parameters were generated via Excel's Data Analysis ToolPak and integrated into an interactive VBA UserForm designed for bank branch officers. By inputting applicant age, monthly income, and requested loan amount, the tool evaluates default probability in real-time and renders automated approval decisions.

📁 **File:** `KrediRiskSkoruHesaplama.xlsm` (Excel Macro-Enabled Workbook)

---

### 📌 Table of Contents
1. [Data Preparation & Cleaning](#-1-data-preparation--cleaning)
2. [Multiple Linear Regression Modeling](#-2-multiple-linear-regression-modeling)
3. [VBA UserForm Architecture & Decision Engine](#-3-vba-userform-architecture--decision-engine)
4. [Deployment & Preservation](#-4-deployment--preservation)
5. [Usage Instructions](#-usage-instructions)
6. [Limitations & Future Improvements](#-limitations--future-improvements)

---

### 📊 1. Data Preparation & Cleaning

* **Raw Data Audit:** Evaluated Kaggle's 32,581-row `credit_risk_dataset`. Resolved date-casting issues (e.g., Excel improperly interpreting numeric values like `12.42` as date string formats like `Dec-42` in columns such as `loan_int_rate`).
* **Feature Selection:** Filtered out uninformative and corrupted attributes, selecting 3 core independent predictor variables ($X$) and 1 binary dependent target variable ($Y$):

| Variable | Column | Description |
| :--- | :--- | :--- |
| **$Y$ (Target)** | `loan_status` | Loan Status $\rightarrow$ 1 = Default / High Risk, 0 = Non-Default |
| **$X_1$** | `person_age` | Applicant Age |
| **$X_2$** | `person_income` | Annual Income |
| **$X_3$** | `loan_amnt` | Requested Loan Amount |

---

### 📈 2. Multiple Linear Regression Modeling

* **Full-Scale Sampling:** Utilized the entire dataset ($n = 32,581$) rather than a subset to ensure statistical power and valid metric estimation.
* **Excel Data Analysis ToolPak:** Executed standard Ordinary Least Squares (OLS) regression, exporting outputs dynamically into `Sheet2` (SUMMARY OUTPUT).

#### Model Metrics:
| Metric | Value |
| :--- | :--- |
| **Observations ($n$)** | 32,581 |
| **Multiple R** | 0.2078 |
| **$R^2$** | 0.0432 |
| **Significance (F)** | $\approx 0$ (Statistically significant at 99.9% confidence level) |

> 💡 **Note:** The lower $R^2$ ($\approx 4.3\%$) is expected due to restricting features to 3 highly interpretable baseline inputs. The objective was to build an explainable, operational decision support tool rather than an uninterpretable black-box model.

#### Regression Coefficients ($\beta$):
* $\beta_0$ (Intercept): `0.19813` — Base probability of default
* $\beta_1$ (`person_age`): `+0.00018` — Slight positive correlation with default risk
* $\beta_2$ (`person_income`): `-0.00000124` — Inverse relationship; higher income reduces default risk
* $\beta_3$ (`loan_amnt`): `+0.0000101` — Higher requested amounts increase default risk

#### Linear Probability Model (LPM) Equation:
$$\text{Risk Score} = \beta_0 + (\beta_1 \times \text{Age}) + (\beta_2 \times \text{Annual Income}) + (\beta_3 \times \text{Loan Amount})$$

---

### 💻 3. VBA UserForm Architecture & Decision Engine

* **Interface Design:** Developed a user-friendly VBA UserForm (`UserForm1`) comprising 3 numerical inputs (Age, Monthly Income, Requested Loan) and a dynamic outcome indicator label.
* **Algorithmic Protections & Solutions:**
  * **Data Validation:** Enforced string completion checks and `IsNumeric` guards to prevent runtime type errors.
  * **Scale Harmonization:** Automatically converts monthly user inputs into annualized values ($\text{Monthly} \times 12$) to align with the underlying regression training parameters.
  * **Boundary Control:** Implemented clamping logic to cap calculated probabilities strictly within $[0, 1]$, mitigating the standard mathematical tail vulnerability of Linear Probability Models.
  * **Visual Decision Thresholding:** Configured a benchmark default probability cutoff at $35\%$:
    * Risk Score $< 35\%$ $\rightarrow$ 🟢 **"CREDIT APPROVED"** (Green UI Accent)
    * Risk Score $\ge 35\%$ $\rightarrow$ 🔴 **"CREDIT REJECTED"** (Red UI Accent)
  * **Dynamic Coefficient Binding:** VBA fetches regression weights dynamically from cells `B17:B20` in `Sheet2`, allowing seamless model re-calibration without code alteration.

---

### 💾 4. Deployment & Preservation

The project is compiled and distributed as an **Excel Macro-Enabled Workbook (`.xlsm`)** to retain visual forms, user-defined triggers, and VBA routines.

---

### 🚀 Usage Instructions

1. Download `KrediRiskSkoruHesaplama.xlsm`.
2. Open in Microsoft Excel and select **"Enable Content"** on the security warning bar to enable macros.
3. Launch the form using the trigger button on `Sheet1` (or press `Alt + F8` and select `UserForm1`).
4. Enter **Age**, **Monthly Income**, and **Requested Loan Amount**, then click **Calculate**.

---

### ⚠️ Limitations & Future Improvements

* **Logistic Regression:** Transitioning from LPM to a standard Binary Logistic Regression framework to model non-linear probability curves.
* **Feature Expansion:** Incorporating employment duration (`person_emp_length`), credit history length, and homeownership status.
* **Parametric Thresholding:** Parameterizing the fixed $35\%$ threshold to accommodate changing institutional risk appetites.

🛠️ **Tools Used:** Microsoft Excel (Analysis ToolPak), VBA (Visual Basic for Applications)  
📊 **Dataset:** Kaggle — *Credit Risk Dataset*

---
---

## 🇹🇷 Türkçe Versiyon

🚧 **Geliştirme Durumu:** Bu proje aktif olarak geliştirilmektedir. Şu anki versiyon temel bir prototip niteliğindedir; lojistik regresyon geçişi, ek değişkenler ve parametrik risk eşiği gibi geliştirmeler zamanla eklenecektir.

Kaggle üzerinden alınan bir kredi risk veri seti kullanılarak geliştirilmiş, çoklu doğrusal regresyon tabanlı bir kredi risk skorlama modeli. Model, Excel'in Veri Çözümleme eklentisiyle üretilmiş ve sonuçları bir VBA UserForm arayüzü aracılığıyla şube çalışanının kullanımına sunulmuştur. Kullanıcı yaş, aylık gelir ve talep edilen borç miktarını girer; sistem anlık olarak temerrüt (ödeyememe) riskini hesaplayıp krediyi onaylar ya da reddeder.

📁 **Dosya:** `KrediRiskSkoruHesaplama.xlsm` (Excel Macro-Enabled Workbook)

---

### 📌 İçindekiler
1. [Veri Hazırlama ve Temizlik](#-1-veri-hazırlama-ve-temizlik-aşaması)
2. [Çoklu Doğrusal Regresyon Modellemesi](#-2-çoklu-doğrusal-regresyon-modellemesi)
3. [VBA UserForm Arayüzü ve Karar Mekanizması](#-3-vba-userform-arayüzü-ve-karar-mekanizması)
4. [Dağıtım ve Kaydetme](#-4-dağıtım-ve-kaydetme-deployment)
5. [Nasıl Kullanılır?](#-nasıl-kullanılır)
6. [Sınırlamalar ve Geliştirme Fikirleri](#-sınırlamalar-ve-geliştirme-fikirleri)

---

### 📊 1. Veri Hazırlama ve Temizlik Aşaması

* **Ham Veri Analizi:** Kaggle'dan alınan 32.581 satırlık kredi risk veri seti (`credit_risk_dataset`) incelendi. Faiz oranı (`loan_int_rate`) gibi bazı sayısal sütunlarda, Excel'in otomatik tarih/ay dönüştürme davranışından kaynaklanan hatalı format sorunları (Ara.42 gibi — Excel'in "12.42" değerini "Aralık.42" tarihine çevirmesi) tespit edildi.
* **Değişken Seçimi:** Model mimarisine sadık kalınarak hata barındıran veya modelle doğrudan ilgisi olmayan sütunlar elendi. Finansal model için en kritik 3 bağımsız değişken ($X$) ve 1 bağımlı değişken ($Y$) bir araya getirildi:

| Değişken | Excel Sütunu | Açıklama |
| :--- | :--- | :--- |
| **$Y$ (Bağımlı)** | `loan_status` | Kredi Durumu → 1 = Riskli / Temerrüt, 0 = Düzenli |
| **$X_1$** | `person_age` | Başvuru sahibinin yaşı |
| **$X_2$** | `person_income` | Yıllık gelir |
| **$X_3$** | `loan_amnt` | Talep edilen kredi (borç) miktarı |

---

### 📈 2. Çoklu Doğrusal Regresyon Modellemesi

* **Büyük Veri Gücü:** Modelin istatistiksel olarak güvenilir ve anlamlı olması için veri setinin tamamı olan **32.581 satır** regresyon analizine dahil edildi.
* **Excel Veri Çözümleme Eklentisi:** Excel'in `Data Analysis → Regression` aracı aktif edilerek model çalıştırıldı. Sonuçlar `Sheet2` sayfasındaki SUMMARY OUTPUT tablosuna otomatik olarak yazıldı.

#### Model İstatistikleri:
| Metrik | Değer |
| :--- | :--- |
| **Gözlem Sayısı ($n$)** | 32.581 |
| **Multiple R** | 0.2078 |
| **$R^2$** | 0.0432 |
| **Anlamlılık (F)** | $\approx 0$ (%99.9 güven düzeyinde anlamlı) |

> 💡 **Not:** $R^2$ değerinin düşük olması ($\approx \%4.3$) beklenen bir durumdur; çünkü model kasıtlı olarak yalnızca 3 basit ve yorumlanabilir değişkenle sınırlandırılmıştır. Amaç, karmaşık bir kara kutu değil, şube çalışanının anlayabileceği şeffaf ve açıklanabilir bir karar aracı üretmektir.

#### Katsayıların ($\beta$) Çıkarılması:
* $\beta_0$ (Sabit / Intercept): `0.19813` — Modelin taban risk seviyesi
* $\beta_1$ (`person_age`): `+0.00018` — Yaş arttıkça risk çok küçük bir oranda artıyor
* $\beta_2$ (`person_income`): `-0.00000124` — Gelir arttıkça ödememe riski düşüyor (negatif etki)
* $\beta_3$ (`loan_amnt`): `+0.0000101` — Talep edilen borç arttıkça risk artıyor

#### Elde Edilen Doğrusal Olasılık Modeli (LPM):
$$\text{Risk Skoru} = \beta_0 + (\beta_1 \times \text{Yaş}) + (\beta_2 \times \text{Yıllık Gelir}) + (\beta_3 \times \text{Borç Miktarı})$$

---

### 💻 3. VBA UserForm Arayüzü ve Karar Mekanizması

* **Arayüz Tasarımı:** Şube çalışanının kolayca veri girebileceği, sade ve dinamik bir Excel UserForm (`UserForm1`) tasarlandı. Form 3 giriş alanı (yaş, aylık gelir, borç) ve 1 sonuç etiketinden oluşuyor.
* **Akıllı Kod Mimarisi & Çözümler:**
  * **Veri Doğrulama (Girdi Kontrolü):** Boş alan kontrolü ve `IsNumeric` ile sayısal olmayan girdi engellemesi yapıldı.
  * **Ölçek Dengesi (Aylık → Yıllık Dönüşüm):** Forma girilen aylık gelir, koddaki regresyon modeline uygunluk için otomatik olarak 12 ile çarpılarak yıllık formata dönüştürülür.
  * **Sınır Kontrolü (Boundary Control):** Doğrusal olasılık modellerinin (LPM) uç değerlerde $\%0$'ın altına veya $\%100$'ün üzerine çıkma zayıflığı koddaki mantık denetimiyle 0 ile 1 arasına sabitlendi.
  * **Görsel Karar Mekanizması:** Referans risk eşiği $\%35$ olarak belirlendi:
    * Risk $< \%35$ $\rightarrow$ 🟢 **"KREDİ ONAYLANDI"** (Yeşil)
    * Risk $\ge \%35$ $\rightarrow$ 🔴 **"KREDİ REDDEDİLDİ"** (Kırmızı)
  * **Katsayıların Dinamik Okunması:** VBA kodu, katsayıları sabitlemek yerine `Sheet2` sayfasındaki hücrelerden dinamik okur. Veri seti güncellendiğinde kod değişikliğine gerek kalmaz.

---

### 💾 4. Dağıtım ve Kaydetme (Deployment)

Makroların ve UserForm arayüzünün kaybolmaması için dosya, **Excel Macro-Enabled Workbook (`.xlsm`)** formatında kaydedilmiştir.

---

### 🚀 Nasıl Kullanılır?

1. `KrediRiskSkoruHesaplama.xlsm` dosyasını indirin.
2. Excel'de açtığınızda çıkan güvenlik uyarısında **"İçeriği Etkinleştir" (Enable Content)** seçeneğine tıklayın.
3. `Sheet1` sayfasındaki butona tıklayarak (veya `Alt+F8` ile `UserForm1`'i açarak) formu başlatın.
4. Formdaki 3 alanı doldurun (**Yaş**, **Aylık Gelir**, **Talep Edilen Borç**) ve **Hesapla** butonuna basın.

---

### ⚠️ Sınırlamalar ve Geliştirme Fikirleri

* **Lojistik Regresyon Geçişi:** Doğrusal Olasılık Modeli (LPM) yerine Lojistik Regresyon kullanılarak model doğruluğu artırılabilir.
* **Değişken Çeşitliliği:** Kredi geçmişi, istihdam süresi (`person_emp_length`) ve ev sahipliği durumu gibi değişkenler eklenebilir.
* **Parametrik Risk Eşiği:** $\%35$'lik sabit eşik, bankanın risk iştahına göre dinamik hale getirilebilir.

🛠️ **Kullanılan Araçlar:** Microsoft Excel (Analysis ToolPak), VBA (Visual Basic for Applications)  
📊 **Veri Seti:** Kaggle — *Credit Risk Dataset*
