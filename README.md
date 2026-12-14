# Prostat Kanserinde Mikroarray Gen Ekspresyon Analizi (GSE200879)

İstanbul Topkapı Üniversitesi • Mühendislik ve Doğa Bilimleri Fakültesi • Yazılım Mühendisliği  
**Ders:** FET407 – Biyoinformatiğe Giriş (Güz Dönemi) • **Öğretim Elemanı:** Dr. Öğr. Üyesi Mahsa Torkamanian Afshar

Bu proje, NCBI Gene Expression Omnibus (GEO) veri tabanından alınan **GSE200879** prostat kanseri mikroarray veri seti üzerinde tümör ve normal prostat dokuları arasındaki gen ekspresyon farklarını (DEG), görselleştirmeleri ve protein-protein etkileşim ağını incelemektedir.

### Grup Üyeleri

| Grup No | Öğrenci No | Adı Soyadı |
| :---: | :---: | :--- |
| **15** | `22040301100` | MOHAMAD HUSSEIN |
| **15** | `22040301167` | MOHAMAD HADDAD |
| **15** | `23040301040` | İLHAN YANMAZ |

---

## 1. Veri Seti ve Analiz Özeti

| Özellik | Değer |
| :--- | :--- |
| **Kanser Türü** | Prostat Kanseri (*Homo sapiens*) |
| **GEO Erişim No** | [`GSE200879`](https://www.ncbi.nlm.nih.gov/geo/query/acc.cgi?acc=GSE200879) |
| **Platform** | `GPL32170` – Affymetrix Human Transcriptome Array 2.0 (16.202 prob seti) |
| **Örnekler (137 GSM)** | **Tumor:** 128 örnek (115 primer tümör + 13 hormona dirençli) • **Normal:** 9 sağlıklı prostat dokusu |
| **İstatistiksel Yöntem** | NCBI GEO2R (`limma` moderated t-test, Benjamini-Hochberg FDR düzeltmesi) |
| **Karşılaştırma ve Eşik** | `Tumor vs Normal` (`Tümör − Normal`) • `adj.P.Val < 0.05` ve `log2FC ≥ +1` veya `log2FC ≤ −1` |
| **Anlamlı Gen Sayısı** | 538 anlamlı prob seti (118 artan, 420 azalan) → **482 benzersiz gen** (94 artan, 388 azalan) |

---

## 2. Grafikler

### 2.1 Boxplot (Normalizasyon Kontrolü)
![Boxplot](boxplot.png)

### 2.2 PCA (Temel Bileşen Analizi)
![PCA](pca.png)

### 2.3 Volcano Plot (Değişim ve Anlamlılık)
![Volcano Plot](volcano.jpg)

### 2.4 Heatmap (En Önemli 10 Gen)
![Heatmap](heatmap.png)

---

## 3. En Önemli 10 Gen (5 Upregulated + 5 Downregulated)

Protein kodlayan ve tekrar/belirsiz kayıtları temizlenmiş listeden `adj.P.Val` değerine göre seçilen en anlamlı 5 artan ve 5 azalan gen:

| # | Gene Symbol | log2FC | Kat Değişimi | adj.P.Val | Durum |
| :---: | :--- | :---: | :---: | :---: | :--- |
| **1** | **HPN** | `+1.924` | 3.79 kat artış | `3.85e-10` | Upregulated (Artmış) |
| **2** | **SIM2** | `+2.061` | 4.17 kat artış | `4.40e-09` | Upregulated (Artmış) |
| **3** | **ARHGEF38** | `+1.386` | 2.61 kat artış | `3.57e-08` | Upregulated (Artmış) |
| **4** | **NETO2** | `+1.800` | 3.48 kat artış | `8.63e-07` | Upregulated (Artmış) |
| **5** | **BICD1** | `+1.268` | 2.41 kat artış | `2.04e-06` | Upregulated (Artmış) |
| **6** | **DUOXA1** | `-1.386` | 2.61 kat azalış | `3.19e-16` | Downregulated (Azalmış) |
| **7** | **STAC** | `-1.652` | 3.14 kat azalış | `4.16e-16` | Downregulated (Azalmış) |
| **8** | **C2orf88** | `-1.419` | 2.67 kat azalış | `4.54e-16` | Downregulated (Azalmış) |
| **9** | **KRT4** | `-1.175` | 2.26 kat azalış | `7.72e-14` | Downregulated (Azalmış) |
| **10** | **CYP4B1** | `-1.670` | 3.18 kat azalış | `2.98e-13` | Downregulated (Azalmış) |

---

## 4. STRING Protein-Protein Etkileşim Ağı

![STRING Network](string_network.png)

Seçilen 10 protein arasında doğrudan etkileşim gözlenmemiş (`0` etkileşim), `+More` ile 1. derece etkileşim ortakları eklendiğinde **15 protein ve 7 etkileşim** (`KRT4–RNF208–CYP4B1`, `HPN–TMPRSS11F`, `STAC–KIR3DL3–TRIM45`, `SIM2–FOXR2`) ortaya çıkmıştır.

---

## 5. Proje Dosyaları ve Yeniden Çalıştırma

* [FET407_Final_Raporu_GSE200879.pdf](FET407_Final_Raporu_GSE200879.pdf) — Final proje raporu (PDF, tarayıcıdan doğrudan okunabilir)
* `FET407_Final_Raporu_GSE200879.docx` — Final proje raporu (Word)
* `FET407_Final_Sunumu_Grup15_GSE200879.pptx` — 11 slaytlık grup sunumu (PowerPoint)

```bash
python -m venv .venv
.venv\Scripts\pip install -r requirements.txt
.venv\Scripts\python generate_plots.py
.venv\Scripts\python build_report.py
.venv\Scripts\python build_presentation.py
```
