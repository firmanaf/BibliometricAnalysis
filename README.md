# **Bibliometric Analysis – QGIS Processing Plugin**
### *End-to-End Bibliometrics, Systematic Literature Review, and Research Gap Finder*

---

### **Authors**
Firman Afrianto, Nuryantiningsih Pusporini, Annisa Dira Hariyanto, Dimas Tri Rendragraha, Johan Wahyu Panuntun, Angga Anugerah Ardana, Maya Safira, Adipandang Yudono, Muhammad Sani Roychansyah, Yori Herwangi, Kiky Permana Setiawan

### **Email Contact**
firmanafrianto@mail.ugm.ac.id

© 2025 All Rights Reserved

---

## **Overview**
**Bibliometric Analysis** is a QGIS Processing Toolbox plugin designed to automate the full workflow of **Bibliometric Analysis** and **Systematic Literature Review (SLR)** using input folders containing **RIS** or **BibTeX** files.

The plugin enables:
- Publication trend analysis
- Extraction of top journals, top authors, and top keywords
- Keyword co-occurrence networks and author co-authorship networks
- **TF–IDF–based clustering** for SLR workflows (Auto, KMeans, Spectral)
- **PRISMA-style summary** generation
- **Theme × Method × Region** research gap identification
- Keyword Gap Matrix using **Jaccard** or **PMI**
- Full **heatmap, pivot table, CSV/XLSX** outputs

Suitable for **Urban & Regional Planning**, **Geography**, **Environmental Studies**, **Social Sciences**, and various interdisciplinary research fields.

---

## **Key Features**

| Feature | Description |
|--------|-------------|
| Automatic parsing of RIS/BibTeX | Multi-pattern handling & deduplication |
| Bibliometric summary | Publication trends, top journals, authors, keywords |
| Keyword & co-authorship networks | Network analysis with centrality metrics |
| PRISMA autosummary | JSON-based screening summary |
| SLR clustering (TF-IDF) | Auto / KMeans / Spectral |
| Cluster labeling | Top weighted representative keywords |
| Research Gap Finder | Ranking based on Theme × Method × Region |
| Keyword Gap Matrix | Jaccard / PMI scoring & heatmaps |
| Multi-format export | CSV / XLSX / PNG |
| Fallback mode | Works without Excel engine |

---

## **Input Requirements**
**Folder containing:**
- `*.ris`
- `*.bib`

**Optional dictionaries:**
- `method_dictionary.csv`
- `region_dictionary.csv`

---

## **Output Products**

| Output | Format |
|--------|--------|
| Bibliometric Summary | CSV / XLSX |
| Keyword & Author Networks | PNG + CSV |
| Heatmaps | PNG |
| Gap Matrix & Ranking | CSV + PNG |
| PRISMA Summary | JSON |
| SLR Clustering Result | CSV |
| Silhouette Score | JSON |

---
### **Clone repository**
```bash
git clone https://github.com/<username>/BibliometricAnalysis.git
