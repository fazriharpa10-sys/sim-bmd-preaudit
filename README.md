# 🏛️ SIM-BMD Control & Pre-Audit System (Regional Government Level)

An automated regional asset (*Barang Milik Daerah / BMD*) internal control, reconciliation, and pre-audit companion prototype built to bridge local government financial systems (**SIPD** and **e-BMD**) and minimize recurring audit findings by the Audit Board of Indonesia (**BPK**).

🔗 **Live Interactive Prototype:** [Access SIM-BMD Web App](https://streamlit.app) *(Replace with your active `.streamlit.app` URL)*

---

## 🎯 Background & Problem Statement
In regional government financial management—particularly across archipelagic districts—fragmented records between treasury disbursements, capital expenditure realizations (**SIPD**), and fixed asset registers (**e-BMD**) often cause manual reconciliation delays, unrecorded assets, and compliance red flags during external audits. This prototype serves as a lightweight, data-driven internal control middleware aligned with Indonesian regulations (**Permendagri No. 108/2016** and **Permendagri No. 7/2024**).

## ✨ Key Modules & Features
1. **📊 Executive Consolidation Dashboard:** Real-time summary of acquisition values, accumulated depreciation, and net book values across regional agencies (*OPD* and *UPTD*).
2. **🚨 Automated Pre-Audit Red Flag Detection:** SQL-driven rule engine that automatically flags severely damaged assets (*Rusak Berat*) still recorded under intracomptable fixed assets, capitalization threshold discrepancies, and uncertified government land (*KIB A*).
3. **⚖️ Automated SIPD vs. e-BMD Reconciliation Engine:** Python (`Pandas`) matching engine that cleans raw Excel exports, reconciles capital expenditure *SP2D* records against *e-BMD* asset additions, and exports multi-sheet audit working papers (`.xlsx`).
4. **➕ Smart Asset Acquisition Entry:** Automated classification between intracomptable and extracomptable assets based on regulatory capitalization thresholds.
5. **🏷️ Cloud Visual QR Labeling & Legal Safeguards:** Generates printable QR code stickers linked to cloud-hosted asset profiles (including physical photos) for mobile field verification, alongside land certificate (*KIB A*) and vehicle tax/STNK (*KIB B*) expiry monitoring.

## 🛠️ Tech Stack
* **Database & Audit Views:** SQLite / Relational SQL (`bmd_pemda.db`)
* **Data Processing & Reconciliation:** Python, Pandas, OpenPyXL
* **Web Interface & Cloud Deployment:** Streamlit, Streamlit Community Cloud
* **Physical Asset Tagging:** Python `qrcode` & Pillow

## ⚠️ Data Privacy Disclaimer
All records stored in the public repository database (`bmd_pemda.db`) are **synthetic/simulated datasets** created strictly for functional demonstration and academic/scholarship portfolio purposes. No confidential government data is exposed.

---

## 👨‍💻 Author & Developer
**[Harpa Fazri]**  
Accounting & Regional Financial Management Practitioner  
Regional Financial and Asset Management Agency (*BKAD*), Alor Regency, East Nusa Tenggara, Indonesia  
*GitHub:* [@fazriharpa10-sys](https://github.com)
