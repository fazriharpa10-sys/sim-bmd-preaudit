# 🏛️ SIM-BMD Control & Pre-Audit System (Regional Government Level)

An automated regional asset (*Barang Milik Daerah / BMD*) internal control, working-paper automation, and pre-audit companion prototype designed to bridge regional treasury/accounting general ledgers (**SIPD**) with manual asset working papers (**KIB A–F**) and minimize recurring audit findings by the Audit Board of Indonesia (**BPK**).

🔗 **Live Interactive Prototype:** [Access SIM-BMD Web App](https://streamlit.app) *(Ganti dengan URL `.streamlit.app` aktif milikmu)*

---

## 🎯 Background & Problem Statement
In regional government financial management—particularly across archipelagic districts—reconciling capital expenditure disbursements from **SIPD** general ledgers with manual asset working papers (**KIB A–F**) across accounting and asset divisions is labor-intensive and prone to human error. Contract payments split across multiple installment terms (*termin*) and funding sources (*SILPA* vs. current-year budget) often require days of manual sorting prior to financial statement (*LKPD*) compilation and external BPK audits. This prototype acts as a lightweight, data-driven internal control middleware aligned with Indonesian regulations (**Permendagri No. 108/2016** and **Permendagri No. 7/2024**).

## ✨ Key Modules & Features
1. **📊 Executive Consolidation Dashboard:** Real-time summary of acquisition values, accumulated depreciation, and net book values across regional agencies (*OPD* and *UPTD*).
2. **🚨 Automated Pre-Audit Red Flag Detection:** SQL-driven rule engine that automatically flags severely damaged assets (*Rusak Berat*) still recorded under intracomptable fixed assets, capitalization threshold discrepancies, and uncertified government land (*KIB A*).
3. **⚖️ Automated SIPD General Ledger Parser & KIB A–F Working Paper Generator:** Python (`Pandas` & `OpenPyXL`) engine that parses raw SIPD capital expenditure ledgers, sorts transactions chronologically, extracts contractor names (*CV/PT*) and sub-unit locations (*schools/health centers*), merges multi-term installments per project package, separates **SILPA** vs. **New Capital Expenditure (*BM Baru*)**, and exports a formatted 6-sheet Excel working paper (**KIB A – KIB F**) ready for LRA reconciliation.
4. **➕ Smart Asset Acquisition Entry:** Automated classification between intracomptable and extracomptable assets based on regulatory capitalization thresholds.
5. **🏷️ Cloud Visual QR Labeling & Legal Safeguards:** Generates printable QR code stickers linked to public cloud-hosted asset profiles (including physical photos) for mobile field verification via cellular data, alongside land certificate (*KIB A*) and vehicle tax/STNK (*KIB B*) expiry monitoring.

## 🛠️ Tech Stack
* **Database & Audit Views:** SQLite / Relational SQL (`bmd_pemda.db`)
* **Data Processing & Working Paper Automation:** Python, Pandas, OpenPyXL (`sipd_parser.py`, `excel_builder.py`)
* **Web Interface & Cloud Deployment:** Streamlit, Streamlit Community Cloud
* **Physical Asset Tagging:** Python `qrcode` & Pillow

## ⚠️ Data Privacy Disclaimer
All records stored in the public repository database (`bmd_pemda.db`) are **synthetic/simulated datasets** created strictly for functional demonstration and academic/scholarship portfolio purposes. Actual regional accounting ledgers are processed strictly offline on local workstations.

---

## 👨‍💻 Author & Developer
**[Harpa fazri bin mucklis ola]**  
Accounting, Treasury & Regional Asset Practitioner  
Regional Financial and Asset Management Agency (*BKAD*), Alor Regency, East Nusa Tenggara, Indonesia  
*GitHub:* [@fazriharpa10-sys](https://github.com)
