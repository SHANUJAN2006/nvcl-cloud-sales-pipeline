# ☁️ Cloud-Based Multi-Sheet Inventory & Sales Analytics App

An end-to-end cloud-deployed web application built using **Python**, **GitHub Cloud**, and **Streamlit Cloud** to automate daily stock tracking, multi-sheet Excel parsing, and monthly/annual fast-moving product analytics.

---

## 🌐 Live Cloud Application
👉 **[Click Here to Open the Live Web App](https://streamlit.app)**

---

## 📌 Project Summary
Traditional inventory management relies on complex, multi-sheet Excel (`.xls`) files where daily sales deductions (`-`) and order points are tracked manually across different product categories. 

I engineered this **Cloud-Native Data Pipeline & Web Application** to:
1. Store and version-control raw Excel datasets securely in **GitHub Cloud**.
2. Automatically clean, forward-fill merged headers, and parse multiple Excel sheets (`Stock`, `Colo Roofing`, `Cladding`, `STOCK ITEM`, `Net`, `GI Wire`, etc.) using **Python & Pandas**.
3. Deploy a real-time, mobile-friendly interactive dashboard on **Streamlit Community Cloud** with zero server maintenance cost.

---

## ✨ Key Features & Capabilities
* **📊 12-Month & Annual Sales Analytics:** Automatically aggregates daily negative (`-`) stock deductions by date to calculate exact monthly and yearly sales volumes.
* **🔥 Fast-Moving Product Ranking:** Ranks products from highest to lowest sales velocity with interactive bar charts to identify top-performing items instantly.
* **📑 Multi-Sheet Dynamic Explorer:** Seamlessly switch between different Excel sheets (`Stock`, `Colo Roofing`, `Cladding`, `STOCK ITEM`, `NORMAL ITEMS`, `ORDER ITEMS`) with one click.
* **🔍 Live Stock & Order Point Monitor:** Filters items that have reached their **`Order Point`** versus **`OK`** status, allowing instant inventory replenishment decisions.
* **📥 One-Click Report Export:** Download cleaned monthly or annual sales reports directly as `.csv` files.

---

## 🛠️ Tech Stack & Cloud Architecture
* **Programming Language:** Python 3
* **Data Engineering & Parsing:** Pandas, XLRD, OpenPyXL
* **Web Application Framework:** Streamlit
* **Cloud Storage & CI/CD:** GitHub (Automatic continuous deployment on file updates)
* **Cloud Hosting:** Streamlit Community Cloud

---

## 📂 Repository Structure
```text
nvcl-cloud-sales-pipeline/
├── 01 - VAVUNIYA STOCK ON - 30.11.2026.xls  # Multi-sheet inventory & daily sales dataset
├── app.py                                   # Complete Python & Streamlit cloud web application
├── requirements.txt                         # Cloud environment dependencies
└── README.md                                # Project architecture & documentation
```

---

## 👨‍💻 Developer
**J. Shanujan**  
*Cloud & Python Application Developer*  
🔗 GitHub Profile: [@SHANUJAN2006](https://github.com)
## 🌐 Live Cloud Application
🔗 **Live Web App URL:** https://nvcl-cloud-sales-pipeline-9oas7qrhfvp5yvwbiesli8.streamlit.app/
