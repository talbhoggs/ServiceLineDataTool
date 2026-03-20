# ServiceLineDataTool

## 📌 Overview
ServiceLineDataTool is a **proof-of-concept Java project** created a few years ago to demonstrate how spreadsheet data can be ingested and transformed into database insert scripts.  
It was originally presented to a client as a **simple working example** of data ingestion and persistence.

---

## ✨ Purpose
- Show how a Java program can **read spreadsheet data**.
- Convert spreadsheet rows into **SQL insert statements**.
- Provide a lightweight **demo ETL workflow** (Extract → Transform → Load).

---

## 🔑 Features
- **Spreadsheet Input:** Reads data from an Excel file (`sat_names.xlsx` included in the repo).
- **Data Processing:** Iterates through rows and values.
- **Database Output:** Generates SQL insert scripts for populating a database.
- **Maven Build System:** Uses `pom.xml` and Maven wrapper for reproducible builds.

---

## 🛠️ Tech Stack
- **Language:** Java (100%)  
- **Build Tool:** Maven  
- **Artifacts:**  
  - `pom.xml` → Maven configuration  
  - `mvnw`, `mvnw.cmd` → Maven wrapper scripts  
  - `sat_names.xlsx` → Sample spreadsheet input  

---

## 🚀 Usage
1. Clone the repository:
   ```bash
   git clone https://github.com/talbhoggs/ServiceLineDataTool.git
   cd ServiceLineDataTool
