# ⚙️ Laboratory Data ETL & Automation

![Python](https://img.shields.io/badge/Python-Automation-yellow) ![ETL](https://img.shields.io/badge/Focus-ETL-blue) ![Efficiency](https://img.shields.io/badge/Efficiency-90%25-brightgreen)

## 📋 Project Overview
This utility was created to modernize data workflows within a **Geological Laboratory**. It addresses the challenge of digitizing results from legacy equipment that output unstructured Excel binaries (XLS).

The script automates the **Extract, Transform, and Load (ETL)** process, parsing thousands of raw files and mapping them to standardized reporting templates required by the institution.

## 🔧 Solution Architecture
1.  **File Parsing:** Recursive directory scanning to identify and process non-standard legacy files.
2.  **Data Mapping:** Intelligent matching of chemical element columns to the strict database schema.
3.  **Excel Injection:** Low-level manipulation using `openpyxl` to inject data into official templates while preserving complex formatting.

## 🛠️ Tech Stack
* **Python:** `pandas`, `openpyxl`, `os`, `traceback`.
* **Concept:** Data Normalization & Process Automation.

## 🏆 Achievement
Significantly reduced human error in data transcription and cut down reporting time from days to minutes.
