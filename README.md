# Automated Report Generator

A Python automation script that reads raw sales data from Excel, processes it, and automatically generates a formatted **Excel report** and a clean **PDF summary** — no manual work required.

---

## 📌 Problem it solves

Manual reporting is slow, error-prone, and doesn't scale. This script takes raw data and produces publication-ready reports in seconds — the same logic behind enterprise automation workflows.

---

## ⚙️ How it works
```
input/sales_data.xlsx  →  report_generator.py  →  output/report_summary.xlsx
                                                →  output/report_summary.pdf
```

1. Reads sales data from Excel
2. Groups and aggregates by region (total sales, average, transaction count)
3. Exports a formatted Excel file with styled headers and alternating rows
4. Exports a clean PDF report with timestamp

---

## 📊 Sample Output

![PDF Report](output/report_summary.pdf)

---

## 🛠️ Tech Stack

- Python 3.x
- pandas
- openpyxl
- reportlab

---

## 🚀 How to run
```bash
pip install pandas openpyxl reportlab
python report_generator.py
```

---

## 📁 Project Structure
```
automated-report-generator/
├── input/
│   └── sales_data.xlsx       # Input data
├── output/
│   └── report_summary.xlsx   # Generated Excel report
│   └── report_summary.pdf    # Generated PDF report
└── report_generator.py       # Main script
```

---

*Built by [Andrés Montes](https://linkedin.com/in/andres-felipe-montes-guerrero) · Process Automation Engineer*
