# FullDataAnalysis
# 📊 Universal Data Analysis Dashboard

> Internship Project by **Mst. Mafroza Haque Iqra**  
> IT Division, ACME Laboratories Ltd. | Summer 2024–2025

---

## 📌 Overview
A complete **all-in-one automated data analysis dashboard** built using Python and Streamlit. Developed during the internship at ACME Laboratories Ltd. to help the IT Division efficiently explore, clean, transform, and visualize large datasets — reducing manual work and enabling data-driven decision making.

---

## ✨ Features

### 📁 File Upload & Data Preview
- Supports **CSV** and **Excel (XLSX)** file uploads (up to 200MB)
- Auto-displays summary on upload: total rows, columns, numeric cols, datetime cols
- Filtered data preview available instantly after upload

### 🧹 Automatic Data Cleaning
- Removes **duplicate rows** automatically
- **Imputes missing values** automatically
- **Detects column types** — numeric, categorical, datetime

### 📊 Visualizations
- **Histogram** — distribution of numeric columns
- **Scatter Plot** — relationship between two numeric variables (e.g., Quantity Sold vs Purchase Price)
- **Box Plot** — spread and outlier analysis
- **Correlation Heatmap** — relationships between all numeric features
- **Time-Series Graph** — trends over time with resampling support
- **Outlier Detection** — identifies anomalies in the dataset
- **KMeans Clustering** — clusters data using k=3 on features like Quantity_Sold, Purchase_Price, and Selling_Price

### 🔍 Filters
- Side panel filters that apply across **all tabs simultaneously**
- Supports **numeric range filtering**

### 📤 Report Export
- Download individual section reports as **Word** or **PDF**
- Export full report as **Full Word Report** or **Full PDF Report**
- Export filtered data as **CSV** or **Excel**

### 🔌 API Testing with Postman
- Tested dashboard data flow via **GET requests** to `localhost:8501`
- Sent **HTTP requests** (GET, POST, PUT) and validated **JSON responses**
- Verified correct data communication between internal systems
- Built **bar chart visualizations** from API responses directly inside Postman

---

## 🛠️ Tech Stack

| Tool | Purpose |
|---|---|
| Python | Core programming language |
| Pandas | Data cleaning and transformation |
| Matplotlib | Data visualization |
| Seaborn | Advanced visualization styling |
| Streamlit | Dashboard UI and deployment |
| Jupyter Notebook | Development and testing |
| Postman | API testing and validation |

---

## 🚀 How to Run

```bash
# Clone the repository
git clone https://github.com/Mafrozahaque350/FullDataAnalysis.git

# Go to project directory
cd FullDataAnalysis

# Install dependencies
pip install -r requirements.txt

# Run the dashboard
streamlit run app.py

## 📦 Requirements
streamlit
pandas
matplotlib
seaborn
openpyxl
scikit-learn
python-docx
fpdf
