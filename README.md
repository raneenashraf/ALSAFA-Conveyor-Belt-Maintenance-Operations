# 🏭 Alsafa Conveyor Belt Maintenance Analytics & Strategic BI Suite
### *Bilingual Executive Dashboard, Reliability Engineering (MTBF), 3-Scenario Forecasting Engine & ABC/Pareto Inventory Intelligence*

<div align="center">

![Python Version](https://img.shields.io/badge/Python-3.13+-3776AB?style=for-the-badge&logo=python&logoColor=white)
![Streamlit](https://img.shields.io/badge/Streamlit-1.41+-FF4B4B?style=for-the-badge&logo=streamlit&logoColor=white)
![Plotly](https://img.shields.io/badge/Plotly-5.24+-3F4F75?style=for-the-badge&logo=plotly&logoColor=white)
![Pandas](https://img.shields.io/badge/Pandas-2.2+-150458?style=for-the-badge&logo=pandas&logoColor=white)
![Statsmodels](https://img.shields.io/badge/Statsmodels-Time%20Series-00A86B?style=for-the-badge)
![Power BI Ready](https://img.shields.io/badge/Power%20BI-DAX%20Star%20Schema-F2C811?style=for-the-badge&logo=powerbi&logoColor=black)
![Bilingual](https://img.shields.io/badge/Language-English%20%7C%20%D8%A7%D9%84%D8%B9%D8%B1%D8%A8%D9%8A%D8%A9-0A2540?style=for-the-badge)

</div>

---

## 📌 Executive Summary & C-Suite Takeaways (`ملخص الإدارة العليا`)

Over the **9-month operational evaluation horizon (June 2025 – February 2026)**, Alsafa Conveyor Belt Maintenance Operations recorded exactly **323 verified maintenance tickets**, amounting to **2,665,234.40 EGP** in total expenditure and consuming **1,057.38 physical material units** across plant production lines.

Our deep-dive diagnostic analytics engine uncovered that operational maintenance is currently trapped in a **reactive fire-fighting cycle**:
* **🚨 57.0% of all maintenance interventions** are classified as **Corrective / Emergency repairs**, creating severe financial volatility ($CV = 3.22$).
* **⚙️ Critical Reliability Bottle-necks:** Major production lines such as *Mill 9 Cement Line* (`1.7 Days MTBF`) and *Stone Crusher Main Line* (`1.0 Days MTBF`) suffer from chronic, recurring lateral edge slicing (`Repair Strip 1m x 30cm`), accounting for **>88 repeated band-aid patches**.
* **💡 Strategic Opportunity:** By implementing our automated **Class A Safety Stock & Reorder Point Policy** and transitioning from mechanical fasteners to scheduled **vulcanized hot splicing** under our **Optimistic Scenario**, management can immediately unlock **~242,000 EGP in half-year savings (`~484,000 EGP annualized`)** while completely eliminating catastrophic belt stockout risks.

---

## 📂 Core Project Deliverables

This repository contains a complete, production-ready Data Science, Business Intelligence, and Software Engineering suite structured for C-suite executive presentations and warehouse operations:

| Deliverable File | Type & Technology | Description & Key Features |
| :--- | :--- | :--- |
| **`alsafa_executive_webapp.py`** | **Interactive Web Application**<br/>*(Streamlit + Plotly)* | Complete **9-Page Interactive Bilingual Web App** with real-time **English / Arabic (`العربية`) switcher** (`RTL/LTR` layout). Includes what-if budget simulation sliders, 3-scenario forecasting charts, MTBF gauges, ABC/Pareto inventory tables, and a **No-Code Data Entry & Smart Material Prediction Assistant (Page 9)**. |
| **`conveyor_analytics_pipeline.py`** | **Automated Analytics Engine**<br/>*(Python + Statsmodels)* | End-to-end data processing pipeline performing data cleaning, dual-language standardization, statistical moments ($Skewness, Kurtosis$), Holt-Winters exponential smoothing, and multi-sheet Excel generation. |
| **`Alsafa_Maintenance_Analytics_Cleaned_Forecast.xlsx`** | **Enterprise Workbook**<br/>*(Excel 6-Sheet Star Schema)* | Cleaned multi-sheet workbook containing `Executive Summary KPIs`, `Clean Data`, `Monthly Aggregates`, `Inventory ABC`, `Time Series Forecast`, and `Statistical Moments`. |
| **`Executive_Maintenance_Analytics_Report.pdf`** | **Publication-Grade Report**<br/>*(ReportLab PDF Engine)* | Formatted multi-page PDF report designed for board distribution, embedding summary tables, root-cause narratives, and executive recommendations. |
| **`charts/`** (`01` to `11`) | **High-Res Visual Suite**<br/>*(300 DPI PNG Suite)* | 11 publication-grade analytical charts utilizing our curated Executive Color Theme (`#0A2540`, `#20639B`, `#00A86B`, `#ED553B`). |

---

## 🌐 Interactive 9-Page Bilingual Web Application (`alsafa_executive_webapp.py`)

The application features instant dual-language switching with complete right-to-left (`RTL`) styling across **9 dedicated pages**:

### 📑 Dashboard Navigation Architecture
1. **Page 1: Executive Overview & KPIs (`ملخص الإدارة العليا ومؤشرات الأداء`)** — High-level metrics, total spend, intervention ratios, and historical spend vs. 3-Month Moving Average.
2. **Page 2: Material vs Service Analysis (`تحليل الخامات والخدمات`)** — Financial breakdown across physical materials and contractor services.
3. **Page 3: Reliability & MTBF Engineering (`هندسة الموثوقية ومعدل الأعطال MTBF`)** — Mean Time Between Failures gauges across all 7 production lines with cost anomaly detection.
4. **Page 4: Machine Breakdown Heatmaps (`الخرائط الحرارية وتشخيص الأعطال`)** — Monthly breakdown cluster matrices and multi-level treemaps by belt width (`650mm` to `1200mm`).
5. **Page 5: Inventory ABC & Pareto 80/20 (`ذكاء المخزون وتحليل ABC وباريتو`)** — Financial concentration curves showing the exact **5 Class A items** responsible for 80% of spend, alongside our recommended Safety Stock ($SS$) and Reorder Point ($ROP$) matrix.
6. **Page 6: 3-Scenario Forecasting Engine (`محرك التنبؤ متعدد السيناريوهات`)** — 6-Month projections (`March – August 2026`) across **Expected (Baseline)**, **Optimistic (-15% spend)**, and **Worst-Case (Surge)** scenarios with 95% Confidence Intervals.
7. **Page 7: C-Suite Decision Simulator (`محاكاة قرارات الإدارة العليا والميزانية`)** — Interactive sliders allowing executives to adjust *Preventive Shift (%)*, *Hot Splicing Adoption (%)*, and *Supplier Lead Time Reduction* to see live projected savings on a dynamic waterfall chart.
8. **Page 8: Executive AI Insights & Storytelling (`رؤى الذكاء الاصطناعي والسرد التلقائي`)** — Automated narrative generation answering: *What Happened? Why Did It Happen? What Will Happen Next? and What Actions to Take?*
9. **Page 9: Data Entry & Smart Material Forecast (`إدخال البيانات ومستشار التنبؤ للخامات`)** — **Designed specifically for non-technical users:**
   * **🔮 Tab 1 (Smart Material Advisor / `مستشار المخزون الذكي`):** Replaces mathematical jargon (`ARIMA/p,d,q`) with plain-language summary cards: *"Past Monthly Usage"*, *"Next Month Expected Demand"*, and *"Required Safety Stock Buffer"*, plus an automated advice box in Arabic and English telling warehouse controllers exactly how many units to order immediately.
   * **📝 Tab 2 (Quick Data Entry Form / `شاشة إدخال حركة صيانة`):** An intuitive web form where staff can select or type any material, enter consumed quantity and price, and submit directly into `Alsafa_Live_Backlog.csv`.
   * **🗑️ Live Undo & Clear Options (`↩️ التراجع ومسح آخر حركة` / `🗑️ مسح جميع البيانات المضافة`):** Displays a live table of recently added user records right below the form. Users can click **Undo** to remove the last record or **Clear All** to reset the dashboard exactly to its original baseline! Any modification immediately refreshes data versioning and recalculates all forecasts across the entire 9-page dashboard in real time.

---

## 🔬 Scientific & Statistical Methodology

### 1. Data Cleaning & Dual-Language Standardization
The raw dataset (`Alsafa_Maintenance_Final_Report.xlsx`) contained aggregate summary rows and mixed Arabic/English descriptions. Our cleaning pipeline parsed headers at index 1, filtered out summary rows (`إجمالي مصاريف...`), removed records missing `Job_ID`, and mapped technical entries into standardized English categories (`Repair Strip 1m x 30cm (with ply)`, `Change Packing Plant Belt 650mm`, `Conveyor Belt Replacement Service`).

### 2. Time Series Model Evaluation & SARIMA Exclusion Rationale
We backtested three statistical engines against monthly historical aggregates ($N=8$ complete months): `ARIMA(1,1,0)`, `Holt-Winters Double Exponential Smoothing`, and `Prophet`.

> [!WARNING]
> **Why SARIMA (`Seasonal ARIMA`) Was Programmatically Excluded:**  
> `SARIMA` models require estimation of both non-seasonal ($p,d,q$) and seasonal ($P,D,Q,m$) parameters. For annual seasonality ($m=12$), statistical best practices demand at least two full seasonal cycles ($\ge 24$ monthly observations). Attempting to fit SARIMA on our $N=8$ observation dataset results in singular parameter convergence failures and severe overfitting.  
> **Champion Model:** Cross-validation selected **Holt-Winters Double Exponential Smoothing (`Damped Trend`)** as our champion forecasting engine for both Monthly Total Spend (`RMSE = 116,865.27`, `MAPE = 37.08%`) and Material Unit Demand (`RMSE = 74.33`).

### 3. Inventory Intelligence & Class A Policy ($SS$ & $ROP$)
Using Pareto's 80/20 rule, we classified items into **Class A (80% spend)**, **Class B (15% spend)**, and **Class C (5% spend)**. For each Class A critical item, we calculated:
* **Safety Stock:** $SS = Z \cdot \sigma_d \sqrt{L}$ (where $Z=1.65$ for a 95% service level and $L=1.5$ months lead time).
* **Reorder Point:** $ROP = (d \cdot L) + SS$ (where $d$ is average monthly consumption).

| Class A Material Description | Avg Monthly Demand ($d$) | Safety Stock ($SS$) | Reorder Point ($ROP$) | Inventory Health Score | Recommended Strategic Action |
| :--- | :---: | :---: | :---: | :---: | :--- |
| **Repair Strip 1m x 30cm (with ply)** | `20.96 Units` | `34.84 Units` | `66.28 Units` | **80 / 100** | Enforce automatic purchase orders upon reaching ROP. |
| **Change Packing Plant Belt 650mm** | `11.33 Units` | `39.49 Units` | `56.48 Units` | **65 / 100** | High financial impact; establish VMI framework contract. |
| **Conveyor Belt Replacement Service** | `2.00 Units` | `10.63 Units` | `13.63 Units` | **65 / 100** | Schedule preventive inspections to avoid emergency rates. |

---

## 🚀 Installation & Quick Start Guide

### 1. Prerequisites
Ensure you have Python 3.10+ installed on Windows, macOS, or Linux.

### 2. Install Dependencies
Open your terminal inside the project directory (`C:\Users\Al-Ansar Technology\OneDrive\Desktop\YAKOUT_APP`) and run:

```bash
pip install pandas numpy statsmodels plotly streamlit reportlab openpyxl
```

### 3. Launch the Interactive Bilingual Web Application
To start the 9-Page Streamlit Executive Dashboard right in your web browser:

```powershell
python -m streamlit run alsafa_executive_webapp.py
```
*(On Windows with exact path execution: `& "python.exe" -m streamlit run "alsafa_executive_webapp.py"`)*

### 4. Execute the Automated Analytics Engine & Export Reports
To re-run data cleaning, backtest forecasting engines, and generate the cleaned multi-sheet Excel workbook (`Alsafa_Maintenance_Analytics_Cleaned_Forecast.xlsx`) and PDF report:

```powershell
python conveyor_analytics_pipeline.py
```

---

## 🇸🇦 موجز نطاق المشروع ومؤشرات الإدارة العليا (بالعربية)

مشروع تحليلات وذكاء أعمال صيانة سيور الناقلات بشركة **الصفا** يهدف إلى تحويل إدارة الصيانة والمخزون من النمط العلاجي التفاعلي الإسعافي إلى نمط استباقي وقائي ومؤتمت بالكامل.

* **📉 التشخيص المالي والفني:** أظهر تحليل **323 حركة صيانة** بإجمالي **2.66 مليون جنيه** أن **57%** من التدخلات هي إصلاحات طوارئ، وأن خط طاحونة 9 أسمنت الرئيسية يسجل عطلاً كل **1.7 يوم** فقط نتيجة التآكل المستمر وحواف السيور المتزحلقة.
* **🔮 محرك التنبؤ والمخزون الذكي:** باستخدام نموذج **Holt-Winters** الإحصائي، يتوقع النظام استهلاك كل قطعة غيار خلال الـ 6 أشهر القادمة. وبتطبيق **تصنيف ABC وقاعدة باريتو (80/20)**، تم تحديد **5 خامات حرجَة** تمثل 80% من التكلفة، وتم حساب **رصيد الأمان (Safety Stock)** و**نقطة إعادة الطلب (ROP)** لكل منها آلياً.
* **📊 الشاشة 9 التفاعلية لغير المتخصصين:** تتيح لأي موظف أو أمين مخزن معرفة الكمية المطلوب طلبها فوراً بلغة عربية بسيطة دون تعقيدات إحصائية، مع إمكانية إدخال حركات استهلاك جديدة من خلال نموذج تفاعلي مبسط، والتراجع أو مسح الحركات بضغطة زر واحدة لتحديث التوقعات والرسومات في نفس اللحظة!

---

<div align="center">
<b>Alsafa Conveyor Belt Maintenance Operations Analytics & BI Suite</b><br/>
<i>Engineered for C-Suite Strategic Presentations & Operational Warehouse Excellence</i>
</div>
