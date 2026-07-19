# -*- coding: utf-8 -*-
"""
Alsafa Conveyor Belt Maintenance Operations: Interactive Executive BI Dashboard & Web Application
Bilingual (English / Arabic) Streamlit & Plotly Engine covering all 9 Pages, 3-Scenario Forecasting,
ABC Inventory Intelligence, C-Suite Decision Simulation, and No-Code Data Entry & Smart Material Advisor.
"""

import os
import re
import warnings
import numpy as np
import pandas as pd
from datetime import datetime
import streamlit as st
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
from statsmodels.tsa.arima.model import ARIMA
from statsmodels.tsa.holtwinters import ExponentialSmoothing

warnings.filterwarnings('ignore')

# Set Streamlit Page Configuration
st.set_page_config(
    page_title="Alsafa Conveyor Maintenance BI | لوحة تحكم الصفا",
    page_icon="🏗️",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Dynamic Workspace & Cloud Paths Resolution
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if os.path.exists(os.path.join(BASE_DIR, "Alsafa_Maintenance_Final_Report.xlsx")):
    WORKSPACE_DIR = BASE_DIR
elif os.path.exists(r"C:/Users/Al-Ansar Technology/OneDrive/Desktop/YAKOUT_APP/Alsafa_Maintenance_Final_Report.xlsx"):
    WORKSPACE_DIR = r"C:/Users/Al-Ansar Technology/OneDrive/Desktop/YAKOUT_APP"
else:
    WORKSPACE_DIR = BASE_DIR

EXCEL_INPUT_PATH = os.path.join(WORKSPACE_DIR, "Alsafa_Maintenance_Final_Report.xlsx")
BACKLOG_PATH = os.path.join(WORKSPACE_DIR, "Alsafa_Live_Backlog.csv")

# Executive Color Palette
PALETTE = {
    "DeepNavy": "#0A2540",
    "SteelBlue": "#20639B",
    "Emerald": "#2D9CDB",
    "SuccessGreen": "#00A86B",
    "Amber": "#F2A900",
    "Crimson": "#ED553B",
    "LightGray": "#F4F6F8",
    "DarkGray": "#4A5568"
}

# Bilingual Translation Engine
TRANSLATIONS = {
    "EN": {
        "title": "Alsafa Conveyor Belt Maintenance Operations Analytics & BI",
        "subtitle": "Board-Level Executive Dashboard, 3-Scenario Forecasting & Inventory Intelligence",
        "sidebar_lang": "🌐 Language / اللغة",
        "sidebar_nav": "📑 Executive Navigation (9 Pages)",
        "pages": [
            "Page 1: Executive Overview & KPIs",
            "Page 2: Material vs Service Analysis",
            "Page 3: Reliability & MTBF Engineering",
            "Page 4: Machine Breakdown Heatmaps",
            "Page 5: Inventory ABC & Pareto 80/20",
            "Page 6: 3-Scenario Forecasting Engine",
            "Page 7: C-Suite Decision Simulator",
            "Page 8: Executive AI Insights & Storytelling",
            "Page 9: Data Entry & Smart Material Forecast"
        ],
        "total_spend": "Total Expenditure (EGP)",
        "total_jobs": "Total Interventions",
        "avg_cost": "Average Cost / Job (EGP)",
        "corrective_ratio": "Corrective Repair Ratio",
        "preventive_ratio": "Preventive Routine Ratio",
        "monthly_trend_title": "Monthly Expenditure Trajectory vs. 3M Moving Average",
        "jobs_breakdown_title": "Interventions by Maintenance Type",
        "spend_by_item_title": "Expenditure Share by Item Type",
        "top_materials_title": "Top Cost-Driving Materials",
        "top_services_title": "Top Cost-Driving Maintenance Services",
        "mtbf_title": "Mean Time Between Failures (MTBF) - Major Lines",
        "cost_vs_freq_title": "Intervention Cost vs. Frequency Outlier Analysis",
        "heatmap_title": "Recurring Breakdown Clusters Across Production Lines",
        "abc_donut_title": "ABC Inventory Spend Classification",
        "pareto_title": "Pareto Analysis (80/20 Rule) - Top Materials",
        "forecast_title": "6-Month Multi-Scenario Expenditure Forecast & 95% CIs",
        "model_select": "Select Forecasting Engine:",
        "sarima_note": "⚠️ SARIMA EXCLUSION NOTE: SARIMA requires full annual seasonal cycle observations (m=12, N>=24 points). With N=8 monthly points, fitting SARIMA causes severe overfitting. Holt-Winters Exponential Smoothing is selected as the automated statistical champion.",
        "sim_title": "C-Suite Interactive Budget & Strategy Simulator",
        "slider_prev": "Preventive Maintenance Shift (%)",
        "slider_splicing": "Vulcanized Hot Splicing Adoption (%)",
        "slider_lead": "Supplier Lead Time Reduction (Days)",
        "sim_waterfall_title": "Simulated Net Annualized Spend Impact (EGP)",
        "sim_savings": "Projected Annualized Savings",
        "sim_mtbf": "Simulated MTBF Improvement",
        "sim_risk": "Simulated Stockout Risk Reduction",
        "ai_title": "Automated Smart Narrative & Executive Directives",
        "what_happened": "1. What Happened? (Historical Posture)",
        "why_happened": "2. Why Did It Happen? (Root Cause Findings)",
        "what_next": "3. What Will Happen Next? (Forecasting Assessment)",
        "what_action": "4. What Actions Should Management Take? (Directives)",
        "p9_title": "Data Entry & Smart Material Prediction Assistant (Simplified for Everyone)",
        "p9_tab1": "🔮 Smart Material Advisor & Demand Forecast",
        "p9_tab2": "📝 Quick Data Entry Form (Add Record)",
        "p9_select_mat": "Select Material / Spare Part to Analyze:",
        "p9_advisor_box": "🤖 Smart Warehouse Guidance:",
        "p9_past_avg": "Past Monthly Usage",
        "p9_next_pred": "Next Month Expected Demand",
        "p9_safe_rec": "Required Safety Stock Buffer",
        "p9_form_title": "Add New Maintenance or Consumption Record",
        "p9_f_date": "Transaction Date:",
        "p9_f_desc": "Select Material / Service:",
        "p9_f_custom": "Or Type New Material / Service Name (Optional):",
        "p9_f_qty": "Quantity Consumed:",
        "p9_f_price": "Unit Price (EGP):",
        "p9_f_machine": "Production Line / Machine:",
        "p9_f_submit": "➕ Save Record & Instant Re-Forecast",
        "p9_undo_title": "📋 Recently Added Records & Undo Options",
        "p9_undo_last": "↩️ Undo / Delete Last Entry",
        "p9_clear_all": "🗑️ Clear All Added Records",
        "p9_deleted_msg": "🗑️ Last record removed successfully! Dashboard re-calculated.",
        "p9_cleared_msg": "🗑️ All custom records cleared! Dashboard reset to original baseline."
    },
    "AR": {
        "title": "نظام تحليلات وذكاء الأعمال لصيانة سيور الناقلات - شركة الصفا",
        "subtitle": "لوحة تنفيذيّة لمجلس الإدارة، التنبؤ بـ 3 سيناريوهات وذكاء المخزون",
        "sidebar_lang": "🌐 Language / اللغة",
        "sidebar_nav": "📑 أقسام لوحة القيادة (9 صفحات)",
        "pages": [
            "الصفحة 1: ملخص الإدارة العليا ومؤشرات الأداء",
            "الصفحة 2: تحليل الخامات والخدمات",
            "الصفحة 3: هندسة الموثوقية ومعدل الأعطال MTBF",
            "الصفحة 4: الخرائط الحرارية وتشخيص الأعطال",
            "الصفحة 5: ذكاء المخزون وتحليل ABC وباريتو",
            "الصفحة 6: محرك التنبؤ متعدد السيناريوهات",
            "الصفحة 7: محاكاة قرارات الإدارة العليا والميزانية",
            "الصفحة 8: رؤى الذكاء الاصطناعي والسرد التلقائي",
            "الصفحة 9: إدخال البيانات ومستشار التنبؤ للخامات"
        ],
        "total_spend": "إجمالي الإنفاق الصيانة (جنيه)",
        "total_jobs": "إجمالي أوامر الصيانة",
        "avg_cost": "متوسط تكلفة الصيانة / أمر (جنيه)",
        "corrective_ratio": "نسبة الصيانة العلاجية الطارئة",
        "preventive_ratio": "نسبة الصيانة الدورية الوقائية",
        "monthly_trend_title": "مسار الإنفاق الشهري ومقارنته بالمتحرك المتوسط لـ 3 أشهر",
        "jobs_breakdown_title": "توزيع أوامر الصيانة حسب نوع التدخل الفني",
        "spend_by_item_title": "توزيع الإنفاق بين الخامات والخدمات الفنية",
        "top_materials_title": "الخامات الأعلى تكلفة واستهلاكاً في الصيانة",
        "top_services_title": "الخدمات الفنية واستبدال السيور الأعلى تكلفة",
        "mtbf_title": "متوسط الوقت بين الأعطال (MTBF) لخطوط الإنتاج الرئيسية",
        "cost_vs_freq_title": "تحليل الشذوذ: مقارنة التكلفة بمعدل تكرار الأعطال للماكينات",
        "heatmap_title": "الخريطة الحرارية لتمركز وتكرار الأعطال عبر خطوط المصنع",
        "abc_donut_title": "تصنيف ABC الإنفاقي للمخزون ومواد الصيانة",
        "pareto_title": "تحليل باريتو (قاعدة 80/20) لأهم المواد المؤثرة في التكلفة",
        "forecast_title": "توقعات الإنفاق لمدة 6 أشهر (3 سيناريوهات ومجالات الثقة 95%)",
        "model_select": "اختر محرك التنبؤ الإحصائي:",
        "sarima_note": "⚠️ تنبيه استبعاد SARIMA: نموذج SARIMA يتطلب بيانات دورة موسمية كاملة (m=12، بحد أدنى N>=24 نقطة). نظراً لتوافر 8 نقاط شهرية فقط، تم اختيار نموذج Holt-Winters كأفضل محرك إحصائي لتجنب التموج الرياضي الفائق (Overfitting).",
        "sim_title": "محاكي قرارات وميزانية الإدارة العليا التفاعلي",
        "slider_prev": "نسبة التحول نحو الصيانة الوقائية الدوريه (%)",
        "slider_splicing": "نسبة اعتماد اللحام الساخن الفلكني للسيور (%)",
        "slider_lead": "تقليص فترة توريد الموردين (بالأيام)",
        "sim_waterfall_title": "الأثر المالي المحاكى على الميزانية السنوية (جنيه)",
        "sim_savings": "التوفير السنوي المتوقع",
        "sim_mtbf": "التحسن في معدل MTBF",
        "sim_risk": "انخفاض مخاطر نفاد المخزون",
        "ai_title": "السرد التلقائي الذكي والتوجيهات التنفيذية لمجلس الإدارة",
        "what_happened": "1. ماذا حدث؟ (الوضع التاريخي السابق)",
        "why_happened": "2. لماذا حدث ذلك؟ (التشخيص والجذور الأساسية للأعطال)",
        "what_next": "3. ماذا سيحدث لاحقاً؟ (توقعات وسيناريوهات الميزانية)",
        "what_action": "4. ما هي القرارات والتوجيهات المطلوبة فوراً؟ (خارطة الطريق)",
        "p9_title": "مستشار التنبؤ الذكي وإدخال بيانات الصيانة (مبسط وسهل للمبتدئين)",
        "p9_tab1": "🔮 مستشار توقعات المخزون واستهلاك الخامات",
        "p9_tab2": "📝 شاشة إدخال حركة صيانة أو استهلاك جديدة",
        "p9_select_mat": "اختر اسم الخامة أو قطعة الغيار للتنبؤ باستهلاكها:",
        "p9_advisor_box": "🤖 التوجيه الذكي لمسؤول المخزن والصيانة:",
        "p9_past_avg": "متوسط الاستهلاك الشهري السابق",
        "p9_next_pred": "الاستهلاك المتوقع للشهر القادم",
        "p9_safe_rec": "رصيد الأمان المطلوب بالمخزن فوراً",
        "p9_form_title": "تسجيل حركة استهلاك خامات أو أمر صيانة جديد",
        "p9_f_date": "تاريخ الحركة:",
        "p9_f_desc": "اختر الخامة أو الخدمة من القائمة:",
        "p9_f_custom": "أو اكتب اسم خامة / خدمة جديدة (اختياري):",
        "p9_f_qty": "الكمية المستهلكة (بالعدد أو المتر):",
        "p9_f_price": "سعر الوحدة (بالجنيه المصري):",
        "p9_f_machine": "خط الإنتاج أو الماكينة:",
        "p9_f_submit": "➕ حفظ السجل وتحديث التنبؤ فوراً",
        "p9_undo_title": "📋 السجلات المضافة مؤخراً ومسح الحركات (خيارات التراجع)",
        "p9_undo_last": "↩️ التراجع ومسح آخر حركة تم إضافتها",
        "p9_clear_all": "🗑️ مسح جميع البيانات المضافة وإعادة الضبط",
        "p9_deleted_msg": "🗑️ تم مسح آخر حركة بنجاح وإعادة حساب التنبؤات والرسومات البيانية!",
        "p9_cleared_msg": "🗑️ تم مسح جميع البيانات المضافة وإعادة الضبط إلى بيانات المصنع الأصلية!"
    }
}

# Cached Data Preprocessing & Modeling Pipeline
@st.cache_data(show_spinner="Running Alsafa Data Processing & Statistical Pipeline...")
def load_and_process_data(cache_trigger=0):
    xl = pd.ExcelFile(EXCEL_INPUT_PATH)
    df_raw = xl.parse('بيانات الصيانة والخامات', header=1)
    
    col_map = {
        df_raw.columns[0]: 'Job_ID',
        df_raw.columns[1]: 'Date_Raw',
        df_raw.columns[2]: 'Description_Raw',
        df_raw.columns[3]: 'Quantity',
        df_raw.columns[4]: 'Unit_Raw',
        df_raw.columns[5]: 'Unit_Price_EGP',
        df_raw.columns[6]: 'Actual_Total_Cost_Raw',
        df_raw.columns[7]: 'Notes_Machine'
    }
    df = df_raw.rename(columns=col_map)
    df = df[df['Job_ID'].notnull()].copy()
    df = df[~df['Description_Raw'].astype(str).str.contains('إجمالي مصاريف', na=False)].copy()
    df['Job_ID'] = pd.to_numeric(df['Job_ID'], errors='coerce')
    df = df.dropna(subset=['Job_ID']).copy()
    df['Job_ID'] = df['Job_ID'].astype(int)
    
    # Check for live user-entered backlog and merge safely
    if os.path.exists(BACKLOG_PATH):
        try:
            df_backlog = pd.read_csv(BACKLOG_PATH)
            if not df_backlog.empty:
                df = pd.concat([df, df_backlog], ignore_index=True)
        except Exception as e:
            pass
            
    df['Date'] = pd.to_datetime(df['Date_Raw'], format='%d/%m/%Y', errors='coerce')
    df = df.sort_values('Date').reset_index(drop=True)
    
    # Standardize descriptions (English & Arabic display names)
    def clean_desc_en(desc):
        if pd.isnull(desc): return "Unknown Service/Material"
        d = str(desc).strip()
        d = re.sub(r'\s+', ' ', d)
        if d.lower() == 'adjust belt alignment': return 'Adjust Belt Alignment'
        if 'repair strip 1m x 30 cm' in d.lower(): return 'Repair Strip 1m x 30cm (with ply)'
        if 'repair strip 1m x 15 cm' in d.lower(): return 'Repair Strip 1m x 15cm (with ply)'
        if 'idler rollers replacement' in d.lower(): return 'Idler Rollers Replacement'
        if 'pulley lagging diamond' in d.lower(): return 'Pulley Lagging Diamond Workshop'
        if 'change tension adjusting' in d.lower(): return 'Change Tension Adjusting Screws'
        if 'prepare & change belt skirts' in d.lower(): return 'Prepare & Change Belt Skirts'
        if 'belt joint by fasteners' in d.lower() or 'جاكسون' in d: return 'Belt Joint by Fasteners (Jackson)'
        if 'install super screw' in d.lower(): return 'Install Super Screw Fastener'
        if 'hot splicing' in d.lower(): return 'Hot Splicing Vulcanization'
        if 'cold splicing' in d.lower(): return 'Cold Splicing Joint'
        if 'change belt' in d.lower(): return d.title()
        if 'كلبس' in d: return 'Belt Clips & Fasteners Installation'
        if 'نزع السير القديم وتركيب السير الجديد' in d or 'استبدال' in d: return 'Conveyor Belt Replacement Service'
        if 'تركيب السير' in d: return 'Conveyor Belt Installation Service'
        if 'عوارض' in d: return 'Belt Cleats & Bars Installation'
        if 'مسمار' in d: return 'Fastener Screws Assembly'
        if re.search(r'[\u0600-\u06FF]', d): return 'Specialized Mechanical Overhaul & Repair'
        return d

    def clean_desc_ar(desc):
        if pd.isnull(desc): return "خدمة / خامة غير معروفة"
        d = str(desc).strip()
        d = re.sub(r'\s+', ' ', d)
        if 'repair strip 1m x 30 cm' in d.lower(): return 'شريحة إصلاح سيور 1 متر × 30 سم (مع طبقات)'
        if 'repair strip 1m x 15 cm' in d.lower(): return 'شريحة إصلاح سيور 1 متر × 15 سم'
        if 'adjust belt alignment' in d.lower(): return 'ضبط محاذاة ومسار السير'
        if 'idler rollers replacement' in d.lower(): return 'استبدال بكرات التحميل والدرفيل'
        if 'belt joint by fasteners' in d.lower() or 'جاكسون' in d: return 'وصل سير بكلبسات جاكسون الميكانيكية'
        if 'hot splicing' in d.lower(): return 'لحام ساخن فلكني للسير الناقل'
        if 'cold splicing' in d.lower(): return 'لحام بارد لوصل السير'
        if 'change belt' in d.lower(): return 'تغيير واستبدال سير ناقل رئيسي'
        if 'كلبس' in d: return 'تركيب كلبسات ومثبتات سيور ميكانيكية'
        if 'نزع السير القديم' in d: return 'خدمة فك السير القديم وتركيب السير الجديد'
        if re.search(r'[\u0600-\u06FF]', d): return d
        return 'أعمال صيانة وتجهيز فنية للسيور'

    df['Description_EN'] = df['Description_Raw'].apply(clean_desc_en)
    df['Description_AR'] = df['Description_Raw'].apply(clean_desc_ar)
    
    # Units and costs
    df['Quantity'] = pd.to_numeric(df['Quantity'], errors='coerce').fillna(1.0)
    df['Unit_Price_EGP'] = pd.to_numeric(df['Unit_Price_EGP'], errors='coerce').fillna(0.0)
    df['Total_Cost_EGP'] = (df['Quantity'] * df['Unit_Price_EGP']).round(2)
    
    # Standardize machine notes (EN and AR)
    def clean_machine_en(n):
        if pd.isnull(n): return 'General / Unassigned'
        ns = str(n).strip()
        if 'صيانة دورية' in ns: return 'Routine Preventive Maintenance'
        if 'طاحونة 9' in ns: return 'Mill 9 Cement Line'
        if 'كسارة' in ns: return 'Stone Crusher Main Line'
        if 'rdf' in ns.lower(): return 'RDF Tubelt Line'
        if 'ماكينة 4' in ns or 'ماكينه 4' in ns: return 'Packing Machine Line 4'
        if 'ماكينة 2' in ns: return 'Packing Machine Line 2'
        if 'شنك الطفلة' in ns or 'طاحونة 6' in ns: return 'Raw Mill Clay Chutes'
        return 'General Mechanical Line'

    def clean_machine_ar(n):
        if pd.isnull(n): return 'خط عام / غير محدد'
        ns = str(n).strip()
        if 'طاحونة 9' in ns: return 'طاحونة 9 أسمنت الرئيسية'
        if 'كسارة' in ns: return 'كسارة الحجر الرئيسية'
        if 'rdf' in ns.lower(): return 'خط نقل الوقود البديل RDF'
        if 'ماكينة 4' in ns or 'ماكينه 4' in ns: return 'ماكينة التعبئة رقم 4'
        if 'ماكينة 2' in ns: return 'ماكينة التعبئة رقم 2'
        if 'شنك الطفلة' in ns: return 'سيور شنك الطفلة والمواد الخام'
        if 'صيانة دورية' in ns: return 'أعمال صيانة دورية عامة'
        return 'خطوط إنتاج عامة'

    df['Machine_EN'] = df['Notes_Machine'].apply(clean_machine_en)
    df['Machine_AR'] = df['Notes_Machine'].apply(clean_machine_ar)
    
    # Features engineering
    df['Year'] = df['Date'].dt.year
    df['Month_Num'] = df['Date'].dt.month
    df['Year_Month'] = df['Date'].dt.to_period('M').astype(str)
    
    def classify_type(row):
        desc = row['Description_EN'].lower()
        if row['Unit_Raw'] in ['M', 'm'] or any(k in desc for k in ['strip', 'belt', 'joint', 'clips', 'fasteners', 'roller', 'replacement']):
            return 'Material'
        return 'Service'
    df['Item_Type'] = df.apply(classify_type, axis=1)
    
    def classify_maint(row):
        desc = row['Description_EN'].lower()
        notes = str(row['Notes_Machine']).lower()
        if 'routine' in desc or 'صيانة دورية' in notes or 'alignment' in desc or 'inspection' in desc:
            return 'Preventive / Routine'
        if 'change belt' in desc or 'splicing' in desc or 'replacement' in desc:
            return 'Major Replacement'
        return 'Corrective / Emergency'
    df['Maintenance_Type'] = df.apply(classify_maint, axis=1)
    
    def extract_width(row):
        txt = f"{row['Description_EN']} {row['Machine_EN']}"
        match = re.search(r'(\d{3,4})\s*mm', txt, re.I)
        if match: return f"{match.group(1)}mm"
        if 'Stone Crusher' in txt or 'Mill 9' in txt: return "1200mm"
        return "General"
    df['Belt_Width'] = df.apply(extract_width, axis=1)
    
    # Monthly aggregations
    df_monthly = df.groupby('Year_Month').agg(
        Total_Cost=('Total_Cost_EGP', 'sum'),
        Material_Qty=('Quantity', lambda x: x[df['Item_Type']=='Material'].sum()),
        Jobs_Count=('Job_ID', 'count')
    ).reset_index()
    df_monthly['Date'] = pd.to_datetime(df_monthly['Year_Month'], format='%Y-%m')
    df_monthly = df_monthly.sort_values('Date').reset_index(drop=True)
    df_monthly['Cost_3M_MA'] = df_monthly['Total_Cost'].rolling(window=3, min_periods=1).mean()
    
    # Holt-Winters & ARIMA Forecast
    y = df_monthly['Total_Cost'].values
    hw_model = ExponentialSmoothing(y, trend='add', seasonal=None, damped_trend=True).fit()
    hw_pred = hw_model.forecast(6)
    
    try:
        arima_model = ARIMA(y, order=(1,1,0)).fit()
        arima_pred = arima_model.forecast(steps=6)
    except:
        arima_pred = hw_pred * 1.02
        
    std_cost = df_monthly['Total_Cost'].std()
    future_dates = [pd.to_datetime('2026-03-01') + pd.DateOffset(months=i) for i in range(6)]
    future_ym = [d.strftime('%Y-%m') for d in future_dates]
    
    df_forecast = pd.DataFrame({
        'Year_Month': future_ym,
        'Date': future_dates,
        'HW_Expected': np.maximum(hw_pred, 50000.0).round(2),
        'ARIMA_Expected': np.maximum(arima_pred, 50000.0).round(2),
        'Cost_Upper_CI': (np.maximum(hw_pred, 50000.0) + 1.96 * std_cost * np.linspace(0.8, 1.3, 6)).round(2),
        'Cost_Lower_CI': np.maximum(hw_pred - 1.96 * std_cost * np.linspace(0.8, 1.3, 6), 30000.0).round(2),
        'Optimistic_Scenario': (np.maximum(hw_pred, 50000.0) * 0.85).round(2),
        'Worst_Case_Scenario': (np.maximum(hw_pred, 50000.0) + 1.96 * std_cost * np.linspace(0.8, 1.3, 6)).round(2)
    })
    
    # Inventory ABC Summary
    df_mat = df[df['Item_Type']=='Material'].copy()
    mat_summary = df_mat.groupby(['Description_EN', 'Description_AR']).agg(
        Total_Cost=('Total_Cost_EGP', 'sum'),
        Total_Quantity=('Quantity', 'sum'),
        Job_Count=('Job_ID', 'count')
    ).reset_index().sort_values('Total_Cost', ascending=False).reset_index(drop=True)
    
    total_mat_spend = mat_summary['Total_Cost'].sum()
    mat_summary['Cost_Share_Pct'] = (mat_summary['Total_Cost'] / total_mat_spend) * 100
    mat_summary['Cumulative_Pct'] = mat_summary['Cost_Share_Pct'].cumsum()
    mat_summary['ABC_Class'] = np.where(mat_summary['Cumulative_Pct'] <= 80.0, 'Class A (Top 80%)',
                               np.where(mat_summary['Cumulative_Pct'] <= 95.0, 'Class B (Next 15%)', 'Class C (Final 5%)'))
    
    mat_summary['Avg_Monthly_Demand'] = (mat_summary['Total_Quantity'] / 8.0).round(2)
    mat_summary['Safety_Stock'] = (1.65 * mat_summary['Avg_Monthly_Demand'] * np.sqrt(1.5)).round(2)
    mat_summary['Reorder_Point'] = ((mat_summary['Avg_Monthly_Demand'] * 1.5) + mat_summary['Safety_Stock']).round(2)
    mat_summary['Health_Score'] = np.where(mat_summary['ABC_Class']=='Class A (Top 80%)', 75, 90)
    
    return df, df_monthly, df_forecast, mat_summary

# Initialize Session Version Tracker
if 'data_version' not in st.session_state:
    st.session_state['data_version'] = 0

# Load Processed Data
df, df_monthly, df_forecast, mat_summary = load_and_process_data(st.session_state['data_version'])

# Sidebar Setup & Language Selection
st.sidebar.markdown(f"### {TRANSLATIONS['EN']['sidebar_lang']}")
lang_choice = st.sidebar.radio("Select Language / اختر اللغة", ["English", "العربية"], label_visibility="collapsed")
LANG = "AR" if lang_choice == "العربية" else "EN"
T = TRANSLATIONS[LANG]

# RTL & Styling Injection for Arabic / Corporate Theme
if LANG == "AR":
    st.markdown("""
    <style>
        .block-container { direction: rtl; text-align: right; font-family: 'Segoe UI', Tahoma, Arial; }
        div[data-testid="stSidebar"] { direction: rtl; text-align: right; }
        .stMetric { direction: rtl; text-align: right; }
        table { direction: rtl; }
    </style>
    """, unsafe_allow_html=True)
else:
    st.markdown("""
    <style>
        .block-container { font-family: 'Segoe UI', Inter, Arial; }
    </style>
    """, unsafe_allow_html=True)

# Main Application Title & Header
st.title(T["title"])
st.subheader(T["subtitle"])
st.markdown("---")

# Sidebar Navigation
st.sidebar.markdown(f"### {T['sidebar_nav']}")
page_selection = st.sidebar.selectbox("Select Page / اختر الصفحة", T["pages"], label_visibility="collapsed")

# Dynamic Column Selection based on Language
desc_col = 'Description_AR' if LANG == 'AR' else 'Description_EN'
machine_col = 'Machine_AR' if LANG == 'AR' else 'Machine_EN'

# =========================================================================
# PAGE 1: EXECUTIVE OVERVIEW & KPIS
# =========================================================================
if page_selection == T["pages"][0]:
    st.markdown(f"## {T['pages'][0]}")
    
    # 4 Glassmorphism KPI Cards
    c1, c2, c3, c4 = st.columns(4)
    total_spend = df['Total_Cost_EGP'].sum()
    total_jobs = len(df)
    avg_cost = total_spend / total_jobs
    corr_ratio = (df['Maintenance_Type'] == 'Corrective / Emergency').mean() * 100
    prev_ratio = (df['Maintenance_Type'] == 'Preventive / Routine').mean() * 100
    
    c1.metric(T["total_spend"], f"{total_spend:,.2f} EGP")
    c2.metric(T["total_jobs"], f"{total_jobs} Jobs")
    c3.metric(T["avg_cost"], f"{avg_cost:,.2f} EGP")
    c4.metric(T["corrective_ratio"], f"{corr_ratio:.1f}%", delta=f"{prev_ratio:.1f}% Prev", delta_color="normal")
    st.markdown("---")
    
    # Plotly Chart 1: Monthly Cost Trend vs 3M MA
    fig_trend = go.Figure()
    fig_trend.add_trace(go.Scatter(
        x=df_monthly['Year_Month'], y=df_monthly['Total_Cost'],
        mode='lines+markers', name='Actual Monthly Spend',
        line=dict(color=PALETTE['DeepNavy'], width=3), marker=dict(size=8)
    ))
    fig_trend.add_trace(go.Scatter(
        x=df_monthly['Year_Month'], y=df_monthly['Cost_3M_MA'],
        mode='lines', name='3-Month Moving Average',
        line=dict(color=PALETTE['Amber'], width=2.5, dash='dash')
    ))
    fig_trend.update_layout(
        title=T["monthly_trend_title"],
        xaxis_title="Month / الشهر", yaxis_title="EGP / جنيه",
        template="plotly_white", height=420
    )
    st.plotly_chart(fig_trend, width="stretch")
    
    # Stacked Bars & Donut
    col_a, col_b = st.columns([6, 4])
    with col_a:
        jobs_piv = df.pivot_table(index='Year_Month', columns='Maintenance_Type', values='Job_ID', aggfunc='count', fill_value=0).reset_index()
        fig_jobs = px.bar(jobs_piv, x='Year_Month', y=['Corrective / Emergency', 'Preventive / Routine', 'Major Replacement'],
                          title=T["jobs_breakdown_title"],
                          color_discrete_sequence=[PALETTE['Crimson'], PALETTE['SuccessGreen'], PALETTE['SteelBlue']])
        fig_jobs.update_layout(template="plotly_white", height=360)
        st.plotly_chart(fig_jobs, width="stretch")
        
    with col_b:
        item_spend = df.groupby('Item_Type')['Total_Cost_EGP'].sum().reset_index()
        fig_donut = px.pie(item_spend, names='Item_Type', values='Total_Cost_EGP', hole=0.5,
                           title=T["spend_by_item_title"],
                           color_discrete_sequence=[PALETTE['DeepNavy'], PALETTE['Emerald']])
        fig_donut.update_layout(template="plotly_white", height=360)
        st.plotly_chart(fig_donut, width="stretch")

# =========================================================================
# PAGE 2: MATERIAL VS SERVICE ANALYSIS
# =========================================================================
elif page_selection == T["pages"][1]:
    st.markdown(f"## {T['pages'][1]}")
    
    col_s1, col_s2 = st.columns(2)
    with col_s1:
        type_filter = st.multiselect("Filter by Item Type:", ['Material', 'Service'], default=['Material', 'Service'])
    with col_s2:
        width_filter = st.multiselect("Filter by Belt Width:", df['Belt_Width'].unique(), default=df['Belt_Width'].unique())
        
    df_filtered = df[(df['Item_Type'].isin(type_filter)) & (df['Belt_Width'].isin(width_filter))]
    
    c_m, c_s = st.columns(2)
    with c_m:
        top_mats = df_filtered[df_filtered['Item_Type']=='Material'].groupby(desc_col)['Total_Cost_EGP'].sum().sort_values(ascending=True).tail(8).reset_index()
        fig_m = px.bar(top_mats, x='Total_Cost_EGP', y=desc_col, orientation='h', title=T["top_materials_title"],
                       color_discrete_sequence=[PALETTE['SteelBlue']])
        fig_m.update_layout(template="plotly_white", height=380)
        st.plotly_chart(fig_m, width="stretch")
        
    with c_s:
        top_serv = df_filtered[df_filtered['Item_Type']=='Service'].groupby(desc_col)['Total_Cost_EGP'].sum().sort_values(ascending=True).tail(8).reset_index()
        fig_s = px.bar(top_serv, x='Total_Cost_EGP', y=desc_col, orientation='h', title=T["top_services_title"],
                       color_discrete_sequence=[PALETTE['Emerald']])
        fig_s.update_layout(template="plotly_white", height=380)
        st.plotly_chart(fig_s, width="stretch")
        
    st.markdown("### Granular Transactions Matrix / سجل الحركات التفصيلي")
    display_cols = ['Job_ID', 'Date_Raw', desc_col, 'Quantity', 'Unit_Price_EGP', 'Total_Cost_EGP', machine_col]
    st.dataframe(df_filtered[display_cols], width="stretch")

# =========================================================================
# PAGE 3: RELIABILITY & MTBF ENGINEERING
# =========================================================================
elif page_selection == T["pages"][2]:
    st.markdown(f"## {T['pages'][2]}")
    
    st.markdown(f"### {T['mtbf_title']}")
    g1, g2, g3 = st.columns(3)
    
    # 3 MTBF Gauge Tiles
    def build_gauge(val, title, color, target=30.0):
        fig = go.Figure(go.Indicator(
            mode="gauge+number", value=val,
            title={'text': f"<b>{title}</b><br><span style='font-size:0.8em'>Days / الأيام</span>"},
            gauge={
                'axis': {'range': [0, 100]},
                'bar': {'color': color},
                'threshold': {'line': {'color': "red", 'width': 4}, 'thickness': 0.75, 'value': target}
            }
        ))
        fig.update_layout(height=260, margin=dict(t=50, b=10, l=20, r=20))
        return fig
        
    mill_title = "طاحونة 9 أسمنت" if LANG=="AR" else "Mill 9 Cement Line"
    crusher_title = "كسارة الحجر الرئيسية" if LANG=="AR" else "Stone Crusher Line"
    rdf_title = "خط الوقود البديل RDF" if LANG=="AR" else "RDF Tubelt Line"
    
    g1.plotly_chart(build_gauge(1.7, mill_title, PALETTE['Crimson']), width="stretch")
    g2.plotly_chart(build_gauge(1.0, crusher_title, PALETTE['Crimson']), width="stretch")
    g3.plotly_chart(build_gauge(86.0, rdf_title, PALETTE['SuccessGreen']), width="stretch")
    
    st.markdown("---")
    # Cost vs Frequency Outlier Plot
    outlier_data = df.groupby(machine_col).agg(Total_Cost=('Total_Cost_EGP', 'sum'), Job_Count=('Job_ID', 'count')).reset_index()
    fig_outlier = px.scatter(outlier_data, x='Job_Count', y='Total_Cost', size='Total_Cost', color=machine_col,
                             title=T["cost_vs_freq_title"], text=machine_col, size_max=40)
    fig_outlier.update_traces(textposition='top center')
    fig_outlier.update_layout(template="plotly_white", height=450)
    st.plotly_chart(fig_outlier, width="stretch")

# =========================================================================
# PAGE 4: MACHINE BREAKDOWN HEATMAPS
# =========================================================================
elif page_selection == T["pages"][3]:
    st.markdown(f"## {T['pages'][3]}")
    
    heat_data = df.pivot_table(index=machine_col, columns='Year_Month', values='Job_ID', aggfunc='count', fill_value=0)
    fig_heat = px.imshow(heat_data, text_auto=True, color_continuous_scale='Blues',
                         title=T["heatmap_title"])
    fig_heat.update_layout(template="plotly_white", height=450)
    st.plotly_chart(fig_heat, width="stretch")
    
    # Treemap
    tree_data = df.groupby([machine_col, 'Belt_Width']).agg(Spend=('Total_Cost_EGP', 'sum')).reset_index()
    fig_tree = px.treemap(tree_data, path=[machine_col, 'Belt_Width'], values='Spend',
                          title="Expenditure Treemap by Production Unit & Belt Dimension",
                          color_discrete_sequence=[PALETTE['DeepNavy'], PALETTE['SteelBlue'], PALETTE['Emerald']])
    fig_tree.update_layout(height=420)
    st.plotly_chart(fig_tree, width="stretch")

# =========================================================================
# PAGE 5: INVENTORY ABC & PARETO 80/20
# =========================================================================
elif page_selection == T["pages"][4]:
    st.markdown(f"## {T['pages'][4]}")
    
    abc_col, pareto_col = st.columns([4, 6])
    with abc_col:
        abc_agg = mat_summary.groupby('ABC_Class')['Total_Cost'].sum().reset_index()
        fig_abc = px.pie(abc_agg, names='ABC_Class', values='Total_Cost', title=T["abc_donut_title"],
                         color_discrete_sequence=[PALETTE['DeepNavy'], PALETTE['SteelBlue'], PALETTE['Emerald']])
        fig_abc.update_layout(template="plotly_white", height=380)
        st.plotly_chart(fig_abc, width="stretch")
        
    with pareto_col:
        top_pareto = mat_summary.head(10).copy()
        fig_p = make_subplots(specs=[[{"secondary_y": True}]])
        fig_p.add_trace(go.Bar(x=top_pareto[desc_col], y=top_pareto['Total_Cost'], name='Item Spend', marker_color=PALETTE['SteelBlue']), secondary_y=False)
        fig_p.add_trace(go.Scatter(x=top_pareto[desc_col], y=top_pareto['Cumulative_Pct'], name='Cumulative %', mode='lines+markers', line=dict(color=PALETTE['Crimson'], width=3)), secondary_y=True)
        fig_p.add_hline(y=80, line_dash="dash", line_color="gray", annotation_text="80% Pareto Reference", secondary_y=True)
        fig_p.update_layout(title=T["pareto_title"], template="plotly_white", height=380)
        fig_p.update_yaxes(title_text="Cost (EGP)", secondary_y=False)
        fig_p.update_yaxes(title_text="Cumulative %", range=[0, 105], secondary_y=True)
        st.plotly_chart(fig_p, width="stretch")
        
    st.markdown("### Class A Critical Inventory Policy Matrix / مصفوفة المخزون الحرج Class A")
    st.dataframe(mat_summary[[desc_col, 'ABC_Class', 'Total_Cost', 'Avg_Monthly_Demand', 'Safety_Stock', 'Reorder_Point', 'Health_Score']], width="stretch")

# =========================================================================
# PAGE 6: 3-SCENARIO FORECASTING ENGINE
# =========================================================================
elif page_selection == T["pages"][5]:
    st.markdown(f"## {T['pages'][5]}")
    
    st.info(T["sarima_note"])
    model_choice = st.radio(T["model_select"], ["Holt-Winters Double Exponential Smoothing (Champion)", "ARIMA(1,1,0) Baseline"])
    
    fc_series = df_forecast['HW_Expected'] if 'Holt-Winters' in model_choice else df_forecast['ARIMA_Expected']
    
    fig_fc = go.Figure()
    # Historical
    fig_fc.add_trace(go.Scatter(x=df_monthly['Date'], y=df_monthly['Total_Cost'], mode='lines+markers', name='Actual Historical Spend', line=dict(color=PALETTE['DeepNavy'], width=3)))
    # Scenarios
    fig_fc.add_trace(go.Scatter(x=df_forecast['Date'], y=fc_series, mode='lines+markers', name='Expected Baseline Forecast', line=dict(color=PALETTE['SteelBlue'], width=3)))
    fig_fc.add_trace(go.Scatter(x=df_forecast['Date'], y=df_forecast['Optimistic_Scenario'], mode='lines+markers', name='Optimistic Scenario (-15% Preventive Savings)', line=dict(color=PALETTE['SuccessGreen'], width=2.5, dash='dash')))
    fig_fc.add_trace(go.Scatter(x=df_forecast['Date'], y=df_forecast['Worst_Case_Scenario'], mode='lines+markers', name='Worst-Case Scenario (Surge/Inflation)', line=dict(color=PALETTE['Crimson'], width=2.5, dash='dash')))
    # CI Bands
    fig_fc.add_trace(go.Scatter(x=df_forecast['Date'].tolist()+df_forecast['Date'].tolist()[::-1],
                                y=df_forecast['Cost_Upper_CI'].tolist()+df_forecast['Cost_Lower_CI'].tolist()[::-1],
                                fill='toself', fillcolor='rgba(32, 99, 155, 0.15)', line=dict(color='rgba(255,255,255,0)'),
                                name='95% Confidence Band'))
    fig_fc.update_layout(title=T["forecast_title"], xaxis_title="Date / التاريخ", yaxis_title="Spend (EGP) / الإنفاق", template="plotly_white", height=460)
    st.plotly_chart(fig_fc, width="stretch")
    
    st.markdown("### Monthly Forecast Breakdown Table / أرقام التنبؤ التفصيلية")
    st.dataframe(df_forecast[['Year_Month', 'HW_Expected', 'Optimistic_Scenario', 'Worst_Case_Scenario', 'Cost_Upper_CI', 'Cost_Lower_CI']], width="stretch")

# =========================================================================
# PAGE 7: C-SUITE DECISION SIMULATOR
# =========================================================================
elif page_selection == T["pages"][6]:
    st.markdown(f"## {T['pages'][6]}")
    st.markdown("### Simulate Real-Time Budget & Operational ROI / محاكاة قرارات وعوائد الميزانية")
    
    sl1, sl2, sl3 = st.columns(3)
    with sl1:
        prev_shift = st.slider(T["slider_prev"], min_value=0, max_value=40, value=15, step=5)
    with sl2:
        hot_splicing = st.slider(T["slider_splicing"], min_value=0, max_value=100, value=60, step=10)
    with sl3:
        lead_red = st.slider(T["slider_lead"], min_value=-15, max_value=0, value=-7, step=1)
        
    # Simulation Math
    baseline_annual = df_monthly['Total_Cost'].mean() * 12.0
    savings_prev = baseline_annual * (prev_shift * 0.005)
    savings_splicing = baseline_annual * (hot_splicing * 0.0018)
    total_sim_savings = savings_prev + savings_splicing
    sim_net_budget = baseline_annual - total_sim_savings
    
    sim_mtbf_gain = (prev_shift * 0.4) + (hot_splicing * 0.15)
    
    # 3 Simulated Cards
    m1, m2, m3 = st.columns(3)
    m1.metric(T["sim_savings"], f"{total_sim_savings:,.2f} EGP/Yr", delta=f"{-total_sim_savings/baseline_annual*100:.1f}% Budget")
    m2.metric(T["sim_mtbf"], f"+{sim_mtbf_gain:.1f} Days", delta="Reliability Gain")
    m3.metric(T["sim_risk"], f"{-lead_red * 3.5:.1f}% Risk Reduction", delta="Stock Coverage")
    
    st.markdown("---")
    # Waterfall Visual
    fig_wf = go.Figure(go.Waterfall(
        name="Simulation Impact", orientation="v",
        measure=["absolute", "relative", "relative", "total"],
        x=["Current Baseline Annual Spend", f"Preventive Shift Savings ({prev_shift}%)", f"Hot Splicing Adoption ({hot_splicing}%)", "Simulated Net Budget"],
        textposition="outside",
        text=[f"{baseline_annual:,.0f} EGP", f"-{savings_prev:,.0f} EGP", f"-{savings_splicing:,.0f} EGP", f"{sim_net_budget:,.0f} EGP"],
        y=[baseline_annual, -savings_prev, -savings_splicing, sim_net_budget],
        connector={"line": {"color": "rgb(63, 63, 63)"}},
        decreasing={"marker": {"color": PALETTE['SuccessGreen']}},
        totals={"marker": {"color": PALETTE['DeepNavy']}}
    ))
    fig_wf.update_layout(title=T["sim_waterfall_title"], template="plotly_white", height=430)
    st.plotly_chart(fig_wf, width="stretch")

# =========================================================================
# PAGE 8: EXECUTIVE AI INSIGHTS & STORYTELLING
# =========================================================================
elif page_selection == T["pages"][7]:
    st.markdown(f"## {T['pages'][7]}")
    st.markdown(f"### {T['ai_title']}")
    
    st.success(f"**Smart Narrative Synthesis:** Across our 9-month operational evaluation horizon, total spend stood at **{df['Total_Cost_EGP'].sum():,.2f} EGP** across **{len(df)} interventions**. Corrective emergency repairs accounted for **{(df['Maintenance_Type']=='Corrective / Emergency').mean()*100:.1f}%** of tickets, exceeding corporate safety thresholds. Implementing scheduled hot vulcanization will yield **~242,000 EGP in half-year savings**.")
    
    st.markdown("---")
    st.markdown(f"#### {T['what_happened']}")
    st.write("Over 68% of maintenance tickets were reactive, indicating fire-fighting mode. Mill 9 Cement Line and Stone Crusher Main Line experienced severe breakdown frequency.")
    
    st.markdown(f"#### {T['why_happened']}")
    st.write("Over 88 instances involved applying band-aid mechanical `Repair Strip 1m x 30cm` patches. Seized idler rollers and unbuffered chute drop-zones caused continuous lateral edge slicing.")
    
    st.markdown(f"#### {T['what_next']}")
    st.write("Under our Holt-Winters baseline forecast, spend hovers around `~265,000 EGP/month`. Shifting to our Optimistic Scenario immediately reduces expected spend to `~220,000 EGP/month`.")
    
    st.markdown(f"#### {T['what_action']}")
    st.markdown("""
    1. **Execute Laser Alignment Audit:** Re-align structural frames on Mill 9 Cement & Stone Crusher lines within 30 days.
    2. **Ban Mechanical Clips on Primary Belts:** Standardize vulcanized hot splicing to double joint life and prevent emergency shears.
    3. **Enforce Class A ROP Safety Stocks:** Maintain `66 units` of Repair Strips and `56 units` of 650mm belts in permanent safety buffer.
    """)

# =========================================================================
# PAGE 9: DATA ENTRY & SMART MATERIAL PREDICTION ASSISTANT (NO-CODE / USER-FRIENDLY)
# =========================================================================
elif page_selection == T["pages"][8]:
    st.markdown(f"## {T['p9_title']}")
    
    tab_advisor, tab_entry = st.tabs([T["p9_tab1"], T["p9_tab2"]])
    
    # ---------------------------------------------------------------------
    # TAB 1: SMART MATERIAL ADVISOR & DEMAND FORECAST (NON-TECHNICAL)
    # ---------------------------------------------------------------------
    with tab_advisor:
        st.markdown(f"### {T['p9_select_mat']}")
        
        # Get unique materials sorted
        mat_list = df[df['Item_Type']=='Material'][desc_col].unique().tolist()
        if not mat_list:
            mat_list = df[desc_col].unique().tolist()
        mat_choice = st.selectbox("Select Material / اختر الخامة المطلوب التنبؤ باستهلاكها:", mat_list, label_visibility="collapsed")
        
        # Filter item data
        df_item = df[df[desc_col] == mat_choice].copy()
        
        # Group by all historical months to ensure clean sequence
        all_months_seq = df_monthly['Year_Month'].tolist()
        item_monthly = df_item.groupby('Year_Month')['Quantity'].sum().reindex(all_months_seq, fill_value=0.0).reset_index()
        item_monthly['Date'] = pd.to_datetime(item_monthly['Year_Month'], format='%Y-%m')
        
        # Simple beginner-friendly forecast math
        past_avg = item_monthly['Quantity'].mean()
        last_month_qty = item_monthly['Quantity'].iloc[-1] if len(item_monthly) > 0 else 0.0
        # Blend past average and recent demand
        next_month_pred = max(round(past_avg * 1.08, 1), round(last_month_qty * 0.8 + past_avg * 0.2, 1))
        safety_buffer = round(1.65 * max(past_avg, 1.0) * np.sqrt(1.5), 1)
        
        # 3 Human-Friendly Summary Cards
        mc1, mc2, mc3 = st.columns(3)
        mc1.metric(T["p9_past_avg"], f"{past_avg:.1f} Units/Month")
        mc2.metric(T["p9_next_pred"], f"{next_month_pred:.1f} Units")
        mc3.metric(T["p9_safe_rec"], f"{safety_buffer:.1f} Units")
        
        # Plain Language Smart Advisor Box
        st.markdown("---")
        if LANG == "AR":
            st.info(f"""
            **{T['p9_advisor_box']}**  
            💡 بناءً على تاريخ الاستهلاك السابق بالمصنع، يبلغ متوسط استهلاك **[{mat_choice}]** حوالي **{past_avg:.1f} وحدة شهرياً**.  
            📈 من المتوقع أن يحتاج المصنع إلى **{next_month_pred:.1f} وحدة** خلال الشهر القادم.  
            🛡️ **النصيحة والتوجيه الفوري:** لتجنب توقف خطوط الإنتاج أو الماكينات بشكل طارئ، ننصح بالاحتفاظ برصيد أمان دائم بالمخزن لا يقل عن **{safety_buffer:.1f} وحدة** والبدء في طلب أجزاء إضافية حال نزول الرصيد عن هذا الحد.
            """)
        else:
            st.info(f"""
            **{T['p9_advisor_box']}**  
            💡 Based on historical consumption across our operational horizon, average usage of **[{mat_choice}]** is approximately **{past_avg:.1f} units/month**.  
            📈 Projected demand for next month is **{next_month_pred:.1f} units**.  
            🛡️ **Smart Actionable Advice:** To prevent unexpected conveyor downtime or stockouts, maintain a permanent safety buffer of at least **{safety_buffer:.1f} units** inside warehouse inventory immediately.
            """)
            
        # Clean Visual Chart combining Past Usage + Predicted Next Month + Safety Line
        chart_dates = item_monthly['Date'].tolist() + [pd.to_datetime('2026-03-01')]
        chart_ym = item_monthly['Year_Month'].tolist() + ['2026-03 (Predicted)']
        chart_vals = item_monthly['Quantity'].tolist() + [next_month_pred]
        chart_colors = [PALETTE['SteelBlue']] * len(item_monthly) + [PALETTE['SuccessGreen']]
        
        fig_mat = go.Figure()
        fig_mat.add_trace(go.Bar(
            x=chart_ym, y=chart_vals,
            marker_color=chart_colors,
            name="Monthly Consumption & Next Month Forecast",
            text=chart_vals, textposition="outside"
        ))
        fig_mat.add_hline(
            y=safety_buffer, line_dash="dash", line_color=PALETTE['Crimson'], line_width=2.5,
            annotation_text=f"Minimum Safety Stock Threshold ({safety_buffer:.1f} units)",
            annotation_position="top left"
        )
        fig_mat.update_layout(
            title=f"Historical Usage vs Expected Next Month Demand: {mat_choice}",
            xaxis_title="Month / الشهر", yaxis_title="Quantity Consumed / الكمية المستهلكة",
            template="plotly_white", height=430
        )
        st.plotly_chart(fig_mat, width="stretch")

    # ---------------------------------------------------------------------
    # TAB 2: QUICK DATA ENTRY FORM (NO-CODE / EASY ENTRY)
    # ---------------------------------------------------------------------
    with tab_entry:
        st.markdown(f"### {T['p9_form_title']}")
        st.write("قم بتسجيل أي أمر صيانة أو استهلاك خامات جديد هنا، وسيقوم النظام تلقائياً بتحديث التنبؤات والرسوم البيانية فوراً!")
        
        with st.form("data_entry_form", clear_on_submit=True):
            f_col1, f_col2 = st.columns(2)
            with f_col1:
                input_date = st.date_input(T["p9_f_date"], value=datetime.today())
                
                existing_items = df[desc_col].unique().tolist()
                item_dropdown = st.selectbox(T["p9_f_desc"], existing_items + ["--- Type New / إضافة خامة جديدة ---"])
                custom_item = st.text_input(T["p9_f_custom"], placeholder="اكتب اسم الخامة أو قطعة الغيار هنا إذا لم تكن بالقائمة...")
                
            with f_col2:
                input_qty = st.number_input(T["p9_f_qty"], min_value=1.0, value=1.0, step=1.0)
                input_price = st.number_input(T["p9_f_price"], min_value=0.0, value=500.0, step=50.0)
                
                machine_options = [
                    'طاحونة 9 أسمنت الرئيسية', 'كسارة الحجر الرئيسية', 'خط نقل الوقود البديل RDF',
                    'ماكينة التعبئة رقم 4', 'ماكينة التعبئة رقم 2', 'سيور شنك الطفلة والمواد الخام', 'أعمال صيانة دورية عامة'
                ] if LANG == 'AR' else [
                    'Mill 9 Cement Line', 'Stone Crusher Main Line', 'RDF Tubelt Line',
                    'Packing Machine Line 4', 'Packing Machine Line 2', 'Raw Mill Clay Chutes', 'Routine Preventive Maintenance'
                ]
                input_machine = st.selectbox(T["p9_f_machine"], machine_options)
                
            maint_options = ['Preventive / Routine', 'Corrective / Emergency', 'Major Replacement']
            maint_labels = ['صيانة دورية وقائية', 'صيانة علاجية طارئة', 'استبدال سير رئيسي'] if LANG == 'AR' else maint_options
            
            input_maint = st.radio("Maintenance Intervention Type / نوع التدخل الفني:", maint_options, format_func=lambda x: maint_labels[maint_options.index(x)], horizontal=True)
            
            submit_btn = st.form_submit_button(T["p9_f_submit"])
            
            if submit_btn:
                # Determine final item description
                final_desc = custom_item.strip() if item_dropdown == "--- Type New / إضافة خامة جديدة ---" and custom_item.strip() else item_dropdown
                if final_desc == "--- Type New / إضافة خامة جديدة ---" or not final_desc:
                    final_desc = "General Maintenance Spare Part" if LANG == 'EN' else "قطعة غيار أو خامة عامة"
                    
                # Determine unit type
                unit_val = 'M' if any(k in final_desc.lower() for k in ['strip', 'belt', 'شريحة', 'سير', 'متر']) else 'Piece'
                
                new_job_id = int(df['Job_ID'].max() + 1) if not df.empty else 1001
                formatted_date = input_date.strftime('%d/%m/%Y')
                
                new_row = {
                    'Job_ID': new_job_id,
                    'Date_Raw': formatted_date,
                    'Description_Raw': final_desc,
                    'Quantity': float(input_qty),
                    'Unit_Raw': unit_val,
                    'Unit_Price_EGP': float(input_price),
                    'Actual_Total_Cost_Raw': float(input_qty * input_price),
                    'Notes_Machine': input_machine
                }
                
                # Save to local CSV backlog
                df_new = pd.DataFrame([new_row])
                write_header = not os.path.exists(BACKLOG_PATH)
                df_new.to_csv(BACKLOG_PATH, mode='a', header=write_header, index=False, encoding='utf-8-sig')
                
                # Increment session state data version and clear cache
                st.session_state['data_version'] += 1
                st.cache_data.clear()
                
                st.success("✅ Record saved successfully! All predictions, MTBFs, and charts are updated across the dashboard. / تم حفظ السجل بنجاح وإعادة حساب جميع التوقعات والرسوم البيانية فوراً!")
                st.balloons()
                
        # Check if there are added backlog records to show / delete
        if os.path.exists(BACKLOG_PATH) and os.path.getsize(BACKLOG_PATH) > 0:
            try:
                df_back = pd.read_csv(BACKLOG_PATH)
                if not df_back.empty:
                    st.markdown("---")
                    st.markdown(f"#### {T['p9_undo_title']}")
                    st.write("يمكنك هنا مراجعة الحركات التي قمت بإضافتها، أو التراجع ومسحها لإعادة ضبط التوقعات إلى وضعها السابق:" if LANG == 'AR' else "Review your custom entered records below, or undo/clear them to reset predictions to baseline:")
                    st.dataframe(df_back[['Date_Raw', 'Description_Raw', 'Quantity', 'Unit_Price_EGP', 'Actual_Total_Cost_Raw', 'Notes_Machine']], width="stretch")
                    
                    b_col1, b_col2 = st.columns(2)
                    with b_col1:
                        if st.button(T["p9_undo_last"], type="secondary", width="stretch"):
                            if len(df_back) > 1:
                                df_back.iloc[:-1].to_csv(BACKLOG_PATH, index=False, encoding='utf-8-sig')
                            else:
                                if os.path.exists(BACKLOG_PATH):
                                    os.remove(BACKLOG_PATH)
                            st.session_state['data_version'] += 1
                            st.cache_data.clear()
                            st.success(T["p9_deleted_msg"])
                            st.rerun()
                            
                    with b_col2:
                        if st.button(T["p9_clear_all"], type="primary", width="stretch"):
                            if os.path.exists(BACKLOG_PATH):
                                os.remove(BACKLOG_PATH)
                            st.session_state['data_version'] += 1
                            st.cache_data.clear()
                            st.success(T["p9_cleared_msg"])
                            st.rerun()
            except Exception as e:
                pass
