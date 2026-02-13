import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from io import BytesIO
from fpdf import FPDF
import base64
from st_aggrid import AgGrid
import xlsxwriter
from datetime import datetime

# ------------------------------------------------------------------------------
# 1. CONFIGURATION & SETUP
# ------------------------------------------------------------------------------

st.set_page_config(
    page_title="Port Ops Analytics Hub",
    page_icon="🚢",
    layout="wide",
    initial_sidebar_state="expanded",
)


# ------------------------------------------------------------------------------
# TRANSLATIONS
# ------------------------------------------------------------------------------
TRANSLATIONS = {
    "en": {
        "page_title": "Port Ops Analytics Hub",
        "nav_title": "🚢 Port Ops Hub",
        "nav_laundry": "Data Laundry", 
        "nav_vlookup": "Smart VLOOKUP",
        "nav_reconciler": "Smart Reconciler",
        "nav_dedupe": "Granular Deduplication",
        "nav_anomaly": "Anomaly Detector",
        "nav_pivot": "Pivot Analytics",
        "nav_dashboard": "Dashboard",
        "nav_report": "Issue Reporting",
        "ready_msg": "System Ready\nv1.2.0",
        
        # Data Laundry
        "laundry_header": "🚿 The Data Laundry",
        "laundry_desc": "Upload raw files to clean and standardize them instantly.",
        "upload_label": "Upload Raw Excel/CSV",
        "file_success": "File uploaded successfully!",
        "orig_preview": "Original Data Preview",
        "clean_tools": "Cleaning Tools",
        "btn_dedupe": "Remove Duplicates",
        "btn_fill": "Fill Missing (0 / Last Valid)",
        "btn_trim": "Trim Whitespace",
        "btn_reset": "Reset Data",
        "cleaned_snap": "### Cleaned Data Snapshot",
        "dl_cleaned": "Download Cleaned Data (Excel)",
        "msg_dedupe": "Removed {} duplicates.",
        "msg_filled": "Missing values filled.",
        "msg_trimmed": "Whitespace trimmed from text columns.",
        "msg_reset": "Data reset to original upload.",
        
        # Tool Descriptions (Laundry)
        "info_dedupe": "Identify and remove duplicate rows to ensure uniqueness.",
        "info_fill": "Replace empty cells: 0 for numbers, previous value for text.",
        "info_trim": "Clean up messy text by removing leading/trailing spaces.",
        "info_reset": "Made a mistake? Revert to the original uploaded file.",
        
        # General
        "download_btn": "Download",
        "files_loaded": "Files Loaded.",
        "error_load": "Error loading file: {}",
        "warning_upload": "Please upload a file first.",
        "success_merge": "Merged Successfully!",
        
        # VLOOKUP
        "vl_header": "⚡ Smart VLOOKUP Wizard",
        "vl_desc": "Merge columns from a Reference File into your Main File based on a common key.",
        "vl_main": "Upload Main File",
        "vl_ref": "Upload Reference File",
        "vl_config": "Configuration",
        "vl_key_main": "Join Key (Main File)",
        "vl_key_ref": "Join Key (Reference File)",
        "vl_cols": "Select Columns to Add",
        "vl_btn": "Perform Merge",
        "vl_set_main": "Set as 'Main Data' for other modules?",
        
        # Smart Merge
        "sm_header": "⚡ Smart Merge (Full-Row Integrity)",
        "sm_desc": "Merge two files with different keys and perform strict full-row de-duplication.",
        "sm_main_upload": "Upload Main File (Left)",
        "sm_ref_upload": "Upload Reference File (Right)",
        "sm_config": "Merge Configuration",
        "sm_key_main": "Select Key Column from Main File",
        "sm_key_ref": "Select Key Column from Reference File",
        "sm_cols": "Select Columns to Add from Reference",
        "sm_btn": "Run Smart Merge",
        "sm_success": "Merge & Clean Complete!",
        "sm_metric_before": "Rows Before Merge",
        "sm_metric_raw": "Rows After Merge (Raw)",
        "sm_metric_final": "Rows After Dedup (Final)",
        "sm_removed": "Exact Duplicates Removed",
        "sm_dl_btn": "Download Merged Excel",
        "sm_help_upload": "Step 1: Upload your two files. The 'Main File' is your primary list, and 'Reference File' contains extra data you want to bring in.",
        "sm_help_config": "Step 2: Choose the common column (ID) in both files to link them. Then, pick which columns from the Reference file you want to add to your Main file.",
        "sm_help_btn": "Step 3: Click to merge. The system will combine the data AND automatically remove only 100% identical duplicate rows to keep your data clean.",
        "um_metric_removed": "Duplicates Removed",
        
        # PDF Unlocker
        "pdf_header": "🔓 PDF to Excel Unlocker",
        "pdf_desc": "Unlock tabular data trapped in PDF files and convert it to Excel.",
        "pdf_upload": "Upload PDF File",
        "pdf_btn": "Process PDF",
        "pdf_success": "PDF Processed Successfully!",
        "pdf_error": "No structured tables found. This might be a scanned document or image-based PDF.",
        "pdf_preview": "Extracted Data Preview (First 20 Rows)",
        "pdf_dl_btn": "Download Extracted Excel",
        "pdf_help_expander": "ℹ️ How to use this module",
        "pdf_help_text": """
        **1. Upload PDF:**
        *   Select a PDF file that contains tables (e.g., Invoices, Manifests).
        
        **2. Process:**
        *   Click **Process PDF**. The system will scan every page.
        *   It automatically detects tables and handles repeating headers across pages.
        
        **3. Result:**
        *   Preview the data and download the clean Excel file.
        """,
        
        # Navigation Groups (New)
        "menu_home": "Home Dashboard",
        "menu_clean": "Data Cleaning",
        "menu_merge": "Smart Merge",
        "menu_pdf": "PDF Extractor",
        "menu_report": "Reports",
        
        # Dedupe
        "dd_header": "🧹 Granular De-duplication Engine",
        "dd_row_count": "Current Row Count: {}",
        "dd_cols": "Select Columns to check for Uniqueness",
        "dd_keep": "Keep Strategy",
        "dd_first": "First Occurrence",
        "dd_last": "Last Occurrence",
        "dd_btn": "Run De-duplication",
        "dd_msg_done": "De-duplication Complete!",
        "dd_orig": "Original Rows",
        "dd_removed": "Rows Removed",
        "dd_final": "Final Rows",
        "dd_help_cols": "Choose specific columns to define what a 'duplicate' is. e.g., if you select 'ID' and 'Date', rows are duplicates only if BOTH match. Leave empty to check the entire row.",
        "dd_help_keep": "Decide which row to keep: the first one found in the file, or the last one.",
        "dd_help_btn": "Click to scan the dataset and remove duplicates based on your settings above.",

        # Pivot
        "pivot_header": "📈 Instant Pivot Analytics",
        "pivot_group": "Group By (Category)",
        "pivot_calc": "Calculate (Value)",
        "pivot_func": "Function",
        "pivot_help_group": "Select a text column to categorize your data (e.g., Shipping Line, Status).",
        "pivot_help_calc": "Select a number column to calculate (e.g., Cost, Weight).",
        "pivot_help_func": "Choose the math operation: Total (Sum), Average (Mean), Count of items, etc.",
        
        # Reconciler
        "rec_header": "🔗 Smart Reconciler",
        "rec_desc": "Compare two files to find missing records or discrepancies.",
        "rec_upload_a": "Upload Finance File (List A)",
        "rec_upload_b": "Upload Operations File (List B)",
        "rec_key_select": "Select Join Key",
        "rec_btn": "Run Reconciliation",
        "rec_matched": "Matched Records",
        "rec_only_a": "Only in List A",
        "rec_only_b": "Only in List B",
        "rec_help_upload": "Upload two different lists you want to compare (e.g., your records vs the bank's records).",
        "rec_help_key": "Choose the unique ID present in BOTH files (e.g., Invoice ID or Container No) to match records against each other.",
        "rec_help_btn": "Click to compare. The system will produce 3 reports: What matches, what's missing in File A, and what's missing in File B.",
        
        # Anomaly
        "ano_header": "🚨 Rule-Based Anomaly Detector",
        "ano_desc": "Define logic to catch errors automatically.",
        "ano_rule": "Define a Rule",
        "ano_col": "Select Column to Check",
        "ano_cond": "Condition",
        "ano_val": "Value",
        "ano_btn": "Scan Data",
        "ano_found": "Found {} Violations!",
        "ano_none": "No anomalies found based on this rule.",
        "ano_help_rule": "Build a logic rule. Example: If 'Status' (Column) 'Equals' (Condition) 'Hold' (Value).",
        "ano_help_btn": "Click to scan every single row in your file. Any row matching your rule will be flagged and shown below.",
        
        # Dashboard
        "dash_header": "📊 Analyst Dashboard",
        "dash_cat": "Categorical Breakdown",
        "dash_num": "Numeric Distribution",
        "dash_time": "Timeline Analysis",
        "dash_help_auto": "This dashboard automatically generates charts based on your data types. No configuration needed.",
        
        # Reporting
        "rep_header": "📝 Official Report Generator",
        "rep_source": "Select Data Source",
        "rep_main": "Current Main Dataset",
        "rep_ano": "Last Detected Anomalies",
        "rep_rows": "Select Max Rows",
        "rep_analyst": "Analyst Name",
        "rep_gen_btn": "Generate PDF Report",
        "rep_dl_btn": "📄 Download Official PDF Report",
        "rep_help_source": "Choose which data to put in the PDF: The full cleaned dataset, or just the error rows found by the Anomaly Detector.",
        "rep_help_btn": "Click to generate a professional, printable PDF document formatted for official use.",
        
        # VLookup
        "vl_help_upload": "Upload the Main file you want to enrich, and the Reference file containing the extra data.",
        "vl_help_config": "Link the files using a common ID. Then select which columns from the Reference file should be copied over to the Main file.",
        "vl_help_btn": "Click to perform a 'Left Join'. The data from Reference will be added to Main where the IDs match.",
    },
    "ar": {
        "page_title": "منصة تحليلات الموانئ",
        "nav_title": "🚢 مركز عمليات الموانئ",
        "nav_laundry": "غسيل البيانات",
        "nav_vlookup": "معالج الدمج الذكي",
        "nav_unified": "الدمج الموحد (VLOOKUP)",
        "nav_pdf": "محول PDF (Unlocker)",
        "nav_reconciler": "المطابقة الذكية",
        "nav_dedupe": "إزالة التكرار المتقدم",
        "nav_anomaly": "كاشف الأخطاء",
        "nav_pivot": "التحليل الفوري",
        "nav_dashboard": "لوحة المعلومات",
        "nav_report": "إعداد التقارير",
        "ready_msg": "النظام جاهز\nv1.3.0",
        
        # Data Laundry
        "laundry_header": "🚿 غسيل البيانات",
        "laundry_desc": "قم برفع الملفات الخام لتنظيفها وتوحيدها فوراً.",
        "upload_label": "رفع ملف إكسل/CSV",
        "file_success": "تم رفع الملف بنجاح!",
        "orig_preview": "معاينة البيانات الأصلية",
        "clean_tools": "أدوات التنظيف",
        "btn_dedupe": "إزالة التكرارات",
        "btn_fill": "ملء القيم المفقودة (0 / السابق)",
        "btn_trim": "إزالة المسافات الزائدة",
        "btn_reset": "إعادة تعيين البيانات",
        "cleaned_snap": "### لقطة البيانات المنظفة",
        "dl_cleaned": "تحميل البيانات المنظفة (Excel)",
        "msg_dedupe": "تم إزالة {} تكرار.",
        "msg_filled": "تم ملء القيم المفقودة.",
        "msg_trimmed": "تم إزالة المسافات من النصوص.",
        "msg_reset": "تم إعادة تعيين البيانات للوضع الأصلي.",
        
        # Tool Descriptions (Laundry)
        "info_dedupe": "تحديد وإزالة الصفوف المكررة لضمان الفرادة.",
        "info_fill": "استبدال الخلايا الفارغة: 0 للأرقام، والقيمة السابقة للنصوص.",
        "info_trim": "تنظيف النصوص من المسافات الزائدة في البداية والنهاية.",
        "info_reset": "هل أخطأت؟ العودة إلى الملف الأصلي المرفوع.",
        
        # General
        "download_btn": "تحميل",
        "files_loaded": "تم تحميل الملفات.",
        "error_load": "خطأ في تحميل الملف: {}",
        "warning_upload": "الرجاء رفع ملف أولاً.",
        "success_merge": "تم الدمج بنجاح!",
        
        # VLOOKUP
        "vl_header": "⚡ معالج الدمج الذكي (VLOOKUP)",
        "vl_desc": "دمج أعمدة من ملف مرجعي إلى ملفك الرئيسي بناءً على مفتاح مشترك.",
        "vl_main": "رفع الملف الرئيسي",
        "vl_ref": "رفع الملف المرجعي",
        "vl_config": "الإعدادات",
        "vl_key_main": "مفتاح الربط (الملف الرئيسي)",
        "vl_key_ref": "مفتاح الربط (الملف المرجعي)",
        "vl_cols": "اختر الأعمدة للإضافة",
        "vl_btn": "تنفيذ الدمج",
        "vl_set_main": "تعيين كـ 'بيانات رئيسية' للوحدات الأخرى؟",
        "vl_help_upload": "ارفع الملف الرئيسي الذي تريد دعمه، والملف المرجعي الذي يحتوي على البيانات الإضافية.",
        "vl_help_config": "اربط الملفين باستخدام معرف مشترك. ثم اختر الأعمدة التي تريد نسخها من المرجعي إلى الرئيسي.",
        "vl_help_btn": "انقر لتنفيذ 'الدمج اليساري' (Left Join). ستضاف البيانات من المرجعي إلى الرئيسي حيث تتطابق المعرفات.",
        
        # Smart Merge
        "sm_header": "⚡ الدمج الذكي (مع فحص التكامل)",
        "sm_desc": "دمج ملفين بمفاتيح مختلفة مع إزالة صارمة للتكرار المطابق تماماً.",
        "sm_main_upload": "رفع الملف الرئيسي (اليسار)",
        "sm_ref_upload": "رفع الملف المرجعي (اليمين)",
        "sm_config": "إعدادات الدمج",
        "sm_key_main": "اختر عمود المفتاح من الرئيسي",
        "sm_key_ref": "اختر عمود المفتاح من المرجعي",
        "sm_cols": "اختر الأعمدة للإضافة من المرجعي",
        "sm_btn": "تشغيل الدمج الذكي",
        "sm_success": "اكتمال الدمج والتنظيف!",
        "sm_metric_before": "الصفوف قبل الدمج",
        "sm_metric_raw": "الصفوف بعد الدمج (خام)",
        "sm_metric_final": "الصفوف النهائية (بعد التنظيف)",
        "sm_removed": "تكرارات تامة محذوفة",
        "sm_dl_btn": "تحميل ملف الإكسل المدمج",
        "sm_help_upload": "الخطوة 1: ارفع ملفاتك. 'الملف الرئيسي' هو قائمتك الأساسية، و'المرجعي' يحتوي البيانات الإضافية.",
        "sm_help_config": "الخطوة 2: اختر العمود المشترك (المعرف) في كلا الملفين للربط بينهما. ثم اختر الأعمدة التي تريد إضافتها.",
        "sm_help_btn": "الخطوة 3: انقر للدمج. سيقوم النظام بدمج البيانات ثم حذف الصفوف المتطابقة 100% تلقائياً لضمان نظافة البيانات.",

        # Dedupe
        "dd_header": "🧹 محرك إزالة التكرار المتقدم",
        "dd_row_count": "عدد الصفوف الحالي: {}",
        "dd_cols": "اختر الأعمدة للتحقق من التكرار",
        "dd_keep": "استراتيجية الإبقاء",
        "dd_first": "الإبقاء على الأول",
        "dd_last": "الإبقاء على الأخير",
        "dd_btn": "تشغيل إزالة التكرار",
        "dd_msg_done": "اكتملت عملية إزالة التكرار!",
        "dd_orig": "الصفوف الأصلية",
        "dd_removed": "الصفوف المحذوفة",
        "dd_final": "الصفوف المتبقية",
        "dd_help_cols": "اختر أعمدة محددة لتعريف 'التكرار'. مثلاً: إذا اخترت 'المعرف' و'التاريخ'، سيعد الصف مكرراً فقط إذا تطابق كلاهما.",
        "dd_help_keep": "قرر أي صف تريد الاحتفاظ به: أول صف يظهر في الملف، أم الأخير.",
        "dd_help_btn": "انقر لفحص البيانات وإزالة التكرارات بناءً على إعداداتك.",

        # Pivot
        "pivot_header": "📈 التحليل المحوري الفوري",
        "pivot_group": "تجميع حسب (فئة)",
        "pivot_calc": "حساب (قيمة)",
        "pivot_func": "الدالة",
        "pivot_help_group": "اختر عمود نصي لتصنيف بياناتك (مثل: خط الشحن، الحالة).",
        "pivot_help_calc": "اختر عمود رقمي للحساب (مثل: التكلفة، الوزن).",
        "pivot_help_func": "اختر العملية الحسابية: المجموع، المتوسط، العدد، إلخ.",
        
        # Reconciler
        "rec_header": "🔗 المطابقة الذكية",
        "rec_desc": "مقارنة ملفين للعثور على السجلات المفقودة أو الاختلافات.",
        "rec_upload_a": "رفع ملف المالية (القائمة أ)",
        "rec_upload_b": "رفع ملف العمليات (القائمة ب)",
        "rec_key_select": "اختر مفتاح الربط",
        "rec_btn": "تشغيل المطابقة",
        "rec_matched": "سجلات متطابقة",
        "rec_only_a": "فقط في القائمة أ",
        "rec_only_b": "فقط في القائمة ب",
        "rec_help_upload": "ارفع قائمتين مختلفتين للمقارنة (مثلاً: سجلاتك مقابل سجلات البنك).",
        "rec_help_key": "اختر المعرف الفريد الموجود في كلا الملفين (مثل رقم الفاتورة) للمطابقة.",
        "rec_help_btn": "انقر للمقارنة. سينتج النظام 3 تقارير: ما تطابق، ما فقد من الملف أ، وما فقد من الملف ب.",
        
        # Anomaly
        "ano_header": "🚨 كاشف الأخطاء (بناءً على القواعد)",
        "ano_desc": "حدد قواعد منطقية لاكتشاف الأخطاء تلقائياً.",
        "ano_rule": "تعريف قاعدة",
        "ano_col": "اختر العمود للفحص",
        "ano_cond": "الشرط",
        "ano_val": "القيمة",
        "ano_btn": "فحص البيانات",
        "ano_found": "تم العثور على {} مخالفة!",
        "ano_none": "لم يتم العثور على شذوذ بناءً على هذه القاعدة.",
        "ano_help_rule": "ابنِ قاعدة منطقية. مثال: إذا كان 'الحالة' (عمود) 'يساوي' (شرط) 'تعليق' (قيمة).",
        "ano_help_btn": "انقر لفحص كل صف في ملفك. سيتم وضع علامة على أي صف يطابق قاعدتك.",
        
        # Dashboard
        "dash_header": "📊 لوحة معلومات المحلل",
        "dash_cat": "التوزيع حسب الفئات",
        "dash_num": "التوزيع الرقمي",
        "dash_time": "التحليل الزمني",
        "dash_help_auto": "تقوم هذه اللوحة بتوليد رسوم بيانية تلقائياً بناءً على نوع البيانات. لا حاجة للإعداد.",
        
        # Reporting
        "rep_header": "📝 مولد التقارير الرسمي",
        "rep_source": "اختر مصدر البيانات",
        "rep_main": "مجموعة البيانات الحالية",
        "rep_ano": "آخر أخطاء مكتشفة",
        "rep_rows": "عدد الصفوف في التقرير",
        "rep_analyst": "اسم المحلل",
        "rep_gen_btn": "توليد تقرير PDF",
        "rep_dl_btn": "📄 تحميل التقرير الرسمي (PDF)",
        "rep_help_source": "اختر البيانات التي ستوضع في التقرير: البيانات الكاملة، أو فقط صفوف الأخطاء المكتشفة.",
        "rep_help_btn": "انقر لتوليد وثيقة PDF احترافية قابلة للطباعة للاستخدام الرسمي.",
    }
}

def get_text(key):
    """Retrieve translation based on session state."""
    lang = st.session_state.get('lang', 'en')
    return TRANSLATIONS[lang].get(key, key)

# Custom CSS for a professional, "Dark Mode" corporate look (optional enhancement)
# Note: Layout Direction handled dynamically
def apply_style():
    lang = st.session_state.get('lang', 'en')
    direction = 'rtl' if lang == 'ar' else 'ltr'
    align = 'right' if lang == 'ar' else 'left'
    
    st.markdown(f"""
    <style>
    .main {{
        background-color: #f5f5f5;
        direction: {direction};
    }}
    .stMarkdown, .stButton, .stSelectbox, .stHeader, .stMetric {{
        text-align: {align};
        direction: {direction};
    }}
    /* Specific fix for text inputs and selects in RTL */
    .stTextInput > div > div > input {{
        direction: {direction};
        text-align: {align};
    }}
    .stSelectbox > div > div > div {{
        direction: {direction};
    }}
    
    .stButton>button {{
        width: 100%;
        border-radius: 5px;
        height: 3em;
        background-color: #004e92;
        color: white;
    }}
    .stButton>button:hover {{
        background-color: #002d55;
        border-color: #002d55;
    }}
    h1 {{
        color: #004e92;
    }}
    h2, h3 {{
        color: #333333;
    }}
    </style>
    """, unsafe_allow_html=True)

# Call apply_style at the start of app render


# Initialize Session State for Data Persistence
if 'main_df' not in st.session_state:
    st.session_state['main_df'] = None
if 'reconcile_df' not in st.session_state:
    st.session_state['reconcile_df'] = None


# ------------------------------------------------------------------------------
# 2. HELPER FUNCTIONS
# ------------------------------------------------------------------------------

def load_data(file, key_suffix="default"):
    """Loads CSV or Excel files, asking for sheet selection if needed."""
    try:
        if file.name.endswith('.csv'):
            return pd.read_csv(file)
        else:
            # Check sheets
            xl = pd.ExcelFile(file)
            if len(xl.sheet_names) > 1:
                sheet = st.selectbox(
                    f"Select Sheet for {file.name}", 
                    xl.sheet_names, 
                    key=f"sheet_{key_suffix}"
                )
                return pd.read_excel(file, sheet_name=sheet)
            else:
                return pd.read_excel(file)
    except Exception as e:
        st.error(f"Error loading file: {e}")
        return None

def convert_df_to_excel(df):
    """Converts a DataFrame to an Excel byte stream for download."""
    output = BytesIO()
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        df.to_excel(writer, index=False, sheet_name='Sheet1')
    processed_data = output.getvalue()
    return processed_data

def convert_df_to_csv(df):
    """Converts a DataFrame to a CSV byte stream for download."""
    return df.to_csv(index=False).encode('utf-8')

class PDFReport(FPDF):
    """Custom PDF Report Generator Class."""
    def header(self):
        self.set_font('Arial', 'B', 12)
        self.cell(0, 10, 'Port Operations - Official Exception Report', 0, 1, 'C')
        self.ln(10)

    def footer(self):
        self.set_y(-15)
        self.set_font('Arial', 'I', 8)
        self.cell(0, 10, f'Page {self.page_no()}', 0, 0, 'C')

    def chapter_title(self, title):
        self.set_font('Arial', 'B', 12)
        self.cell(0, 10, title, 0, 1, 'L')
        self.ln(4)

    def chapter_body(self, body):
        self.set_font('Arial', '', 10)
        self.multi_cell(0, 10, body)
        self.ln()

def generate_pdf_report(dataframe, analyst_name="Analyst"):
    """Generates a PDF report from selected dataframe rows."""
    pdf = PDFReport()
    pdf.add_page()
    
    # Metadata
    pdf.set_font("Arial", size=10)
    pdf.cell(200, 10, txt=f"Date: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}", ln=True)
    pdf.cell(200, 10, txt=f"Reporting Officer: {analyst_name}", ln=True)
    pdf.ln(10)

    # Content
    pdf.chapter_title("Issue Description")
    pdf.chapter_body("The following records have been flagged for review due to operational discrepancies or rule violations.")

    pdf.chapter_title("Flagged Records Details")
    
    # Simple Table for PDF (Column headers + Data)
    # Note: For very wide tables, FPDF can be tricky. We'll list key fields.
    cols = dataframe.columns.tolist()
    
    # Set thinner font for data
    pdf.set_font("Arial", size=8)
    
    # Header Row
    line_height = pdf.font_size * 2
    col_width = pdf.w / (len(cols) + 1)  # Distribute width roughly
    
    for row in dataframe.itertuples(index=False):
        row_text = " | ".join([str(x) for x in row])
        pdf.multi_cell(0, 5, txt=row_text, border=1)
        pdf.ln(1)
        
    pdf.ln(10)
    pdf.cell(200, 10, txt="_______________________", ln=True)
    pdf.cell(200, 10, txt="Authorized Signature", ln=True)

    return pdf.output(dest='S').encode('latin-1', errors='replace')


# ------------------------------------------------------------------------------
# 3. MODULES
# ------------------------------------------------------------------------------

def render_data_laundry():
    st.header(get_text("laundry_header"))
    st.markdown(get_text("laundry_desc"))

    uploaded_file = st.file_uploader(get_text("upload_label"), type=['xlsx', 'xls', 'csv'])

    if uploaded_file:
        df = load_data(uploaded_file, "laundry")
        if df is not None:
            st.session_state['main_df'] = df
            st.success(get_text("file_success") + f" Shape: {df.shape}")
            
            with st.expander(get_text("orig_preview")):
                st.dataframe(df.head())

            st.subheader(get_text("clean_tools"))
            
            c1, c2, c3, c4 = st.columns(4)
            
            if c1.button(get_text("btn_dedupe")):
                initial_count = len(st.session_state['main_df'])
                st.session_state['main_df'] = st.session_state['main_df'].drop_duplicates()
                final_count = len(st.session_state['main_df'])
                st.success(f"Removed {initial_count - final_count} duplicates.")

            if c2.button("Fill Missing (0 / Last Valid)"):
                # Numeric -> 0, Object -> Forward Fill
                num_cols = st.session_state['main_df'].select_dtypes(include=['number']).columns
                obj_cols = st.session_state['main_df'].select_dtypes(include=['object']).columns
                
                st.session_state['main_df'][num_cols] = st.session_state['main_df'][num_cols].fillna(0)
                st.session_state['main_df'][obj_cols] = st.session_state['main_df'][obj_cols].ffill()
                st.success("Missing values filled.")

            if c3.button("Trim Whitespace"):
                # Apply strip to all string columns
                df_obj = st.session_state['main_df'].select_dtypes(['object'])
                st.session_state['main_df'][df_obj.columns] = df_obj.apply(lambda x: x.str.strip())
                st.success("Whitespace trimmed from text columns.")

            if c4.button("Reset Data"):
                st.session_state['main_df'] = df
                st.warning("Data reset to original upload.")

            # Show cleaned data
            st.markdown("### Cleaned Data Snapshot")
            st.dataframe(st.session_state['main_df'].head(10))

            # Download
            st.download_button(
                label="Download Cleaned Data (Excel)",
                data=convert_df_to_excel(st.session_state['main_df']),
                file_name="cleaned_data.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

def render_smart_reconciler():
    st.header(get_text("rec_header"))
    st.markdown(get_text("rec_desc"))

    c1, c2 = st.columns(2)
    with c1:
        st.info(get_text("rec_help_upload"))
        file_a = st.file_uploader(get_text("rec_upload_a"), type=['xlsx', 'csv'], key='ra')
    with c2:
        file_b = st.file_uploader(get_text("rec_upload_b"), type=['xlsx', 'csv'], key='rb')

    if file_a and file_b:
        df_a = load_data(file_a, "rec_a")
        df_b = load_data(file_b, "rec_b")

        if df_a is not None and df_b is not None:
            st.info(get_text("files_loaded") + " " + get_text("rec_key_select"))
            st.caption(get_text("rec_help_key"))
            
            # Find common columns
            common_cols = list(set(df_a.columns) & set(df_b.columns))
            
            if not common_cols:
                st.error("No common column headers found! Please ensure headers match (e.g., 'ContainerID').")
            else:
                join_key = st.selectbox("Select Join Key", common_cols)
                
                st.info(get_text("rec_help_btn"))
                if st.button("Run Reconciliation"):
                    # Outer join to find all records
                    merged_df = pd.merge(df_a, df_b, on=join_key, how='outer', indicator=True)
                    
                    st.session_state['reconcile_df'] = merged_df
                    
                    # Split into categories
                    in_both = merged_df[merged_df['_merge'] == 'both']
                    only_a = merged_df[merged_df['_merge'] == 'left_only']
                    only_b = merged_df[merged_df['_merge'] == 'right_only']
                    
                    st.success("Reconciliation Complete!")
                    
                    metric_c1, metric_c2, metric_c3 = st.columns(3)
                    metric_c1.metric("Matched Records", len(in_both))
                    metric_c2.metric(f"Only in {file_a.name}", len(only_a))
                    metric_c3.metric(f"Only in {file_b.name}", len(only_b))
                    
                    # Tabs for details
                    tab1, tab2, tab3 = st.tabs(["Discrepancies (List A Only)", "Discrepancies (List B Only)", "Full Merge"])
                    
                    with tab1:
                        st.subheader(f"Missing from {file_b.name}")
                        st.dataframe(only_a)
                        if not only_a.empty:
                            st.download_button("Download List A Discrepancies", convert_df_to_excel(only_a), "missing_in_B.xlsx")
                            
                    with tab2:
                        st.subheader(f"Missing from {file_a.name}")
                        st.dataframe(only_b)
                        if not only_b.empty:
                            st.download_button("Download List B Discrepancies", convert_df_to_excel(only_b), "missing_in_A.xlsx")
                            
                    with tab3:
                        st.dataframe(merged_df)

def render_anomaly_detector():
    st.header(get_text("ano_header"))
    st.markdown(get_text("ano_desc"))

    if st.session_state['main_df'] is not None:
        df = st.session_state['main_df']
        
        with st.form("rule_form"):
            st.subheader(get_text("ano_rule"))
            st.caption(get_text("ano_help_rule"))
            col = st.selectbox(get_text("ano_col"), df.columns)
            condition = st.selectbox(get_text("ano_cond"), ["==", "!=", ">", "<", "Contains", "Is Null"])
            value = st.text_input(get_text("ano_val"))
            
            st.info(get_text("ano_help_btn"))
            submit = st.form_submit_button(get_text("ano_btn"))
        
        if submit:
            error_df = pd.DataFrame()
            
            try:
                # Logic Engine
                if condition == "==":
                    # Try numeric conversion if possible for comparison
                    if pd.to_numeric(df[col], errors='coerce').notnull().all():
                         error_df = df[df[col] == float(value)]
                    else:
                         error_df = df[df[col].astype(str) == value]
                         
                elif condition == "!=":
                     if pd.to_numeric(df[col], errors='coerce').notnull().all():
                         error_df = df[df[col] != float(value)]
                     else:
                         error_df = df[df[col].astype(str) != value]
                         
                elif condition == ">":
                    error_df = df[pd.to_numeric(df[col], errors='coerce') > float(value)]
                    
                elif condition == "<":
                    error_df = df[pd.to_numeric(df[col], errors='coerce') < float(value)]
                    
                elif condition == "Contains":
                    error_df = df[df[col].astype(str).str.contains(value, case=False, na=False)]
                    
                elif condition == "Is Null":
                    error_df = df[df[col].isnull()]
                
                st.session_state['last_errors'] = error_df
                
                if not error_df.empty:
                    st.error(f"Found {len(error_df)} Violations!")
                    st.dataframe(error_df)
                else:
                    st.success("No anomalies found based on this rule.")
                    
            except Exception as e:
                st.error(f"Error applying rule: {e}")

    else:
        st.warning("Please upload a file in the 'Data Laundry' tab first.")

def render_dashboard():
    st.header("📊 Analyst Dashboard")
    
    if st.session_state['main_df'] is not None:
        df = st.session_state['main_df']
        
        # Simple auto-viz
        num_cols = df.select_dtypes(include=['number']).columns
        cat_cols = df.select_dtypes(include=['object']).columns
        
        c1, c2 = st.columns(2)
        
        with c1:
            st.subheader("Categorical Breakdown")
            if len(cat_cols) > 0:
                x_axis = st.selectbox("Select Category", cat_cols)
                fig = px.bar(df[x_axis].value_counts().reset_index(), x='index', y=x_axis, labels={'index': x_axis, x_axis: 'Count'})
                st.plotly_chart(fig, use_container_width=True)
            else:
                st.info("No categorical data found.")

        with c2:
            st.subheader("Numeric Distribution")
            if len(num_cols) > 0:
                y_axis = st.selectbox("Select Value", num_cols)
                fig2 = px.box(df, y=y_axis)
                st.plotly_chart(fig2, use_container_width=True)
            else:
                st.info("No numeric data found.")
                
        # Time Series if date exists
        st.subheader("Timeline Analysis")
        # Try to detect date columns
        date_cols = [c for c in df.columns if 'date' in c.lower() or 'time' in c.lower()]
        if date_cols:
            date_col = st.selectbox("Select Date Column", date_cols)
            try:
                df[date_col] = pd.to_datetime(df[date_col])
                daily_counts = df.set_index(date_col).resample('D').size()
                fig3 = px.line(daily_counts, title="Daily Activity Volume")
                st.plotly_chart(fig3, use_container_width=True)
            except:
                st.warning("Could not parse selected column as date.")
        else:
            st.info("No columns with 'date' or 'time' in name detected.")
            
    else:
        st.warning("Please upload a file in the 'Data Laundry' tab first.")

def render_reporting():
    st.header("📝 Official Report Generator")
    
    # Check if we have error data from Anomaly detector or raw data
    data_source = st.radio("Select Data Source", ["Current Main Dataset", "Last Detected Anomalies"])
    
    target_df = None
    if data_source == "Current Main Dataset" and st.session_state['main_df'] is not None:
        target_df = st.session_state['main_df']
    elif data_source == "Last Detected Anomalies" and 'last_errors' in st.session_state:
        target_df = st.session_state['last_errors']
    
    if target_df is not None and not target_df.empty:
        st.dataframe(target_df.head(5))
        st.write(f"Total Rows: {len(target_df)}")
        
        st.caption(get_text("rep_help_source"))
        max_rows = st.slider(get_text("rep_rows") + " " + "(First N)", 5, 100, 20)
        analyst_name = st.text_input(get_text("rep_analyst"), "John Doe")
        
        st.info(get_text("rep_help_btn"))
        if st.button(get_text("rep_gen_btn")):
            try:
                # Slice data
                report_data = target_df.head(max_rows)
                pdf_bytes = generate_pdf_report(report_data, analyst_name)
                
                # b64 = base64.b64encode(pdf_bytes).decode()
                # href = f'<a href="data:application/octet-stream;base64,{b64}" download="Port_Operations_Report.pdf">Download PDF Report</a>'
                # st.markdown(href, unsafe_allow_html=True)
                
                st.download_button(
                    label="📄 Download Official PDF Report",
                    data=pdf_bytes,
                    file_name=f"Port_Report_{datetime.now().strftime('%Y%m%d')}.pdf",
                    mime="application/pdf"
                )
                st.success("PDF Generated Successfully!")
            except Exception as e:
                st.error(f"Error generating PDF: {e}")
    else:
        st.warning("No data available to report on.")

# ------------------------------------------------------------------------------
# 5. ADVANCED MODULES
# ------------------------------------------------------------------------------

def render_unified_merge():
    st.header(get_text("um_header"))
    st.markdown(get_text("um_desc"))
    
    # 0. Help Section (Clutter-free)
    with st.expander(get_text("um_help_expander")):
        st.markdown(get_text("um_help_text"))

    # 1. Upload Section
    c1, c2 = st.columns(2)
    with c1:
        main_file = st.file_uploader(get_text("um_main_upload"), type=['xlsx', 'csv'], key='um_main')
    with c2:
        ref_file = st.file_uploader(get_text("um_ref_upload"), type=['xlsx', 'csv'], key='um_ref')
    
    if main_file and ref_file:
        df_main = load_data(main_file, "um_main_load")
        df_ref = load_data(ref_file, "um_ref_load")
        
        if df_main is not None and df_ref is not None:
            st.success(get_text("files_loaded"))
            
            with st.form("um_form"):
                st.subheader("⚙️ " + "Configuration") # Hardcoded icon just for visual pop
                
                c_key1, c_key2 = st.columns(2)
                key_main = c_key1.selectbox(get_text("um_key_main"), df_main.columns)
                key_ref = c_key2.selectbox(get_text("um_key_ref"), df_ref.columns)
                
                cols_to_add = st.multiselect(get_text("um_cols"), 
                                           [c for c in df_ref.columns])
                
                # Checkbox for Strict Dedupe logic
                strict_dedupe = st.checkbox(get_text("um_strict_dedupe"), value=False)
                
                submit_merge = st.form_submit_button(get_text("um_btn"))
            
            if submit_merge:
                try:
                    with st.spinner("Processing..."):
                        # Prep Data
                        rows_before = len(df_main)
                        
                        # Filter Reference Columns
                        if cols_to_add:
                            # If join key not in selection, we need it momentarily for merge
                            cols_needed = list(set(cols_to_add + [key_ref]))
                            df_ref_clean = df_ref[cols_needed]
                        else:
                            # Fallback: keep only key if nothing selected? Or maybe they just want filter? 
                            # If user selects NO columns, it acts like a filter (inner join) or just adds nothing?
                            # Standard VLOOKUP behavior: usually adds columns. If none, maybe just checking existence?
                            # Let's keep key at minimum.
                            df_ref_clean = df_ref[[key_ref]]

                        # Perform Left Join
                        merged_df = pd.merge(df_main, df_ref_clean, left_on=key_main, right_on=key_ref, how='left', suffixes=('_main', '_ref'))
                        
                        # Logic Branch: Strict Dedupe
                        if strict_dedupe:
                            final_df = merged_df.drop_duplicates(keep='first')
                            removed_count = len(merged_df) - len(final_df)
                        else:
                            final_df = merged_df
                            removed_count = 0
                            
                        # Metrics in a nice card
                        st.success(get_text("um_success"))
                        
                        m1, m2, m3 = st.columns(3)
                        m1.metric(get_text("um_metric_added"), len(cols_to_add))
                        m2.metric(get_text("um_metric_rows"), len(final_df))
                        if strict_dedupe:
                            m3.metric(get_text("um_metric_removed"), removed_count, delta_color="inverse")
                        
                        st.dataframe(final_df.head(10))
                        
                        # Download and Session State
                        col_dl, col_set = st.columns(2)
                        col_dl.download_button(
                            label=get_text("download_btn") + " Excel",
                            data=convert_df_to_excel(final_df),
                            file_name="unified_merge_output.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )
                        
                        if col_set.checkbox("Set as 'Main Data'", key="um_set_main"):
                            st.session_state['main_df'] = final_df
                            st.rerun()
                    
                except Exception as e:
                    st.error(f"Error: {e}")

def render_pdf_unlocker():
    st.header(get_text("pdf_header"))
    st.warning("This module is currently disabled due to missing system dependencies (pdfplumber).")
        
    pass

def render_granular_dedupe():
    st.header("🧹 Granular De-duplication Engine")
    
    if st.session_state['main_df'] is not None:
        df = st.session_state['main_df']
        st.write(f"Current Row Count: {len(df)}")
        
        with st.form("dedupe_form"):
            subset_cols = st.multiselect("Select Columns to check for Uniqueness (Leave empty to check all)", df.columns)
            keep_option = st.radio("Keep Strategy", ["First Occurrence", "Last Occurrence"])
            submit_dedupe = st.form_submit_button("Run De-duplication")
            
        if submit_dedupe:
            subset = subset_cols if subset_cols else None
            keep = 'first' if keep_option == "First Occurrence" else 'last'
            
            initial_count = len(df)
            df_deduped = df.drop_duplicates(subset=subset, keep=keep)
            final_count = len(df_deduped)
            removed = initial_count - final_count
            
            st.success("De-duplication Complete!")
            c1, c2, c3 = st.columns(3)
            c1.metric("Original Rows", initial_count)
            c2.metric("Rows Removed", removed)
            c3.metric("Final Rows", final_count)
            
            if removed > 0:
                st.session_state['main_df'] = df_deduped
                st.info("Main dataset has been updated.")
                st.dataframe(df_deduped.head())
            else:
                st.info("No duplicates found with these settings.")
    else:
        st.warning("Please upload a file in 'Data Laundry' first.")

def render_pivot_analytics():
    st.header("📈 Instant Pivot Analytics")
    
    if st.session_state['main_df'] is not None:
        df = st.session_state['main_df']
        
        c1, c2, c3 = st.columns(3)
        group_col = c1.selectbox("Group By (Category)", df.select_dtypes(include=['object', 'category']).columns)
        agg_col = c2.selectbox("Calculate (Value)", df.select_dtypes(include=['number']).columns)
        func = c3.selectbox("Function", ["Sum", "Mean", "Count", "Min", "Max"])
        
        if group_col and agg_col:
            try:
                if func == "Sum":
                    pivot = df.groupby(group_col)[agg_col].sum().reset_index()
                elif func == "Mean":
                    pivot = df.groupby(group_col)[agg_col].mean().reset_index()
                elif func == "Count":
                    pivot = df.groupby(group_col)[agg_col].count().reset_index()
                elif func == "Min":
                    pivot = df.groupby(group_col)[agg_col].min().reset_index()
                elif func == "Max":
                    pivot = df.groupby(group_col)[agg_col].max().reset_index()
                
                # Sort by value descending
                # Sort by value descending
                pivot = pivot.sort_values(by=agg_col, ascending=False)
                
                st.subheader(f"{func} of {agg_col} by {group_col}")
                
                # Chart and Table side-by-side
                viz_col, data_col = st.columns([2, 1])
                
                with viz_col:
                    fig = px.bar(pivot, x=group_col, y=agg_col, color=agg_col)
                    st.plotly_chart(fig, use_container_width=True)
                    
                with data_col:
                    st.dataframe(pivot)
                    
            except Exception as e:
                st.error(f"Could not compute pivot: {e}")
    else:
        st.warning("Please upload a file in 'Data Laundry' first.")

def inject_custom_css():
    """Injects professional CSS for Enterprise SaaS look."""
    lang = st.session_state.get('lang', 'en')
    direction = 'rtl' if lang == 'ar' else 'ltr'
    align = 'right' if lang == 'ar' else 'left'
    
    st.markdown(f"""
    <style>
        /* Import Font */
        @import url('https://fonts.googleapis.com/css2?family=Roboto:wght@300;400;500;700&display=swap');
        
        /* Root Variables for Consistency */
        :root {{
            --primary-color: #0056b3; /* Deep Corporate Blue */
            --secondary-color: #e2e6ea; /* Light Grey-Blue */
            --background-color: #f8f9fa; /* Clean Off-White */
            --text-color: #2d3748; /* Soft Dark Grey */
            --alert-bg: #fff3cd; /* Soft Gold */
            --alert-border: #ffeeba;
            --alert-text: #856404;
        }}
        
        html, body, [class*="css"] {{
            font-family: 'Roboto', sans-serif;
            direction: {direction};
            color: var(--text-color);
        }}
        
        /* App Background */
        .stApp {{
            background-color: var(--background-color);
        }}
        
        /* Sidebar Styling */
        [data-testid="stSidebar"] {{
            background-color: #ffffff;
            border-right: 1px solid #dee2e6;
            box-shadow: 2px 0 5px rgba(0,0,0,0.02);
        }}
        
        /* Main Content Container - White Card */
        .block-container {{
            background-color: #ffffff;
            padding: 2rem;
            border-radius: 8px;
            box-shadow: 0 4px 12px rgba(0, 0, 0, 0.05);
            margin-top: 1rem;
            border-top: 4px solid var(--primary-color);
        }}
        
        /* Hide Default Streamlit Elements */
        #MainMenu {{visibility: hidden;}}
        footer {{visibility: hidden;}}
        header {{visibility: hidden;}}
        
        /* Button Styling - Primary Action */
        .stButton>button {{
            background-color: var(--primary-color);
            color: white !important;
            border-radius: 6px;
            border: none;
            padding: 0.6rem 1.2rem;
            font-weight: 600;
            font-size: 0.95rem;
            box-shadow: 0 2px 4px rgba(0,0,0,0.1);
            transition: all 0.2s ease-in-out;
            width: 100%;
            text-transform: uppercase;
            letter-spacing: 0.5px;
        }}
        .stButton>button:hover {{
            background-color: #004494;
            box-shadow: 0 4px 8px rgba(0,0,0,0.15);
            transform: translateY(-1px);
        }}
        
        /* Expander Styling - Clean & Professional */
        .streamlit-expanderHeader {{
            background-color: #ffffff;
            border-radius: 4px;
            color: var(--primary-color) !important;
            font-weight: 600;
            border: 1px solid #e9ecef;
        }}
        
        /* Metrics Styling */
        [data-testid="stMetricValue"] {{
            font-size: 2rem;
            font-weight: 700;
            color: var(--primary-color) !important;
        }}
        [data-testid="stMetricLabel"] {{
             color: #6c757d !important;
             font-weight: 500;
             font-size: 0.9rem;
        }}
        
        /* Headers Styling */
        h1, h2, h3 {{
            color: var(--primary-color) !important;
            font-weight: 700;
        }}
        h1 {{ margin-top: 0; }}
        
        p, div, label, span, li {{
            color: var(--text-color) !important;
            line-height: 1.5;
        }}
        
        /* Refined Alert/Warning Boxes */
        .stAlert {{
            background-color: var(--alert-bg);
            border: 1px solid var(--alert-border);
            color: var(--alert-text) !important;
            border-radius: 6px;
            padding: 1rem;
        }}
        
        /* Alignment based on language */
        .stMarkdown, .stButton, .stSelectbox, .stHeader, .stMetric, .stRadio {{
            text-align: {align};
        }}
        
        /* Custom Header Styling */
        .custom-header {{
            color: var(--primary-color) !important;
            font-weight: 800;
            font-size: 2.2rem;
            margin-bottom: 0.5rem;
            text-align: {align};
        }}
        .custom-subheader {{
            color: #6c757d !important;
            font-weight: 500;
            font-size: 1.1rem;
            margin-bottom: 2rem;
            padding-bottom: 1rem;
            border-bottom: 1px solid #dee2e6;
            text-align: {align};
        }}
    </style>
    """, unsafe_allow_html=True)

# ------------------------------------------------------------------------------
# 8. MAIN APP LOGIC
# ------------------------------------------------------------------------------

def main():
    # 1. Setup Session & Language
    if 'lang' not in st.session_state:
        st.session_state['lang'] = 'en'
    
    # 2. Inject CSS (Optional - keeping for styling if it works, otherwise standard)
    inject_custom_css()
    
    # 3. Sidebar (Standard)
    st.sidebar.title(get_text("nav_title"))
    
    # Language Selector
    lang_choice = st.sidebar.radio("Language / اللغة", ["English", "العربية"])
    new_lang = 'ar' if lang_choice == "العربية" else 'en'
    
    if st.session_state['lang'] != new_lang:
        st.session_state['lang'] = new_lang
        st.rerun()
        
    st.sidebar.markdown("---")
    
    # Standard Radio Navigation (Fallback)
    # Note: PDF Unlocker is hidden as it requires missing dependency
    app_mode = st.sidebar.radio(get_text("nav_title"), 
        [get_text("menu_home"),      # Dashboard
         get_text("nav_laundry"), 
         get_text("menu_merge"),     # Unified Merge
         get_text("nav_reconciler"), 
         get_text("nav_dedupe"), 
         get_text("nav_anomaly"), 
         # get_text("nav_pivot"),    # Integrated into Home now
         get_text("menu_report")])
    
    st.sidebar.info(get_text("ready_msg"))

    # 4. Routing
    if app_mode == get_text("menu_home"):
        render_dashboard()
        st.markdown("---")
        render_pivot_analytics()

    elif app_mode == get_text("nav_laundry"):
        render_data_laundry()

    elif app_mode == get_text("menu_merge"):
        render_unified_merge()
        
    elif app_mode == get_text("nav_reconciler"):
        render_smart_reconciler()

    elif app_mode == get_text("nav_dedupe"):
        render_granular_dedupe()

    elif app_mode == get_text("nav_anomaly"):
        render_anomaly_detector()

    elif app_mode == get_text("menu_report"):
        render_report_generator()

if __name__ == "__main__":
    main()
