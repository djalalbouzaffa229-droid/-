import streamlit as st
import sqlite3
import pandas as pd
import os
from datetime import datetime
from io import BytesIO
from docx import Document

# --- 1. إعدادات الصفحة والألوان المخصصة ---
st.set_page_config(page_title="المتجر الرسمي لرواية بتول", page_icon="📖", layout="centered")

PRIMARY_COLOR = "#8B0000"      # لون العناوين والأزرار (أحمر داكن ملكي)
BG_COLOR = "#FAF6F0"           # لون خلفية الصفحة (عاجي دافئ)
TEXT_COLOR = "#2C2C2C"         # لون النصوص

st.markdown(f"""
    <style>
    .stApp {{
        background-color: {BG_COLOR};
        color: {TEXT_COLOR};
    }}
    h1, h2, h3 {{
        color: {PRIMARY_COLOR} !important;
    }}
    .stButton>button, .stLinkButton>a {{
        background-color: {PRIMARY_COLOR} !important;
        color: white !important;
        border-radius: 8px;
        border: none;
        font-weight: bold;
    }}
    </style>
""", unsafe_allow_html=True)

# --- 2. إعداد قاعدة البيانات ---
def init_db():
    conn = sqlite3.connect("batoul_fixed.db")
    cursor = conn.cursor()
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS orders (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            reader_name TEXT,
            contact TEXT,
            version TEXT,
            payment_method TEXT,
            notes TEXT,
            order_date TEXT
        )
    """)
    conn.commit()
    conn.close()

def save_order(name, contact, version, payment, notes):
    conn = sqlite3.connect("batoul_fixed.db")
    cursor = conn.cursor()
    date_now = datetime.now().strftime("%Y-%m-%d %H:%M")
    cursor.execute("""
        INSERT INTO orders (reader_name, contact, version, payment_method, notes, order_date)
        VALUES (?, ?, ?, ?, ?, ?)
    """, (name, contact, version, payment, notes, date_now))
    conn.commit()
    conn.close()

def get_orders():
    conn = sqlite3.connect("batoul_fixed.db")
    df = pd.read_sql_query("SELECT * FROM orders ORDER BY id DESC", conn)
    conn.close()
    return df

# دالة لاستخراج النص من ملف Word لقراءته داخل المتجر
def read_docx_text(file_path):
    doc = Document(file_path)
    full_text = [para.text for para in doc.paragraphs if para.text.strip()]
    return "\n\n".join(full_text)

init_db()

# --- 3. الترويسة وقسم الغلاف ---
st.title("📖 المتجر الرسمي لرواية: بتول")
st.subheader("تأليف: جلال بوزافة")
st.divider()

col_cover, col_info = st.columns([1, 2])

with col_cover:
    if os.path.exists("cover.jpg"):
        st.image("cover.jpg", caption="غلاف رواية بتول", use_container_width=True)
    else:
        st.info("📚 **غلاف الرواية**\n\n*(ارفع صورة الغلاف من لوحة تحكم المؤلف في القائمة الجانبية)*")

with col_info:
    st.markdown("### ✨ عن الرواية")
    st.write(
        "رحلة أدبية مشوقة تجمع بين الغموض والمشاعر الإنسانية العميقة، "
        "حيث تتشابك الأسرار وتنكشف الحقائق في حبكة تأخذ القارئ من الصفحة الأولى حتى السطر الأخير."
    )
    st.markdown("**التصنيف:** دراما، تشويق، ورومانسية")
    st.markdown("**اللغات المتوفرة:** العربية، الإنجليزية، الإيطالية، التركية")
    
    KINDLE_URL = "https://amazon.com"
    st.link_button("🛒 شراء النسخة الرقمية عبر أمازون كيندل", KINDLE_URL, use_container_width=True)

st.divider()

# --- 4. عينة قراءة مجانية ---
with st.expander("👁️ اقرأ مقتطفاً مجانياً من الفصل الأول قبل الشراء"):
    st.markdown("""
    > **مقتطف حصري من رواية بتول:**
    > 
    > "لم تكن تلك الليلة تشبه ما سبقها؛ فكل خطوة في الممر المظلم كانت تحمل صدىً لماضٍ ظنّ الجميع أنه طُوي إلى الأبد..."
    """)

st.divider()

# --- 5. منطقة القراء (دعم Word و TXT و PDF) ---
st.subheader("🔓 منطقة القراء: اقرأ الرواية الكاملة بعد الشراء")
READER_ACCESS_CODE = "BATOUL2026"

user_code = st.text_input("أدخل رمز القراءة (Access Code):", type="password", placeholder="أدخل الرمز الذي وصلك بعد الدفع...")

if user_code:
    if user_code.strip() == READER_ACCESS_CODE:
        st.success("✅ تم التحقق بنجاح! قراءة ممتعة لرواية بتول.")
        
        if os.path.exists("batoul_novel.docx"):
            novel_text = read_docx_text("batoul_novel.docx")
            st.markdown("### 📖 نص الرواية الكامل")
            st.text_area("استمتع بالقراءة:", novel_text, height=450)
            with open("batoul_novel.docx", "rb") as docx_file:
                st.download_button(
                    "📥 تحميل الرواية الكاملة (Word)",
                    docx_file.read(),
                    file_name="رواية_بتول.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                )
                
        elif os.path.exists("batoul_novel.txt"):
            with open("batoul_novel.txt", "r", encoding="utf-8") as f:
                novel_text = f.read()
            st.markdown("### 📖 نص الرواية الكامل")
            st.text_area("استمتع بالقراءة:", novel_text, height=450)
            st.download_button("📥 تحميل نسخة نصية (TXT)", novel_text, file_name="رواية_بتول.txt")
            
        elif os.path.exists("batoul_novel.pdf"):
            with open("batoul_novel.pdf", "rb") as pdf_file:
                st.download_button("📥 تحميل الرواية الكاملة (PDF)", pdf_file.read(), file_name="رواية_بتول.pdf", mime="application/pdf")
        else:
            st.warning("تم تفعيل الرمز، ولكن المؤلف لم يرفع ملف الرواية بعد في لوحة التحكم.")
    else:
        st.error("❌ رمز القراءة غير صحيح.")

st.divider()

# --- 6. نموذج طلب الشراء ---
st.subheader("💎 اطلب نسختك مباشرة")
c1, c2 = st.columns(2)
with c1:
    st.info("### 📱 النسخة الرقمية\n• قراءة فورية داخل المتجر أو تحميل\n• **السعر:** 1000 دج / 7$")
with c2:
    st.success("### 📚 النسخة الورقية\n• توصيل متوفر داخل الجزائر\n• **السعر:** 1800 دج")

with st.form("order_form", clear_on_submit=True):
    reader_name = st.text_input("الاسم الكامل:")
    contact = st.text_input("رقم الهاتف (واتساب) أو البريد الإلكتروني:")
    version = st.selectbox("النسخة المطلوبة:", [
        "النسخة الرقمية - العربية",
        "النسخة الورقية - العربية",
        "النسخة الرقمية - الإنجليزية",
        "النسخة الرقمية - الإيطالية",
        "النسخة الرقمية - التركية"
    ])
    payment = st.selectbox("وسيلة الدفع المناسبة لك:", [
        "بريدي موب / CCP (الجزائر)",
        "الدفع عند الاستلام (للنسخة الورقية)",
        "Amazon Kindle / دفع دولي"
    ])
    notes = st.text_area("ملاحظات إضافية (العنوان للنسخة الورقية):", height=70)
    
    if st.form_submit_button("✅ إرسال وتأكيد الطلب"):
        if not reader_name.strip() or not contact.strip():
            st.error("يرجى إدخال الاسم ووسيلة التواصل لإتمام الطلب.")
        else:
            save_order(reader_name.strip(), contact.strip(), version, payment, notes.strip())
            st.success(f"شكراً لك يا {reader_name}! تم استلام طلبك بنجاح، وسنرسل لك رمز القراءة فور تأكيد الدفع.")

# --- 7. لوحة تحكم المؤلف السرية ---
with st.sidebar:
    st.header("🔐 لوحة تحكم المؤلف")
    admin_pass = st.text_input("كلمة مرور المؤلف:", type="password")
    
    if admin_pass == "1234":
        st.success("مرحباً بك يا جلال!")
        
        st.markdown("###  1. رفع غلاف الرواية")
        uploaded_cover = st.file_uploader("اختر صورة الغلاف:", type=["jpg", "jpeg", "png"])
        if uploaded_cover is not None:
            with open("cover.jpg", "wb") as f:
                f.write(uploaded_cover.getbuffer())
            st.success("تم حفظ الغلاف! حدّث الصفحة (F5).")
            
        st.divider()
        
        st.markdown("### 📄 2. رفع ملف الرواية (Word / TXT / PDF)")
        st.caption(f"رمز القراءة للزبائن: **{READER_ACCESS_CODE}**")
        uploaded_novel = st.file_uploader("ارفع الرواية الكاملة:", type=["docx", "txt", "pdf"])
        if uploaded_novel is not None:
            # حذف أي نسخة سابقة بصيغة مختلفة لتجنب التعارض
            for old_file in ["batoul_novel.docx", "batoul_novel.txt", "batoul_novel.pdf"]:
                if os.path.exists(old_file):
                    os.remove(old_file)
                    
            ext = uploaded_novel.name.split(".")[-1].lower()
            with open(f"batoul_novel.{ext}", "wb") as f:
                f.write(uploaded_novel.getbuffer())
            st.success(f"تم رفع الرواية بصيغة ({ext.upper()}) بنجاح!")
            
        st.divider()
        
        st.markdown("### 📊 3. سجل الطلبات")
        df_orders = get_orders()
        if df_orders.empty:
            st.info("لا توجد طلبات مسجلة حتى الآن.")
        else:
            st.metric("إجمالي الطلبات", len(df_orders))
            st.dataframe(df_orders, use_container_width=True, hide_index=True)
            excel_buf = BytesIO()
            df_orders.to_excel(excel_buf, index=False)
            excel_buf.seek(0)
            st.download_button("📥 تحميل الطلبات (Excel)", excel_buf, file_name="طلبات_بتول.xlsx")
            
    elif admin_pass != "":
        st.error("كلمة المرور غير صحيحة!")


