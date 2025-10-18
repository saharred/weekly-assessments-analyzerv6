import os, sys, tempfile, io, zipfile
from pathlib import Path
from datetime import date
import pandas as pd
import streamlit as st
import matplotlib.pyplot as plt

ROOT = Path(__file__).parent.resolve()
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from src.analyzer import analyze_wide_fixed_positions  # noqa

st.set_page_config(page_title="Weekly Assessments Analyzer (v3.6)", layout="wide")
st.title("Weekly Assessments Analyzer — v3.6")
st.caption("Wide fixed (names H1, dues H3) with per-column date filtering.")

with st.sidebar:
    mode = st.radio("المصدر:", ["مجلد data/ في المستودع", "رفع ملفات من جهازك"])
    start_col = st.text_input("بداية الأعمدة (حرف عمود)", value="H")
    names_row = st.number_input("صف أسماء التقييمات (Excel)", min_value=1, value=1, step=1)
    due_row = st.number_input("صف تواريخ الاستحقاق (Excel)", min_value=1, value=3, step=1)

    st.subheader("فلترة بالتاريخ (اختياري)")
    use_date = st.checkbox("تفعيل الفلترة")
    date_range = None
    if use_date:
        rng = st.date_input("النطاق", value=(date(2025,1,1), date(2025,12,31)))
        if isinstance(rng, tuple) and len(rng)==2:
            date_range = rng

run = st.button("تشغيل التحليل الآن")

uploaded = None
tmp_dir = None

def list_sheets_local(path):
    return pd.ExcelFile(path).sheet_names

def show_table(df: pd.DataFrame, title: str, fname: str):
    st.subheader(title)
    st.dataframe(df, use_container_width=True)
    st.download_button("تنزيل CSV", df.to_csv(index=False).encode("utf-8"), fname, "text/csv")

def draw_category_chart(df: pd.DataFrame):
    counts = df["category"].value_counts().sort_index()
    fig, ax = plt.subplots()
    counts.plot(kind="bar", ax=ax)
    ax.set_title("توزيع الفئات")
    ax.set_xlabel("الفئة")
    ax.set_ylabel("عدد الطلاب")
    st.pyplot(fig)

def draw_pct_hist(df: pd.DataFrame):
    fig, ax = plt.subplots()
    ax.hist(df["solve_pct"].dropna())
    ax.set_title("توزيع نسبة الإنجاز")
    ax.set_xlabel("% الإنجاز")
    ax.set_ylabel("عدد الطلاب")
    st.pyplot(fig)

def draw_top_remaining(df: pd.DataFrame, top_n=10):
    top = df.sort_values("remaining", ascending=False).head(top_n)
    fig, ax = plt.subplots()
    ax.barh(top["student_name"], top["remaining"])
    ax.set_title(f"أعلى الطلاب من حيث التقييمات المتبقية (Top {top_n})")
    ax.set_xlabel("عدد التقييمات المتبقية")
    ax.invert_yaxis()
    st.pyplot(fig)

def make_html_reports(df: pd.DataFrame) -> bytes:
    css = "<style>body{direction:rtl;font-family:sans-serif;margin:24px;}table{width:100%;border-collapse:collapse;margin-top:12px;}th,td{border:1px solid #ddd;padding:8px;}th{background:#f5f5f5;}</style>"
    files = []
    for _, row in df.iterrows():
        html = f"<html><head><meta charset='utf-8'>{css}</head><body><h1>تقرير الطالب</h1><h2>{row.get('student_name','')}</h2><div>المادة: {row.get('subject','')}</div><table><tr><th>إجمالي</th><td>{row.get('total_assessments',0)}</td></tr><tr><th>منجز</th><td>{row.get('solved',0)}</td></tr><tr><th>المتبقي</th><td>{row.get('remaining',0)}</td></tr><tr><th>الإنجاز</th><td>{row.get('solve_pct',0)}%</td></tr><tr><th>الفئة</th><td>{row.get('category','')}</td></tr><tr><th>التوصية</th><td>{row.get('recommendation','')}</td></tr><tr><th>غير منجز</th><td>{row.get('unsolved_titles','')}</td></tr></table><p>اطبع كـ PDF من المتصفح.</p></body></html>"
        name = str(row.get("student_name","report")).replace(" ", "_")
        files.append((f"{name}.html", html.encode("utf-8")))
    import io, zipfile as zf
    bio = io.BytesIO()
    with zf.ZipFile(bio, "w", zf.ZIP_DEFLATED) as z:
        for fn, content in files:
            z.writestr(fn, content)
    return bio.getvalue()

if mode == "رفع ملفات من جهازك":
    uploaded = st.file_uploader("ارفعي .xlsx/.xls", type=["xlsx","xls"], accept_multiple_files=True)
    if uploaded:
        tmp_dir = tempfile.mkdtemp(prefix="uploads_")
        st.subheader("تحديد الشيتات")
        selections = []
        for uf in uploaded:
            p = os.path.join(tmp_dir, uf.name)
            with open(p, "wb") as out: out.write(uf.getbuffer())
            try:
                sheets = list_sheets_local(p)
                chosen = st.multiselect(f"الشيتات في {uf.name}", sheets, default=sheets)
                for s in chosen:
                    selections.append((p, s))
            except Exception as ex:
                st.error(f"فشل قراءة {uf.name}: {ex}")

if run and tmp_dir:
    try:
        parts = []
        for f,s in selections:
            df, _due = analyze_wide_fixed_positions(
                f, s, start_col_letter=start_col.strip() or "H",
                names_row=int(names_row)-1, due_row=int(due_row)-1,
                date_range=date_range
            )
            parts.append(df)
        if parts:
            all_df = pd.concat(parts, ignore_index=True)
            cols = ["student_name","subject","total_assessments","solved","remaining",
                    "unsolved_titles","solve_pct","category","recommendation"]
            cols = [c for c in cols if c in all_df.columns]
            all_df = all_df[cols]
            show_table(all_df, "الملخّص", "summary.csv")
            st.divider(); st.subheader("رسوم بيانية")
            draw_category_chart(all_df); draw_pct_hist(all_df); draw_top_remaining(all_df, top_n=10)
            st.divider()
            if st.button("إنشاء تقارير HTML للطلاب (قابلة للطباعة PDF)"):
                z = make_html_reports(all_df)
                st.download_button("تنزيل التقارير (ZIP)", z, file_name="student_reports_html.zip")
        else:
            st.warning("لا توجد بيانات صالحة.")
    except SystemExit as e:
        st.error(str(e))
    except Exception as ex:
        st.exception(ex)
elif run:
    st.warning("من فضلك ارفعي ملفات وحددي الشيتات أولًا.")
else:
    st.info("اختاري الملفات والشيتات ثم اضغطي تشغيل. الأسماء من H1 والتواريخ من H3 مع فلترة التاريخ.")
