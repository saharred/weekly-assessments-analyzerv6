import os, re, glob
import pandas as pd
from pathlib import Path
from typing import Dict, List, Optional, Tuple

DATA_DIR = os.environ.get("DATA_DIR", "data")
IGNORE_CODES = {"i","ab","x"}

AR_MONTHS = {
    "يناير":"Jan","فبراير":"Feb","مارس":"Mar","أبريل":"Apr","ابريل":"Apr",
    "مايو":"May","يونيو":"Jun","يوليو":"Jul","أغسطس":"Aug","اغسطس":"Aug",
    "سبتمبر":"Sep","أكتوبر":"Oct","اكتوبر":"Oct","نوفمبر":"Nov","ديسمبر":"Dec"
}

def _to_date_any(s):
    if pd.isna(s): return pd.NaT
    txt = str(s).strip()
    if not txt: return pd.NaT
    for ar,en in AR_MONTHS.items():
        txt = txt.replace(ar, en)
    for dayfirst in (True, False):
        try:
            return pd.to_datetime(txt, dayfirst=dayfirst, errors="raise").date()
        except Exception:
            pass
    return pd.NaT

def list_sheets(path:str):
    return pd.ExcelFile(path).sheet_names

def _read_sheet(path:str, sheet:str, header=None):
    engine = "xlrd" if Path(path).suffix.lower()==".xls" else None
    return pd.read_excel(path, sheet_name=sheet, engine=engine, header=header)

def _col_letter_to_idx(letter: str) -> int:
    letter = letter.upper()
    idx = 0
    for ch in letter:
        if not ('A' <= ch <= 'Z'): continue
        idx = idx * 26 + (ord(ch) - ord('A') + 1)
    return idx - 1

def classify_ar(pct: float) -> str:
    if pct is None: return "غير محدد"
    if pct >= 90: return "البلاتينية"
    if pct >= 80: return "الذهبي"
    if pct >= 70: return "الفضي"
    if pct >= 60: return "البرونزي"
    return "تحتاج إلى تحسين"

def recommendation_for(category: str, total: int, solved: int) -> str:
    if total > 0 and solved == 0:
        return "لم يتم حل التقييمات الأسبوعية، حاول وستجد الرحلة ممتعة"
    if category == "البلاتينية":
        return "أشكرك يا بطل على تميزك"
    if category == "الذهبي":
        return "أداء جيد جدًا، حل جميع التقييمات حتى تصعد إلى الفئة البلاتينية، أنت قدّها"
    if category == "الفضي":
        return "أداء جيد، حل جميع التقييمات حتى تصعد إلى الفئة البلاتينية"
    if category == "البرونزي":
        return "لديك الكثير من التقييمات لم يتم حلها لكن ما زال هناك وقت للوصول إلى الفئة البلاتينية"
    return "اجتهد أكثر، هناك فرصة للوصول إلى الفئة البلاتينية"

def analyze_wide_fixed_positions(path: str, sheet: str,
                                 start_col_letter="H", names_row=0, due_row=2,
                                 date_range: Optional[Tuple[Optional[object], Optional[object]]] = None):
    raw = _read_sheet(path, sheet, header=None)

    start_ci = _col_letter_to_idx(start_col_letter)
    assess_cols = []
    for c in range(start_ci, raw.shape[1]):
        v = raw.iat[names_row, c]
        if pd.isna(v): continue
        s = str(v).strip()
        if not s or s.lower()=="overall": continue
        assess_cols.append(c)
    if not assess_cols:
        raise SystemExit("لم أجد أسماء تقييمات في H1 يميناً.")

    name_map = {c: str(raw.iat[names_row, c]).strip() for c in assess_cols}
    due_map = {c: _to_date_any(raw.iat[due_row, c]) for c in assess_cols}

    if date_range:
        start, end = date_range
        def in_range(d):
            if d is None or pd.isna(d): return False
            if start and d < start: return False
            if end and d > end: return False
            return True
        assess_cols = [c for c in assess_cols if in_range(due_map.get(c))]

    students_anchor = None
    for r in range(raw.shape[0]):
        if any(str(x).strip()=="الطلاب" for x in raw.iloc[r].tolist()):
            students_anchor = r; break
    if students_anchor is None:
        raise SystemExit("لم أجد خلية عنوان 'الطلاب'.")
    name_col = next((ci for ci in range(raw.shape[1]) if str(raw.iat[students_anchor, ci]).strip()=="الطلاب"), 0)
    start_row = students_anchor + 1

    rows = []
    for r in range(start_row, raw.shape[0]):
        student = raw.iat[r, name_col]
        if pd.isna(student) or str(student).strip()=="":
            continue
        student = str(student).strip()
        total = 0; mcount = 0; m_titles = []
        for c in assess_cols:
            val = raw.iat[r, c]
            s = str(val).strip().lower()
            if s in IGNORE_CODES or s=="":
                continue
            total += 1
            if s == "m":
                mcount += 1
                t = name_map.get(c, "")
                if t: m_titles.append(t)
        solved = max(total - mcount, 0)
        pct = round((solved/total)*100, 2) if total>0 else 0.0
        category = classify_ar(pct if total>0 else 0.0)
        reco = recommendation_for(category, total, solved)
        rows.append({
            "student_name": student,
            "subject": sheet,
            "total_assessments": total,
            "solved": solved,
            "remaining": mcount,
            "unsolved_titles": ", ".join(m_titles),
            "solve_pct": pct,
            "category": category,
            "recommendation": reco,
        })
    return pd.DataFrame(rows), due_map
