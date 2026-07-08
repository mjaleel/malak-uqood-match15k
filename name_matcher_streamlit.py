#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
نظام مطابقة الأسماء — نسخة Streamlit
برمجة: محمد عبدالجليل
"""

import bisect
import re
from io import BytesIO

import pandas as pd
import streamlit as st
from rapidfuzz import fuzz, process
from openpyxl.styles import PatternFill

st.set_page_config(
    page_title="نظام مطابقة الأسماء",
    page_icon="🔐",
    layout="wide",
)

# ═══════════════════════════════════════════════════════════════
# 1.  دوال مشتركة
# ═══════════════════════════════════════════════════════════════

def normalize_name(name):
    """تطبيع الاسم للمطابقة - الدالة الأصلية بدون تعديل"""
    if pd.isnull(name):
        return ""
    name = str(name).strip()
    name = name.replace("ه", "ة").replace("أ", "ا").replace("إ", "ا").replace("آ", "ا")
    name = name.replace("ى", "ي").replace("ئ", "ي")
    name = re.sub(r'(عبد)([^\s])', r'\1 \2', name)
    return " ".join(name.split()).lower()


def normalize_school_name(name):
    """
    تطبيع أسماء المدارس مع معالجة الاختصارات والمسافات الزائدة.
    يزيل الاختصارات المدرسية (ع. م. ث. ش. ب. ت.) بالكامل،
    ويُوسِّع ش. إلى "الشهيد" قبل الحذف للمطابقة الصحيحة.
    """
    if pd.isnull(name):
        return ""
    name = str(name).strip()
    name = re.sub(r'\bش\s*\.\s*', 'الشهيد ', name)
    name = re.sub(r'\b[اعمثبتر]\s*\.\s*', '', name)
    name = name.replace("ه", "ة").replace("أ", "ا").replace("إ", "ا").replace("آ", "ا")
    name = name.replace("ى", "ي").replace("ئ", "ي")
    name = re.sub(r'(عبد)([^\s])', r'\1 \2', name)
    return " ".join(name.split()).lower()


def is_first_three_words_match(name1, name2):
    words1 = name1.split()
    words2 = name2.split()
    length = min(len(words1), len(words2), 3)
    if length == 0:
        return False
    if not all(words1[i] == words2[i] for i in range(length)):
        return False
    if len(words1) > 3 and len(words2) > 3:
        return words1[-1] == words2[-1]
    return True


def school_similarity(a, b):
    if not a or not b:
        return 0
    return max(fuzz.ratio(a, b), fuzz.token_set_ratio(a, b))


SCHOOL_THRESHOLD = 70


# ═══════════════════════════════════════════════════════════════
# 2.  دوال المطابقة — C++ (محسّنة بـ bisect)
# ═══════════════════════════════════════════════════════════════

def match_names_cpp(names_df, database_df, name_column_file, name_column_db,
                    selected_columns=None):
    names_df = names_df.copy()
    database_df = database_df.copy()

    names_df["normalized_name"] = names_df[name_column_file].apply(normalize_name)
    database_df["normalized_name"] = database_df[name_column_db].apply(normalize_name)

    duplicate_names = set(
        database_df["normalized_name"][database_df["normalized_name"].duplicated(keep=False)]
    )
    database_df = database_df.drop_duplicates(subset=["normalized_name"])

    columns_to_get = [name_column_db]
    if selected_columns:
        columns_to_get.extend([c for c in selected_columns if c != name_column_db])

    database_map = database_df.set_index("normalized_name")[columns_to_get].to_dict(orient="index")
    db_names_list   = list(database_map.keys())
    db_names_set    = set(db_names_list)
    db_names_sorted = sorted(db_names_list)
    rank            = {name: i for i, name in enumerate(db_names_list)}

    def find_prefix_match(norm):
        cands = []
        lo = bisect.bisect_left(db_names_sorted, norm)
        hi = bisect.bisect_left(db_names_sorted, norm + '\uffff')
        cands.extend(db_names_sorted[lo:hi])
        for i in range(1, len(norm) + 1):
            prefix = norm[:i]
            if prefix in db_names_set:
                cands.append(prefix)
        return min(cands, key=lambda c: rank[c]) if cands else None

    matched_results = []
    for original_name, normalized_name in zip(
            names_df[name_column_file], names_df["normalized_name"]):
        best_match = None
        best_score = 0
        match_data = None

        if normalized_name in db_names_set:
            best_match = normalized_name
            best_score = 100
            match_data = database_map[best_match]
        else:
            res = process.extractOne(
                normalized_name, db_names_list, scorer=fuzz.ratio, score_cutoff=85
            )
            if res:
                best_match, best_score, _ = res
                if (is_first_three_words_match(normalized_name, best_match)
                        or best_match.startswith(normalized_name)):
                    match_data = database_map[best_match]

            if not match_data:
                db_name = find_prefix_match(normalized_name)
                if db_name is not None:
                    match_data = database_map[db_name]
                    best_match = db_name
                    best_score = fuzz.ratio(normalized_name, best_match)

        if match_data:
            note = "✅ تطابق"
            if best_match in duplicate_names:
                note = "⚠️ تطابق لكن يوجد أكثر من شخص بنفس الاسم - تحقق يدوياً"
            result = {
                "الاسم الأصلي": original_name,
                "الاسم المطابق": match_data[name_column_db],
                "نسبة التطابق": f"{round(best_score)}%",
                "ملاحظة": note,
            }
            if selected_columns:
                for col in selected_columns:
                    if col in match_data:
                        result[col] = match_data[col]
        else:
            result = {
                "الاسم الأصلي": original_name,
                "الاسم المطابق": "",
                "نسبة التطابق": "",
                "ملاحظة": "❌ لم يتم العثور على تطابق",
            }
            if selected_columns:
                for col in selected_columns:
                    result[col] = ""
        matched_results.append(result)

    return pd.DataFrame(matched_results)


def match_names_dual_cpp(names_df, database_df, name_column_file, name_column_db,
                         second_col_file, second_col_db, selected_columns=None):
    names_df = names_df.copy()
    database_df = database_df.copy()

    names_df["normalized_name"]   = names_df[name_column_file].apply(normalize_name)
    database_df["normalized_name"] = database_df[name_column_db].apply(normalize_name)
    names_df["normalized_school"]   = names_df[second_col_file].apply(normalize_school_name)
    database_df["normalized_school"] = database_df[second_col_db].apply(normalize_school_name)

    columns_to_keep = [name_column_db, second_col_db, "normalized_school"]
    if selected_columns:
        columns_to_keep.extend([c for c in selected_columns if c not in columns_to_keep])

    name_groups = {}
    cols_idx = {c: database_df.columns.get_loc(c)
                for c in columns_to_keep if c in database_df.columns}
    name_idx = database_df.columns.get_loc("normalized_name")
    for row in database_df.itertuples(index=False, name=None):
        key   = row[name_idx]
        entry = {c: row[idx] for c, idx in cols_idx.items()}
        name_groups.setdefault(key, []).append(entry)

    db_unique_names     = list(name_groups.keys())
    db_unique_names_set = set(db_unique_names)
    db_names_sorted     = sorted(db_unique_names)
    rank                = {name: i for i, name in enumerate(db_unique_names)}

    def find_prefix_match(norm):
        cands = []
        lo = bisect.bisect_left(db_names_sorted, norm)
        hi = bisect.bisect_left(db_names_sorted, norm + '\uffff')
        cands.extend(db_names_sorted[lo:hi])
        for i in range(1, len(norm) + 1):
            prefix = norm[:i]
            if prefix in db_unique_names_set:
                cands.append(prefix)
        return min(cands, key=lambda c: rank[c]) if cands else None

    file_cols = [name_column_file, "normalized_name", second_col_file, "normalized_school"]
    file_idx  = {c: names_df.columns.get_loc(c) for c in file_cols}

    matched_results = []
    for row in names_df.itertuples(index=False, name=None):
        original_name    = row[file_idx[name_column_file]]
        normalized_name  = row[file_idx["normalized_name"]]
        original_school  = row[file_idx[second_col_file]]
        normalized_school = row[file_idx["normalized_school"]]

        best_match = None
        best_score = 0
        candidates = []

        if normalized_name in db_unique_names_set:
            best_match = normalized_name
            best_score = 100
            candidates = name_groups[best_match]
        else:
            res = process.extractOne(
                normalized_name, db_unique_names, scorer=fuzz.ratio, score_cutoff=85
            )
            if res:
                best_match, best_score, _ = res
                if (is_first_three_words_match(normalized_name, best_match)
                        or best_match.startswith(normalized_name)):
                    candidates = name_groups[best_match]

            if not candidates:
                found = find_prefix_match(normalized_name)
                if found is not None:
                    candidates = name_groups[found]
                    best_match = found
                    best_score = fuzz.ratio(normalized_name, best_match)

        chosen = None
        note_name    = "❌ لم يتم العثور على تطابق"
        matched_school_display = ""
        school_score_display   = ""
        note_school  = "❌ لم يتم العثور على تطابق"

        if len(candidates) == 1:
            chosen    = candidates[0]
            note_name = "✅ تطابق"
        elif len(candidates) > 1:
            scored    = [(c, school_similarity(normalized_school, c["normalized_school"]))
                         for c in candidates]
            qualified = [c for c, s in scored if s >= SCHOOL_THRESHOLD]
            if len(qualified) == 1:
                chosen    = qualified[0]
                note_name = "✅ تطابق (تم الفصل بواسطة المدرسة)"
            else:
                note_name   = "⚠️ تطابق الاسم لكن يوجد أكثر من شخص بنفس الاسم - تحقق يدوياً"
                note_school = "⚠️ بانتظار تحقق يدوي"

        if chosen:
            sc = school_similarity(normalized_school, chosen["normalized_school"])
            matched_school_display = chosen[second_col_db]
            school_score_display   = f"{round(sc)}%"
            note_school = "✅ تطابق" if sc >= SCHOOL_THRESHOLD else "❌ لم يتم العثور على تطابق"

        result = {
            "الاسم الأصلي": original_name,
            "الاسم المطابق": chosen[name_column_db] if chosen else "",
            "نسبة تطابق الاسم": f"{round(best_score)}%" if candidates else "",
            "ملاحظة الاسم": note_name,
            f"{second_col_file} (الأصلي)": original_school,
            f"{second_col_db} (المطابق)": matched_school_display,
            "نسبة تطابق المدرسة": school_score_display,
            "ملاحظة المدرسة": note_school,
        }
        if selected_columns:
            for col in selected_columns:
                result[col] = chosen.get(col, "") if chosen else ""
        matched_results.append(result)

    return pd.DataFrame(matched_results)


# ═══════════════════════════════════════════════════════════════
# 3.  دوال المطابقة — Python (الأصلية)
# ═══════════════════════════════════════════════════════════════

def match_names_py(names_df, database_df, name_column_file, name_column_db,
                   selected_columns=None):
    names_df = names_df.copy()
    database_df = database_df.copy()

    names_df["normalized_name"]   = names_df[name_column_file].apply(normalize_name)
    database_df["normalized_name"] = database_df[name_column_db].apply(normalize_name)

    duplicate_names = set(
        database_df["normalized_name"][database_df["normalized_name"].duplicated(keep=False)]
    )
    database_df = database_df.drop_duplicates(subset=["normalized_name"])

    columns_to_get = [name_column_db]
    if selected_columns:
        columns_to_get.extend([c for c in selected_columns if c != name_column_db])

    database_map   = database_df.set_index("normalized_name")[columns_to_get].to_dict(orient="index")
    db_names_list  = list(database_map.keys())

    matched_results = []
    for original_name, normalized_name in zip(
            names_df[name_column_file], names_df["normalized_name"]):
        best_match = None
        best_score = 0

        res = process.extractOne(normalized_name, db_names_list, scorer=fuzz.ratio)
        if res:
            best_match, best_score, _ = res

        match_data = None
        if best_score >= 85 and best_match:
            if (is_first_three_words_match(normalized_name, best_match)
                    or best_match.startswith(normalized_name)):
                match_data = database_map[best_match]

        if not match_data:
            for db_name in db_names_list:
                if db_name.startswith(normalized_name) or normalized_name.startswith(db_name):
                    match_data = database_map[db_name]
                    best_match = db_name
                    best_score = fuzz.ratio(normalized_name, best_match)
                    break

        if match_data:
            note = "✅ تطابق"
            if best_match in duplicate_names:
                note = "⚠️ تطابق لكن يوجد أكثر من شخص بنفس الاسم - تحقق يدوياً"
            result = {
                "الاسم الأصلي": original_name,
                "الاسم المطابق": match_data[name_column_db],
                "نسبة التطابق": f"{round(best_score)}%",
                "ملاحظة": note,
            }
            if selected_columns:
                for col in selected_columns:
                    if col in match_data:
                        result[col] = match_data[col]
        else:
            result = {
                "الاسم الأصلي": original_name,
                "الاسم المطابق": "",
                "نسبة التطابق": "",
                "ملاحظة": "❌ لم يتم العثور على تطابق",
            }
            if selected_columns:
                for col in selected_columns:
                    result[col] = ""
        matched_results.append(result)

    return pd.DataFrame(matched_results)


def match_names_dual_py(names_df, database_df, name_column_file, name_column_db,
                        second_col_file, second_col_db, selected_columns=None):
    names_df = names_df.copy()
    database_df = database_df.copy()

    names_df["normalized_name"]   = names_df[name_column_file].apply(normalize_name)
    database_df["normalized_name"] = database_df[name_column_db].apply(normalize_name)
    names_df["normalized_school"]   = names_df[second_col_file].apply(normalize_school_name)
    database_df["normalized_school"] = database_df[second_col_db].apply(normalize_school_name)

    columns_to_keep = [name_column_db, second_col_db, "normalized_school"]
    if selected_columns:
        columns_to_keep.extend([c for c in selected_columns if c not in columns_to_keep])

    name_groups = {}
    for _, row in database_df.iterrows():
        key   = row["normalized_name"]
        entry = {c: row[c] for c in columns_to_keep if c in database_df.columns}
        name_groups.setdefault(key, []).append(entry)

    db_unique_names = list(name_groups.keys())

    matched_results = []
    for _, file_row in names_df.iterrows():
        original_name     = file_row[name_column_file]
        normalized_name   = file_row["normalized_name"]
        original_school   = file_row[second_col_file]
        normalized_school = file_row["normalized_school"]

        best_match = None
        best_score = 0
        res = process.extractOne(normalized_name, db_unique_names, scorer=fuzz.ratio)
        if res:
            best_match, best_score, _ = res

        candidates = []
        if best_score >= 85 and best_match:
            if (is_first_three_words_match(normalized_name, best_match)
                    or best_match.startswith(normalized_name)):
                candidates = name_groups[best_match]

        if not candidates:
            for db_name in db_unique_names:
                if db_name.startswith(normalized_name) or normalized_name.startswith(db_name):
                    candidates = name_groups[db_name]
                    best_match = db_name
                    best_score = fuzz.ratio(normalized_name, best_match)
                    break

        chosen = None
        note_name    = "❌ لم يتم العثور على تطابق"
        matched_school_display = ""
        school_score_display   = ""
        note_school  = "❌ لم يتم العثور على تطابق"

        if len(candidates) == 1:
            chosen    = candidates[0]
            note_name = "✅ تطابق"
        elif len(candidates) > 1:
            scored    = [(c, school_similarity(normalized_school, c["normalized_school"]))
                         for c in candidates]
            qualified = [c for c, s in scored if s >= SCHOOL_THRESHOLD]
            if len(qualified) == 1:
                chosen    = qualified[0]
                note_name = "✅ تطابق (تم الفصل بواسطة المدرسة)"
            else:
                note_name   = "⚠️ تطابق الاسم لكن يوجد أكثر من شخص بنفس الاسم - تحقق يدوياً"
                note_school = "⚠️ بانتظار تحقق يدوي"

        if chosen:
            sc = school_similarity(normalized_school, chosen["normalized_school"])
            matched_school_display = chosen[second_col_db]
            school_score_display   = f"{round(sc)}%"
            note_school = "✅ تطابق" if sc >= SCHOOL_THRESHOLD else "❌ لم يتم العثور على تطابق"

        result = {
            "الاسم الأصلي": original_name,
            "الاسم المطابق": chosen[name_column_db] if chosen else "",
            "نسبة تطابق الاسم": f"{round(best_score)}%" if candidates else "",
            "ملاحظة الاسم": note_name,
            f"{second_col_file} (الأصلي)": original_school,
            f"{second_col_db} (المطابق)": matched_school_display,
            "نسبة تطابق المدرسة": school_score_display,
            "ملاحظة المدرسة": note_school,
        }
        if selected_columns:
            for col in selected_columns:
                result[col] = chosen.get(col, "") if chosen else ""
        matched_results.append(result)

    return pd.DataFrame(matched_results)


# ═══════════════════════════════════════════════════════════════
# 4.  دوال التصدير
# ═══════════════════════════════════════════════════════════════

def to_excel_basic(df):
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False)
        wb = writer.book
        ws = wb.active
        red_fill    = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
        orange_fill = PatternFill(start_color="FFE0B2", end_color="FFE0B2", fill_type="solid")
        for column in ws.columns:
            max_length = max(len(str(cell.value)) if cell.value else 0 for cell in column)
            ws.column_dimensions[column[0].column_letter].width = max_length + 2
        note_col_idx = None
        for idx, cell in enumerate(ws[1], 1):
            if "ملاحظة" in str(cell.value):
                note_col_idx = idx
                break
        if note_col_idx:
            for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
                val = str(row[note_col_idx - 1].value)
                if "⚠️" in val:
                    for cell in row:
                        cell.fill = orange_fill
                elif "❌" in val:
                    for cell in row:
                        cell.fill = red_fill
    output.seek(0)
    return output


def to_excel_combined(df):
    """🟢 موجود بقاعدة الملاك | 🔵 موجود بقاعدة العقود | 🟠 يحتاج تحقق يدوي | 🔴 غير موجود بالاثنين"""
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False)
        wb = writer.book
        ws = wb.active
        green_fill  = PatternFill(start_color="CCFFCC", end_color="CCFFCC", fill_type="solid")
        blue_fill   = PatternFill(start_color="CCE5FF", end_color="CCE5FF", fill_type="solid")
        orange_fill = PatternFill(start_color="FFE0B2", end_color="FFE0B2", fill_type="solid")
        red_fill    = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
        for column in ws.columns:
            max_length = max(len(str(cell.value)) if cell.value else 0 for cell in column)
            ws.column_dimensions[column[0].column_letter].width = max_length + 2
        source_idx = None
        for idx, cell in enumerate(ws[1], 1):
            if cell.value == "المصدر":
                source_idx = idx
                break
        if source_idx:
            for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
                val = str(row[source_idx - 1].value)
                if val == "ملاك":
                    fill = green_fill
                elif val == "عقد":
                    fill = blue_fill
                elif "تحقق" in val:
                    fill = orange_fill
                else:
                    fill = red_fill
                for cell in row:
                    cell.fill = fill
    output.seek(0)
    return output


def to_excel_dual(df):
    """🟢 تطابق الاثنان | 🟡 تطابق واحد | 🟠 يحتاج تحقق يدوي | 🔴 لا تطابق"""
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False)
        wb = writer.book
        ws = wb.active
        red_fill    = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
        green_fill  = PatternFill(start_color="CCFFCC", end_color="CCFFCC", fill_type="solid")
        yellow_fill = PatternFill(start_color="FFFACD", end_color="FFFACD", fill_type="solid")
        orange_fill = PatternFill(start_color="FFE0B2", end_color="FFE0B2", fill_type="solid")
        for column in ws.columns:
            max_length = max(len(str(cell.value)) if cell.value else 0 for cell in column)
            ws.column_dimensions[column[0].column_letter].width = max_length + 2
        note_name_idx   = None
        note_school_idx = None
        for idx, cell in enumerate(ws[1], 1):
            if cell.value == "ملاحظة الاسم":
                note_name_idx = idx
            if cell.value == "ملاحظة المدرسة":
                note_school_idx = idx
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            name_val   = str(row[note_name_idx - 1].value)   if note_name_idx   else ""
            school_val = str(row[note_school_idx - 1].value) if note_school_idx else ""
            name_ok      = "✅" in name_val
            school_ok    = "✅" in school_val
            needs_review = "⚠️" in name_val or "⚠️" in school_val
            if needs_review:
                fill = orange_fill
            elif name_ok and school_ok:
                fill = green_fill
            elif name_ok or school_ok:
                fill = yellow_fill
            else:
                fill = red_fill
            for cell in row:
                cell.fill = fill
    output.seek(0)
    return output


# ═══════════════════════════════════════════════════════════════
# 5.  دوال مساعدة للعرض
# ═══════════════════════════════════════════════════════════════

def style_results_df(df):
    """تلوين صفوف نتائج المطابقة الأساسية"""
    def color_row(row):
        note_cols = [c for c in df.columns if "ملاحظة" in c]
        if not note_cols:
            return [""] * len(row)
        note_val = str(row[note_cols[0]])
        if "⚠️" in note_val:
            return ["background-color: #FFE0B2"] * len(row)
        elif "❌" in note_val:
            return ["background-color: #FFCCCC"] * len(row)
        elif "✅" in note_val:
            return ["background-color: #CCFFCC"] * len(row)
        return [""] * len(row)
    return df.style.apply(color_row, axis=1)


def style_combined_df(df):
    """تلوين صفوف نتائج ملاك + عقود"""
    def color_row(row):
        if "المصدر" not in row.index:
            return [""] * len(row)
        val = str(row["المصدر"])
        if val == "ملاك":
            return ["background-color: #CCFFCC"] * len(row)
        elif val == "عقد":
            return ["background-color: #CCE5FF"] * len(row)
        elif "تحقق" in val or "⚠️" in val:
            return ["background-color: #FFE0B2"] * len(row)
        else:
            return ["background-color: #FFCCCC"] * len(row)
    return df.style.apply(color_row, axis=1)


def compute_stats(df, mode):
    """حساب إحصائيات النتائج"""
    total = len(df)
    if mode == "dual":
        mn = len(df[df["ملاحظة الاسم"].str.contains("✅", na=False)])
        ms = len(df[df["ملاحظة المدرسة"].str.contains("✅", na=False)])
        mb = len(df[
            df["ملاحظة الاسم"].str.contains("✅", na=False) &
            df["ملاحظة المدرسة"].str.contains("✅", na=False)
        ])
        nr = len(df[df["ملاحظة الاسم"].str.contains("⚠️", na=False)])
        return (
            f"الإجمالي: {total}   |   تطابق الاسم: {mn}   |   "
            f"تطابق المدرسة: {ms}   |   تطابق الاثنين: {mb}   |   "
            f"يحتاج تحقق: {nr}"
        )
    else:
        matched = len(df[df["ملاحظة"].str.contains("✅", na=False)])
        nr      = len(df[df["ملاحظة"].str.contains("⚠️", na=False)])
        return (
            f"الإجمالي: {total}   |   متطابق: {matched}   |   "
            f"يحتاج تحقق: {nr}   |   غير متطابق: {total - matched - nr}"
        )


# ═══════════════════════════════════════════════════════════════
# 6.  منطق مرحلة العقود
# ═══════════════════════════════════════════════════════════════

def process_contracts(stage1_results, stage1_mode, contracts_df,
                      contracts_name_col, contracts_extra_cols, fn_match):
    """معالجة مرحلة العقود ودمج النتائج — نفس منطق الأصل تماماً"""
    note_col = "ملاحظة الاسم" if stage1_mode == "dual" else "ملاحظة"

    not_found_mask    = stage1_results[note_col].str.contains("❌", na=False)
    needs_review_mask = stage1_results[note_col].str.contains("⚠️", na=False)
    all_names_df      = stage1_results[["الاسم الأصلي"]].copy()

    contracts_matched = fn_match(
        all_names_df, contracts_df,
        "الاسم الأصلي", contracts_name_col,
        contracts_extra_cols if contracts_extra_cols else None
    )

    contracts_matched = contracts_matched.rename(columns={
        "الاسم المطابق": "الاسم المطابق (عقود)",
        "نسبة التطابق":  "نسبة التطابق (عقود)",
        "ملاحظة":        "ملاحظة العقود",
    })

    final = stage1_results.copy()
    final["المصدر"] = "ملاك"
    final.loc[not_found_mask, "المصدر"] = "غير موجود"
    final.loc[needs_review_mask, "المصدر"] = "ملاك (تشابه اسم - يحتاج تحقق)"

    merged = final.merge(contracts_matched, on="الاسم الأصلي", how="left")
    found_in_contracts_any = (
        merged["ملاحظة العقود"].astype(str).str.contains("✅", na=False)
    )
    found_in_contracts_exact = found_in_contracts_any & (
        merged["الاسم الأصلي"].apply(normalize_name)
        == merged["الاسم المطابق (عقود)"].apply(normalize_name)
    )

    was_not_found = merged["المصدر"] == "غير موجود"
    merged.loc[found_in_contracts_any & was_not_found, "المصدر"] = "عقد"

    was_review = merged["المصدر"] == "ملاك (تشابه اسم - يحتاج تحقق)"
    merged.loc[found_in_contracts_exact & was_review, "المصدر"] = (
        "ملاك (تشابه) + موجود بالعقود أيضاً - تحقق يدوياً"
    )

    was_clean_owner = merged["المصدر"] == "ملاك"
    merged.loc[found_in_contracts_exact & was_clean_owner, "المصدر"] = (
        "⚠️ موجود بالملاك والعقود معاً - تحقق يدوياً (احتمال ازدواجية)"
    )

    total_checked     = len(merged)
    owner_only        = int((merged["المصدر"] == "ملاك").sum())
    contract_only     = int((merged["المصدر"] == "عقد").sum())
    both_clean_owner  = int(
        (merged["المصدر"] == "⚠️ موجود بالملاك والعقود معاً - تحقق يدوياً (احتمال ازدواجية)").sum()
    )
    both_review_owner = int(
        (merged["المصدر"] == "ملاك (تشابه) + موجود بالعقود أيضاً - تحقق يدوياً").sum()
    )
    review_only       = int((merged["المصدر"] == "ملاك (تشابه اسم - يحتاج تحقق)").sum())
    not_found_both    = int((merged["المصدر"] == "غير موجود").sum())
    needs_review_total = both_clean_owner + both_review_owner + review_only

    stats = (
        f"فُحص بالعقود: {total_checked}   |   "
        f"ملاك فقط (تطابق نظيف): {owner_only}   |   "
        f"عقد فقط: {contract_only}   |   "
        f"يحتاج تحقق (كل الأنواع): {needs_review_total}   |   "
        f"لم يوجد بالاثنين: {not_found_both}"
    )
    return merged, stats


# ═══════════════════════════════════════════════════════════════
# 7.  واجهة تاب المطابقة
# ═══════════════════════════════════════════════════════════════

def render_match_tab(prefix, fn_match, fn_dual):
    """عرض واجهة تاب المطابقة الكاملة"""

    def sk(key):
        return f"{prefix}_{key}"

    # ── رفع الملفات ──────────────────────────────────────────
    st.subheader("📂 رفع الملفات")
    col1, col2 = st.columns(2)

    with col1:
        names_file = st.file_uploader(
            "📄 ملف الأسماء", type=["xlsx", "xls"], key=sk("names_file")
        )
        if names_file is not None:
            try:
                df = pd.read_excel(names_file)
                st.session_state[sk("names_df")] = df
                st.success(f"✅ تم تحميل: {names_file.name} ({len(df)} صف)")
            except Exception as e:
                st.error(f"❌ فشل تحميل الملف: {e}")

    with col2:
        db_file = st.file_uploader(
            "📊 ملف قاعدة البيانات", type=["xlsx", "xls"], key=sk("db_file")
        )
        if db_file is not None:
            try:
                df = pd.read_excel(db_file)
                st.session_state[sk("db_df")] = df
                st.success(f"✅ تم تحميل: {db_file.name} ({len(df)} صف)")
            except Exception as e:
                st.error(f"❌ فشل تحميل الملف: {e}")

    names_df = st.session_state.get(sk("names_df"))
    db_df    = st.session_state.get(sk("db_df"))

    if names_df is None or db_df is None:
        st.info("ℹ️ يرجى تحميل ملف الأسماء وملف قاعدة البيانات للمتابعة.")
        return

    # ── إعدادات المطابقة ─────────────────────────────────────
    st.subheader("⚙️ إعدادات المطابقة")

    col1, col2 = st.columns(2)
    with col1:
        name_col_file = st.selectbox(
            "🔹 عمود الاسم في ملف الأسماء",
            names_df.columns.tolist(),
            key=sk("name_col_file"),
        )
    with col2:
        name_col_db = st.selectbox(
            "🔹 عمود الاسم في قاعدة البيانات",
            db_df.columns.tolist(),
            key=sk("name_col_db"),
        )

    use_second = st.checkbox(
        "➕ إضافة عمود ثانٍ للمطابقة (مثل اسم المدرسة)",
        key=sk("use_second"),
    )

    second_col_file = None
    second_col_db   = None
    if use_second:
        col3, col4 = st.columns(2)
        with col3:
            second_col_file = st.selectbox(
                "🔸 العمود الثاني في ملف الأسماء",
                names_df.columns.tolist(),
                key=sk("second_col_file"),
            )
        with col4:
            second_col_db = st.selectbox(
                "🔸 العمود الثاني في قاعدة البيانات",
                db_df.columns.tolist(),
                key=sk("second_col_db"),
            )

    # الأعمدة الإضافية
    exclude_cols = {name_col_db}
    if use_second and second_col_db:
        exclude_cols.add(second_col_db)
    extra_cols_options = [c for c in db_df.columns if c not in exclude_cols]

    st.write("📌 الأعمدة المراد جلبها من قاعدة البيانات (ضع علامة ✓ على ما تريد):")
    selected_extra = st.multiselect(
        "اختر الأعمدة الإضافية",
        extra_cols_options,
        key=sk("extra_cols"),
    )

    # ── زر المطابقة ──────────────────────────────────────────
    if st.button("🚀 بدء المطابقة", key=sk("btn_match"), type="primary"):
        selected_cols = selected_extra if selected_extra else None
        with st.spinner("جارٍ المطابقة..."):
            try:
                if use_second and second_col_file and second_col_db:
                    result_df = fn_dual(
                        names_df, db_df,
                        name_col_file, name_col_db,
                        second_col_file, second_col_db,
                        selected_cols,
                    )
                    st.session_state[sk("stage1_mode")] = "dual"
                else:
                    result_df = fn_match(
                        names_df, db_df,
                        name_col_file, name_col_db,
                        selected_cols,
                    )
                    st.session_state[sk("stage1_mode")] = "single"

                st.session_state[sk("result_df")]      = result_df
                st.session_state[sk("stage1_results")] = result_df
                # إعادة تعيين نتائج العقود عند إجراء مطابقة جديدة
                for k in [sk("contracts_result_df"), sk("contracts_stats"),
                          sk("contracts_df")]:
                    st.session_state.pop(k, None)
            except Exception as e:
                st.error(f"❌ خطأ في المطابقة: {e}")

    # ── النتائج ──────────────────────────────────────────────
    result_df   = st.session_state.get(sk("result_df"))
    stage1_mode = st.session_state.get(sk("stage1_mode"))

    if result_df is not None and stage1_mode is not None:
        st.subheader("📊 النتائج")
        stats = compute_stats(result_df, stage1_mode)
        st.info(stats)
        st.dataframe(style_results_df(result_df), use_container_width=True)

        fn_excel   = to_excel_dual if stage1_mode == "dual" else to_excel_basic
        excel_data = fn_excel(result_df)
        st.download_button(
            "⬇️ تحميل النتائج (Excel)",
            data=excel_data,
            file_name="نتائج_المطابقة.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key=sk("download_results"),
        )

        # ── مرحلة العقود ─────────────────────────────────────
        st.divider()
        st.subheader("🔎 مرحلة إضافية: البحث في قاعدة العقود")
        use_contracts = st.checkbox(
            "➕ تفعيل البحث في قاعدة العقود لكل الأسماء"
            " (لكشف من هو موجود بالملاك والعقود معاً)",
            key=sk("use_contracts"),
        )

        if use_contracts:
            contracts_file = st.file_uploader(
                "📑 اختر ملف قاعدة العقود",
                type=["xlsx", "xls"],
                key=sk("contracts_file"),
            )
            if contracts_file is not None:
                try:
                    cdf = pd.read_excel(contracts_file)
                    st.session_state[sk("contracts_df")] = cdf
                    st.success(f"✅ تم تحميل: {contracts_file.name} ({len(cdf)} صف)")
                except Exception as e:
                    st.error(f"❌ فشل تحميل الملف: {e}")

            contracts_df = st.session_state.get(sk("contracts_df"))
            if contracts_df is not None:
                contracts_name_col = st.selectbox(
                    "🔹 عمود الاسم في قاعدة العقود",
                    contracts_df.columns.tolist(),
                    key=sk("contracts_name_col"),
                )
                st.write("📌 الأعمدة المراد جلبها من قاعدة العقود:")
                contracts_extra = st.multiselect(
                    "اختر الأعمدة الإضافية من العقود",
                    contracts_df.columns.tolist(),
                    key=sk("contracts_extra"),
                )

                if st.button(
                    "🚀 بدء البحث في قاعدة العقود",
                    key=sk("btn_contracts"),
                    type="primary",
                ):
                    with st.spinner("جارٍ البحث في قاعدة العقود..."):
                        try:
                            stage1 = st.session_state.get(sk("stage1_results"))
                            merged, c_stats = process_contracts(
                                stage1, stage1_mode,
                                contracts_df, contracts_name_col,
                                contracts_extra if contracts_extra else None,
                                fn_match,
                            )
                            st.session_state[sk("contracts_result_df")] = merged
                            st.session_state[sk("contracts_stats")]     = c_stats
                        except Exception as e:
                            st.error(f"❌ خطأ في البحث بقاعدة العقود: {e}")

        # ── نتائج العقود ─────────────────────────────────────
        contracts_result_df = st.session_state.get(sk("contracts_result_df"))
        if contracts_result_df is not None:
            st.subheader("📊 نتائج موحّدة (ملاك + عقود)")
            c_stats = st.session_state.get(sk("contracts_stats"), "")
            st.info(c_stats)
            st.dataframe(
                style_combined_df(contracts_result_df), use_container_width=True
            )

            combined_excel = to_excel_combined(contracts_result_df)
            st.download_button(
                "⬇️ تحميل النتائج النهائية (ملاك + عقود)",
                data=combined_excel,
                file_name="نتائج_المطابقة_ملاك_وعقود.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=sk("download_contracts"),
            )


# ═══════════════════════════════════════════════════════════════
# 8.  النافذة الرئيسية
# ═══════════════════════════════════════════════════════════════

def main():
    st.title("🔐 نظام مطابقة الأسماء")
    st.caption("👨‍💻 برمجة: محمد عبدالجليل")
    st.divider()

    # ── كلمة المرور ──────────────────────────────────────────
    if "authenticated" not in st.session_state:
        st.session_state.authenticated = False

    if not st.session_state.authenticated:
        st.subheader("🔑 تسجيل الدخول")
        pw = st.text_input("كلمة المرور:", type="password", key="pw_input")
        if st.button("دخول", key="btn_login"):
            if pw == "mjaleel":
                st.session_state.authenticated = True
                st.rerun()
            else:
                st.error("❌ كلمة المرور غير صحيحة.")
        return

    st.success("✅ تم التحقق من كلمة المرور.")

    # ── التابات ──────────────────────────────────────────────
    tab_cpp, tab_py = st.tabs(["⚡ C++", "🐍 Python"])

    with tab_cpp:
        render_match_tab("cpp", match_names_cpp, match_names_dual_cpp)

    with tab_py:
        render_match_tab("py", match_names_py, match_names_dual_py)


main()
