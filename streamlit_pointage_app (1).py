import io
from datetime import datetime, time, timedelta
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Gestion du pointage", page_icon="⏱️", layout="wide")

st.title("⏱️ Gestion du pointage — Calcul des heures et des retards")
st.caption("Importez votre fichier Excel, vérifiez et modifiez les données, puis exportez le résultat.")

def to_minutes(value):
    """Convertit une heure Excel ou une chaîne horaire en minutes depuis minuit."""
    if pd.isna(value) or str(value).strip() == "":
        return None
    if isinstance(value, pd.Timestamp):
        return value.hour * 60 + value.minute + value.second / 60
    if isinstance(value, datetime):
        return value.hour * 60 + value.minute + value.second / 60
    if isinstance(value, time):
        return value.hour * 60 + value.minute + value.second / 60
    if isinstance(value, timedelta):
        return value.total_seconds() / 60
    # Valeur numérique Excel parfois stockée comme fraction de journée
    if isinstance(value, (int, float)) and 0 <= value < 1:
        return value * 24 * 60
    parsed = pd.to_datetime(str(value).strip(), errors="coerce")
    if pd.isna(parsed):
        return None
    return parsed.hour * 60 + parsed.minute + parsed.second / 60

def fmt_duration(minutes):
    if pd.isna(minutes) or minutes is None:
        return ""
    minutes = max(0, int(round(minutes)))
    return f"{minutes // 60:02d}:{minutes % 60:02d}"

def choose_column(label, columns, default=None, optional=False):
    options = ["— Aucun —"] + list(columns) if optional else list(columns)
    index = 0
    if default in options:
        index = options.index(default)
    value = st.selectbox(label, options, index=index)
    return None if value == "— Aucun —" else value

uploaded = st.file_uploader("حمّل ملف Excel ديال البوانتاج (.xlsx أو .xls)", type=["xlsx", "xls"])

if uploaded:
    try:
        workbook = pd.ExcelFile(uploaded)
        sheet = st.selectbox("اختيار ورقة العمل", workbook.sheet_names)
        original = pd.read_excel(uploaded, sheet_name=sheet)
    except Exception as exc:
        st.error(f"تعذر قراءة الملف: {exc}")
        st.stop()

    if original.empty:
        st.warning("الورقة المختارة لا تحتوي على بيانات.")
        st.stop()

    st.subheader("1) ربط الأعمدة")
    st.info("اختَر العمود المناسب لكل معلومة. يمكن أن تكون أسماء الأعمدة في ملفك مختلفة.")
    cols = list(original.columns)
    c1, c2, c3 = st.columns(3)
    with c1:
        employee_col = choose_column("اسم/رقم الأجير", cols, optional=True)
        date_col = choose_column("تاريخ العمل", cols, optional=True)
    with c2:
        arrival_col = choose_column("ساعة الدخول الفعلية", cols)
        departure_col = choose_column("ساعة الخروج الفعلية", cols)
    with c3:
        planned_col = choose_column("ساعة بداية العمل المقررة", cols)
        break_start_col = choose_column("بداية الاستراحة (اختياري)", cols, optional=True)
        break_end_col = choose_column("نهاية الاستراحة (اختياري)", cols, optional=True)

    st.subheader("2) إعدادات الحساب")
    a, b, c = st.columns(3)
    with a:
        grace = st.number_input("السماح قبل احتساب التأخير (دقائق)", min_value=0, max_value=120, value=0)
    with b:
        required_hours = st.number_input("الساعات اليومية المرجعية", min_value=0.0, max_value=24.0, value=8.0, step=0.5)
    with c:
        overnight = st.checkbox("السماح بورديات تتجاوز منتصف الليل", value=False)

    st.subheader("3) مراجعة وتعديل البيانات")
    edited = st.data_editor(
        original,
        use_container_width=True,
        num_rows="dynamic",
        key="pointage_editor",
    )

    if st.button("احسب ساعات العمل والتأخير", type="primary", use_container_width=True):
        result = edited.copy()
        work_values, late_values, break_values, status_values = [], [], [], []

        for _, row in result.iterrows():
            arr = to_minutes(row.get(arrival_col))
            dep = to_minutes(row.get(departure_col))
            planned = to_minutes(row.get(planned_col))
            bs = to_minutes(row.get(break_start_col)) if break_start_col else None
            be = to_minutes(row.get(break_end_col)) if break_end_col else None

            if arr is None or dep is None:
                work_values.append(None)
                late_values.append(None)
                break_values.append(None)
                status_values.append("بيانات ناقصة")
                continue

            gross = dep - arr
            if gross < 0 and overnight:
                gross += 24 * 60
            elif gross < 0:
                work_values.append(None)
                late_values.append(None)
                break_values.append(None)
                status_values.append("تحقق من توقيت الخروج")
                continue

            pause = 0
            if bs is not None and be is not None:
                pause = be - bs
                if pause < 0 and overnight:
                    pause += 24 * 60
                if pause < 0:
                    pause = 0

            net = max(0, gross - pause)
            late = max(0, arr - planned - grace) if planned is not None else None

            work_values.append(net)
            late_values.append(late)
            break_values.append(pause)
            status_values.append("مكتمل")

        result["مدة الاستراحة"] = [fmt_duration(x) for x in break_values]
        result["ساعات العمل الصافية"] = [fmt_duration(x) for x in work_values]
        result["التأخير"] = [fmt_duration(x) if x is not None else "" for x in late_values]
        result["حالة السطر"] = status_values

        result["_work_min"] = work_values
        result["_late_min"] = late_values
        valid_work = [x for x in work_values if x is not None]
        valid_late = [x for x in late_values if x is not None]
        total_work = sum(valid_work) if valid_work else 0
        total_late = sum(valid_late) if valid_late else 0

        st.session_state["pointage_result"] = result
        st.session_state["pointage_summary"] = {
            "rows": len(result),
            "valid": len(valid_work),
            "work": total_work,
            "late": total_late,
            "required": required_hours,
        }

if "pointage_result" in st.session_state:
    result = st.session_state["pointage_result"].copy()
    summary = st.session_state["pointage_summary"]
    st.subheader("4) النتيجة")
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("عدد الأسطر", summary["rows"])
    m2.metric("الأسطر المحسوبة", summary["valid"])
    m3.metric("مجموع ساعات العمل", fmt_duration(summary["work"]))
    m4.metric("مجموع التأخير", fmt_duration(summary["late"]))

    display_result = result.drop(columns=["_work_min", "_late_min"], errors="ignore")
    st.dataframe(display_result, use_container_width=True, hide_index=True)

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        display_result.to_excel(writer, index=False, sheet_name="Résultat pointage")
        # Synthèse par salarié si un champ d'identification a été choisi
        if employee_col and employee_col in result.columns:
            temp = result.copy()
            temp["_work_min"] = pd.to_numeric(temp["_work_min"], errors="coerce")
            temp["_late_min"] = pd.to_numeric(temp["_late_min"], errors="coerce")
            summary_df = temp.groupby(employee_col, dropna=False).agg(
                Nombre_de_jours=("_work_min", "count"),
                Total_minutes_travaillees=("_work_min", "sum"),
                Total_minutes_retard=("_late_min", "sum"),
            ).reset_index()
            summary_df["Total_heures_travaillees"] = summary_df["Total_minutes_travaillees"].apply(fmt_duration)
            summary_df["Total_retard"] = summary_df["Total_minutes_retard"].apply(fmt_duration)
            summary_df.to_excel(writer, index=False, sheet_name="Synthèse")
    output.seek(0)

    st.download_button(
        "⬇️ Télécharger le fichier Excel",
        data=output.getvalue(),
        file_name="pointage_calcule.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )

st.divider()
st.caption("ملاحظة: الحساب يعتمد على ساعات الدخول والخروج التي تحددها. إذا كان نظام الورديات أو الاستراحات مختلفاً، يجب تكييف القواعد قبل اعتماد النتائج في الأجور.")
