# -*- coding: utf-8 -*-
import streamlit as st
import pandas as pd
from datetime import datetime
from core import Inputs, distribute, tiers_from_p1

st.set_page_config(page_title="حساب استهلاكات السواقط", layout="wide")
st.markdown("<h2 style='text-align:center;'>حساب استهلاكات السواقط</h2>", unsafe_allow_html=True)

target_q_placeholder = st.empty()
target_v_placeholder = st.empty()
st.write("---")

col_inputs, col_outputs = st.columns([1.2, 1.1])
with col_inputs:
    st.markdown("### **المعطيات**")
    c1, c2 = st.columns(2)
    with c1:
        st.markdown("#### بداية الفترة")
        sdate = st.date_input("تاريخ قراءة بداية الفترة", datetime.today().replace(day=1))
        b2 = st.number_input("الاستهلاك الكلي (بداية)", value=0.0, step=0.1, format="%.1f")
        c2v = st.number_input("استهلاك الشهر السابق (بداية)", value=0.0, step=0.1, format="%.1f")
        d2 = st.number_input("الاستهلاك الحالي (بداية)", value=0.0, step=0.1, format="%.1f")
        e2 = st.number_input("الرصيد الحالي (بداية)", value=0.0, step=0.001, format="%.3f")
        c7 = st.number_input("قيمة الشحنة (الأولى)", value=0.0, step=0.001, format="%.3f")
        p1_options = [2.35, 2.50, 2.60, 3.00, 4.00]
        p1 = st.selectbox("سعر الشريحة (الأولى)", p1_options, index=1)
    with c2:
        st.markdown("#### نهاية الفترة")
        edate = st.date_input("تاريخ قراءة نهاية الفترة", datetime.today())
        b3 = st.number_input("الاستهلاك الكلي (نهاية)", value=0.0, step=0.1, format="%.1f")
        c3 = st.number_input("استهلاك الشهر السابق (نهاية)", value=0.0, step=0.1, format="%.1f")
        d3 = st.number_input("الاستهلاك الحالي (نهاية)", value=0.0, step=0.1, format="%.1f")
        e3 = st.number_input("الرصيد الحالي (نهاية)", value=0.0, step=0.001, format="%.3f")
        c8 = st.number_input("قيمة الشحنة (الثانية)", value=0.0, step=0.001, format="%.3f")
        p2_calc, p3_calc = tiers_from_p1(p1)
        st.caption(f"سعر الشريحة الثانية: {p2_calc:.2f} — سعر الشريحة الثالثة: {p3_calc:.2f}")

    stamp = 0.036
    st.info(f"دمغة الاستهلاك (ثابتة): {stamp:.3f}")
    monthly_fee_option = st.selectbox("الرسوم الشهرية", options=[6.20, 7.10, 12.0, 13.68, 17.5, 19.5, 0.0, "حر"], index=0)
    if monthly_fee_option == "حر":
        monthly_fee = st.number_input("رسوم شهرية مخصصة", value=0.0, step=0.01, format="%.2f")
    else:
        monthly_fee = float(monthly_fee_option)
    zero_tail = st.number_input("عدد الشهور بدون استهلاك (قبل الشهر الأخير)", min_value=0, value=0, step=1)
    go = st.button("احسب", use_container_width=True)

with col_outputs:
    st.markdown("### **المخرجات**")
    out_table_placeholder = st.empty()
    download_placeholder = st.empty()
    checks_placeholder = st.empty()

if go:
    inp = Inputs(
        start_date=pd.Timestamp(sdate),
        end_date=pd.Timestamp(edate),
        B2_STOT=b2,
        C2_SPREV=c2v,
        D2_SCUR=d2,
        E2_START_BAL=e2,
        F2_SDATE=pd.Timestamp(sdate),
        B3_ETOT=b3,
        C3_EPREV=c3,
        D3_ECUR=d3,
        E3_END_BAL=e3,
        F3_EDATE=pd.Timestamp(edate),
        topup1_net=c7,
        topup2_net=c8,
        p1=p1, p2=0.0, p3=0.0,
        stamp=stamp,
        monthly_fee=monthly_fee,
        zero_tail=int(zero_tail)
    )
    res = distribute(inp)
    target_q_placeholder.markdown(f"<div style='background:#065f46;color:#fff;padding:12px;border-radius:12px;text-align:center;'><b>الكمية المستهدفة</b> (م³): {res.q_target:.1f}</div>", unsafe_allow_html=True)
    target_v_placeholder.markdown(f"<div style='background:#0e7490;color:#fff;padding:12px;border-radius:12px;text-align:center;'><b>القيمة المستهدفة</b> (جنيه): {res.v_target:.3f}</div>", unsafe_allow_html=True)

    out_table_placeholder.dataframe(res.table, use_container_width=True)

    xlsx_path = "/mnt/data/swaqat_result.xlsx"
    with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
        res.table.to_excel(writer, index=False, sheet_name="نتيجة التوزيع")
    csv_path = "/mnt/data/swaqat_result.csv"
    res.table.to_csv(csv_path, index=False)

    download_placeholder.download_button("تحميل النتيجة (Excel)", data=open(xlsx_path,"rb").read(), file_name="swaqat_result.xlsx")
    download_placeholder.download_button("تحميل النتيجة (CSV)", data=open(csv_path,"rb").read(), file_name="swaqat_result.csv")

    checks_placeholder.write({
        "مجموع الكميات": float(res.table["Quantity(m3)"].sum()),
        "مجموع قيمة بدون رسوم": float(res.table["Value+Stamp_noFee(EGP)"].sum()),
        "مجموع الرسوم الشهرية": float(res.table["MonthlyFee(EGP)"].sum()),
        "مجموع القيم النهائية": float(res.table["Value(EGP)"].sum()),
        "التحقق الكمي": f"{res.checks['q_sum']} == {res.checks['q_target']}",
        "التحقق القيمي (نهائي)": f"{res.checks['v_sum']} == {res.checks['v_target']}",
    })
else:
    target_q_placeholder.markdown("<div style='background:#065f46;color:#fff;padding:12px;border-radius:12px;text-align:center;'><b>الكمية المستهدفة</b> (م³): —</div>", unsafe_allow_html=True)
    target_v_placeholder.markdown("<div style='background:#0e7490;color:#fff;padding:12px;border-radius:12px;text-align:center;'><b>القيمة المستهدفة</b> (جنيه): —</div>", unsafe_allow_html=True)
