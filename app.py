import streamlit as st
import pandas as pd
from datetime import date
import os

st.set_page_config(page_title="ระบบจัดการค่าแรง & สลิปเงินเดือน", layout="wide")

# --- Setup Data Directory & File Paths ---
DATA_DIR = "data"
if not os.path.exists(DATA_DIR):
    os.makedirs(DATA_DIR)

EMP_FILE = os.path.join(DATA_DIR, "employees.xlsx")
ATT_FILE = os.path.join(DATA_DIR, "attendance.xlsx")
ADV_FILE = os.path.join(DATA_DIR, "advances.xlsx")

# --- Helper Functions for Excel I/O ---
def load_data(file_path, default_df):
    if os.path.exists(file_path):
        try:
            return pd.read_excel(file_path)
        except Exception:
            return default_df
    return default_df

def save_data(df, file_path):
    df.to_excel(file_path, index=False)

# --- Default Initial Data ---
default_emp = pd.DataFrame([
    {"emp_id": "EMP-001", "name": "นายสมชาย ใจดี", "position": "ช่างปูน", "daily_rate": 500.0, "ot_rate_hr": 93.75},
    {"emp_id": "EMP-002", "name": "นายสมศักดิ์ มีสุข", "position": "ช่างเหล็ก", "daily_rate": 550.0, "ot_rate_hr": 103.12},
])
default_att = pd.DataFrame(columns=["date", "emp_id", "work_day", "ot_hours", "site"])
default_adv = pd.DataFrame(columns=["date", "emp_id", "amount", "remark"])

# Load Data into Session State
if 'employees' not in st.session_state:
    st.session_state.employees = load_data(EMP_FILE, default_emp)
if 'attendance' not in st.session_state:
    st.session_state.attendance = load_data(ATT_FILE, default_att)
if 'advances' not in st.session_state:
    st.session_state.advances = load_data(ADV_FILE, default_adv)

# UI Title
st.title("🏗️ ระบบจัดการค่าแรงรายวัน & ออกสลิปเงินเดือน")
st.caption("ห้างหุ้นส่วนจำกัด ไชยแก้วเอ็นจิเนียริ่ง")

tabs = st.tabs(["1. บันทึกลงเวลาหน้างาน", "2. บันทึกเบิกเงินล่วงหน้า", "3. คำนวณงวด & ออกสลิปเงินเดือน", "4. จัดการรายชื่อพนักงาน"])

# --- TAB 1: บันทึกเข้างาน ---
with tabs[0]:
    st.subheader("📌 บันทึกการทำงานรายวัน")
    col1, col2 = st.columns(2)
    with col1:
        att_date = st.date_input("วันที่ทำงาน", date.today())
        emp_choice = st.selectbox("เลือกพนักงาน", st.session_state.employees["name"].tolist(), key="att_emp")
        site_name = st.text_input("หน้างาน / โครงสร้าง", "ไซต์งานอุดรธานี")
    with col2:
        work_day = st.selectbox("จำนวนวันทำงาน", [1.0, 0.5, 0.0], index=0)
        ot_hours = st.number_input("จำนวนชั่วโมง OT", min_value=0.0, max_value=8.0, step=0.5, value=0.0)
        
    if st.button("บันทึกการทำงาน", type="primary"):
        emp_id = st.session_state.employees.loc[st.session_state.employees["name"] == emp_choice, "emp_id"].values[0]
        new_att = pd.DataFrame([{"date": str(att_date), "emp_id": emp_id, "work_day": work_day, "ot_hours": ot_hours, "site": site_name}])
        st.session_state.attendance = pd.concat([st.session_state.attendance, new_att], ignore_index=True)
        save_data(st.session_state.attendance, ATT_FILE)
        st.success(f"บันทึกข้อมูลของ {emp_choice} เรียบร้อยแล้ว!")

    st.markdown("---")
    st.write("📋 ประวัติการลงเวลาล่าสุด")
    st.dataframe(st.session_state.attendance, use_container_width=True)

# --- TAB 2: บันทึกการเบิกเงิน ---
with tabs[1]:
    st.subheader("💸 บันทึกการเบิกเงินล่วงหน้า (Advance)")
    col1, col2 = st.columns(2)
    with col1:
        adv_date = st.date_input("วันที่เบิกเงิน", date.today(), key="adv_date_in")
        adv_emp_choice = st.selectbox("เลือกพนักงาน", st.session_state.employees["name"].tolist(), key="adv_emp")
    with col2:
        adv_amount = st.number_input("จำนวนเงินที่เบิก (บาท)", min_value=0.0, step=100.0, value=500.0)
        adv_remark = st.text_input("เหตุผล / หมายเหตุ", "สำรองค่าใช้จ่ายส่วนตัว")

    if st.button("บันทึกรายการเบิกเงิน", type="primary"):
        emp_id = st.session_state.employees.loc[st.session_state.employees["name"] == adv_emp_choice, "emp_id"].values[0]
        new_adv = pd.DataFrame([{"date": str(adv_date), "emp_id": emp_id, "amount": adv_amount, "remark": adv_remark}])
        st.session_state.advances = pd.concat([st.session_state.advances, new_adv], ignore_index=True)
        save_data(st.session_state.advances, ADV_FILE)
        st.success(f"บันทึกการเบิกเงิน {adv_amount:,.2f} บาท ของ {adv_emp_choice} เรียบร้อยแล้ว!")

    st.markdown("---")
    st.write("📋 ประวัติการเบิกเงินล่วงหน้า")
    st.dataframe(st.session_state.advances, use_container_width=True)

# --- TAB 3: สรุปงวดและออกสลิปเงินเดือน ---
with tabs[2]:
    st.subheader("📄 ออกสลิปเงินเดือนประจำงวด (Payslip Generator)")
    col1, col2 = st.columns(2)
    with col1:
        selected_emp = st.selectbox("เลือกพนักงานเพื่อออกสลิป", st.session_state.employees["name"].tolist(), key="slip_emp")
    with col2:
        period_str = st.text_input("งวดประจำวันที่", "16 สิงหาคม 2569 - 31 สิงหาคม 2569")

    emp_info = st.session_state.employees[st.session_state.employees["name"] == selected_emp].iloc[0]
    emp_id = emp_info["emp_id"]

    # คำนวณยอด
    emp_att = st.session_state.attendance[st.session_state.attendance["emp_id"] == emp_id]
    emp_adv = st.session_state.advances[st.session_state.advances["emp_id"] == emp_id]

    total_days = float(emp_att["work_day"].sum()) if not emp_att.empty else 0.0
    total_ot = float(emp_att["ot_hours"].sum()) if not emp_att.empty else 0.0
    total_advance = float(emp_adv["amount"].sum()) if not emp_adv.empty else 0.0

    basic_pay = total_days * float(emp_info["daily_rate"])
    ot_pay = total_ot * float(emp_info["ot_rate_hr"])
    gross_pay = basic_pay + ot_pay
    net_pay = max(0.0, gross_pay - total_advance)

    st.markdown("---")
    st.markdown(f"""
    <div style="border: 2px solid #0f172a; padding: 20px; border-radius: 10px; background-color: #ffffff; color: #0f172a;">
        <h3 style="text-align: center; margin-bottom: 0;">ห้างหุ้นส่วนจำกัด ชัยแก้วเอ็นจิเนียริ่ง</h3>
        <h4 style="text-align: center; margin-top: 5px; color: #475569;">ใบแจ้งค่าแรง / สลิปเงินเดือน (Payslip)</h4>
        <p style="text-align: center; color: #64748b;"><b>ประจำงวด:</b> {period_str}</p>
        <hr>
        <p><b>รหัสพนักงาน:</b> {emp_info['emp_id']} &nbsp;&nbsp;|&nbsp;&nbsp; <b>ชื่อ:</b> {emp_info['name']} &nbsp;&nbsp;|&nbsp;&nbsp; <b>ตำแหน่ง:</b> {emp_info['position']}</p>
        <p><b>อัตราค่าแรง:</b> {float(emp_info['daily_rate']):,.2f} บาท/วัน &nbsp;&nbsp;|&nbsp;&nbsp; <b>อัตรา OT:</b> {float(emp_info['ot_rate_hr']):,.2f} บาท/ชม.</p>
        <hr>
        <table style="width:100%; border-collapse: collapse;">
            <tr style="background-color: #f1f5f9; font-weight: bold;">
                <td style="padding: 8px;">รายการรายรับ</td>
                <td style="text-align: right; padding: 8px;">จำนวน</td>
                <td style="text-align: right; padding: 8px;">จำนวนเงิน (บาท)</td>
            </tr>
            <tr>
                <td style="padding: 6px 8px;">ค่าแรงปกติ</td>
                <td style="text-align: right; padding: 6px 8px;">{total_days} วัน</td>
                <td style="text-align: right; padding: 6px 8px;">{basic_pay:,.2f}</td>
            </tr>
            <tr>
                <td style="padding: 6px 8px;">ค่าล่วงเวลา (OT)</td>
                <td style="text-align: right; padding: 6px 8px;">{total_ot} ชม.</td>
                <td style="text-align: right; padding: 6px 8px;">{ot_pay:,.2f}</td>
            </tr>
            <tr style="font-weight: bold; color: #166534;">
                <td colspan="2" style="padding: 8px;">รวมรายรับทั้งหมด (Gross Pay)</td>
                <td style="text-align: right; padding: 8px;">{gross_pay:,.2f}</td>
            </tr>
        </table>
        <br>
        <table style="width:100%; border-collapse: collapse;">
            <tr style="background-color: #f1f5f9; font-weight: bold;">
                <td style="padding: 8px;">รายการหัก</td>
                <td style="text-align: right; padding: 8px;">จำนวนเงิน (บาท)</td>
            </tr>
            <tr>
                <td style="padding: 6px 8px;">หัก เงินเบิกล่วงหน้า (Advance Log)</td>
                <td style="text-align: right; padding: 6px 8px;">{total_advance:,.2f}</td>
            </tr>
            <tr style="font-weight: bold; color: #991b1b;">
                <td style="padding: 8px;">รวมรายการหักทั้งหมด (Total Deductions)</td>
                <td style="text-align: right; padding: 8px;">{total_advance:,.2f}</td>
            </tr>
        </table>
        <hr>
        <h3 style="text-align: right; color: #0369a1;">ยอดรับสุทธิ (Net Payable): {net_pay:,.2f} บาท</h3>
    </div>
    """, unsafe_allow_html=True)

# --- TAB 4: จัดการพนักงาน ---
with tabs[3]:
    st.subheader("👷 เพิ่มรายชื่อพนักงานใหม่")
    col1, col2, col3 = st.columns(3)
    with col1:
        new_name = st.text_input("ชื่อ-นามสกุล")
        new_pos = st.text_input("ตำแหน่ง", "ช่างทั่วไป")
    with col2:
        new_rate = st.number_input("ค่าแรงรายวัน (บาท)", min_value=0.0, step=50.0, value=450.0)
    with col3:
        new_ot = st.number_input("ค่า OT/ชม. (บาท)", min_value=0.0, step=10.0, value=84.38)

    if st.button("เพิ่มพนักงาน"):
        if new_name:
            new_id = f"EMP-{len(st.session_state.employees)+1:03d}"
            new_emp = pd.DataFrame([{"emp_id": new_id, "name": new_name, "position": new_pos, "daily_rate": new_rate, "ot_rate_hr": new_ot}])
            st.session_state.employees = pd.concat([st.session_state.employees, new_emp], ignore_index=True)
            save_data(st.session_state.employees, EMP_FILE)
            st.success(f"เพิ่มพนักงาน {new_name} รหัส {new_id} เรียบร้อยแล้ว")

    st.markdown("---")
    st.dataframe(st.session_state.employees, use_container_width=True)
