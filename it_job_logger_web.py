# it_job_logger_web.py
import os
from datetime import datetime, date

import streamlit as st
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter

# ----------------- ค่าคงที่/ชื่อไฟล์ -----------------
EXCEL_FILE = "โปรแกรมบันทึกงาน_IT.xlsx"
SHEET_MAIN = "บันทึกงาน"
SHEET_CFG  = "รายการ"

# ขั้นตอนสถานะงาน
STATUS_STEPS = [
    "รออนุมัติส่งซื้อ",
    "กำลังดำเนินการ",
    "รออะไหล่",
    "ส่งซ่อมภายนอก",
    "จบงาน",
]

# เฮดเดอร์หลัก (รองรับการอัปเกรดสคีมาอัตโนมัติ)
HEADERS = [
    "เลขรับงาน","สาขา","ประเภทงาน","ชื่อผู้เบิก/ผู้แจ้ง","รายละเอียดงาน/เหตุผล",
    "วัน-เวลารับเรื่อง","ผู้รับเรื่อง","วัน-เวลาสำเร็จ","ผู้ยืนยันเสร็จ",
    "ผู้อนุมัติการเบิก","เลขที่เอกสารอ้างอิง","สถานะ","ระยะเวลา (ชั่วโมง)",
    "อุปกรณ์","จำนวน","Serial/ทรัพย์สิน","รหัสประเภท","ลำดับในวัน","ปี","เดือน",
    "สถานะงาน (ขั้นตอน)","เลขงาน (RUN)"
]

# ค่าเริ่มต้น
DEFAULT_BRANCHES  = ["โคราช","ขอนแก่น","อุบล","อุดร","เชียงใหม่"]
DEFAULT_JOB_TYPES = [("แจ้งซ่อม","RM"), ("เบิกอุปกรณ์","BE"), ("เปลี่ยนอุปกรณ์","RP")]

# ----------------- Utilities -----------------
def force_rerun():
    try:
        st.rerun()
    except Exception:
        st.experimental_rerun()

# ----------------- Excel helpers -----------------
def ensure_workbook():
    """สร้างไฟล์/ชีท/หัวตาราง และค่าเริ่มต้นในชีท 'รายการ' ถ้ายังไม่มี + อัปเกรดหัวตารางให้ครบ"""
    if not os.path.exists(EXCEL_FILE):
        wb = Workbook()
        ws = wb.active
        ws.title = SHEET_MAIN
        ws.append(HEADERS)
        # ตั้งความกว้างคร่าว ๆ
        widths = [20,14,16,18,28,20,16,20,18,18,18,14,16,20,10,20,12,12,8,10,18,14]
        for c, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(c)].width = w

        cfg = wb.create_sheet(SHEET_CFG)
        cfg["A1"], cfg["B1"] = "ประเภทงาน", "รหัส"
        for i, (name, code) in enumerate(DEFAULT_JOB_TYPES, start=2):
            cfg[f"A{i}"] = name
            cfg[f"B{i}"] = code
        cfg["D1"] = "สาขา"
        for i, b in enumerate(DEFAULT_BRANCHES, start=2):
            cfg[f"D{i}"] = b
        wb.save(EXCEL_FILE)
        return

    # ถ้ามีไฟล์แล้ว → อัปเกรดหัวตาราง/ชีท
    wb = load_workbook(EXCEL_FILE)

    # main sheet
    if SHEET_MAIN not in wb.sheetnames:
        ws = wb.create_sheet(SHEET_MAIN, 0)
        ws.append(HEADERS)
    else:
        ws = wb[SHEET_MAIN]
        existing = [c.value for c in ws[1]]
        changed = False
        for h in HEADERS:
            if h not in existing:
                ws.cell(row=1, column=len(existing)+1).value = h
                existing.append(h)
                changed = True
        if changed:
            for col_idx in range(1, len(existing)+1):
                col_letter = get_column_letter(col_idx)
                if not ws.column_dimensions[col_letter].width:
                    ws.column_dimensions[col_letter].width = 16

    # cfg sheet
    if SHEET_CFG not in wb.sheetnames:
        cfg = wb.create_sheet(SHEET_CFG)
        cfg["A1"], cfg["B1"] = "ประเภทงาน", "รหัส"
        for i, (name, code) in enumerate(DEFAULT_JOB_TYPES, start=2):
            cfg[f"A{i}"] = name
            cfg[f"B{i}"] = code
        cfg["D1"] = "สาขา"
        for i, b in enumerate(DEFAULT_BRANCHES, start=2):
            cfg[f"D{i}"] = b

    wb.save(EXCEL_FILE)
    wb.close()

def read_config():
    """อ่านสาขาและประเภทงานจากชีท 'รายการ' (ลิสต์ไม่ซ้ำและคงลำดับ)"""
    ensure_workbook()
    wb = load_workbook(EXCEL_FILE)
    ws = wb[SHEET_CFG]
    branches, job_types, seen = [], [], set()

    # Branches: column D
    for i in range(2, ws.max_row + 1):
        val = ws[f"D{i}"].value
        if val and val not in branches:
            branches.append(str(val))

    # Job types: columns A (name), B (code)
    for i in range(2, ws.max_row + 1):
        name = ws[f"A{i}"].value
        code = ws[f"B{i}"].value
        if name and code and (name, code) not in seen:
            job_types.append((str(name), str(code).upper()))
            seen.add((name, code))
    wb.close()
    if not branches: branches = DEFAULT_BRANCHES[:]
    if not job_types: job_types = DEFAULT_JOB_TYPES[:]
    return branches, job_types

def write_config(branches, job_types):
    """เขียนทับชีท 'รายการ' ด้วย branches และ job_types ใหม่ทั้งหมด"""
    ensure_workbook()
    wb = load_workbook(EXCEL_FILE)
    if SHEET_CFG not in wb.sheetnames:
        wb.create_sheet(SHEET_CFG)
    ws = wb[SHEET_CFG]
    # ล้างช่วง A:Z
    for row in ws["A1":"Z9999"]:
        for cell in row:
            cell.value = None
    # เขียนหัว
    ws["A1"], ws["B1"] = "ประเภทงาน", "รหัส"
    ws["D1"] = "สาขา"
    # job types
    r = 2
    for name, code in job_types:
        ws[f"A{r}"] = name
        ws[f"B{r}"] = code
        r += 1
    # branches
    r = 2
    for b in branches:
        ws[f"D{r}"] = b
        r += 1
    wb.save(EXCEL_FILE)
    wb.close()

def get_header_col(ws, header_name):
    """คืน column index (1-based) ของชื่อหัวตาราง; ถ้าไม่พบ คืน None"""
    for idx, cell in enumerate(ws[1], start=1):
        if cell.value == header_name:
            return idx
    return None

def max_running_no(ws):
    """หาเลข RUN สูงสุด (จากคอลัมน์ 'เลขงาน (RUN)') แล้วคืนเป็น int"""
    col = get_header_col(ws, "เลขงาน (RUN)")
    if not col:
        return 0
    m = 0
    for r in range(2, ws.max_row + 1):
        val = ws.cell(row=r, column=col).value
        if val is None or str(val).strip() == "":
            continue
        try:
            n = int(str(val).strip())
            if n > m: m = n
        except ValueError:
            continue
    return m

def generate_job_number(ws, received_dt, job_type_code):
    """เลขรับงาน: yyyymmdd-CODE-xxx ต่อวัน/ต่อประเภท"""
    if not received_dt or not job_type_code:
        return "", ""
    date_str = received_dt.strftime("%Y%m%d")
    col_dt   = get_header_col(ws, "วัน-เวลารับเรื่อง")
    col_code = get_header_col(ws, "รหัสประเภท")
    col_seq  = get_header_col(ws, "ลำดับในวัน")
    seq = 0
    for r in range(2, ws.max_row + 1):
        dt_cell  = ws.cell(row=r, column=col_dt).value if col_dt else None
        code_cell= ws.cell(row=r, column=col_code).value if col_code else None
        if isinstance(dt_cell, datetime) and dt_cell.date() == received_dt.date() and code_cell == job_type_code:
            try:
                seq = max(seq, int(ws.cell(row=r, column=col_seq).value if col_seq else 0))
            except (TypeError, ValueError):
                pass
    seq += 1
    return f"{date_str}-{job_type_code}-{seq:03d}", seq

def append_row_to_excel(data):
    """บันทึก 1 แถวลง Excel + คำนวณเลขรับงาน/สถานะ/ชั่วโมง + เลขงาน RUN"""
    ensure_workbook()
    wb = load_workbook(EXCEL_FILE)
    ws = wb[SHEET_MAIN]

    # อัปเกรดหัวตารางให้ครบทุกคอลัมน์ (กันไฟล์เก่า)
    existing = [c.value for c in ws[1]]
    for h in HEADERS:
        if h not in existing:
            ws.cell(row=1, column=len(existing)+1).value = h
            existing.append(h)

    # map ประเภท -> code
    _, job_types = read_config()
    code_map = {lbl: code for (lbl, code) in job_types}
    type_code = code_map.get(data["job_type"], "")

    # เลขรับงาน + ลำดับในวัน
    job_no, seq = generate_job_number(ws, data["received_dt"], type_code) if data["received_dt"] else ("", "")

    # เลขงาน RUN (6 หลัก)
    run_max = max_running_no(ws)
    run_no = f"{run_max + 1:06d}"

    # สถานะสรุปเดิม (คงเพื่อความเข้ากันได้)
    if data["step_status"] == "จบงาน" or data["completed_dt"]:
        status_summary = "เสร็จสิ้น"
        if not data["completed_dt"]:
            data["completed_dt"] = datetime.now().replace(second=0, microsecond=0)
    else:
        status_summary = "รอดำเนินการ"

    # ระยะเวลาชั่วโมง
    if data["received_dt"] and data["completed_dt"]:
        duration = round((data["completed_dt"] - data["received_dt"]).total_seconds() / 3600, 2)
    else:
        duration = ""

    # ปี/เดือน helper
    year_val  = data["received_dt"].year if data["received_dt"] else ""
    month_val = data["received_dt"].strftime("%Y-%m") if data["received_dt"] else ""

    row_map = {
        "เลขรับงาน": job_no,
        "สาขา": data["branch"],
        "ประเภทงาน": data["job_type"],
        "ชื่อผู้เบิก/ผู้แจ้ง": data["requester"],
        "รายละเอียดงาน/เหตุผล": data["details"],
        "วัน-เวลารับเรื่อง": data["received_dt"],
        "ผู้รับเรื่อง": data["receiver"],
        "วัน-เวลาสำเร็จ": data["completed_dt"],
        "ผู้ยืนยันเสร็จ": data["confirmer"],
        "ผู้อนุมัติการเบิก": data["approver"],
        "เลขที่เอกสารอ้างอิง": data["refdoc"],
        "สถานะ": status_summary,
        "ระยะเวลา (ชั่วโมง)": duration,
        "อุปกรณ์": data["equipment"],
        "จำนวน": data["qty"],
        "Serial/ทรัพย์สิน": data["serial"],
        "รหัสประเภท": type_code,
        "ลำดับในวัน": seq,
        "ปี": year_val,
        "เดือน": month_val,
        "สถานะงาน (ขั้นตอน)": data["step_status"],
        "เลขงาน (RUN)": run_no,
    }

    ws.append([row_map.get(h, "") for h in HEADERS])

    # ฟอร์แมตวันเวลาให้แถวล่าสุด
    last = ws.max_row
    for hname in ["วัน-เวลารับเรื่อง", "วัน-เวลาสำเร็จ"]:
        col = get_header_col(ws, hname)
        if col:
            ws.cell(row=last, column=col).number_format = "yyyy-mm-dd hh:mm"

    wb.save(EXCEL_FILE)
    wb.close()
    return job_no, run_no

def read_as_dataframe():
    """อ่านข้อมูลเป็น DataFrame (กันสูตร/แถวว่าง/ชนิดข้อมูล)"""
    ensure_workbook()
    wb = load_workbook(EXCEL_FILE)
    ws = wb[SHEET_MAIN]
    rows = list(ws.values)
    wb.close()
    if len(rows) <= 1:
        return pd.DataFrame(columns=HEADERS)

    headers_actual = [str(x) if x is not None else "" for x in rows[0]]
    df = pd.DataFrame(rows[1:], columns=headers_actual)

    # เติมคอลัมน์ที่ขาดให้มีครบตาม HEADERS
    for h in HEADERS:
        if h not in df.columns:
            df[h] = pd.NA

    # แปลงชนิด
    df = df.replace("", pd.NA)
    for c in ["วัน-เวลารับเรื่อง","วัน-เวลาสำเร็จ"]:
        if c in df.columns:
            df[c] = pd.to_datetime(df[c], errors="coerce")
    for c in ["จำนวน","ระยะเวลา (ชั่วโมง)"]:
        if c in df.columns:
            df[c] = pd.to_numeric(df[c], errors="coerce")
    if "เดือน" in df.columns:
        df["เดือน"] = df["เดือน"].astype("string").fillna(pd.NA)

    # ตัดแถวว่างจริง
    keep_cols = [c for c in ["สาขา","ประเภทงาน","ชื่อผู้เบิก/ผู้แจ้ง","วัน-เวลารับเรื่อง","เลขรับงาน","เลขงาน (RUN)"] if c in df.columns]
    df = df.dropna(how="all", subset=keep_cols)
    return df

# ----------------- UI -----------------
st.set_page_config(page_title="โปรแกรมบันทึกงาน IT", page_icon="🛠️", layout="wide")
st.title("🛠️ โปรแกรมบันทึกงาน IT → Excel (Streamlit)")

tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "บันทึกงาน", "ดูงานทั้งหมด / กรอง", "ตั้งค่า", "ดาวน์โหลดไฟล์", "จัดการข้อมูลพื้นฐาน"
])

# ---------- Tab 1: ฟอร์มบันทึก ----------
with tab1:
    st.subheader("ฟอร์มบันทึกงาน")
    branches, job_types = read_config()

    # ====== ตัวเลือกที่อยากให้พรีวิวเลขรับงานทันที (อยู่นอก form) ======
    col_p1, col_p2, col_p3 = st.columns(3)
    branch_sel    = col_p1.selectbox("สาขา", branches, index=0 if branches else None, key="sel_branch")
    job_type_sel  = col_p2.selectbox("ประเภทงาน", [x[0] for x in job_types], index=0 if job_types else None, key="sel_jobtype")
    step_status   = col_p3.selectbox("สถานะงาน (ขั้นตอน)", STATUS_STEPS, index=1, key="sel_step")

    col_d1, col_d2 = st.columns(2)
    d1 = col_d1.date_input("วันที่รับเรื่อง", value=date.today(), key="sel_date")
    t1 = col_d2.time_input("เวลา (รับเรื่อง)", value=datetime.now().time().replace(second=0, microsecond=0), key="sel_time")

    # พรีวิวเลขรับงานแบบทันที
    ensure_workbook()
    try:
        received_preview = datetime.combine(d1, t1)
    except Exception:
        received_preview = None
    code_dict = {lbl: code for (lbl, code) in job_types}
    type_code = code_dict.get(job_type_sel, "")
    preview_no = "-"
    if received_preview and type_code:
        wb_p = load_workbook(EXCEL_FILE)
        ws_p = wb_p[SHEET_MAIN]
        preview_no, _ = generate_job_number(ws_p, received_preview, type_code)
        wb_p.close()

    st.info(f"เลขรับงาน (คาดการณ์): **{preview_no}**")

    # ====== ฟอร์มบันทึก (ส่วนอื่น ๆ) ======
    with st.form("it_form", clear_on_submit=False):
        c1, c2, c3 = st.columns(3)
        requester= c1.text_input("ชื่อผู้เบิก/ผู้แจ้ง")
        receiver = c2.text_input("ผู้รับเรื่อง")
        confirmer= c3.text_input("ผู้ยืนยันเสร็จ")
        approver = c3.text_input("ผู้อนุมัติการเบิก")
        refdoc   = c3.text_input("เลขที่เอกสารอ้างอิง")

        details  = st.text_area("รายละเอียดงาน/เหตุผล", height=90)

        done = c2.checkbox("งานเสร็จแล้ว (ใส่วันที่เสร็จ/ให้ระบบปิดงานอัตโนมัติ)")
        if done or step_status == "จบงาน":
            d2 = c2.date_input("วันที่เสร็จสิ้น", value=date.today())
            t2 = c2.time_input("เวลา (เสร็จสิ้น)", value=datetime.now().time().replace(second=0, microsecond=0))
        else:
            d2, t2 = None, None

        equipment = c1.text_input("อุปกรณ์")
        qty       = c2.number_input("จำนวน", min_value=0, value=1, step=1)
        serial    = c3.text_input("Serial/ทรัพย์สิน")

        submitted = st.form_submit_button("บันทึกลง Excel", use_container_width=True)
        if submitted:
            if not requester.strip():
                st.error("กรุณากรอก: ชื่อผู้เบิก/ผู้แจ้ง")
            else:
                received_dt = datetime.combine(d1, t1) if (d1 and t1) else None
                completed_dt= datetime.combine(d2, t2) if ((done or step_status=="จบงาน") and d2 and t2) else None
                job_no, run_no = append_row_to_excel({
                    "branch":branch_sel, "job_type":job_type_sel, "requester":requester.strip(),
                    "details":details.strip(), "received_dt":received_dt, "receiver":receiver.strip(),
                    "completed_dt":completed_dt, "confirmer":confirmer.strip(), "approver":approver.strip(),
                    "refdoc":refdoc.strip(), "equipment":equipment.strip(), "qty":int(qty), "serial":serial.strip(),
                    "step_status": step_status,
                })
                st.success(f"บันทึกเรียบร้อย ✅ เลขรับงาน: **{job_no or '-'}** · เลขงาน (RUN): **{run_no}**")

# ---------- Tab 2: ดู/กรอง ----------
with tab2:
    st.subheader("ดูงานทั้งหมด / ตัวกรอง")
    df = read_as_dataframe()
    if df.empty:
        st.info("ยังไม่มีข้อมูล")
    else:
        colA, colB, colC, colD = st.columns(4)
        branch_f = colA.multiselect("สาขา", sorted(df["สาขา"].dropna().unique().tolist()))
        type_f   = colB.multiselect("ประเภทงาน", sorted(df["ประเภทงาน"].dropna().unique().tolist()))
        step_f   = colC.multiselect("สถานะงาน (ขั้นตอน)", sorted(df["สถานะงาน (ขั้นตอน)"].dropna().unique().tolist()))
        month_f  = colD.multiselect("เดือน (yyyy-mm)", sorted(df["เดือน"].dropna().unique().tolist()))

        st.markdown("### 🔎 ค้นหาโดยเลขรับงาน / เลขงาน (RUN)")
        c1, c2, c3, c4 = st.columns([3,2,1,1])

        # ค่าคงอยู่ด้วย session_state
        if "job_query" not in st.session_state:
            st.session_state.job_query = ""
        if "job_mode" not in st.session_state:
            st.session_state.job_mode = "ตรงทั้งหมด"

        job_input = c1.text_input("เลขรับงาน หรือ RUN", value=st.session_state.job_query, placeholder="เช่น 20250823-RM-001 หรือ 000123", key="job_input")
        job_mode  = c2.radio("โหมดค้นหา", ["ตรงทั้งหมด", "บางส่วน"], horizontal=True, key="job_mode_ctrl")
        do_search = c3.button("ค้นหาเลขรับงาน")
        do_clear  = c4.button("ล้างการค้นหา")

        # อัปเดตสถานะการค้นหาเมื่อกดปุ่ม
        if do_search:
            st.session_state.job_query = job_input.strip()
            st.session_state.job_mode = job_mode
        if do_clear:
            st.session_state.job_query = ""
            st.session_state.job_mode = "ตรงทั้งหมด"
            st.session_state.job_input = ""

        # เริ่มกรองข้อมูลตามตัวกรองทั่วไป
        q = df.copy()
        if branch_f: q = q[q["สาขา"].isin(branch_f)]
        if type_f:   q = q[q["ประเภทงาน"].isin(type_f)]
        if step_f:   q = q[q["สถานะงาน (ขั้นตอน)"].isin(step_f)]
        if month_f:  q = q[q["เดือน"].isin(month_f)]

        # ใช้เงื่อนไขค้นหาเลขงาน/เลขรับงานหากมีค่าใน session_state.job_query
        query = (st.session_state.job_query or "").strip()
        if query:
            # เตรียมซีรีส์ข้อความ
            sr_run = q["เลขงาน (RUN)"].astype(str).fillna("")
            sr_job = q["เลขรับงาน"].astype(str).fillna("")
            if st.session_state.job_mode == "ตรงทั้งหมด":
                mask = (sr_run.str.strip().str.lower() == query.lower()) | (sr_job.str.strip().str.lower() == query.lower())
            else:  # บางส่วน (partial)
                mask = sr_run.str.contains(query, case=False, na=False) | sr_job.str.contains(query, case=False, na=False)
            q = q[mask]

        st.dataframe(q, use_container_width=True, hide_index=True)

        c1m, c2m, c3m = st.columns(3)
        c1m.metric("จำนวนงานทั้งหมด", len(q))
        if "จำนวน" in q.columns:
            c2m.metric("รวมจำนวนอุปกรณ์", int(pd.to_numeric(q["จำนวน"], errors="coerce").fillna(0).sum()))
        if "ระยะเวลา (ชั่วโมง)" in q.columns:
            c3m.metric("เวลาเฉลี่ย (ชม.)", round(pd.to_numeric(q["ระยะเวลา (ชั่วโมง)"], errors="coerce").fillna(0).mean(), 2))

        csv_bytes = q.to_csv(index=False).encode("utf-8-sig")
        st.download_button("ดาวน์โหลด (CSV เฉพาะที่กรอง)", data=csv_bytes,
                           file_name="it_jobs_filtered.csv", mime="text/csv")

# ---------- Tab 3: ตั้งค่า ----------
with tab3:
    st.subheader("ตั้งค่า")
    st.write("- หากต้องการแก้ลิสต์สาขา/ประเภทงานด้วยตนเอง สามารถเปิดไฟล์ Excel → ชีท **รายการ** ได้โดยตรง")
    st.caption("แก้ไฟล์เสร็จแล้วกดรีเฟรชหน้าเว็บ (F5) เพื่ออ่านค่าล่าสุด")

# ---------- Tab 4: ดาวน์โหลดไฟล์ ----------
with tab4:
    st.subheader("ดาวน์โหลดไฟล์ Excel ล่าสุด")
    ensure_workbook()
    if os.path.exists(EXCEL_FILE):
        with open(EXCEL_FILE, "rb") as f:
            st.download_button("ดาวน์โหลดโปรแกรมบันทึกงาน_IT.xlsx", data=f.read(),
                               file_name=EXCEL_FILE,
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    else:
        st.info("ยังไม่มีไฟล์ Excel")

# ---------- Tab 5: จัดการข้อมูลพื้นฐาน (สาขา + ประเภทงาน) ----------
with tab5:
    st.subheader("จัดการข้อมูลพื้นฐาน")
    ensure_workbook()
    branches, job_types = read_config()

    col1, col2 = st.columns(2)

    # ====== สาขา ======
    with col1:
        st.markdown("### 📍 สาขา")
        if branches:
            for b in branches:
                c1, c2b = st.columns([4,1])
                c1.write(b)
                if c2b.button("ลบ", key=f"del_branch_{b}"):
                    new_list = [x for x in branches if x != b]
                    write_config(new_list, job_types)
                    st.success(f"ลบสาขา: {b}")
                    force_rerun()

        st.divider()
        st.markdown("**วางชื่อสาขาแบบหลายบรรทัด (นำเข้าทีละชุด)**")
        multi_br = st.text_area("หนึ่งสาขาต่อหนึ่งบรรทัด", height=140,
                                placeholder="ตัวอย่าง:\nSWC001 WISHCO HQ\nSWC003 ลำปลายมาศ")
        colA, colB = st.columns(2)
        if colA.button("เพิ่ม (เฉพาะรายการใหม่)"):
            new_items = [x.strip() for x in multi_br.splitlines() if x.strip()]
            add_list = [x for x in new_items if x not in branches]
            if not add_list:
                st.info("ไม่มีรายการใหม่")
            else:
                write_config(branches + add_list, job_types)
                st.success(f"เพิ่ม {len(add_list)} รายการ")
                force_rerun()
        if colB.button("แทนที่ทั้งหมด"):
            new_items = [x.strip() for x in multi_br.splitlines() if x.strip()]
            if not new_items:
                st.warning("ยังไม่ได้วางรายการ")
            else:
                write_config(new_items, job_types)
                st.success(f"แทนที่ทั้งหมดด้วย {len(new_items)} รายการ")
                force_rerun()

        st.divider()
        st.markdown("**Import CSV (อัตโนมัติ) — สาขา**")
        st.caption("รูปแบบ: 1 คอลัมน์ (ไม่มีหัวก็ได้) — หนึ่งสาขาต่อหนึ่งแถว เช่น `SWC001 WISHCO HQ`")
        br_file = st.file_uploader("เลือกไฟล์ CSV (สาขา)", type=["csv"], key="br_csv")
        br_mode = st.radio("โหมดนำเข้า", ["เพิ่มเฉพาะรายการใหม่", "แทนที่ทั้งหมด"], horizontal=True, key="br_mode")
        if br_file and st.button("Import CSV → สาขา"):
            # รองรับทั้ง utf-8 และ utf-8-sig
            try:
                df_up = pd.read_csv(br_file, header=None, dtype=str, encoding="utf-8")
            except Exception:
                df_up = pd.read_csv(br_file, header=None, dtype=str, encoding="utf-8-sig")
            csv_items = [str(x).strip() for x in df_up.iloc[:, 0].dropna().tolist() if str(x).strip()]
            if br_mode == "แทนที่ทั้งหมด":
                write_config(csv_items, job_types)
                st.success(f"แทนที่รายการสาขาทั้งหมดด้วย {len(csv_items)} รายการจาก CSV")
            else:
                add_list = [x for x in csv_items if x not in branches]
                write_config(branches + add_list, job_types)
                st.success(f"เพิ่ม {len(add_list)} รายการใหม่จาก CSV (รายการซ้ำจะถูกข้าม)")
            force_rerun()

    # ====== ประเภทงาน ======
    with col2:
        st.markdown("### ⚙️ ประเภทงาน")
        if job_types:
            for name, code in job_types:
                c1, c2b, _ = st.columns([4,1,1])
                c1.write(f"{name} ({code})")
                if c2b.button("ลบ", key=f"del_job_{name}_{code}"):
                    new_j = [(n, c) for (n, c) in job_types if not (n == name and c == code)]
                    write_config(branches, new_j)
                    st.success(f"ลบประเภทงาน: {name} ({code})")
                    force_rerun()

        st.divider()
        new_job_name = st.text_input("ชื่อประเภทงานใหม่")
        new_job_code = st.text_input("รหัสงาน (เช่น RM, BE, RP)").upper()
        if st.button("บันทึกประเภทงาน"):
            nj, nc = new_job_name.strip(), new_job_code.strip().upper()
            if not nj or not nc:
                st.warning("กรุณากรอกชื่อและรหัสงาน")
            elif (nj, nc) in job_types:
                st.warning("มีประเภทงานนี้อยู่แล้ว")
            else:
                write_config(branches, job_types + [(nj, nc)])
                st.success(f"เพิ่มประเภทงานใหม่: {nj} ({nc})")
                force_rerun()

        st.divider()
        st.markdown("**Import CSV (อัตโนมัติ) — ประเภทงาน**")
        st.caption("รูปแบบ: 2 คอลัมน์ (ไม่มีหัวก็ได้) → คอลัมน์แรก = ชื่อประเภทงาน, คอลัมน์สอง = รหัสงาน เช่น `แจ้งซ่อม, RM`")
        jt_file = st.file_uploader("เลือกไฟล์ CSV (ประเภทงาน)", type=["csv"], key="jt_csv")
        jt_mode = st.radio("โหมดนำเข้า", ["เพิ่มเฉพาะรายการใหม่", "แทนที่ทั้งหมด"], horizontal=True, key="jt_mode")
        if jt_file and st.button("Import CSV → ประเภทงาน"):
            # รองรับทั้ง utf-8 และ utf-8-sig
            try:
                df_jt = pd.read_csv(jt_file, header=None, dtype=str, encoding="utf-8")
            except Exception:
                df_jt = pd.read_csv(jt_file, header=None, dtype=str, encoding="utf-8-sig")
            pairs = []
            for _, row in df_jt.iterrows():
                name = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ""
                code = str(row.iloc[1]).strip().upper() if len(row) > 1 and pd.notna(row.iloc[1]) else ""
                if name and code:
                    pairs.append((name, code))

            if jt_mode == "แทนที่ทั้งหมด":
                write_config(branches, pairs)
                st.success(f"แทนที่ประเภทงานทั้งหมดด้วย {len(pairs)} รายการจาก CSV")
            else:
                existing = set(job_types)
                add_pairs = [p for p in pairs if p not in existing]
                write_config(branches, job_types + add_pairs)
                st.success(f"เพิ่ม {len(add_pairs)} รายการใหม่จาก CSV (รายการซ้ำจะถูกข้าม)")
            force_rerun()
