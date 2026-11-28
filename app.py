"""แอปสร้าง "ภาพประกอบคำให้การพยานในชั้นสืบสวน" (แบบ ข) — ถ่ายรูปแล้วได้ไฟล์ PPTX ตามแบบฟอร์ม"""
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

import streamlit as st

from pptx_builder import build_pptx, prepare_image, thai_date

HERE = Path(__file__).parent
# ใช้ template_b.pptx ถ้ามี ไม่งั้นใช้ไฟล์ .pptx ไฟล์แรกที่อยู่โฟลเดอร์เดียวกับ app.py
TEMPLATE = HERE / "template_b.pptx"
if not TEMPLATE.exists():
    TEMPLATE = next(iter(sorted(HERE.glob("*.pptx"))), TEMPLATE)
MAX_LINES = 6  # ช่องอธิบายในแบบฟอร์มจุได้ประมาณ 6 บรรทัด

st.set_page_config(page_title="ภาพประกอบคำให้การ", page_icon="📷", layout="centered")
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Sarabun:wght@400;600;700&display=swap');
html, body, [class*="css"], .stMarkdown, .stTextInput, .stTextArea, button { font-family: 'Sarabun', sans-serif !important; }
textarea, input { font-size: 16px !important; }
.block-container { padding-top: 1.5rem; max-width: 760px; }
</style>
""", unsafe_allow_html=True)

st.title("ภาพประกอบคำให้การพยาน")
st.caption("ถ่ายรูป ใส่คำอธิบาย แล้วดาวน์โหลดไฟล์ PowerPoint ตามแบบฟอร์ม (แบบ ข) หน้าละ 1 รูป")

# ---------- หัวกระดาษ ----------
today_th = datetime.now(timezone(timedelta(hours=7))).date()
c1, c2 = st.columns(2)
place = c1.text_input("สถานที่บันทึก", placeholder="เช่น สภ.เมืองนนทบุรี")
rec_date: date = c2.date_input("วันที่บันทึก", value=today_th, format="DD/MM/YYYY")
day, rest = thai_date(rec_date)
c2.caption(f"จะแสดงในไฟล์เป็น: {day} {rest}")

# ---------- รูป ----------
files = st.file_uploader(
    "ถ่ายรูป / เลือกรูป (เลือกได้หลายรูป — บนมือถือกดแล้วเลือก “กล้อง” ได้)",
    type=["jpg", "jpeg", "png", "webp", "heic"],
    accept_multiple_files=True,
)


@st.cache_data(show_spinner=False, max_entries=200)
def _prep(raw: bytes):
    return prepare_image(raw)


pages = []
if files:
    st.subheader(f"หน้าในไฟล์ ({len(files)} หน้า)")
    for idx, f in enumerate(files):
        fid = getattr(f, "file_id", f"{f.name}-{f.size}")
        try:
            jpeg, w, h = _prep(f.getvalue())
        except Exception as e:  # ไฟล์เสียหรือเปิดไม่ได้
            st.error(f"เปิดรูป {f.name} ไม่ได้: {e}")
            continue
        with st.container(border=True):
            left, right = st.columns([1, 2])
            left.image(jpeg, use_container_width=True)
            order = right.number_input("ลำดับหน้า", min_value=1, max_value=len(files),
                                       value=idx + 1, step=1, key=f"o_{fid}")
            text = right.text_area("อธิบาย", key=f"t_{fid}", height=110,
                                   placeholder="เช่น ภาพหน้าจอแชท LINE ระหว่างผู้เสียหายกับคนร้าย (เว้นว่างไว้ = เส้นประให้เขียนมือ)")
            est = sum(max(1, -(-len(line) // 95)) for line in text.strip().split("\n")) if text.strip() else 0
            if est > MAX_LINES:
                right.warning(f"ข้อความยาวประมาณ {est} บรรทัด อาจล้นทับช่องลงชื่อ (แนะนำไม่เกิน {MAX_LINES})")
        pages.append({"order": order, "idx": idx, "jpeg": jpeg, "w": w, "h": h, "text": text})
else:
    st.info("ยังไม่มีรูป — กดปุ่มด้านบนเพื่อถ่ายรูปหรือเลือกรูปจากเครื่อง")

# ---------- สร้างไฟล์ ----------
st.divider()
if pages:
    if not place.strip():
        st.warning("กรุณากรอกสถานที่บันทึกก่อนสร้างไฟล์")
    else:
        pages.sort(key=lambda p: (p["order"], p["idx"]))
        try:
            data = build_pptx(str(TEMPLATE), pages, place.strip(), rec_date)
            st.download_button(
                f"⬇️ ดาวน์โหลดไฟล์ PPTX ({len(pages)} หน้า)",
                data=data,
                file_name=f"ภาพประกอบคำให้การ_{rec_date:%Y%m%d}.pptx",
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                type="primary",
                use_container_width=True,
            )
        except Exception as e:
            st.error(f"สร้างไฟล์ไม่สำเร็จ: {e}")

st.caption("รูปถูกใช้เพื่อสร้างไฟล์ชั่วคราวเท่านั้น ไม่ถูกบันทึกเก็บไว้ในระบบ และจะหายเมื่อปิดหน้า")
