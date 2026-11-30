"""แอปสร้าง "ภาพประกอบคำให้การพยานในชั้นสืบสวน" (แบบ ข) — ถ่ายรูปแล้วได้ไฟล์ PPTX ตามแบบฟอร์ม

โครงสร้าง
- picker/  : ปุ่มถ่ายรูป / เลือกหลายรูป (ย่อรูปบนมือถือก่อนส่ง, บันทึกต้นฉบับรูปที่ถ่ายใหม่ลงเครื่อง)
- editor/  : รายการหน้า — กดค้างแล้วลากย้ายหน้า, หมุน/กลับด้าน, พิมพ์คำอธิบาย, ลบ (ทำงานบนมือถือ ไม่ต้องรอเซิร์ฟเวอร์)
- ข้อมูลชุดงานเก็บชั่วคราวในหน่วยความจำ (ไม่เขียนลงดิสก์) ผูกกับรหัสใน URL (?s=...) รีเฟรชแล้วไม่หาย
- ไฟล์ PPTX สร้างตอนกดดาวน์โหลดเท่านั้น (ไม่สร้างใหม่ทุกครั้งที่แตะหน้าจอ)
"""
import base64
import re
import secrets
import time
from datetime import date, datetime, timedelta, timezone
from io import BytesIO
from pathlib import Path

import streamlit as st
import streamlit.components.v1 as components
from PIL import Image

from pptx_builder import build_pptx, prepare_image, thai_date

HERE = Path(__file__).parent
# ใช้ template_b.pptx ถ้ามี ไม่งั้นใช้ไฟล์ .pptx ไฟล์แรกที่อยู่โฟลเดอร์เดียวกับ app.py
TEMPLATE = HERE / "template_b.pptx"
if not TEMPLATE.exists():
    TEMPLATE = next(iter(sorted(HERE.glob("*.pptx"))), TEMPLATE)

TH_TZ = timezone(timedelta(hours=7))
SESSION_TTL = 3 * 3600   # เก็บข้อมูลชุดงานไว้ 3 ชั่วโมงหลังใช้งานครั้งล่าสุด

photo_picker = components.declare_component("photo_picker", path=str(HERE / "picker"))
page_editor = components.declare_component("page_editor", path=str(HERE / "editor"))

st.set_page_config(page_title="ภาพประกอบคำให้การ", page_icon="📷", layout="centered")
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Sarabun:wght@400;600;700&display=swap');
html, body, [class*="css"], .stMarkdown, .stTextInput, button { font-family: 'Sarabun', sans-serif !important; }
textarea, input { font-size: 16px !important; }
.block-container { padding-top: 1.5rem; max-width: 760px; }
</style>
""", unsafe_allow_html=True)


# ---------- ชุดงานชั่วคราว (กันรีเฟรช) ----------
@st.cache_resource
def _sessions() -> dict:
    return {}


def get_session() -> dict:
    store, now = _sessions(), time.time()
    for k in [k for k, v in store.items() if now - v["t"] > SESSION_TTL]:
        store.pop(k, None)
    tok = st.query_params.get("s", "")
    if not re.fullmatch(r"[A-Za-z0-9_-]{20,}", tok or ""):
        tok = secrets.token_urlsafe(18)
        st.query_params["s"] = tok
    s = store.setdefault(tok, {"t": now, "pages": [], "next_id": 1, "place": "", "date": None, "fname": ""})
    s.setdefault("seen", set())
    s["t"] = now
    return s


S = get_session()
ss = st.session_state


# ---------- รูป ----------
@st.cache_data(show_spinner=False, max_entries=200)
def _prep(raw: bytes):
    return prepare_image(raw)


@st.cache_data(show_spinner=False, max_entries=500)
def thumb_b64(jpeg: bytes) -> str:
    im = Image.open(BytesIO(jpeg))
    im.thumbnail((420, 420))
    out = BytesIO()
    im.convert("RGB").save(out, "JPEG", quality=68)
    return base64.b64encode(out.getvalue()).decode()


def oriented(jpeg: bytes, rot: int, flip: bool):
    """หมุน (องศาตามเข็มนาฬิกา) / กลับด้านซ้าย-ขวา แล้วคืน (jpeg, w, h)"""
    im = Image.open(BytesIO(jpeg))
    if not flip and not rot % 360:
        return jpeg, im.width, im.height
    if flip:
        im = im.transpose(Image.Transpose.FLIP_LEFT_RIGHT)
    if rot % 360:
        im = im.rotate(-rot, expand=True)
    out = BytesIO()
    im.save(out, "JPEG", quality=90)
    return out.getvalue(), im.width, im.height


@st.cache_data(show_spinner=False, max_entries=60)
def big_b64(jpeg: bytes, rot: int, flip: bool) -> str:
    """รูปสำหรับดูขยาย (หมุนแล้ว ด้านยาวไม่เกิน 1600px)"""
    im = Image.open(BytesIO(oriented(jpeg, rot, flip)[0]))
    im.thumbnail((1600, 1600))
    out = BytesIO()
    im.convert("RGB").save(out, "JPEG", quality=85)
    return base64.b64encode(out.getvalue()).decode()


def add_page(jpeg: bytes, w: int, h: int, taken=None):
    pid = S["next_id"]
    S["next_id"] += 1
    S["pages"].append({"id": pid, "jpeg": jpeg, "w": w, "h": h, "text": "", "rot": 0, "flip": False, "taken": taken})


def sort_by_time():
    S["pages"].sort(key=lambda p: (p.get("taken") is None, p.get("taken") or 0, p["id"]))


def clear_all():
    S["pages"] = []
    S["fname"] = ""
    S["seen"].clear()
    ss.pop("fname", None)


def safe_filename(name: str) -> str:
    name = re.sub(r'[\\/:*?"<>|\r\n\t]+', " ", name).strip().strip(".")
    return re.sub(r"\.pptx$", "", name, flags=re.I).strip()[:120]


# ---------- หน้าแอป ----------
st.title("ภาพประกอบคำให้การพยาน")
st.caption("① กรอกหัวกระดาษ  ② ถ่ายรูปหรือเลือกรูป  ③ จัดลำดับ ใส่คำอธิบาย  ④ ดาวน์โหลด")

if "place" not in ss:
    ss.place = S["place"]
if "rec_date" not in ss:
    ss.rec_date = S["date"] or datetime.now(TH_TZ).date()
c1, c2 = st.columns(2)
place = c1.text_input("สถานที่บันทึก", key="place", placeholder="เช่น สภ.เมืองนนทบุรี")
rec_date: date = c2.date_input("วันที่บันทึก", key="rec_date", format="DD/MM/YYYY")
S["place"], S["date"] = place, rec_date
day, rest = thai_date(rec_date)
c2.caption(f"ในไฟล์จะเป็น: {day} {rest}")

# ปุ่มถ่ายรูป / เลือกหลายรูป
picked = photo_picker(max_side=2000, key="picker", default=None)
if picked and picked.get("batch") and picked["batch"] not in S["seen"]:
    S["seen"].add(picked["batch"])
    for it in picked.get("items", []):
        try:
            add_page(*_prep(base64.b64decode(it["b64"])), it.get("taken"))
        except Exception as e:
            st.error(f"เปิดรูป {it.get('name', '')} ไม่ได้: {e}")

# รับการแก้ไขจากรายการหน้า (ลำดับ / หมุน / คำอธิบาย / ลบ)
ed = ss.get("editor")
if ed and ed.get("v") != ss.get("last_ed_v"):
    ss.last_ed_v = ed.get("v")
    gone = set(ed.get("deleted", []))
    info = {int(k): v for k, v in (ed.get("pages") or {}).items()}
    pos = {pid: k for k, pid in enumerate(ed.get("order", []))}
    kept = []
    for p in S["pages"]:
        if p["id"] in gone:
            continue
        if p["id"] in info:
            p["text"] = info[p["id"]].get("text", "")
            p["rot"] = int(info[p["id"]].get("rot", 0)) % 360
            p["flip"] = bool(info[p["id"]].get("flip", False))
        kept.append(p)
    kept.sort(key=lambda p: pos.get(p["id"], len(pos) + p["id"]))  # หน้าที่เพิ่งเพิ่มต่อท้าย
    S["pages"] = kept

# ขอดูภาพขยาย — ส่งรูปละเอียดไปครั้งเดียวต่อคำขอ
zoom_arg = None
z = (ed or {}).get("zoom")
if z and z.get("t") != ss.get("zoom_sent_t"):
    zp = next((p for p in S["pages"] if p["id"] == z.get("id")), None)
    if zp:
        ss.zoom_sent_t = z.get("t")
        zoom_arg = {"id": zp["id"], "t": z["t"], "b64": big_b64(zp["jpeg"], zp.get("rot", 0), zp.get("flip", False))}

pages = S["pages"]
if pages:
    h1, h2 = st.columns([3, 2], vertical_alignment="center")
    h1.subheader(f"หน้าในไฟล์ ({len(pages)} หน้า)")
    h2.button("เรียงตามเวลาถ่าย", on_click=sort_by_time, use_container_width=True,
              help="เรียงจากรูปเก่าไปใหม่ เหมือนลำดับในแกลเลอรี")
    page_editor(
        items=[{"id": p["id"], "thumb": thumb_b64(p["jpeg"]), "text": p["text"],
                "rot": p.get("rot", 0), "flip": p.get("flip", False)} for p in pages],
        zoom=zoom_arg, key="editor", default=None,
    )
else:
    st.info("ยังไม่มีรูป — กด “ถ่ายรูป” หรือ “เลือกหลายรูป” ด้านบน")

# ---------- ดาวน์โหลด ----------
if pages:
    st.divider()
    if "fname" not in ss:
        ss.fname = S["fname"] or f"ภาพประกอบคำให้การ_{rec_date:%Y%m%d}"
    fname = st.text_input("ชื่อไฟล์", key="fname", help="ไม่ต้องพิมพ์ .pptx ระบบเติมให้")
    S["fname"] = fname
    clean = safe_filename(fname) or f"ภาพประกอบคำให้การ_{rec_date:%Y%m%d}"

    if not place.strip():
        st.warning("กรอก “สถานที่บันทึก” ด้านบนก่อน จึงจะดาวน์โหลดได้")
    else:
        snapshot = [dict(p) for p in pages]
        hdr = (place.strip(), rec_date)

        def make_pptx() -> bytes:  # สร้างตอนกดปุ่มเท่านั้น
            ready = []
            for p in snapshot:
                jpeg, w, h = oriented(p["jpeg"], p.get("rot", 0), p.get("flip", False))
                ready.append({**p, "jpeg": jpeg, "w": w, "h": h})
            return build_pptx(str(TEMPLATE), ready, *hdr)

        st.download_button(
            f"⬇️ ดาวน์โหลด {clean}.pptx ({len(pages)} หน้า)",
            data=make_pptx,
            file_name=f"{clean}.pptx",
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            type="primary", use_container_width=True, on_click="ignore",
        )

    with st.expander("เริ่มชุดใหม่"):
        st.write("ลบรูปและคำอธิบายทั้งหมดในชุดนี้ออกจากระบบทันที (รูปที่บันทึกลงเครื่องแล้วยังอยู่)")
        st.button("ล้างข้อมูลทั้งหมด", on_click=clear_all)

st.caption(
    f"ข้อมูลชุดนี้เก็บไว้ชั่วคราว {SESSION_TTL // 3600} ชั่วโมง รีเฟรชแล้วไม่หาย และไม่ถูกเขียนลงดิสก์ "
    "· อย่าส่งลิงก์จากแถบที่อยู่ให้ผู้อื่น (มีรหัสชุดงานของคุณ) ให้ส่งเฉพาะ witness-photo.streamlit.app"
)
