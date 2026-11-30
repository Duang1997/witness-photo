"""แอปสร้าง "ภาพประกอบคำให้การพยานในชั้นสืบสวน" (แบบ ข) — ถ่ายรูปแล้วได้ไฟล์ PPTX ตามแบบฟอร์ม

- ข้อมูลชุดที่ทำอยู่ถูกเก็บชั่วคราวในหน่วยความจำของเซิร์ฟเวอร์ (ไม่เขียนลงดิสก์) ผูกกับรหัสใน URL (?s=...)
  รีเฟรชหน้าแล้วข้อมูลไม่หาย และถูกลบเองเมื่อไม่ได้ใช้งานเกิน SESSION_TTL
- ปุ่มถ่ายรูป/เลือกหลายรูปเป็นคอมโพเนนต์ของแอปเอง (โฟลเดอร์ picker/) ย่อรูปบนมือถือก่อนส่ง เรียงตามลำดับที่เลือก
  และบันทึกต้นฉบับของรูปที่ถ่ายใหม่ลงเครื่องได้ทันทีโดยไม่ต้องส่งกลับจากเซิร์ฟเวอร์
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
SESSION_TTL = 3 * 3600      # เก็บข้อมูลชุดงานไว้ 3 ชั่วโมงหลังใช้งานครั้งล่าสุด
MAX_LINES = 6               # ช่องอธิบายในแบบฟอร์มจุได้ประมาณ 6 บรรทัด
def html_iframe(code: str):
    """ฝังสคริปต์เล็ก ๆ (st.iframe ในเวอร์ชันใหม่ / components.html ในเวอร์ชันเก่า)"""
    if hasattr(st, "iframe"):
        st.iframe(code, height=1)
    else:
        components.html(code, height=0)


photo_picker = components.declare_component("photo_picker", path=str(HERE / "picker"))
page_sorter = components.declare_component("page_sorter", path=str(HERE / "sorter"))

st.set_page_config(page_title="ภาพประกอบคำให้การ", page_icon="📷", layout="centered")
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Sarabun:wght@400;600;700&display=swap');
html, body, [class*="css"], .stMarkdown, .stTextInput, .stTextArea, button { font-family: 'Sarabun', sans-serif !important; }
textarea, input { font-size: 16px !important; }
html, body { overscroll-behavior-y: contain; }
.block-container { padding-top: 1.5rem; max-width: 760px; }
/* ปุ่ม ขึ้น/ลง/ลบ ให้อยู่แถวเดียวบนมือถือ */
[data-testid="stColumn"] [data-testid="stHorizontalBlock"] { flex-wrap: nowrap !important; gap: .4rem; }
[data-testid="stColumn"] [data-testid="stHorizontalBlock"] > div { min-width: 0 !important; width: auto !important; flex: 1 1 0 !important; }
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
    s.setdefault("seen", set())   # file_id ของรูปที่รับเข้าชุดงานแล้ว
    s["t"] = now
    return s


S = get_session()
ss = st.session_state
ss.setdefault("up_n", 0)


@st.cache_data(show_spinner=False, max_entries=100)
def _prep(raw: bytes):
    return prepare_image(raw)


def safe_filename(name: str) -> str:
    name = re.sub(r'[\\/:*?"<>|\r\n\t]+', " ", name).strip().strip(".")
    name = re.sub(r"\.pptx$", "", name, flags=re.I).strip()
    return name[:120]


# ---------- callbacks ----------
def move(pid: int, step: int):
    pages = S["pages"]
    i = next(k for k, p in enumerate(pages) if p["id"] == pid)
    j = i + step
    if 0 <= j < len(pages):
        pages[i], pages[j] = pages[j], pages[i]


def delete(pid: int):
    S["pages"] = [p for p in S["pages"] if p["id"] != pid]
    ss.pop(f"t_{pid}", None)


@st.cache_data(show_spinner=False, max_entries=300)
def oriented(jpeg: bytes, rot: int, flip: bool):
    """หมุน (องศาตามเข็มนาฬิกา) / กลับด้านซ้าย-ขวา แล้วคืน (jpeg, w, h)"""
    im = Image.open(BytesIO(jpeg))
    if flip:
        im = im.transpose(Image.Transpose.FLIP_LEFT_RIGHT)
    if rot % 360:
        im = im.rotate(-rot, expand=True)
    if not flip and not rot % 360:
        return jpeg, im.width, im.height
    out = BytesIO()
    im.save(out, "JPEG", quality=90)
    return out.getvalue(), im.width, im.height


@st.cache_data(show_spinner=False, max_entries=500)
def thumb_b64(jpeg: bytes) -> str:
    im = Image.open(BytesIO(jpeg))
    im.thumbnail((160, 160))
    out = BytesIO()
    im.convert("RGB").save(out, "JPEG", quality=70)
    return base64.b64encode(out.getvalue()).decode()


def view(p: dict) -> dict:
    """หน้าพร้อมรูปที่หมุน/กลับด้านแล้ว สำหรับแสดงผลและสร้างไฟล์"""
    jpeg, w, h = oriented(p["jpeg"], p.get("rot", 0), p.get("flip", False))
    return {**p, "jpeg": jpeg, "w": w, "h": h}


def rotate(pid: int, deg: int):
    for p in S["pages"]:
        if p["id"] == pid:
            p["rot"] = (p.get("rot", 0) + deg) % 360


def flip(pid: int):
    for p in S["pages"]:
        if p["id"] == pid:
            # กลับด้านหลังหมุนแล้ว = กลับด้านก่อน แล้วหมุนทิศตรงข้าม
            p["flip"] = not p.get("flip", False)
            p["rot"] = (-p.get("rot", 0)) % 360


def sort_by_time():
    S["pages"].sort(key=lambda p: (p.get("taken") is None, p.get("taken") or 0, p["id"]))


def add_page(jpeg: bytes, w: int, h: int, taken=None):
    pid = S["next_id"]
    S["next_id"] += 1
    S["pages"].append({"id": pid, "jpeg": jpeg, "w": w, "h": h, "text": "", "rot": 0, "flip": False, "taken": taken})


def save_text(pid: int):
    for p in S["pages"]:
        if p["id"] == pid:
            p["text"] = ss.get(f"t_{pid}", "")


def clear_all():
    for p in S["pages"]:
        ss.pop(f"t_{p['id']}", None)
    S["pages"] = []
    S["fname"] = ""
    S["seen"].clear()
    ss.up_n += 1  # ล้างรายการในช่องอัปโหลด
    ss.pop("fname", None)


# ---------- หน้าแอป ----------
st.title("ภาพประกอบคำให้การพยาน")
st.caption("ถ่ายรูป ใส่คำอธิบาย แล้วดาวน์โหลดไฟล์ PowerPoint ตามแบบฟอร์ม (แบบ ข) หน้าละ 1 รูป")

# หัวกระดาษ — คืนค่าจากชุดงานเมื่อรีเฟรช
if "place" not in ss:
    ss.place = S["place"]
if "rec_date" not in ss:
    ss.rec_date = S["date"] or datetime.now(TH_TZ).date()
c1, c2 = st.columns(2)
place = c1.text_input("สถานที่บันทึก", key="place", placeholder="เช่น สภ.เมืองนนทบุรี")
rec_date: date = c2.date_input("วันที่บันทึก", key="rec_date", format="DD/MM/YYYY")
S["place"], S["date"] = place, rec_date
day, rest = thai_date(rec_date)
c2.caption(f"จะแสดงในไฟล์เป็น: {day} {rest}")

save_new = st.toggle("บันทึกรูปที่ถ่ายใหม่ลงเครื่องอัตโนมัติ", value=True, key="save_new",
                     help="ไฟล์ต้นฉบับความละเอียดเต็มจะถูกบันทึกลงโฟลเดอร์ Download ของมือถือทันทีที่ถ่าย")

# ปุ่มถ่ายรูป / เลือกหลายรูป (ย่อรูปบนมือถือแล้วส่งมาทีเดียว เรียงตามลำดับที่เลือก)
picked = photo_picker(save=save_new, max_side=2000, key="picker", default=None)
if picked and picked.get("batch") and picked["batch"] not in S["seen"]:
    S["seen"].add(picked["batch"])
    for it in picked.get("items", []):
        try:
            jpeg, w, h = _prep(base64.b64decode(it["b64"]))
            add_page(jpeg, w, h, it.get("taken"))
        except Exception as e:
            st.error(f"เปิดรูป {it.get('name', '')} ไม่ได้: {e}")

# วิธีสำรอง: ช่องอัปโหลดของ Streamlit
with st.expander("วิธีสำรอง: อัปโหลดไฟล์รูป"):
    files = st.file_uploader("เลือกไฟล์รูป", type=["jpg", "jpeg", "png", "webp"],
                             accept_multiple_files=True, key=f"up_{ss.up_n}")
    files = [f for f in (files or []) if getattr(f, "file_id", f"{f.name}-{f.size}") not in S["seen"]]
    for f in files:
        S["seen"].add(getattr(f, "file_id", f"{f.name}-{f.size}"))
        try:
            add_page(*_prep(f.getvalue()))
        except Exception as e:
            st.error(f"เปิดรูป {f.name} ไม่ได้: {e}")

# เตือนก่อนออกจากหน้าเมื่อมีงานค้าง (ทำงานได้ในเบราว์เซอร์ส่วนใหญ่)
has_data = "true" if S["pages"] else "false"
html_iframe(f"""<script>
try {{
  const w = window.top;
  if (!w.__ppfGuard) {{
    w.__ppfGuard = true;
    w.addEventListener('beforeunload', e => {{ if (w.__ppfHasData) {{ e.preventDefault(); e.returnValue = ''; }} }});
  }}
  w.__ppfHasData = {has_data};
}} catch (e) {{}}
</script>""")

pages = S["pages"]
if pages:
    h1, h2 = st.columns([3, 2])
    h1.subheader(f"หน้าในไฟล์ ({len(pages)} หน้า)")
    h2.button("เรียงตามเวลาถ่าย", on_click=sort_by_time, use_container_width=True,
              help="เรียงจากรูปเก่าไปใหม่ ตามเวลาของไฟล์รูป (เหมือนลำดับในแกลเลอรี)")
    sort_mode = st.toggle("โหมดจัดลำดับหน้า — กดค้างที่แถวแล้วลากขึ้น/ลง", key="sort_mode")

if pages and sort_mode:
    items = [{"id": p["id"], "thumb": thumb_b64(view(p)["jpeg"]), "text": p["text"].strip()[:60]} for p in pages]
    res = page_sorter(items=items, key="sorter", default=None)
    if res and res.get("v") != ss.get("last_sort_v"):
        ss.last_sort_v = res.get("v")
        pos = {pid: k for k, pid in enumerate(res.get("order", []))}
        S["pages"].sort(key=lambda p: pos.get(p["id"], len(pos) + p["id"]))
        st.rerun()
    st.caption("ลากเสร็จแล้วปิดโหมดจัดลำดับ เพื่อกลับไปแก้คำอธิบาย หมุนรูป หรือลบหน้า")
elif pages:
    for i, p in enumerate(pages):
        pid = p["id"]
        if f"t_{pid}" not in ss:
            ss[f"t_{pid}"] = p["text"]
        with st.container(border=True):
            left, right = st.columns([1, 2])
            left.image(view(p)["jpeg"])
            r1, r2, r3 = left.columns(3)
            r1.button("⟲ ซ้าย", key=f"rl_{pid}", on_click=rotate, args=(pid, -90), help="หมุนซ้าย 90°", use_container_width=True)
            r2.button("⟳ ขวา", key=f"rr_{pid}", on_click=rotate, args=(pid, 90), help="หมุนขวา 90°", use_container_width=True)
            r3.button("⇋ กลับ", key=f"fl_{pid}", on_click=flip, args=(pid,), help="กลับด้านซ้าย-ขวา (ภาพกระจก)", use_container_width=True)
            right.markdown(f"**หน้า {i + 1}**")
            text = right.text_area("อธิบาย", key=f"t_{pid}", height=110, on_change=save_text, args=(pid,),
                                   placeholder="เช่น ภาพหน้าจอแชท LINE ระหว่างผู้เสียหายกับคนร้าย (เว้นว่างไว้ = เส้นประให้เขียนมือ)")
            p["text"] = text
            est = sum(max(1, -(-len(line) // 95)) for line in text.strip().split("\n")) if text.strip() else 0
            if est > MAX_LINES:
                right.warning(f"ข้อความยาวประมาณ {est} บรรทัด อาจล้นทับช่องลงชื่อ (แนะนำไม่เกิน {MAX_LINES})")
            b1, b2, b3 = right.columns(3)
            b1.button("↑ ขึ้น", key=f"u_{pid}", on_click=move, args=(pid, -1), disabled=i == 0, use_container_width=True)
            b2.button("↓ ลง", key=f"d_{pid}", on_click=move, args=(pid, 1), disabled=i == len(pages) - 1, use_container_width=True)
            b3.button("ลบ", key=f"x_{pid}", on_click=delete, args=(pid,), use_container_width=True)
else:
    st.info("ยังไม่มีรูป — กดปุ่มด้านบนเพื่อถ่ายรูปหรือเลือกรูปจากเครื่อง")

# ---------- ตั้งชื่อไฟล์และดาวน์โหลด ----------
st.divider()
if pages:
    if "fname" not in ss:
        ss.fname = S["fname"] or f"ภาพประกอบคำให้การ_{rec_date:%Y%m%d}"
    fname = st.text_input("ชื่อไฟล์", key="fname", help="ไม่ต้องพิมพ์ .pptx ระบบเติมให้")
    S["fname"] = fname
    clean = safe_filename(fname) or f"ภาพประกอบคำให้การ_{rec_date:%Y%m%d}"
    st.caption(f"จะได้ไฟล์: {clean}.pptx")

    if not place.strip():
        st.warning("กรุณากรอกสถานที่บันทึกก่อนสร้างไฟล์")
    else:
        try:
            data = build_pptx(str(TEMPLATE), [view(p) for p in pages], place.strip(), rec_date)
            st.download_button(
                f"⬇️ ดาวน์โหลดไฟล์ PPTX ({len(pages)} หน้า)",
                data=data,
                file_name=f"{clean}.pptx",
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                type="primary",
                use_container_width=True,
            )
        except Exception as e:
            st.error(f"สร้างไฟล์ไม่สำเร็จ: {e}")

    with st.expander("เริ่มชุดใหม่"):
        st.write("ลบรูปและคำอธิบายทั้งหมดในชุดนี้ออกจากระบบทันที (รูปที่บันทึกลงเครื่องแล้วยังอยู่)")
        st.button("ล้างข้อมูลทั้งหมด", on_click=clear_all)

st.caption(
    f"ข้อมูลชุดนี้เก็บไว้ชั่วคราว {SESSION_TTL // 3600} ชั่วโมง รีเฟรชหน้าแล้วไม่หาย และไม่ถูกเขียนลงดิสก์ "
    "· อย่าส่งลิงก์จากแถบที่อยู่ให้ผู้อื่น เพราะมีรหัสชุดงานของคุณอยู่ (ส่งเฉพาะ witness-photo.streamlit.app)"
)
