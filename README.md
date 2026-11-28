# ภาพประกอบคำให้การพยาน (แบบ ข) — Streamlit

ถ่ายรูปหรือเลือกรูปจากมือถือ ใส่คำอธิบาย แล้วดาวน์โหลดไฟล์ PPTX ตามแบบฟอร์ม หน้าละ 1 รูป

## ไฟล์ในโฟลเดอร์
- `app.py` — หน้าแอป
- `pptx_builder.py` — ตัวสร้างไฟล์ PPTX จากแม่แบบ
- `template_b.pptx` — แม่แบบฟอร์ม (แบบ ข) ต้องอยู่โฟลเดอร์เดียวกับ app.py
- `requirements.txt`, `.streamlit/config.toml`

## ลองบนคอมพิวเตอร์
```
pip install -r requirements.txt
streamlit run app.py
```

## นำขึ้น streamlit.app (ฟรี)
1. สร้าง repository ใหม่บน GitHub แล้วอัปโหลดไฟล์ทั้งหมดในโฟลเดอร์นี้ (รวมโฟลเดอร์ `.streamlit`)
2. เข้า https://share.streamlit.io แล้ว Sign in ด้วย GitHub
3. กด **Create app** → เลือก repository, branch `main`, Main file `app.py`
4. ตั้ง App URL เช่น `witness-photo` → กด **Deploy** (รอประมาณ 2–3 นาที)
5. ได้ลิงก์ `https://witness-photo.streamlit.app` ส่งให้คนอื่นเปิดจากมือถือได้เลย ไม่ต้องมีบัญชี
