"""สร้างไฟล์ PPTX "ภาพประกอบคำให้การพยาน" (แบบ ข) จากแม่แบบ template_b.pptx"""
import io
import re
import zipfile
from datetime import date
from html import escape

from PIL import Image, ImageOps

try:  # รองรับรูป HEIC จาก iPhone
    from pillow_heif import register_heif_opener
    register_heif_opener()
except ImportError:
    pass

TH_MONTHS = ["มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน",
             "กรกฎาคม", "สิงหาคม", "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม"]

# พื้นที่วางรูป (หน่วย EMU) ระหว่างหัวกระดาษกับช่องอธิบาย
AREA_X, AREA_Y, AREA_W, AREA_H = 457200, 1190000, 5943600, 5710000

RPR = ('<a:rPr lang="th-TH" sz="1600" dirty="0">'
       '<a:latin typeface="TH SarabunPSK" panose="020B0500040200020003" pitchFamily="34" charset="-34"/>'
       '<a:cs typeface="TH SarabunPSK" panose="020B0500040200020003" pitchFamily="34" charset="-34"/></a:rPr>')

SLIDE_CT = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"
SLIDE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
IMAGE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"


def esc(s: str) -> str:
    return escape(str(s), quote=True)


def thai_date(d: date) -> tuple[str, str]:
    """คืนค่า (วัน, 'เดือน ปีพ.ศ.') เช่น ('28', 'พฤศจิกายน 2569')"""
    return str(d.day), f"{TH_MONTHS[d.month - 1]} {d.year + 543}"


def prepare_image(raw: bytes, max_side: int = 2000) -> tuple[bytes, int, int]:
    """หมุนตาม EXIF, ย่อด้านยาวไม่เกิน max_side, แปลงเป็น JPEG"""
    im = ImageOps.exif_transpose(Image.open(io.BytesIO(raw)))
    if im.mode != "RGB":
        bg = Image.new("RGB", im.size, "white")
        bg.paste(im, mask=im.convert("RGBA").split()[-1] if "A" in im.getbands() else None)
        im = bg
    im.thumbnail((max_side, max_side))
    out = io.BytesIO()
    im.save(out, "JPEG", quality=85)
    return out.getvalue(), im.width, im.height


def _fit(w: int, h: int) -> tuple[int, int, int, int]:
    s = min(AREA_W / w, AREA_H / h)
    cx, cy = round(w * s), round(h * s)
    return AREA_X + (AREA_W - cx) // 2, AREA_Y + (AREA_H - cy) // 2, cx, cy


def _must_replace(x: str, old: str, new: str) -> str:
    if old not in x:
        raise ValueError(f"แม่แบบไม่ตรง: ไม่พบ {old[:40]}")
    return x.replace(old, new, 1)


def _slide_xml(tpl: str, page: dict, place: str, rec_date: date, n: int) -> str:
    day, rest = thai_date(rec_date)
    x = _must_replace(tpl, "<a:t>สภ.เมืองนนทบุรี</a:t>", f"<a:t>{esc(place)}</a:t>")
    x = _must_replace(x, "<a:t> 23 </a:t>", f"<a:t> {esc(day)} </a:t>")
    x = _must_replace(x, "<a:t>ตุลาคม 2569</a:t>", f"<a:t>{esc(rest)}</a:t>")

    # ช่องอธิบาย (shape id 6) — ถ้าเว้นว่างจะคงเส้นประไว้ให้เขียนมือ
    text = (page.get("text") or "").replace("\r", "").strip()
    if text:
        s_idx = x.index('<p:cNvPr id="6"')
        b_start = x.index("<a:lstStyle/>", s_idx) + len("<a:lstStyle/>")
        b_end = x.index("</p:txBody>", s_idx)
        paras = []
        for i, line in enumerate(text.split("\n")):
            if i == 0:
                paras.append(f"<a:p><a:r>{RPR}<a:t>อธิบาย </a:t></a:r><a:r>{RPR}<a:t>{esc(line)}</a:t></a:r></a:p>")
            else:
                paras.append(f"<a:p><a:r>{RPR}<a:t>{esc(line)}</a:t></a:r></a:p>")
        x = x[:b_start] + "".join(paras) + x[b_end:]

    # แทนกรอบ "ภาพโทรศัพท์มือถือ" (สองรูปทรงสุดท้าย) ด้วยรูปจริง
    cut = x.find('<p:sp><p:nvSpPr><p:cNvPr id="2"')
    end = x.find("</p:spTree>")
    if cut < 0 or end < cut:
        raise ValueError("แม่แบบไม่ตรง: ไม่พบกรอบรูป")
    px, py, cx, cy = _fit(page["w"], page["h"])
    pic = (f'<p:pic><p:nvPicPr><p:cNvPr id="20" name="ภาพ {n}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/>'
           '</p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/>'
           f'</a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="{px}" y="{py}"/><a:ext cx="{cx}" cy="{cy}"/>'
           '</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:ln w="9525"><a:solidFill>'
           '<a:srgbClr val="000000"/></a:solidFill></a:ln></p:spPr></p:pic>')
    return x[:cut] + pic + x[end:]


def build_pptx(template_path: str, pages: list[dict], place: str, rec_date: date) -> bytes:
    """pages: [{'jpeg': bytes, 'w': int, 'h': int, 'text': str}, ...] หน้าละ 1 รูป"""
    if not pages:
        raise ValueError("ยังไม่มีรูป")
    with zipfile.ZipFile(template_path) as zin:
        files = {name: zin.read(name) for name in zin.namelist()}

    tpl = files.pop("ppt/slides/slide10.xml").decode("utf-8")
    slide_rels = files.pop("ppt/slides/_rels/slide10.xml.rels").decode("utf-8")
    ct = files["[Content_Types].xml"].decode("utf-8").replace(
        f'<Override PartName="/ppt/slides/slide10.xml" ContentType="{SLIDE_CT}"/>', "")
    rels = re.sub(r'<Relationship Id="rId11"[^>]*slides/slide10\.xml"/>', "",
                  files["ppt/_rels/presentation.xml.rels"].decode("utf-8"))
    pres = files["ppt/presentation.xml"].decode("utf-8")

    ids, new_rels, overrides = [], [], []
    for i, page in enumerate(pages):
        n = i + 1
        files[f"ppt/slides/slide{n}.xml"] = _slide_xml(tpl, page, place, rec_date, n).encode("utf-8")
        files[f"ppt/slides/_rels/slide{n}.xml.rels"] = slide_rels.replace(
            "</Relationships>",
            f'<Relationship Id="rId2" Type="{IMAGE_REL}" Target="../media/photo{n}.jpeg"/></Relationships>'
        ).encode("utf-8")
        files[f"ppt/media/photo{n}.jpeg"] = page["jpeg"]
        ids.append(f'<p:sldId id="{300 + i}" r:id="rIdS{n}"/>')
        new_rels.append(f'<Relationship Id="rIdS{n}" Type="{SLIDE_REL}" Target="slides/slide{n}.xml"/>')
        overrides.append(f'<Override PartName="/ppt/slides/slide{n}.xml" ContentType="{SLIDE_CT}"/>')

    pres = re.sub(r"<p:sldIdLst>.*?</p:sldIdLst>", "<p:sldIdLst>" + "".join(ids) + "</p:sldIdLst>", pres, flags=re.S)
    files["ppt/presentation.xml"] = pres.encode("utf-8")
    files["ppt/_rels/presentation.xml.rels"] = rels.replace("</Relationships>", "".join(new_rels) + "</Relationships>").encode("utf-8")
    files["[Content_Types].xml"] = ct.replace("</Types>", "".join(overrides) + "</Types>").encode("utf-8")
    if "docProps/app.xml" in files:
        files["docProps/app.xml"] = re.sub(r"<Slides>\d+</Slides>", f"<Slides>{len(pages)}</Slides>",
                                           files["docProps/app.xml"].decode("utf-8")).encode("utf-8")

    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        zout.writestr("[Content_Types].xml", files.pop("[Content_Types].xml"))  # ต้องอยู่ลำดับแรก
        for name, data in files.items():
            zout.writestr(name, data)
    return out.getvalue()
