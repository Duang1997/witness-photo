"""สร้างไฟล์ PPTX "ภาพประกอบคำให้การพยาน" (แบบ ข) จากแม่แบบ

ใช้ได้กับแม่แบบหลายแบบ: ไฟล์ template_b.pptx (1 หน้า), ไฟล์ฟอร์มต้นฉบับ 15 หน้า,
หรือไฟล์ที่เปิดแก้ใน PowerPoint แล้วบันทึกใหม่ — ระบบจะหาหน้าแบบ ข
(หน้าที่มีข้อความ "อธิบาย") มาใช้เป็นต้นแบบเอง
"""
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

DEFAULT_RPR = ('<a:rPr lang="th-TH" sz="1600" dirty="0">'
               '<a:latin typeface="TH SarabunPSK" panose="020B0500040200020003" pitchFamily="34" charset="-34"/>'
               '<a:cs typeface="TH SarabunPSK" panose="020B0500040200020003" pitchFamily="34" charset="-34"/></a:rPr>')

SLIDE_CT = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"
SLIDE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
IMAGE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
LAYOUT_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"

RE_SP = re.compile(r"<p:sp>.*?</p:sp>", re.S)
RE_PARA = re.compile(r"<a:p>.*?</a:p>|<a:p\s[^>]*>.*?</a:p>", re.S)
RE_RUN = re.compile(r"<a:r>.*?</a:r>", re.S)
RE_T = re.compile(r"<a:t>(.*?)</a:t>", re.S)


def esc(s: str) -> str:
    return escape(str(s), quote=False)


def thai_date(d: date) -> tuple[str, str]:
    """คืนค่า (วัน, 'เดือน ปีพ.ศ.') เช่น ('28', 'พฤศจิกายน 2569')"""
    return str(d.day), f"{TH_MONTHS[d.month - 1]} {d.year + 543}"


def prepare_image(raw: bytes, max_side: int = 2000) -> tuple[bytes, int, int]:
    """หมุนตาม EXIF, ย่อด้านยาวไม่เกิน max_side, แปลงเป็น JPEG"""
    im = ImageOps.exif_transpose(Image.open(io.BytesIO(raw)))
    if im.mode != "RGB":
        rgba = im.convert("RGBA")
        bg = Image.new("RGB", im.size, "white")
        bg.paste(rgba, mask=rgba.split()[-1])
        im = bg
    im.thumbnail((max_side, max_side))
    out = io.BytesIO()
    im.save(out, "JPEG", quality=85)
    return out.getvalue(), im.width, im.height


def _fit(w: int, h: int) -> tuple[int, int, int, int]:
    s = min(AREA_W / w, AREA_H / h)
    cx, cy = round(w * s), round(h * s)
    return AREA_X + (AREA_W - cx) // 2, AREA_Y + (AREA_H - cy) // 2, cx, cy


def _text(xml: str) -> str:
    return "".join(RE_T.findall(xml))


def _rpr(run: str) -> str:
    m = re.search(r"<a:rPr[^>]*/>|<a:rPr[^>]*[^/]>.*?</a:rPr>", run, re.S)
    return m.group(0) if m else DEFAULT_RPR


def _set_label_value(sp: str, label: str, value: str) -> str:
    """ในย่อหน้าที่ขึ้นต้นด้วย label (เช่น 'สถานที่บันทึก') — คงส่วน 'label :' ไว้ แทนค่าหลัง ':' ด้วย value"""
    def fix(m):
        para = m.group(0)
        if label not in _text(para):
            return para
        runs = RE_RUN.findall(para)
        keep, seen_colon = [], False
        for r in runs:
            keep.append(r)
            if ":" in _text(r):
                seen_colon = True
                break
        if not seen_colon:
            return para
        val_rpr = _rpr(runs[len(keep)]) if len(runs) > len(keep) else _rpr(keep[-1]).replace(' b="1"', "")
        sep = "" if _text(keep[-1]).endswith(" ") else " "
        new_runs = "".join(keep) + f"<a:r>{val_rpr}<a:t>{sep}{esc(value)}</a:t></a:r>"
        start = para.index(runs[0])
        end = para.index(runs[-1]) + len(runs[-1])
        return para[:start] + new_runs + para[end:]
    return RE_PARA.sub(fix, sp)


def _set_explanation(sp: str, text: str) -> str:
    """เขียนคำอธิบายแทนเส้นประในกล่อง 'อธิบาย'"""
    body_start = sp.find("<a:lstStyle/>")
    body_start = body_start + len("<a:lstStyle/>") if body_start >= 0 else sp.index("</a:bodyPr>") + len("</a:bodyPr>")
    body_end = sp.index("</p:txBody>")
    first_run = RE_RUN.search(sp)
    rpr = _rpr(first_run.group(0)) if first_run else DEFAULT_RPR
    paras = []
    for i, line in enumerate(text.split("\n")):
        prefix = f"<a:r>{rpr}<a:t>อธิบาย </a:t></a:r>" if i == 0 else ""
        paras.append(f"<a:p>{prefix}<a:r>{rpr}<a:t>{esc(line)}</a:t></a:r></a:p>")
    return sp[:body_start] + "".join(paras) + sp[body_end:]


def _slide_xml(tpl: str, page: dict, place: str, rec_date: date, n: int) -> str:
    day, rest = thai_date(rec_date)
    text = (page.get("text") or "").replace("\r", "").strip()
    px, py, cx, cy = _fit(page["w"], page["h"])
    pic = (f'<p:pic><p:nvPicPr><p:cNvPr id="900" name="ภาพ {n}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/>'
           '</p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdPhoto"/><a:stretch><a:fillRect/>'
           f'</a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="{px}" y="{py}"/><a:ext cx="{cx}" cy="{cy}"/>'
           '</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:ln w="9525"><a:solidFill>'
           '<a:srgbClr val="000000"/></a:solidFill></a:ln></p:spPr></p:pic>')

    def fix_sp(m):
        sp = m.group(0)
        t = _text(sp)
        if "ภาพโทรศัพท์มือถือ" in t:
            return ""  # ป้ายกำกับในกรอบรูป
        if not t.strip() and 'txBox="1"' not in sp:
            return ""  # กรอบสี่เหลี่ยมว่างที่จองที่รูปไว้
        if "สถานที่บันทึก" in t or "วันที่บันทึก" in t:
            sp = _set_label_value(sp, "สถานที่บันทึก", place)
            sp = _set_label_value(sp, "วันที่บันทึก", f"{day} {rest}")
        elif t.lstrip().startswith("อธิบาย") and text:
            sp = _set_explanation(sp, text)
        return sp

    x = RE_SP.sub(fix_sp, tpl)
    # ลบรูปเดิมที่อาจค้างอยู่ในหน้าแม่แบบ แล้ววางรูปใหม่
    x = re.sub(r"<p:pic>.*?</p:pic>", "", x, flags=re.S)
    return x.replace("</p:spTree>", pic + "</p:spTree>", 1)


def _resolve(base_dir: str, target: str) -> str:
    parts = (base_dir + "/" + target).split("/") if not target.startswith("/") else target[1:].split("/")
    out = []
    for p in parts:
        if p == "..":
            out.pop()
        elif p and p != ".":
            out.append(p)
    return "/".join(out)


def build_pptx(template_path, pages: list[dict], place: str, rec_date: date) -> bytes:
    """pages: [{'jpeg': bytes, 'w': int, 'h': int, 'text': str}, ...] หน้าละ 1 รูป"""
    if not pages:
        raise ValueError("ยังไม่มีรูป")
    with zipfile.ZipFile(template_path) as zin:
        files = {name: zin.read(name) for name in zin.namelist()}

    pres = files["ppt/presentation.xml"].decode("utf-8")
    rels = files["ppt/_rels/presentation.xml.rels"].decode("utf-8")
    ct = files["[Content_Types].xml"].decode("utf-8")

    # หาไฟล์สไลด์ทั้งหมดตามลำดับใน sldIdLst
    rel_target = {m.group(1): m.group(2) for m in re.finditer(
        r'<Relationship[^>]*Id="([^"]+)"[^>]*Type="' + re.escape(SLIDE_REL) + r'"[^>]*Target="([^"]+)"', rels)}
    rel_target.update({m.group(2): m.group(1) for m in re.finditer(
        r'<Relationship[^>]*Target="([^"]+)"[^>]*Type="' + re.escape(SLIDE_REL) + r'"[^>]*Id="([^"]+)"', rels)})
    order = re.findall(r'<p:sldId [^>]*r:id="([^"]+)"', pres)
    slide_paths = [_resolve("ppt", rel_target[r]) for r in order if r in rel_target]
    if not slide_paths:
        raise ValueError("แม่แบบไม่มีหน้าสไลด์")

    # เลือกหน้าแบบ ข เป็นต้นแบบ
    def score(p):
        t = _text(files[p].decode("utf-8"))
        return (2 if "ภาพโทรศัพท์มือถือ" in t else 0) + (1 if "อธิบาย" in t else 0)
    tpl_path = max(slide_paths, key=score)
    if score(tpl_path) == 0:
        raise ValueError("ไม่พบหน้าแบบ ข (หน้าที่มีช่อง 'อธิบาย') ในแม่แบบ")
    tpl = files[tpl_path].decode("utf-8")
    tpl_rels_path = tpl_path.replace("slides/", "slides/_rels/") + ".rels"
    layout = re.search(r'Type="' + re.escape(LAYOUT_REL) + r'"[^>]*Target="([^"]+)"|Target="([^"]+)"[^>]*Type="'
                       + re.escape(LAYOUT_REL) + '"', files[tpl_rels_path].decode("utf-8"))
    layout_target = layout.group(1) or layout.group(2)
    # ดึงเฉพาะความสัมพันธ์ที่ต้นแบบใช้จริง (layout) — ตั้ง rId ใหม่ให้ตรงกับใน XML
    layout_rid = re.search(r'Id="([^"]+)"[^>]*Type="' + re.escape(LAYOUT_REL), files[tpl_rels_path].decode("utf-8"))

    # ลบสไลด์เดิมทั้งหมด (และ notes) ออกจากแพ็กเกจ
    for p in list(files):
        if re.match(r"ppt/(slides|notesSlides)/(_rels/)?[^/]+\.xml(\.rels)?$", p):
            del files[p]
    ct = re.sub(r'<Override PartName="/ppt/(slides|notesSlides)/[^"]+"[^>]*/>', "", ct)
    rels = re.sub(r'<Relationship[^>]*' + re.escape(SLIDE_REL) + r'"[^>]*/>', "", rels)

    ids, new_rels, overrides = [], [], []
    for i, page in enumerate(pages):
        n = i + 1
        files[f"ppt/slides/slide{n}.xml"] = _slide_xml(tpl, page, place, rec_date, n).encode("utf-8")
        files[f"ppt/slides/_rels/slide{n}.xml.rels"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'<Relationship Id="{layout_rid.group(1) if layout_rid else "rId1"}" Type="{LAYOUT_REL}" Target="{layout_target}"/>'
            f'<Relationship Id="rIdPhoto" Type="{IMAGE_REL}" Target="../media/photo{n}.jpeg"/>'
            '</Relationships>').encode("utf-8")
        files[f"ppt/media/photo{n}.jpeg"] = page["jpeg"]
        ids.append(f'<p:sldId id="{300 + i}" r:id="rIdS{n}"/>')
        new_rels.append(f'<Relationship Id="rIdS{n}" Type="{SLIDE_REL}" Target="slides/slide{n}.xml"/>')
        overrides.append(f'<Override PartName="/ppt/slides/slide{n}.xml" ContentType="{SLIDE_CT}"/>')

    # ลบไฟล์รูปเก่าที่ไม่มีใครอ้างถึงแล้ว (จากหน้าเดิมของแม่แบบ)
    all_rels = "".join(v.decode("utf-8", "ignore") for k, v in files.items() if k.endswith(".rels"))
    for p in list(files):
        if p.startswith("ppt/media/") and p.split("/")[-1] not in all_rels:
            del files[p]

    pres = re.sub(r"<p:sldIdLst>.*?</p:sldIdLst>", "<p:sldIdLst>" + "".join(ids) + "</p:sldIdLst>", pres, flags=re.S)
    if 'Extension="jpeg"' not in ct:
        ct = ct.replace("<Default ", '<Default Extension="jpeg" ContentType="image/jpeg"/><Default ', 1)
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
