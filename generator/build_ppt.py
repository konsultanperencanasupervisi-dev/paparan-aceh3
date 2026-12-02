"""Generator PPT interaktif paparan harian per kab/kota (Aceh 3).
Pemakaian: python3 build_ppt.py data/data.json out.pptx
Fitur: menu beranda, filter status, peta dengan pin yang bisa diklik, zoom Morph peta->kecamatan,
foto klik-untuk-perbesar (slide tersembunyi), tombol Beranda/Kembali, (Link Maps)."""
import json, sys, copy
from lxml import etree
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn

IMG = "img/"; PH = "ph/ppt/"
NAVY = RGBColor(0x1F, 0x3A, 0x68); BLUE = RGBColor(0x2F, 0x6F, 0xB3); YEL = RGBColor(0xF2, 0xB7, 0x05)
BG = RGBColor(0xF6, 0xF8, 0xFB); WHITE = RGBColor(255, 255, 255); GREY = RGBColor(0x5B, 0x67, 0x78)
LINE = RGBColor(0xDD, 0xE3, 0xEC); LIGHTBLUE = RGBColor(0xE8, 0xF0, 0xFA)
ST = {  # status -> (bg, fg, label pendek)
    "Menunggu Keputusan": (RGBColor(0xFD, 0xE4, 0xE4), RGBColor(0xB4, 0x23, 0x18), "MENUNGGU KEPUTUSAN PPK"),
    "Ditangani": (RGBColor(0xFE, 0xF3, 0xC7), RGBColor(0x92, 0x40, 0x0E), "DIPUTUSKAN DITANGANI"),
    "Dalam Penanganan": (RGBColor(0xFE, 0xF3, 0xC7), RGBColor(0x92, 0x40, 0x0E), "DALAM PENANGANAN"),
    "Selesai": (RGBColor(0xDC, 0xFC, 0xE7), RGBColor(0x16, 0x65, 0x34), "SELESAI"),
    "Tidak Perlu": (RGBColor(0xDC, 0xFC, 0xE7), RGBColor(0x16, 0x65, 0x34), "TIDAK PERLU PENANGANAN"),
}
PIN = {"Menunggu Keputusan": RGBColor(0xD9, 0x2D, 0x20), "Ditangani": RGBColor(0xE8, 0x9B, 0x00),
       "Dalam Penanganan": RGBColor(0xE8, 0x9B, 0x00), "Selesai": RGBColor(0x1F, 0x9D, 0x55), "Tidak Perlu": RGBColor(0x1F, 0x9D, 0x55)}
BULAN = ["", "Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September", "Oktober", "November", "Desember"]
def tgl(s):
    y, m, d = s.split("-"); return f"{int(d)} {BULAN[int(m)]} {y}"

# georeferensi citra peta kab (img 1128x668). Acuan: G. Leuser (3.75N, 97.17E) di px (405,563), skala ~900 px/derajat
MAP = dict(file="29_s04_062e960b33.png", w=1128, h=668, ax=405, ay=563, alon=97.17, alat=3.75, s=900)
def geo2px(lat, lon):
    return MAP["ax"] + (lon - MAP["alon"]) * MAP["s"], MAP["ay"] - (lat - MAP["alat"]) * MAP["s"]

SW, SH = Inches(13.333), Inches(7.5)

class Deck:
    def __init__(s, D):
        s.D = D; s.p = Presentation(); s.p.slide_width = SW; s.p.slide_height = SH
        s.lay = s.p.slide_layouts[6]
    def new(s, hidden=False):
        sl = s.p.slides.add_slide(s.lay)
        bg = sl.background.fill; bg.solid(); bg.fore_color.rgb = BG
        if hidden: sl._element.set("show", "0")
        return sl

# ---------- helpers ----------
def box(sl, x, y, w, h, fill=WHITE, line=LINE, shape=MSO_SHAPE.ROUNDED_RECTANGLE, name=None, radius=0.06):
    sh = sl.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill is None: sh.fill.background()
    else: sh.fill.solid(); sh.fill.fore_color.rgb = fill
    if line is None: sh.line.fill.background()
    else: sh.line.color.rgb = line; sh.line.width = Pt(0.75)
    sh.shadow.inherit = False
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE: sh.adjustments[0] = radius
    if name: sh.name = name
    sh.text_frame.text = ""
    return sh

def text(sl, x, y, w, h, runs, size=14, color=NAVY, bold=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, name=None, shape=None):
    """runs: str atau list paragraf; paragraf = str atau list of (teks, dict style)"""
    tb = shape if shape is not None else sl.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if name: tb.name = name
    tf = tb.text_frame; tf.word_wrap = True; tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Inches(0.08); tf.margin_top = tf.margin_bottom = Inches(0.04)
    paras = runs if isinstance(runs, list) else [runs]
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        segs = para if isinstance(para, list) else [(para, {})]
        for t, st in segs:
            r = p.add_run(); r.text = t; f = r.font
            f.size = Pt(st.get("size", size)); f.bold = st.get("bold", bold); f.name = "Calibri"
            f.color.rgb = st.get("color", color); f.italic = st.get("italic", False)
            if st.get("link"): r.hyperlink.address = st["link"]
        if isinstance(para, list) and para and para[0][1].get("space"):
            p.space_before = Pt(para[0][1]["space"])
    return tb

def link_slide(shape, target):
    shape.click_action.target_slide = target

def link_back(shape):
    """aksi 'slide terakhir dilihat' (Kembali)"""
    sl_part = shape.part
    cNvPr = shape._element.xpath("./*[1]/p:cNvPr")[0]
    for old in cNvPr.findall(qn("a:hlinkClick")): cNvPr.remove(old)
    h = etree.SubElement(cNvPr, qn("a:hlinkClick")); h.set(qn("r:id"), ""); h.set("action", "ppaction://hlinkshowjump?jump=lastslideviewed")

def button(sl, x, y, w, h, label, target=None, back=False, fill=WHITE, fg=NAVY, size=11, line=LINE):
    b = box(sl, x, y, w, h, fill=fill, line=line, radius=0.3)
    text(sl, 0, 0, 0, 0, [[(label, {"bold": True, "color": fg, "size": size})]], align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=b)
    if back: link_back(b)
    elif target is not None: link_slide(b, target)
    return b

def badge(sl, x, y, status, w=2.6, h=0.34, size=10):
    bg, fg, lab = ST[status]
    b = box(sl, x, y, w, h, fill=bg, line=None, radius=0.5)
    text(sl, 0, 0, 0, 0, [[("● " + lab, {"bold": True, "color": fg, "size": size})]], align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=b)
    return b

def morph(sl, dur=1200):
    xml = ('<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
           '<mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" Requires="p159">'
           f'<p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" spd="slow" p14:dur="{dur}"><p159:morph option="byObject"/></p:transition>'
           '</mc:Choice><mc:Fallback>'
           '<p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" spd="slow"><p:fade/></p:transition>'
           '</mc:Fallback></mc:AlternateContent>')
    el = etree.fromstring(xml)
    root = sl._element
    after = root.find(qn("p:clrMapOvr"))
    if after is None: after = root.find(qn("p:cSld"))
    after.addnext(el)

def fade(sl):
    root = sl._element
    el = etree.SubElement(root, qn("p:transition")); el.set("spd", "med"); etree.SubElement(el, qn("p:fade"))
    after = root.find(qn("p:clrMapOvr"))
    if after is None: after = root.find(qn("p:cSld"))
    root.remove(el); after.addnext(el)

def picture(sl, path, x, y, w=None, h=None, name=None, fit=None):
    """fit=(w,h): crop tengah agar mengisi kotak"""
    if fit:
        from PIL import Image
        iw, ih = Image.open(path).size; bw, bh = fit
        pic = sl.shapes.add_picture(path, Inches(x), Inches(y), Inches(bw), Inches(bh))
        r_img, r_box = iw / ih, bw / bh
        if r_img > r_box:
            c = (1 - r_box / r_img) / 2; pic.crop_left = pic.crop_right = c
        else:
            c = (1 - r_img / r_box) / 2; pic.crop_top = pic.crop_bottom = c
    else:
        pic = sl.shapes.add_picture(path, Inches(x), Inches(y), Inches(w) if w else None, Inches(h) if h else None)
    if name: pic.name = name
    return pic

# ---------- kerangka slide isi ----------
def frame(dk, sl, no, title, sub, home=None, back=True):
    s = dk.D
    bar = box(sl, 0, 0, 13.333, 0.08, fill=YEL, line=None, shape=MSO_SHAPE.RECTANGLE)
    if no:
        nb = box(sl, 0.45, 0.32, 0.62, 0.62, fill=NAVY, line=None, radius=0.18)
        text(sl, 0, 0, 0, 0, [[(no, {"bold": True, "color": WHITE, "size": 18})]], align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=nb)
    tx = 1.25 if no else 0.45
    text(sl, tx, 0.24, 8.6, 0.5, [[(title, {"bold": True, "size": 24})]])
    text(sl, tx, 0.72, 8.6, 0.3, [[(sub.upper(), {"bold": True, "size": 10, "color": BLUE})]])
    sl.shapes.add_picture(IMG + "29_s01_34eb80b58c.png", Inches(12.45), Inches(0.28), Inches(0.55), Inches(0.55))
    # footer
    text(sl, 0.45, 7.08, 8, 0.3, [[(f"MK Penanganan Keadaan Darurat Pasca Bencana Aceh 3 · {s['kab']['nama']} · data per {tgl(s['tanggal_data'])}", {"size": 9, "color": GREY})]])
    if home is not None:
        button(sl, 10.35, 0.34, 1.0, 0.4, "⌂ Beranda", home, size=10)
    if back:
        button(sl, 11.42, 0.34, 0.9, 0.4, "↩ Kembali", back=True, size=10)

# ================= BUILD =================
def build(D, out):
    dk = Deck(D); kab = D["kab"]; FS = D["fasum"]
    kecs = [k for k in D["kec"] if any(f["kec"] == k for f in FS)]
    # --- rencana urutan slide ---
    order = ["cover", "home", "akses", "aceh", "peta", "kron", "ring"]
    for k in kecs:
        order.append(("kec", k))
        for f in FS:
            if f["kec"] == k: order.append(("fas", f["id"]))
    order.append("end")
    hidden = [("flt", "kep"), ("flt", "pan"), ("flt", "ok")]
    for f in FS:
        for i, _ in enumerate(f["foto"]): hidden.append(("zoom", f["id"], i))
    S = {}
    for key in order: S[key] = dk.new()
    for key in hidden: S[key] = dk.new(hidden=True)
    home = S["home"]
    byid = {f["id"]: f for f in FS}
    cnt = lambda sts: [f for f in FS if f["status"] in sts]
    G_KEP = cnt(["Menunggu Keputusan"]); G_PAN = cnt(["Ditangani", "Dalam Penanganan"]); G_OK = cnt(["Tidak Perlu", "Selesai"])
    G_ATT = [f for f in FS if f["perhatian"]]

    # ---------- 1. COVER ----------
    sl = S["cover"]
    box(sl, 0, 0, 13.333, 7.5, fill=WHITE, line=None, shape=MSO_SHAPE.RECTANGLE)
    box(sl, 0, 0, 0.35, 7.5, fill=YEL, line=None, shape=MSO_SHAPE.RECTANGLE)
    sl.shapes.add_picture(IMG + "29_s01_34eb80b58c.png", Inches(0.95), Inches(0.75), Inches(0.95), Inches(0.95))
    text(sl, 2.05, 0.8, 7, 0.9, [[("KEMENTERIAN PEKERJAAN UMUM", {"bold": True, "size": 14})], [("Direktorat Jenderal Prasarana Strategis", {"size": 13, "color": GREY})]])
    text(sl, 0.95, 2.25, 7.4, 2.4, [[("PAPARAN HARIAN", {"bold": True, "size": 14, "color": BLUE})],
                                     [("Penanganan Keadaan Darurat Pasca Bencana", {"bold": True, "size": 30})],
                                     [(kab["nama"], {"bold": True, "size": 30, "color": BLUE})]])
    text(sl, 0.95, 4.85, 7, 0.5, [[(f"Data per {tgl(D['tanggal_data'])}  ·  {len(FS)} fasilitas umum  ·  {len(kecs)} kecamatan", {"size": 14, "color": GREY})]])
    button(sl, 0.95, 5.6, 2.4, 0.55, "Mulai  ▸", home, fill=NAVY, fg=WHITE, size=14, line=None)
    text(sl, 0.95, 6.7, 8, 0.4, [[("MK Penanganan Keadaan Darurat Pasca Bencana Aceh 3 · PT. Karla Pramudhita", {"size": 10, "color": GREY})]])
    # mini peta kanan
    picture(sl, IMG + MAP["file"], 8.4, 0.0, fit=(4.933, 7.5))

    # ---------- 2. BERANDA ----------
    sl = S["home"]; frame(dk, sl, None, "Beranda", f"Ringkasan keputusan & navigasi · {kab['nama']}", home=None, back=False)
    cards = [("Perlu Keputusan PPK", G_KEP, "Menunggu Keputusan", S[("flt", "kep")]),
             ("Dalam Penanganan", G_PAN, "Dalam Penanganan", S[("flt", "pan")]),
             ("Tidak Perlu / Selesai", G_OK, "Tidak Perlu", S[("flt", "ok")])]
    for i, (lab, grp, st, tgt) in enumerate(cards):
        x = 0.45 + i * 2.95; bg, fg, _ = ST[st]
        c = box(sl, x, 1.3, 2.75, 1.75, fill=bg, line=None, radius=0.08)
        text(sl, 0, 0, 0, 0, [[(str(len(grp)), {"bold": True, "size": 44, "color": fg})], [(lab, {"bold": True, "size": 13, "color": fg})], [("klik untuk daftar ▸", {"size": 10, "color": fg})]], align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=c)
        link_slide(c, tgt)
    # perhatian khusus
    att = box(sl, 9.4, 1.3, 3.5, 1.75, fill=LIGHTBLUE, line=None, radius=0.08)
    paras = [[("⚑ Perhatian khusus", {"bold": True, "size": 13, "color": BLUE})]]
    for f in G_ATT[:4]: paras.append([(f"{f['nama']} ({f['desa']})", {"size": 10})])
    if not G_ATT: paras.append([("Tidak ada", {"size": 10})])
    text(sl, 0, 0, 0, 0, paras, anchor=MSO_ANCHOR.MIDDLE, shape=att)
    # navigasi outline
    text(sl, 0.45, 3.3, 6, 0.4, [[("Isi paparan", {"bold": True, "size": 14})]])
    nav = [("1  Akses dari Banda Aceh", S["akses"]), ("2  Peta & sebaran titik", S["peta"]), ("3  Kronologi bencana", S["kron"]), ("4  Ringkasan per kecamatan", S["ring"])]
    for i, (lab, t) in enumerate(nav):
        b = button(sl, 0.45 + (i % 2) * 3.15, 3.8 + (i // 2) * 0.62, 3.0, 0.5, lab, t, size=12)
        b.text_frame.paragraphs[0].alignment = PP_ALIGN.LEFT
    text(sl, 6.95, 3.3, 6, 0.4, [[("Langsung ke kecamatan", {"bold": True, "size": 14})]])
    for i, k in enumerate(kecs):
        n = len([f for f in FS if f["kec"] == k]); nk = len([f for f in G_KEP if f["kec"] == k])
        lab = f"Kec. {k}  ·  {n} fasum" + (f"  ·  {nk} menunggu" if nk else "")
        b = button(sl, 6.95 + (i % 2) * 3.0, 3.8 + (i // 2) * 0.62, 2.85, 0.5, lab, S[("kec", k)], size=10)
    text(sl, 0.45, 5.25, 12.4, 1.5, [[("Cara pakai: ", {"bold": True, "size": 11, "color": GREY}), ("klik kartu angka untuk daftar fasum per status; klik pin peta atau nama fasum untuk detail; klik foto untuk memperbesar; tombol ⌂ Beranda dan ↩ Kembali ada di setiap slide. Gunakan mode Slide Show (F5) agar tautan aktif.", {"size": 11, "color": GREY})]])

    # ---------- 3. AKSES ----------
    sl = S["akses"]; frame(dk, sl, "01", f"Akses menuju {kab['nama']}", "Aksesibilitas dari Kota Banda Aceh", home)
    for i, a in enumerate(kab["akses"]):
        x = 0.45 + i * 6.3
        box(sl, x, 1.25, 6.1, 4.0, fill=WHITE)
        picture(sl, IMG + a["img"], x + 0.12, 1.37, fit=(5.86, 3.2))
        text(sl, x + 0.12, 4.62, 5.9, 0.5, [[(a["jalur"] + "   ", {"bold": True, "size": 13}), (f"{a['jarak']} · {a['waktu']}", {"size": 13, "color": BLUE, "bold": True})]])
    box(sl, 0.45, 5.45, 6.1, 1.45, fill=LIGHTBLUE, line=None)
    text(sl, 0.6, 5.55, 5.8, 1.3, [[("✈ Akses udara", {"bold": True, "size": 13})], [(kab["akses_udara"], {"size": 12})]])
    box(sl, 6.75, 5.45, 6.1, 1.45, fill=LIGHTBLUE, line=None)
    text(sl, 6.9, 5.55, 5.8, 1.3, [[(f"Ibu kota kabupaten: {kab['ibukota']}", {"bold": True, "size": 13})], [(f"Titik acuan: Kota Banda Aceh. Sumber: {kab['akses_sumber']}.", {"size": 12})]])
    fade(sl)

    # ---------- 4. PETA ACEH ----------
    sl = S["aceh"]; frame(dk, sl, "02", f"{kab['nama']} di Provinsi Aceh", "Lokasi kabupaten", home)
    box(sl, 0.45, 1.25, 7.0, 5.65, fill=WHITE)
    picture(sl, IMG + "29_s03_9697761505.png", 0.6, 1.4, fit=(6.7, 5.35), name="!!PetaAceh")
    box(sl, 7.65, 1.25, 5.2, 5.65, fill=WHITE)
    text(sl, 7.85, 1.45, 4.9, 5.3, [[(f"{len(FS)} fasum · {len(kecs)} kecamatan", {"bold": True, "size": 20})],
                                    [(f"Seluruh lokasi berada di {kab['nama']}, dataran tinggi tengah Aceh (ibu kota {kab['ibukota']}).", {"size": 13, "space": 8})],
                                    [("Kecamatan: " + ", ".join(kecs), {"size": 13, "space": 8})],
                                    [("Garis merah = batas kabupaten (citra Google Maps).", {"size": 11, "color": GREY, "space": 14})],
                                    [("Slide berikut memperbesar peta kabupaten ▸", {"size": 12, "color": BLUE, "bold": True, "space": 14})]])
    fade(sl)

    # ---------- 5. PETA KAB + SEBARAN ----------
    VX, VY, VW = 0.45, 1.25, 8.4; VH = VW * MAP["h"] / MAP["w"]  # viewport peta
    def draw_map(sl, zoom=1.0, cx=None, cy=None, only=None):
        """gambar peta dgn zoom; cx,cy = px citra pusat zoom. Pin di-nama agar Morph bisa menganimasikan."""
        k = VW / MAP["w"] * zoom  # inch per px
        if cx is None: cx, cy = MAP["w"] / 2, MAP["h"] / 2
        ox = VX + VW / 2 - cx * k; oy = VY + VH / 2 - cy * k
        pic = sl.shapes.add_picture(IMG + MAP["file"], Inches(ox), Inches(oy), Inches(MAP["w"] * k), Inches(MAP["h"] * k))
        pic.name = "!!PetaKab"
        pins = []
        for f in FS:
            if f["lat"] is None: continue
            px, py = geo2px(f["lat"], f["lon"]); r = 0.11 if zoom < 2 else 0.16
            x, y = ox + px * k, oy + py * k
            if not (VX - 0.2 < x < VX + VW + 0.2 and VY - 0.2 < y < VY + VH + 0.2): continue
            pin = box(sl, x - r, y - r, 2 * r, 2 * r, fill=PIN[f["status"]], line=WHITE, shape=MSO_SHAPE.OVAL, name="!!pin" + f["id"])
            pin.line.width = Pt(1.5)
            link_slide(pin, S[("fas", f["id"])])
            pins.append((f, x, y))
        return pins
    def map_mask(sl):
        # tutup bagian peta yang keluar viewport (agar rapi saat zoom)
        box(sl, 0, 0, 13.333, VY, fill=BG, line=None, shape=MSO_SHAPE.RECTANGLE)
        box(sl, 0, VY + VH, 13.333, 7.5 - VY - VH, fill=BG, line=None, shape=MSO_SHAPE.RECTANGLE)
        box(sl, 0, VY, VX, VH, fill=BG, line=None, shape=MSO_SHAPE.RECTANGLE)
        box(sl, VX + VW, VY, 13.333 - VX - VW, VH, fill=BG, line=None, shape=MSO_SHAPE.RECTANGLE)
    def legend(sl, x, y):
        items = [("Menunggu Keputusan", "Menunggu keputusan PPK"), ("Dalam Penanganan", "Ditangani / dalam penanganan"), ("Tidak Perlu", "Tidak perlu / selesai")]
        for i, (st, lab) in enumerate(items):
            box(sl, x, y + i * 0.3 + 0.06, 0.16, 0.16, fill=PIN[st], line=WHITE, shape=MSO_SHAPE.OVAL)
            text(sl, x + 0.2, y + i * 0.3, 3.5, 0.3, [[(lab, {"size": 10})]])

    sl = S["peta"]
    pins = draw_map(sl)
    map_mask(sl)
    frame(dk, sl, "03", f"Peta {kab['nama']} & sebaran titik", "Klik pin untuk detail · klik kecamatan untuk zoom", home)
    nocoord = [f for f in FS if f["lat"] is None]
    for f, x, y in pins:
        pass
    box(sl, 9.05, 1.25, 3.8, VH, fill=WHITE)
    text(sl, 9.2, 1.35, 3.5, 0.4, [[("Kecamatan (klik untuk zoom)", {"bold": True, "size": 12})]])
    for i, k in enumerate(kecs):
        n = len([f for f in FS if f["kec"] == k])
        b = button(sl, 9.2, 1.78 + i * 0.46, 3.5, 0.38, f"Kec. {k}  ({n})", S[("kec", k)], size=10)
    yy = 1.78 + len(kecs) * 0.46 + 0.1
    legend(sl, 9.2, yy)
    text(sl, 0.45, VY + VH + 0.08, 12.4, 0.75, [[(f"{len(pins)} dari {len(FS)} fasum memiliki koordinat GPS. ", {"bold": True, "size": 10, "color": GREY}),
        ("Belum ada koordinat: " + (", ".join(f"{f['nama']}" for f in nocoord) or "-") + ". Posisi pin = perkiraan pada citra; koordinat pasti lihat (Link Maps) di slide detail.", {"size": 10, "color": GREY})]])
    fade(sl)

    # ---------- 6. KRONOLOGI ----------
    sl = S["kron"]; frame(dk, sl, "04", "Kronologi kejadian bencana", "Sumber resmi (BNPB, BPBA, BPBD, Kementerian PU)", home)
    ev = kab["kronologi"]; n = len(ev)
    y0 = 1.35; rowh = min(0.78, 5.55 / n)
    box(sl, 2.18, y0 + 0.1, 0.05, rowh * n - 0.2, fill=YEL, line=None, shape=MSO_SHAPE.RECTANGLE)
    for i, (d, isi, src) in enumerate(ev):
        y = y0 + i * rowh
        text(sl, 0.45, y, 1.6, rowh, [[(d, {"bold": True, "size": 12, "color": BLUE})]], align=PP_ALIGN.RIGHT)
        box(sl, 2.09, y + 0.07, 0.23, 0.23, fill=NAVY, line=WHITE, shape=MSO_SHAPE.OVAL)
        text(sl, 2.5, y, 10.4, rowh, [[(isi, {"size": 12})], [("Sumber: " + src, {"size": 9, "color": GREY, "italic": True})]])
    fade(sl)

    # ---------- 7. RINGKASAN HIERARKI ----------
    sl = S["ring"]; frame(dk, sl, "05", "Ringkasan: kabupaten → kecamatan → fasum", "Klik baris kecamatan atau nama fasum", home)
    # kotak kabupaten
    kb = box(sl, 0.45, 1.25, 12.4, 0.75, fill=NAVY, line=None, radius=0.12)
    text(sl, 0, 0, 0, 0, [[(f"{kab['nama']}   ", {"bold": True, "size": 16, "color": WHITE}),
                            (f"{len(FS)} fasum  ·  {len(G_KEP)} menunggu keputusan  ·  {len(G_PAN)} dalam penanganan  ·  {len(G_OK)} tidak perlu/selesai", {"size": 13, "color": WHITE})]],
         anchor=MSO_ANCHOR.MIDDLE, shape=kb)
    colw = 12.4 / len(kecs); y = 2.15
    for i, k in enumerate(kecs):
        x = 0.45 + i * colw
        fk = [f for f in FS if f["kec"] == k]
        h = box(sl, x + 0.05, y, colw - 0.1, 0.62, fill=LIGHTBLUE, line=None, radius=0.15)
        text(sl, 0, 0, 0, 0, [[(f"Kec. {k}", {"bold": True, "size": 13})], [(f"{len(fk)} fasum", {"size": 10, "color": GREY})]], align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=h)
        link_slide(h, S[("kec", k)])
        for j, f in enumerate(fk):
            bg, fg, lab = ST[f["status"]]
            c = box(sl, x + 0.05, y + 0.75 + j * 0.66, colw - 0.1, 0.58, fill=WHITE, line=LINE, radius=0.12)
            text(sl, 0, 0, 0, 0, [[(("⚑ " if f["perhatian"] else "") + f["nama"], {"bold": True, "size": 10})], [("● " + lab.title(), {"size": 8.5, "color": fg, "bold": True}), (f"  · {f['desa']}", {"size": 8.5, "color": GREY})]], anchor=MSO_ANCHOR.MIDDLE, shape=c)
            link_slide(c, S[("fas", f["id"])])
    fade(sl)

    # ---------- KECAMATAN (zoom Morph) ----------
    for k in kecs:
        sl = S[("kec", k)]
        fk = [f for f in FS if f["kec"] == k]; wc = [f for f in fk if f["lat"] is not None]
        if wc:
            pts = [geo2px(f["lat"], f["lon"]) for f in wc]
            cx = sum(p[0] for p in pts) / len(pts); cy = sum(p[1] for p in pts) / len(pts); z = 2.2
        else:
            cx, cy, z = None, None, 1.6
        draw_map(sl, z, cx, cy)
        map_mask(sl)
        frame(dk, sl, "05", f"Kecamatan {k}", f"{kab['nama']} · {len(fk)} fasum", home)
        box(sl, 9.05, 1.25, 3.8, VH, fill=WHITE)
        text(sl, 9.2, 1.33, 3.5, 0.35, [[("Fasum (klik untuk detail)", {"bold": True, "size": 12})]])
        for j, f in enumerate(fk):
            bg, fg, lab = ST[f["status"]]
            c = box(sl, 9.2, 1.75 + j * 0.62, 3.5, 0.55, fill=bg, line=None, radius=0.15)
            text(sl, 0, 0, 0, 0, [[(("⚑ " if f["perhatian"] else "") + f["nama"], {"bold": True, "size": 10, "color": NAVY})], [(f"Desa {f['desa']} · " + lab.title(), {"size": 8.5, "color": fg})]], anchor=MSO_ANCHOR.MIDDLE, shape=c)
            link_slide(c, S[("fas", f["id"])])
        note = "Posisi pin = perkiraan pada citra." if wc else "Belum ada koordinat GPS untuk fasum di kecamatan ini; peta menampilkan wilayah kabupaten."
        text(sl, 0.45, VY + VH + 0.08, 12.4, 0.4, [[(note + " Klik pin atau kartu fasum untuk detail.", {"size": 10, "color": GREY})]])
        morph(sl)

    # ---------- DETAIL FASUM ----------
    for f in FS:
        sl = S[("fas", f["id"])]; last = f["updates"][-1] if f["updates"] else {}
        frame(dk, sl, f["id"].split("-")[1], f"{f['nama']}, Desa {f['desa']}", f"Kec. {f['kec']} · {kab['nama']} · update {tgl(f['update_terakhir'])}", home)
        button(sl, 8.95, 0.34, 1.33, 0.4, f"Kec. {f['kec'][:10]}", S[("kec", f["kec"])], size=9)
        # foto 2x2
        fw, fh = 3.45, 2.75; ph = f["foto"]
        for i, p in enumerate(ph[:4]):
            x = 0.45 + (i % 2) * (fw + 0.12); y = 1.25 + (i // 2) * (fh + 0.12)
            pic = picture(sl, PH + p["file"], x, y, fit=(fw, fh), name=f"foto{i+1}")
            link_slide(pic, S[("zoom", f["id"], i)])
        if not ph:
            box(sl, 0.45, 1.25, 2 * fw + 0.12, 2 * fh + 0.12, fill=WHITE); text(sl, 0.45, 3.5, 7, 0.5, "Belum ada foto", align=PP_ALIGN.CENTER)
        text(sl, 0.45, 1.25 + 2 * fh + 0.16, 7.0, 0.3, [[("🔍 Klik foto untuk memperbesar", {"size": 9, "color": GREY})]])
        # panel kanan
        X = 7.65; W = 5.2
        box(sl, X, 1.25, W, 5.72, fill=WHITE)
        badge(sl, X + 0.15, 1.38, f["status"], w=3.0)
        if f["perhatian"]:
            b = box(sl, X + 3.25, 1.38, 1.8, 0.34, fill=LIGHTBLUE, line=None, radius=0.5)
            text(sl, 0, 0, 0, 0, [[("⚑ Perhatian khusus", {"bold": True, "size": 9, "color": BLUE})]], align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=b)
        if f["lat"] is not None:
            koord = [(f"{f['lat']:.6f}° LU, {f['lon']:.6f}° BT  ", {"size": 12}), ("(Link Maps)", {"size": 12, "bold": True, "color": BLUE, "link": f["link"]})]
        else:
            koord = [("Belum ada koordinat GPS (perlu dicatat personil lapangan)", {"size": 12, "color": RGBColor(0xB4, 0x23, 0x18), "italic": True})]
        P = [[("Lokasi: ", {"bold": True, "size": 12}), (f"Desa {f['desa']}, Kec. {f['kec']} · {f['jenis']}", {"size": 12})],
             [("Koordinat: ", {"bold": True, "size": 12})] + koord,
             [("Kondisi eksisting", {"bold": True, "size": 14, "color": BLUE, "space": 10})],
             [(last.get("kondisi", "-"), {"size": 13})],
             [(f"Rusak: {last.get('rusak','-')}  ·  Pembersihan/perbaikan: {last.get('penanganan_lap','-')}", {"size": 11, "color": GREY})]]
        if f["status"] == "Tidak Perlu":
            P += [[("Tindakan penanganan", {"bold": True, "size": 14, "color": BLUE, "space": 10})], [("Tidak perlu tindakan penanganan (tidak rusak / sudah dibersihkan-diperbaiki / ditangani pihak lain).", {"size": 13})]]
        else:
            lab = "Usulan tindakan (menunggu keputusan PPK)" if f["status"] == "Menunggu Keputusan" else "Tindakan penanganan"
            P += [[(lab, {"bold": True, "size": 14, "color": BLUE, "space": 10})], [(last.get("usulan", "-"), {"size": 13})]]
        if last.get("kendala"): P += [[("Kendala: ", {"bold": True, "size": 12}), (last["kendala"], {"size": 12})]]
        if last.get("catatan"): P += [[("Catatan khusus: ", {"bold": True, "size": 12, "color": BLUE}), (last["catatan"], {"size": 12})]]
        kp = f.get("keputusan")
        if kp: P += [[("Keputusan PPK: ", {"bold": True, "size": 12}), (f"{kp['keputusan']} ({tgl(kp['tanggal'])})" + (f", progres {kp['progres']}%" if kp.get("progres") else "") + (f". {kp['catatan']}" if kp.get("catatan") else ""), {"size": 11})]]
        if len(f["updates"]) > 1:
            P += [[("Riwayat update: ", {"bold": True, "size": 11, "color": GREY}), (" → ".join(tgl(u["tanggal"]) for u in f["updates"]), {"size": 11, "color": GREY})]]
        tb = text(sl, X + 0.12, 1.82, W - 0.24, 5.1, P)
        tb.text_frame.auto_size = None
        fade(sl)

    # ---------- FILTER STATUS (tersembunyi) ----------
    for key, title, grp in [("kep", "Perlu keputusan PPK", G_KEP), ("pan", "Pantau penanganan", G_PAN), ("ok", "Tidak perlu penanganan / selesai", G_OK)]:
        sl = S[("flt", key)]; frame(dk, sl, None, title, f"{len(grp)} fasum · klik kartu untuk detail", home)
        for j, f in enumerate(grp):
            c_, r_ = j % 2, j // 2
            x = 0.45 + c_ * 6.25; y = 1.25 + r_ * 1.12
            bg, fg, lab = ST[f["status"]]
            c = box(sl, x, y, 6.1, 1.0, fill=WHITE, line=LINE, radius=0.1)
            picture(sl, PH + f["foto"][0]["file"], x + 0.08, y + 0.08, fit=(1.25, 0.84)) if f["foto"] else None
            last = f["updates"][-1] if f["updates"] else {}
            info = last.get("usulan") if key == "kep" else (last.get("kondisi") if key == "pan" else last.get("kondisi"))
            t = text(sl, x + 1.4, y + 0.05, 4.65, 0.92, [[(("⚑ " if f["perhatian"] else "") + f["nama"], {"bold": True, "size": 11}), (f"  Desa {f['desa']}, Kec. {f['kec']}", {"size": 9, "color": GREY})],
                                                       [(("Usulan: " if key == "kep" else "") + (info or "-")[:150], {"size": 9})]])
            link_slide(c, S[("fas", f["id"])]); link_slide(t, S[("fas", f["id"])])
        if not grp: text(sl, 0.45, 2, 12, 0.5, "Tidak ada fasum pada kategori ini.")

    # ---------- ZOOM FOTO (tersembunyi) ----------
    for f in FS:
        for i, p in enumerate(f["foto"]):
            sl = S[("zoom", f["id"], i)]
            box(sl, 0, 0, 13.333, 7.5, fill=RGBColor(0x11, 0x18, 0x27), line=None, shape=MSO_SHAPE.RECTANGLE)
            r = p["w"] / p["h"]; mh, mw = 6.6, 12.4
            w, h = (mw, mw / r) if mw / r <= mh else (mh * r, mh)
            pic = sl.shapes.add_picture(PH + p["file"], Inches((13.333 - w) / 2), Inches(0.3), Inches(w), Inches(h))
            link_back(pic)
            text(sl, 0.45, 7.0, 9, 0.35, [[(f"{f['nama']}, Desa {f['desa']} · foto {i+1}/{len(f['foto'])} · klik foto untuk kembali", {"size": 11, "color": WHITE})]])
            button(sl, 11.3, 6.95, 1.6, 0.42, "↩ Kembali", back=True, fill=YEL, fg=NAVY, size=11, line=None)
            sl.background.fill.fore_color.rgb = RGBColor(0x11, 0x18, 0x27)

    # ---------- PENUTUP ----------
    sl = S["end"]
    box(sl, 0, 0, 0.35, 7.5, fill=YEL, line=None, shape=MSO_SHAPE.RECTANGLE)
    text(sl, 0.95, 2.6, 11, 1.2, [[("Terima kasih", {"bold": True, "size": 40})], [("Direktorat Jenderal Prasarana Strategis · Kementerian Pekerjaan Umum", {"size": 14, "color": GREY})]])
    button(sl, 0.95, 4.4, 2.6, 0.55, "⌂ Kembali ke Beranda", home, fill=NAVY, fg=WHITE, size=12, line=None)
    sl.shapes.add_picture(IMG + "29_s01_34eb80b58c.png", Inches(11.6), Inches(0.6), Inches(1.0), Inches(1.0))
    dk.p.save(out)
    return len(order), len(hidden)

if __name__ == "__main__":
    D = json.load(open(sys.argv[1]))
    print(build(D, sys.argv[2]))
