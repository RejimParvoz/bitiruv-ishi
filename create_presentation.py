#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Bitiruv malakaviy ishi uchun professional PPTX taqdimot yaratish.
python-pptx kutubxonasisiz, sof XML yordamida.
"""
import zipfile
import os

# ═══════════════════════════════════════════════
# PPTX XML shablonlari
# ═══════════════════════════════════════════════

CONTENT_TYPES = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
<Override PartName="/ppt/slideLayouts/slideLayout2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
{slide_overrides}
</Types>'''


RELS_ROOT = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>'''

PRESENTATION_XML = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
<p:sldIdLst>
{slide_ids}
</p:sldIdLst>
<p:sldSz cx="12192000" cy="6858000"/>
<p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>'''

PRESENTATION_RELS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
<Relationship Id="rId100" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>
{slide_rels}
</Relationships>'''


SLIDE_MASTER = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
<p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
<p:sldLayoutIdLst>
<p:sldLayoutId id="2147483649" r:id="rId1"/>
<p:sldLayoutId id="2147483650" r:id="rId2"/>
</p:sldLayoutIdLst>
</p:sldMaster>'''

SLIDE_MASTER_RELS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout2.xml"/>
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>'''


SLIDE_LAYOUT1 = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="title">
<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
</p:sldLayout>'''

SLIDE_LAYOUT2 = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="obj">
<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
</p:sldLayout>'''

LAYOUT_RELS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>'''


THEME_XML = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Professional">
<a:themeElements>
<a:clrScheme name="Custom">
<a:dk1><a:srgbClr val="1B2A4A"/></a:dk1>
<a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
<a:dk2><a:srgbClr val="2C3E50"/></a:dk2>
<a:lt2><a:srgbClr val="F8F9FA"/></a:lt2>
<a:accent1><a:srgbClr val="1A73E8"/></a:accent1>
<a:accent2><a:srgbClr val="34A853"/></a:accent2>
<a:accent3><a:srgbClr val="FBBC04"/></a:accent3>
<a:accent4><a:srgbClr val="EA4335"/></a:accent4>
<a:accent5><a:srgbClr val="5F6368"/></a:accent5>
<a:accent6><a:srgbClr val="9AA0A6"/></a:accent6>
<a:hlink><a:srgbClr val="1A73E8"/></a:hlink>
<a:folHlink><a:srgbClr val="5F6368"/></a:folHlink>
</a:clrScheme>
<a:fontScheme name="Custom">
<a:majorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
<a:minorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
</a:fontScheme>
<a:fmtScheme name="Custom">
<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
<a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
</a:fmtScheme>
</a:themeElements>
</a:theme>'''


SLIDE_RELS_TMPL = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout2.xml"/>
</Relationships>'''

# ═══════════════════════════════════════════════
# SLAYD GENERATSIYA FUNKSIYALARI
# ═══════════════════════════════════════════════

def esc(text):
    """XML escape"""
    return text.replace('&','&amp;').replace('<','&lt;').replace('>','&gt;').replace('"','&quot;')

def make_textbox(sp_id, name, x, y, cx, cy, paragraphs, font_size=1800, bold=False, color="1B2A4A", align="l"):
    """Matnli textbox yaratish"""
    paras_xml = ""
    for p_text, p_size, p_bold, p_color, p_align in paragraphs:
        b_tag = "<a:b/>" if p_bold else ""
        paras_xml += f'''<a:p><a:pPr algn="{p_align}"/><a:r><a:rPr lang="uz-UZ" sz="{p_size}" dirty="0">{b_tag}<a:solidFill><a:srgbClr val="{p_color}"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>{esc(p_text)}</a:t></a:r></a:p>'''
    
    return f'''<p:sp><p:nvSpPr><p:cNvPr id="{sp_id}" name="{name}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
<p:txBody><a:bodyPr wrap="square" rtlCol="0"/><a:lstStyle/>{paras_xml}</p:txBody></p:sp>'''


def make_rect(sp_id, name, x, y, cx, cy, fill_color):
    """Rangli to'rtburchak"""
    return f'''<p:sp><p:nvSpPr><p:cNvPr id="{sp_id}" name="{name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="{fill_color}"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr></p:sp>'''

def make_slide(shapes_xml):
    """Slayd XML"""
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>
{shapes_xml}
</p:spTree></p:cSld></p:sld>'''

def title_slide(title, subtitle, slide_num=""):
    """Titul slayd (gradient fon bilan)"""
    shapes = make_rect(2, "bg", 0, 0, 12192000, 6858000, "1B2A4A")
    # Dekorativ chiziq
    shapes += make_rect(3, "accent", 500000, 3200000, 4500000, 60000, "1A73E8")
    # Sarlavha
    shapes += make_textbox(4, "title", 500000, 1500000, 11000000, 1500000,
        [(title, 3600, True, "FFFFFF", "l")])
    # Subtitle
    shapes += make_textbox(5, "subtitle", 500000, 3400000, 11000000, 2500000,
        [(subtitle, 2000, False, "B0BEC5", "l")])
    # Slide number
    if slide_num:
        shapes += make_textbox(6, "num", 11400000, 6400000, 600000, 350000,
            [(slide_num, 1200, False, "5F6368", "r")])
    return make_slide(shapes)


def content_slide(title, bullets, slide_num, accent_color="1A73E8"):
    """Kontent slayd (sarlavha + bullet points)"""
    # Ustki panel
    shapes = make_rect(2, "header_bg", 0, 0, 12192000, 900000, accent_color)
    # Sarlavha
    shapes += make_textbox(3, "title", 500000, 150000, 11000000, 700000,
        [(title, 2400, True, "FFFFFF", "l")])
    # Pastki dekor chiziq
    shapes += make_rect(4, "line", 500000, 1050000, 11000000, 30000, accent_color)
    # Bullet points
    paras = []
    for b in bullets:
        if b.startswith("**"):
            # Bold text
            clean = b.replace("**", "")
            paras.append((clean, 1800, True, "1B2A4A", "l"))
        elif b.startswith("  "):
            # Sub-bullet
            paras.append(("    " + b.strip(), 1600, False, "5F6368", "l"))
        else:
            paras.append(("\u2022 " + b, 1700, False, "2C3E50", "l"))
    shapes += make_textbox(5, "content", 500000, 1200000, 11000000, 5200000, paras)
    # Slide number
    shapes += make_textbox(6, "num", 11400000, 6400000, 600000, 350000,
        [(slide_num, 1200, False, "9AA0A6", "r")])
    return make_slide(shapes)

def two_column_slide(title, left_items, right_items, slide_num, accent_color="1A73E8"):
    """Ikki ustunli slayd"""
    shapes = make_rect(2, "header_bg", 0, 0, 12192000, 900000, accent_color)
    shapes += make_textbox(3, "title", 500000, 150000, 11000000, 700000,
        [(title, 2400, True, "FFFFFF", "l")])
    shapes += make_rect(4, "line", 500000, 1050000, 11000000, 30000, accent_color)
    # Chap ustun
    left_paras = [(item, 1500, False, "2C3E50", "l") for item in left_items]
    shapes += make_textbox(5, "left", 500000, 1200000, 5200000, 5200000, left_paras)
    # O'ng ustun
    right_paras = [(item, 1500, False, "2C3E50", "l") for item in right_items]
    shapes += make_textbox(6, "right", 6200000, 1200000, 5500000, 5200000, right_paras)
    # Slide number
    shapes += make_textbox(7, "num", 11400000, 6400000, 600000, 350000,
        [(slide_num, 1200, False, "9AA0A6", "r")])
    return make_slide(shapes)


def conclusion_slide(title, items, slide_num):
    """Xulosa/yakuniy slayd"""
    shapes = make_rect(2, "bg", 0, 0, 12192000, 6858000, "1B2A4A")
    shapes += make_rect(3, "accent", 500000, 900000, 100000, 5000000, "1A73E8")
    shapes += make_textbox(4, "title", 700000, 300000, 11000000, 700000,
        [(title, 2800, True, "FFFFFF", "l")])
    paras = []
    for item in items:
        if item.startswith("**"):
            paras.append((item.replace("**",""), 1800, True, "FFFFFF", "l"))
        else:
            paras.append(("\u2022 " + item, 1600, False, "B0BEC5", "l"))
    shapes += make_textbox(5, "content", 800000, 1100000, 10800000, 5300000, paras)
    shapes += make_textbox(6, "num", 11400000, 6400000, 600000, 350000,
        [(slide_num, 1200, False, "5F6368", "r")])
    return make_slide(shapes)

# ═══════════════════════════════════════════════
# 15 TA SLAYD KONTENTI
# ═══════════════════════════════════════════════
slides = []

# SLAYD 1 - TITUL
slides.append(title_slide(
    "RAQAMLI TO'LOV TIZIMLARI VA ULARNING\nIQTISODIYOTGA TA'SIRI",
    "Bitiruv malakaviy ishi\n\nBajaruvchi: Avazbek\nIlmiy rahbar: Bayramgul\n\nToshkent - 2025"
))


# SLAYD 2 - DOLZARBLIK
slides.append(content_slide(
    "MAVZUNING DOLZARBLIGI",
    [
        "Jahon iqtisodiyotida raqamlashtirish jarayonlarining jadallashuvi",
        "Naqd puldan foydalanish hajmini qisqartirish zarurati",
        "O'zbekistonda mobil banking, QR-to'lovlar keng tarqalmoqda",
        "Bank xizmatlarini ommalashtirish va moliyaviy savodxonlikni oshirish",
        "Yashirin iqtisodiyot ulushini kamaytirish dolzarb masala",
        "Raqamli to'lov tizimlari - iqtisodiy shaffoflik kaliti",
        "**O'zbekistonda naqd pulsiz to'lovlar yildan-yilga o'sib bormoqda**",
    ],
    "2", "1A73E8"
))

# SLAYD 3 - MAQSAD VA VAZIFALAR
slides.append(two_column_slide(
    "ISH MAQSADI VA VAZIFALARI",
    [
        "\u25B6 MAQSAD:",
        "",
        "Raqamli to'lov tizimlarining",
        "iqtisodiyotga ta'sirini nazariy",
        "va amaliy jihatdan o'rganish,",
        "taklif va tavsiyalar ishlab chiqish",
        "",
        "\u25B6 OBYEKT:",
        "Raqamli to'lov tizimlari orqali",
        "amalga oshiriladigan iqtisodiy",
        "va moliyaviy munosabatlar",
    ],
    [
        "\u25B6 VAZIFALAR:",
        "",
        "1. Nazariy asoslarni o'rganish",
        "2. Pul muomalasiga ta'sirni aniqlash",
        "3. Bank tizimiga ta'sirni tahlil qilish",
        "4. O'zbekistondagi holatni baholash",
        "5. Taklif va tavsiyalar ishlab chiqish",
        "",
        "\u25B6 PREDMET:",
        "Raqamli to'lovlarning iqtisodiy",
        "ta'sir mexanizmlari va samaradorligi",
    ],
    "3", "34A853"
))


# SLAYD 4 - 1-BOB: Raqamli to'lov tizimlari tushunchasi
slides.append(content_slide(
    "1-BOB: RAQAMLI TO'LOV TIZIMLARI TUSHUNCHASI",
    [
        "**Raqamli to'lov tizimi - bu:**",
        "  Elektron vositalar orqali pul mablag'larini o'tkazish mexanizmi",
        "",
        "**Asosiy turlari:**",
        "  Bank kartalari (Uzcard, HUMO, Visa, Mastercard)",
        "  Mobil banking ilovalari (Click, Payme, Uzum)",
        "  Internet-banking tizimlari",
        "  QR-kod orqali to'lovlar",
        "  P2P pul o'tkazmalari",
        "  Elektron hamyonlar",
        "",
        "**Iqtisodiy mazmuni:**",
        "  Pul aylanishini tezlashtirish, xizmatlarni soddalashtirish",
    ],
    "4", "1A73E8"
))

# SLAYD 5 - 1-BOB: Rivojlanish bosqichlari
slides.append(two_column_slide(
    "1-BOB: RIVOJLANISH BOSQICHLARI",
    [
        "\u2460 NAQD PUL DAVRI",
        "  Jismoniy pul, chek, veksel",
        "",
        "\u2461 BANK KARTALARI",
        "  Plastik kartalar, ATM, POS",
        "  terminallar tarmog'i",
        "",
        "\u2462 INTERNET-BANKING",
        "  Onlayn operatsiyalar,",
        "  masofaviy xizmatlar",
    ],
    [
        "\u2463 MOBIL TO'LOVLAR",
        "  Smartfon ilovalari, NFC,",
        "  QR-kod tizimlari",
        "",
        "\u2464 ZAMONAVIY TIZIMLAR",
        "  Sun'iy intellekt, blokcheyn,",
        "  biometrik autentifikatsiya,",
        "  real-time to'lovlar",
        "",
        "  O'zbekistonda: HUMO, Uzcard,",
        "  Click, Payme, Uzum Bank",
    ],
    "5", "5F6368"
))


# SLAYD 6 - 1-BOB: Raqamli iqtisodiyot tarkibi
slides.append(content_slide(
    "1-BOB: RAQAMLI IQTISODIYOTNING TARKIBIY QISMLARI",
    [
        "**Raqamli infratuzilma** - Internet, serverlar, bulutli texnologiyalar",
        "**Raqamli platformalar** - E-savdo, ish izlash, ta'lim platformalari",
        "**Ma'lumotlar iqtisodiyoti** - Big Data, AI, tahliliy dasturlar",
        "**Elektron tijorat** - Onlayn savdo, raqamli marketing",
        "**Raqamli moliya** - Mobil banking, elektron hamyonlar, FinTech",
        "**Raqamli ta'lim** - Onlayn kurslar, masofaviy o'qitish",
        "",
        "**Muhim xususiyat:**",
        "  Ma'lumot - asosiy iqtisodiy resurs",
        "  Har bir tarkibiy qism yangi kasblar yaratadi",
    ],
    "6", "34A853"
))

# SLAYD 7 - 2-BOB: Pul muomalasiga ta'sir
slides.append(two_column_slide(
    "2-BOB: PUL MUOMALASI VA NAQD PULSIZ HISOB-KITOBLAR",
    [
        "\u25B6 NAQD PULSIZ IQTISODIYOT:",
        "",
        "\u2022 Pul aylanish tezligi oshadi",
        "\u2022 Savdo operatsiyalari tezlashadi",
        "\u2022 Moliyaviy resurslar samarali",
        "  ishlatiladi",
        "",
        "\u25B6 SOLIQ NAZORATI:",
        "",
        "\u2022 Elektron monitoring tizimlari",
        "\u2022 Soliq tushumlari ortadi",
        "\u2022 Yashirin iqtisodiyot qisqaradi",
    ],
    [
        "\u25B6 BANK TIZIMI:",
        "",
        "\u2022 Mobil banking kengaymoqda",
        "\u2022 Internet banking xizmatlari",
        "\u2022 Masofaviy moliyaviy xizmatlar",
        "",
        "\u25B6 NATIJALAR:",
        "",
        "\u2022 Naqd pul xarajatlari kamayadi",
        "\u2022 Iqtisodiy shaffoflik kuchayadi",
        "\u2022 Bank xizmatlari sifati oshadi",
        "\u2022 Moliyaviy intizom mustahkamlanadi",
    ],
    "7", "1A73E8"
))


# SLAYD 8 - 2-BOB: Bank tizimi va tadbirkorlik
slides.append(content_slide(
    "2-BOB: BANK TIZIMI VA TADBIRKORLIK FAOLIYATIGA TA'SIR",
    [
        "**Bank tizimiga ta'sir:**",
        "  Mobil banking - masofaviy xizmatlar sifatini oshiradi",
        "  Internet banking - operatsiyalar tezlashadi",
        "  FinTech kompaniyalari - raqobat muhitini kuchaytiradi",
        "",
        "**Tadbirkorlik faoliyatiga ta'sir:**",
        "  Onlayn to'lov tizimlari - biznes xarajatlarni kamaytiradi",
        "  Elektron tijorat - savdo geografiyasini kengaytiradi",
        "  Raqamli platformalar - kichik biznes uchun imkoniyat",
        "",
        "**Moliyaviy nazorat:**",
        "  Elektron monitoring - iqtisodiy shaffoflik oshadi",
        "  Avtomatlashtirilgan tizimlar - nazorat samaradorligi",
    ],
    "8", "EA4335"
))

# SLAYD 9 - 2-BOB: Aholi moliyaviy faolligi
slides.append(content_slide(
    "2-BOB: AHOLI MOLIYAVIY FAOLLIGI VA ISTE'MOL MADANIYATI",
    [
        "**O'zbekistonda raqamli to'lovlar o'sishi:**",
        "  HUMO va Uzcard tizimlari keng tarqalmoqda",
        "  QR-to'lovlar savdo va xizmat sohalarida faol",
        "  Mobil banking foydalanuvchilari soni ortib bormoqda",
        "",
        "**Aholining moliyaviy xulq-atvori o'zgarmoqda:**",
        "  Onlayn xaridlar va to'lovlar odatiy holga aylandi",
        "  Masofaviy moliyaviy xizmatlar keng ommalashdi",
        "  Kundalik to'lovlarda naqd puldan voz kechish kuzatilmoqda",
        "",
        "**Mavjud muammolar:**",
        "  Ayrim hududlarda internet sifati past",
        "  Raqamli savodxonlik darajasi bir xil emas",
        "  Kiberxavfsizlik masalalari dolzarb",
    ],
    "9", "5F6368"
))


# SLAYD 10 - 3-BOB: Xalqaro tajriba
slides.append(two_column_slide(
    "3-BOB: XALQARO TAJRIBA VA O'ZBEKISTON",
    [
        "\u25B6 AQSh:",
        "  PayPal, Apple Pay, Google Pay",
        "  Elektron tijoratni rivojlantirdi",
        "",
        "\u25B6 XITOY:",
        "  Alipay, WeChat Pay",
        "  Naqd pulsiz iqtisodiyot shakllandi",
        "  Kundalik hayotda keng qo'llaniladi",
        "",
        "\u25B6 JANUBIY KOREYA:",
        "  Soliq nazorati kuchaydi",
        "  Yashirin iqtisodiyot qisqardi",
    ],
    [
        "\u25B6 SINGAPUR:",
        "  Davlat-xususiy sektor hamkorligi",
        "  Zamonaviy infratuzilma",
        "",
        "\u25B6 SKANDINAVIYA:",
        "  Shvetsiya, Norvegiya - naqd pulsiz",
        "  Korrupsiya kamaydi",
        "",
        "\u25B6 O'ZBEKISTON:",
        "  HUMO, Uzcard, Click, Payme",
        "  QR-to'lovlar rivojlanmoqda",
        "  \"Raqamli O'zbekiston-2030\"",
        "  strategiyasi amalga oshirilmoqda",
    ],
    "10", "34A853"
))

# SLAYD 11 - 3-BOB: Infratuzilmani takomillashtirish
slides.append(content_slide(
    "3-BOB: INFRATUZILMANI TAKOMILLASHTIRISH YO'NALISHLARI",
    [
        "**Internet infratuzilmasini modernizatsiyalash**",
        "  Chekka hududlarda internet sifatini yaxshilash",
        "",
        "**Mobil banking xizmatlarini kengaytirish**",
        "  Hududlar bo'yicha qamrovni oshirish",
        "",
        "**Bulutli texnologiyalar** - bank samaradorligini oshirish",
        "**Sun'iy intellekt** - individual xizmatlar va monitoring",
        "**Biometrik autentifikatsiya** - xavfsizlik va qulaylik",
        "",
        "**Xalqaro integratsiya:**",
        "  Visa, Mastercard, UnionPay bilan hamkorlik",
        "  Xalqaro standartlarga mos infratuzilma",
        "",
        "**5G texnologiyalari** - kelgusi bosqich uchun asos",
    ],
    "11", "1A73E8"
))


# SLAYD 12 - 3-BOB: Xavfsizlik va yashirin iqtisodiyot
slides.append(two_column_slide(
    "3-BOB: XAVFSIZLIK VA IQTISODIY SHAFFOFLIK",
    [
        "\u25B6 KIBERXAVFSIZLIK:",
        "",
        "\u2022 Ma'lumotlarni shifrlash",
        "\u2022 Biometrik autentifikatsiya",
        "\u2022 Ikki bosqichli himoya",
        "\u2022 AI-asosli monitoring",
        "\u2022 Fishing va zararli dasturlarga",
        "  qarshi kurash",
        "",
        "\u25B6 FOYDALANUVCHI HUQUQLARI:",
        "",
        "\u2022 Ma'lumotlarni himoya qilish",
        "\u2022 Shikoyatlarni tezkor ko'rib chiqish",
    ],
    [
        "\u25B6 YASHIRIN IQTISODIYOTNI",
        "  QISQARTIRISH:",
        "",
        "\u2022 Elektron operatsiyalar qayd etiladi",
        "\u2022 Soliq bazasi kengayadi",
        "\u2022 Noqonuniy pul aylanishi kamayadi",
        "\u2022 Elektron chek tizimlari",
        "\u2022 QR-to'lov - savdo shaffofligi",
        "",
        "\u25B6 NATIJA:",
        "",
        "\u2022 Budjet tushumlari ortadi",
        "\u2022 Sog'lom raqobat muhiti",
        "\u2022 Davlat nazorati kuchayadi",
    ],
    "12", "EA4335"
))

# SLAYD 13 - XULOSA
slides.append(conclusion_slide(
    "XULOSA",
    [
        "Raqamli to'lov tizimlari iqtisodiy munosabatlarni tubdan o'zgartirmoqda",
        "",
        "Mobil banking, QR-to'lovlar, elektron hamyonlar keng ommalashmoqda",
        "",
        "Elektron to'lovlar iqtisodiy shaffoflikni kuchaytirib,",
        "yashirin iqtisodiyot hajmini qisqartirishga xizmat qilmoqda",
        "",
        "O'zbekistonda raqamlashtirish siyosati muvaffaqiyatli amalga oshirilmoqda",
        "(HUMO, Uzcard, Click, Payme)",
        "",
        "Xalqaro tajriba (AQSh, Xitoy, Singapur, J.Koreya) O'zbekiston uchun",
        "muhim yo'nalishlarni ko'rsatmoqda",
        "",
        "Raqamli infratuzilmani rivojlantirish - iqtisodiy taraqqiyot kaliti",
    ],
    "13"
))


# SLAYD 14 - TAKLIFLAR
slides.append(content_slide(
    "AMALIY TAKLIFLAR",
    [
        "**1.** Raqamli to'lov infratuzilmasini barcha hududlarda kengaytirish",
        "",
        "**2.** FinTech kompaniyalar faoliyatini qo'llab-quvvatlash",
        "",
        "**3.** Elektron tijorat va mobil banking xizmatlarini rivojlantirish",
        "",
        "**4.** Kiberxavfsizlik va ma'lumotlarni himoya qilish kuchaytirish",
        "",
        "**5.** Aholining raqamli va moliyaviy savodxonligini oshirish",
        "",
        "**6.** Elektron davlat xizmatlarini kengaytirish va",
        "  iqtisodiy monitoring tizimlarini takomillashtirish",
    ],
    "14", "34A853"
))

# SLAYD 15 - E'TIBORINGIZ UCHUN RAHMAT
slides.append(title_slide(
    "E'TIBORINGIZ UCHUN\nRAHMAT!",
    "Savollaringizga javob berishga tayyorman\n\nBajaruvchi: Avazbek\nIlmiy rahbar: Bayramgul\n\n2025-yil"
))


# ═══════════════════════════════════════════════
# PPTX FAYLNI YOZISH
# ═══════════════════════════════════════════════
OUTPUT = '/projects/sandbox/bitiruv-ishi/Taqdimot_Raqamli_Tolov_Tizimlari.pptx'

# Slide IDs va relationships
slide_ids_xml = ""
slide_rels_xml = ""
slide_overrides_xml = ""

for i in range(len(slides)):
    sid = 256 + i
    rid = f"rId{10 + i}"
    slide_ids_xml += f'<p:sldId id="{sid}" r:id="{rid}"/>\n'
    slide_rels_xml += f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{i+1}.xml"/>\n'
    slide_overrides_xml += f'<Override PartName="/ppt/slides/slide{i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>\n'

# PPTX yaratish
with zipfile.ZipFile(OUTPUT, 'w', zipfile.ZIP_DEFLATED) as zf:
    # [Content_Types].xml
    zf.writestr('[Content_Types].xml', 
        CONTENT_TYPES.format(slide_overrides=slide_overrides_xml))
    
    # _rels/.rels
    zf.writestr('_rels/.rels', RELS_ROOT)
    
    # ppt/presentation.xml
    zf.writestr('ppt/presentation.xml',
        PRESENTATION_XML.format(slide_ids=slide_ids_xml))
    
    # ppt/_rels/presentation.xml.rels
    zf.writestr('ppt/_rels/presentation.xml.rels',
        PRESENTATION_RELS.format(slide_rels=slide_rels_xml))
    
    # ppt/slideMasters/slideMaster1.xml
    zf.writestr('ppt/slideMasters/slideMaster1.xml', SLIDE_MASTER)
    zf.writestr('ppt/slideMasters/_rels/slideMaster1.xml.rels', SLIDE_MASTER_RELS)
    
    # ppt/slideLayouts
    zf.writestr('ppt/slideLayouts/slideLayout1.xml', SLIDE_LAYOUT1)
    zf.writestr('ppt/slideLayouts/slideLayout2.xml', SLIDE_LAYOUT2)
    zf.writestr('ppt/slideLayouts/_rels/slideLayout1.xml.rels', LAYOUT_RELS)
    zf.writestr('ppt/slideLayouts/_rels/slideLayout2.xml.rels', LAYOUT_RELS)
    
    # ppt/theme/theme1.xml
    zf.writestr('ppt/theme/theme1.xml', THEME_XML)
    
    # Slides
    for i, slide_xml in enumerate(slides):
        zf.writestr(f'ppt/slides/slide{i+1}.xml', slide_xml)
        zf.writestr(f'ppt/slides/_rels/slide{i+1}.xml.rels', SLIDE_RELS_TMPL)

print(f"Taqdimot yaratildi: {OUTPUT}")
print(f"Jami slaydlar: {len(slides)} ta")
print(f"Fayl hajmi: {os.path.getsize(OUTPUT)} bayt")
