#!/usr/bin/env python3
"""
ALFA MIKROMOLIYA MCH — Iyun 2026 Marketing Strategiyasi
Professional PPTX generator using only Python stdlib (zipfile + xml)
PPTX = ZIP container of XML files (OOXML standard)
"""
import zipfile
import os

OUT = "/projects/sandbox/marketing-uchun/Alfa_Mikromoliya_Marketing_Strategiyasi_Iyun2026.pptx"

# ── colour palette ────────────────────────────────────────────
RED    = "C00000"
DARK   = "1A1A2E"
GOLD   = "FFD700"
WHITE  = "FFFFFF"
LIGHT  = "F5F5F5"
ACCENT = "E84040"
DARK2  = "12122A"
GREEN2 = "0A2A0A"
BLUE2  = "0A1535"

# ── helpers ───────────────────────────────────────────────────

def emu(inches): return int(inches * 914400)

def color_xml(hex_): return f'<a:solidFill><a:srgbClr val="{hex_}"/></a:solidFill>'

def bg_xml(hex_):
    return (
        '<p:bg><p:bgPr>'
        f'<a:solidFill><a:srgbClr val="{hex_}"/></a:solidFill>'
        '<a:effectLst/>'
        '</p:bgPr></p:bg>'
    )

def rect_xml(x, y, w, h, fill, idx):
    return f'''<p:sp>
  <p:nvSpPr>
    <p:cNvPr id="{idx}" name="rect{idx}"/>
    <p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>
    <p:nvPr/>
  </p:nvSpPr>
  <p:spPr>
    <a:xfrm><a:off x="{emu(x)}" y="{emu(y)}"/><a:ext cx="{emu(w)}" cy="{emu(h)}"/></a:xfrm>
    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
    {color_xml(fill)}
    <a:ln><a:noFill/></a:ln>
  </p:spPr>
  <p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody>
</p:sp>'''

def txb_xml(x, y, w, h, text, size=18, bold=False, color=WHITE,
            align="l", italic=False, wrap=True, idx=900):
    b = "1" if bold else "0"
    it = "1" if italic else "0"
    algn = align  # l, ctr, r
    wrap_attr = 'wrap="square"' if wrap else 'wrap="none"'
    # Split text into lines
    lines = text.split("\n")
    paras = ""
    for line in lines:
        escaped = line.replace("&","&amp;").replace("<","&lt;").replace(">","&gt;").replace('"',"&quot;").replace("'","&apos;")
        paras += f'''<a:p>
    <a:pPr algn="{algn}"/>
    <a:r>
      <a:rPr lang="uz-UZ" altLang="en-US" sz="{int(size*100)}" b="{b}" i="{it}" dirty="0">
        {color_xml(color)}
      </a:rPr>
      <a:t>{escaped}</a:t>
    </a:r>
  </a:p>'''
    return f'''<p:sp>
  <p:nvSpPr>
    <p:cNvPr id="{idx}" name="txt{idx}"/>
    <p:cNvSpPr txBox="1"/>
    <p:nvPr/>
  </p:nvSpPr>
  <p:spPr>
    <a:xfrm><a:off x="{emu(x)}" y="{emu(y)}"/><a:ext cx="{emu(w)}" cy="{emu(h)}"/></a:xfrm>
    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
    <a:noFill/>
    <a:ln><a:noFill/></a:ln>
  </p:spPr>
  <p:txBody>
    <a:bodyPr {wrap_attr} lIns="45720" rIns="45720" tIns="45720" bIns="45720" anchor="t"/>
    <a:lstStyle/>
    {paras}
  </p:txBody>
</p:sp>'''


# Slide width / height in EMU  (13.33" x 7.5" = widescreen)
SW = emu(13.33)
SH = emu(7.5)

def slide_xml(shapes_body, bg_color=DARK):
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
       xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:cSld>
    {bg_xml(bg_color)}
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr>
        <a:xfrm><a:off x="0" y="0"/><a:ext cx="{SW}" cy="{SH}"/>
        <a:chOff x="0" y="0"/><a:chExt cx="{SW}" cy="{SH}"/></a:xfrm>
      </p:grpSpPr>
      {shapes_body}
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClr/></p:clrMapOvr>
</p:sld>'''

# ─────────────────────────────────────────────────────────────
# Build each slide content
# ─────────────────────────────────────────────────────────────
slides = []  # list of xml strings

def S(*args): return "\n".join(args)  # join shapes

# ═══════════════════════════════════════════
# SLIDE 1 — MUQOVA
# ═══════════════════════════════════════════
s = S(
    rect_xml(0,0,0.28,7.5,RED,2),
    rect_xml(0,5.6,13.33,1.9,RED,3),
    rect_xml(0.45,0.3,12,0.07,GOLD,4),
    txb_xml(0.55,0.5,11,1.1,"ALFA MIKROMOLIYA",50,True,WHITE,"l",idx=10),
    txb_xml(0.55,1.55,11,0.55,"MAS'ULIYATI CHEKLANGAN JAMIYATI",20,False,GOLD,"l",idx=11),
    txb_xml(0.55,2.25,11,0.7,"1 OYLIK SMM & MARKETING STRATEGIYASI",30,True,WHITE,"l",idx=12),
    txb_xml(0.55,3.05,11,0.55,"IYUN 2026  |  INSTAGRAM KONTENT PLANI",20,False,GOLD,"l",idx=13),
    txb_xml(0.55,3.75,11,0.5,'"Pulni oson oling — Biznesingizni boshqlang"',17,False,"CCCCCC","l",True,idx=14),
    txb_xml(0.55,5.85,7,0.45,"Toshmurodova Gozal  |  Marketing Direktori",13,False,WHITE,"l",idx=15),
    txb_xml(9.0,5.85,4,0.45,"Iyun 2026",13,True,GOLD,"r",idx=16),
)
slides.append(slide_xml(s))


# ═══════════════════════════════════════════
# SLIDE 2 — AUDIT
# ═══════════════════════════════════════════
s = S(
    rect_xml(0,0,13.33,1.05,RED,2),
    rect_xml(0,1.05,13.33,0.07,GOLD,3),
    txb_xml(0.4,0.18,12,0.7,"TASHKILOT AUDIT VA VAZIYAT TAHLILI",26,True,WHITE,"l",idx=10),
    rect_xml(0.3,1.25,5.8,5.95,"22223A",11),
    txb_xml(0.5,1.38,5.4,0.45,"ALFA MIKROMOLIYA MCH",15,True,GOLD,"l",idx=12),
    txb_xml(0.5,1.9,5.5,5.0,
        "Rasmiy litsenziyali mikromoliya tashkiloti\n"
        "O'zbekiston Markaziy banki nazoratida\n"
        "Yandiriladigan mahsulotlar:\n"
        "  * Iste'mol kreditlari\n"
        "  * Biznes mikrokreditlar\n"
        "  * Qishloq xo'jaligi kreditlari\n"
        "Maqsad auditoriya:\n"
        "  * Kichik va o'rta tadbirkorlar\n"
        "  * Uy xo'jaligi aholisi\n"
        "  * Qishloq aholisi",
        12,False,WHITE,"l",idx=13),
    rect_xml(6.5,1.25,6.5,5.95,"3A1010",14),
    txb_xml(6.7,1.38,6.1,0.45,"HOZIRGI HOLAT (MUAMMO)",15,True,"FF8080","l",idx=15),
    txb_xml(6.7,1.9,6.1,5.0,
        "Instagram: @alfa.mikromoliyaa\n"
        "  -> Deyarli kontent yo'q\n"
        "  -> 0 ta professional post\n"
        "  -> Brendlash yo'q\n"
        "\n"
        "Raqamli marketing = 0\n"
        "Auditoriya = 0 (yangi boshlanmoqchi)\n"
        "Raqobatchilar soni: 132+ MFO\n"
        "\n"
        "IMKONIYAT:\n"
        "  O'zbekistonda internet penetratsiya\n"
        "  = 94.2% — Moliyaviy xizmatlar\n"
        "  eng tez o'sayotgan digital sektor!",
        12,False,WHITE,"l",idx=16),
)
slides.append(slide_xml(s))


# ═══════════════════════════════════════════
# SLIDE 3 — BOZOR RAQAMLARI
# ═══════════════════════════════════════════
stats = [
    ("$2.62 mlrd","O'zbekistonda MFO\nbozori hajmi (2025)"),
    ("132+ MFO","Faol mikromoliya\ntashkilotlari"),
    ("94.2%","Internet\npenetratsiyasi"),
    ("96,000+","Instagram\ninfluencerlar"),
    ("3-5x","Reels static postdan\nko'p engagement"),
    ("39%","Moliyaviy kontent\nko'ruvchilar"),
]
cols6 = [(0.3,2.6),(4.5,2.6),(8.7,2.6),(0.3,5.1),(4.5,5.1),(8.7,5.1)]
shapes = [
    rect_xml(0,0,13.33,1.05,RED,2),
    rect_xml(0,1.05,13.33,0.07,GOLD,3),
    txb_xml(0.4,0.18,12,0.7,"BOZOR TAHLILI — RAQAMLAR GAPIRADI",26,True,WHITE,"l",idx=10),
]
for i,(stat,desc) in enumerate(stats):
    cx,cy = cols6[i]
    idx0 = 20+i*3
    shapes += [
        rect_xml(cx,cy,4.0,2.2,"22223A",idx0),
        rect_xml(cx,cy,4.0,0.1,RED,idx0+1),
        txb_xml(cx+0.1,cy+0.15,3.8,0.75,stat,28,True,GOLD,"ctr",idx=idx0+2),
        txb_xml(cx+0.1,cy+0.95,3.8,0.8,desc,12,False,WHITE,"ctr",idx=idx0+5),
    ]
slides.append(slide_xml(S(*shapes)))

# ═══════════════════════════════════════════
# SLIDE 4 — MAQSAD AUDITORIYA
# ═══════════════════════════════════════════
personas = [
    ("TADBIRKOR OTABEK","30-50 yosh","Kichik biznes egasi\nBiznes kengaytirmoqchi\nTez va oson kredit izlaydi\nInstagram faol foydalanuvchi"),
    ("FERMER MALIKA","25-45 yosh","Qishloq xo'jaligi\nMavsumiy moliyalash kerak\nWhatsapp & Telegram foydalanadi\nKredit shartlari muhim"),
    ("UY BEKASI ZULFIYA","22-40 yosh","Uy sharoitida biznes\nMikrokredit birinchi marta\nInstagram Stories ko'radi\nOilaviy qaror qabul qiluvchi"),
    ("HUNARMAND JASUR","20-35 yosh","Ustaxona ochmoqchi\nAsbob-uskuna sotib olish\nTez qaror qabul qiladi\nReels va video kontent sevadi"),
]
shapes = [
    rect_xml(0,0,13.33,1.05,RED,2),
    rect_xml(0,1.05,13.33,0.07,GOLD,3),
    txb_xml(0.4,0.18,12,0.7,"MAQSAD AUDITORIYA (TARGET AUDIENCE)",26,True,WHITE,"l",idx=10),
]
for i,(name,age,desc) in enumerate(personas):
    x = 0.3+i*3.26
    idx0 = 20+i*4
    shapes += [
        rect_xml(x,1.3,3.1,5.85,"1E1E35",idx0),
        rect_xml(x,1.3,3.1,0.1,RED,idx0+1),
        txb_xml(x+0.1,1.42,2.9,0.5,name,13,True,GOLD,"ctr",idx=idx0+2),
        txb_xml(x+0.1,1.95,2.9,0.38,age,11,False,"CCCCCC","ctr",idx=idx0+3),
        txb_xml(x+0.1,2.42,2.9,4.5,desc,12,False,WHITE,"l",idx=idx0+4),
    ]
slides.append(slide_xml(S(*shapes)))


# ═══════════════════════════════════════════
# SLIDE 5 — ASOSIY STRATEGIYA (4 USTUN)
# ═══════════════════════════════════════════
pillars = [
    ("1. ISHONCH QURISH\n(Trust Building)",
     "Litsenziya & rasmiy\nhujjatlar ko'rsatish\nXodimlar yuzlari\nOfis va jarayon\nMijoz muvaffaqiyat\nhikoylari"),
    ("2. TA'LIM KONTENT\n(Educational)",
     "Kredit olish\nqo'llanmasi\nFoiz hisoblash\nMFO va bank farqi\nMoliyaviy\nsavodxonlik"),
    ("3. SOTUV KONTENT\n(Sales Content)",
     "Mahsulot shartlari\nAriza berish\njarayoni\nPromo takliflar\nCTA: Hozir\nariza bering!"),
    ("4. VIRUSLI KONTENT\n(Viral / Reels)",
     "Challenge va\ntrend ovoz\nQiziqarli faktlar\nHikoyalar\nBefore/After kredit"),
]
shapes = [
    rect_xml(0,0,13.33,1.05,RED,2),
    rect_xml(0,1.05,13.33,0.07,GOLD,3),
    txb_xml(0.4,0.18,12,0.7,"ASOSIY MARKETING STRATEGIYASI",26,True,WHITE,"l",idx=10),
]
for i,(title,items) in enumerate(pillars):
    x = 0.3+i*3.26
    idx0 = 20+i*4
    shapes += [
        rect_xml(x,1.3,3.1,5.85,"1E1E35",idx0),
        rect_xml(x,1.3,3.1,0.1,GOLD,idx0+1),
        txb_xml(x+0.1,1.42,2.9,0.8,title,13,True,GOLD,"ctr",idx=idx0+2),
        txb_xml(x+0.1,2.35,2.9,4.6,items,12,False,WHITE,"l",idx=idx0+3),
    ]
slides.append(slide_xml(S(*shapes)))

# ═══════════════════════════════════════════
# SLIDE 6 — KONTENT MIX (turlari nisbati)
# ═══════════════════════════════════════════
ctypes = [
    ("REELS\n40%","Asosiy trafik generatori\nViral imkoniyat yuqori\nHafta 3-4 ta\nAlgoritm prioritet beradi",RED),
    ("KARUSEL POST\n25%","Ta'limiy infografika\nMahsulot tushuntirish\nHafta 2-3 ta\nSaves va shares yuqori","8B0000"),
    ("STORIES\n25%","Kunlik faoliyat\nSovol-javob, Poll\nHar kun 3-5 ta\n24 soat ko'rinadi","6B006B"),
    ("LIVE\n10%","Oyda 2-3 ta efir\nMutaxassis bilan suhbat\nMijoz savollari javob\nReal-time muloqot","005A8A"),
]
shapes = [
    rect_xml(0,0,13.33,1.05,RED,2),
    rect_xml(0,1.05,13.33,0.07,GOLD,3),
    txb_xml(0.4,0.18,12,0.7,"KONTENT TURLARI VA NISBATI (CONTENT MIX)",26,True,WHITE,"l",idx=10),
]
for i,(title,desc,clr) in enumerate(ctypes):
    x = 0.3+i*3.26
    idx0 = 20+i*4
    shapes += [
        rect_xml(x,1.3,3.1,5.85,"1E1E35",idx0),
        rect_xml(x,1.3,3.1,0.12,clr,idx0+1),
        txb_xml(x+0.1,1.45,2.9,0.9,title,20,True,GOLD,"ctr",idx=idx0+2),
        txb_xml(x+0.1,2.42,2.9,4.5,desc,12,False,WHITE,"l",idx=idx0+3),
    ]
slides.append(slide_xml(S(*shapes)))


# ═══════════════════════════════════════════
# SLIDE 7 — REALIZATSIYA BOSQICHLARI
# ═══════════════════════════════════════════
phases = [
    ("HAFTA 1\n1-7 IYUN\nASOS QURILADI",
     "Instagram profil to'liq\nBio, highlight, link\nBrendlash: logo, rang\nPinlangan post\n3 ta Reels boshlash\nHashtag strategiyasi\n5 influencer aniqlash",
     RED),
    ("HAFTA 2\n8-14 IYUN\nFAALLASTIRISH",
     "Ta'limiy karusel post\nKredit olish qo'llanma\n1-chi mijoz hikoyasi\nWhatsApp bot ulash\nStories: Poll, Quiz\n1 nano-influencer\nTargetli reklama boshlash",
     "A02020"),
    ("HAFTA 3\n15-21 IYUN\nKUCHAYTIRISH",
     "AKSIYA e'lon boshlash!\nPromo kontent faol\nLive efir: Mutaxassis\nUGC — mijoz videolari\nReklama byudjeti oshir\nCountdown Stories\n2-3 ta influencer",
     "004A7A"),
    ("HAFTA 4\n22-30 IYUN\nKONVERSIYA",
     "Oy natija tahlili\nOy oxirgi imkoniyat post\nMijoz muvaffaqiyat\nseriyasi\nKeyingi oy e'lonlari\nAriza oqimi kuchaytir\nRemartketing reklamalar",
     "1A6A1A"),
]
shapes = [
    rect_xml(0,0,13.33,1.05,RED,2),
    rect_xml(0,1.05,13.33,0.07,GOLD,3),
    txb_xml(0.4,0.18,12,0.7,"REALIZATSIYA BOSQICHLARI — IYUN 2026",26,True,WHITE,"l",idx=10),
]
for i,(title,items,clr) in enumerate(phases):
    x = 0.3+i*3.26
    idx0 = 20+i*4
    shapes += [
        rect_xml(x,1.3,3.1,5.85,"1A1A2E",idx0),
        rect_xml(x,1.3,3.1,0.12,clr,idx0+1),
        txb_xml(x+0.1,1.42,2.9,1.0,title,13,True,GOLD,"ctr",idx=idx0+2),
        txb_xml(x+0.1,2.52,2.9,4.5,items,11.5,False,WHITE,"l",idx=idx0+3),
    ]
slides.append(slide_xml(S(*shapes)))


# ═══════════════════════════════════════════
# SLIDE 8 — IYUN KONTENT KALENDARSI (hafta 1-2)
# ═══════════════════════════════════════════
def cal_slide(title_suffix, week_rows):
    """week_rows = list of 7 tuples: (day_num, content_text) for each day of week"""
    col_w = 1.88
    shapes = [
        rect_xml(0,0,13.33,1.05,RED,2),
        rect_xml(0,1.05,13.33,0.07,GOLD,3),
        txb_xml(0.4,0.18,12,0.7,f"IYUN 2026 KONTENT KALENDARSI — {title_suffix}",24,True,WHITE,"l",idx=10),
    ]
    days = ["DUSHANBA","SESHANBA","CHORSHANBA","PAYSHANBA","JUMA","SHANBA","YAKSHANBA"]
    for i,day in enumerate(days):
        shapes.append(rect_xml(0.07+i*col_w,1.25,col_w-0.05,0.45,"252540",20+i))
        shapes.append(txb_xml(0.07+i*col_w,1.28,col_w-0.05,0.4,day,10,True,GOLD,"ctr",idx=30+i))
    row_y = [1.77, 3.47, 5.17]
    for ri,week in enumerate(week_rows):
        bg = "1E1E35" if ri%2==0 else "1A1A2E"
        for ci,(day_n,cont) in enumerate(week):
            shapes.append(rect_xml(0.07+ci*col_w,row_y[ri],col_w-0.05,1.62,bg,100+ri*10+ci))
            shapes.append(txb_xml(0.1+ci*col_w,row_y[ri]+0.05,0.4,0.35,day_n,14,True,GOLD,"l",idx=200+ri*10+ci))
            shapes.append(txb_xml(0.07+ci*col_w,row_y[ri]+0.45,col_w-0.07,1.1,cont,9.5,False,WHITE,"ctr",idx=300+ri*10+ci))
    return S(*shapes)

week1 = [
    ("1","Reels:\nKim biz?\nTanishuv"),
    ("2","Post:\nXizmatlar\nro'yxati"),
    ("3","Stories:\nPoll: Kredit\nkerakmi?"),
    ("4","Reels:\nAriza 3\nqadam"),
    ("5","Karusel:\n5 sabab\nAlfa"),
    ("6","Stories:\nXodimlar\nbilan salom"),
    ("7","Reels:\nMijoz animatsiya\nhikoylari"),
]
week2 = [
    ("8","Karusel:\nKredit turlari\ntushuntirish"),
    ("9","Reels:\nFoiz hisoblash\nnechta?"),
    ("10","Stories:\nMijoz savol\nQ&A"),
    ("11","Post:\nRasmiy\nlitsenziya"),
    ("12","Reels:\nFermer\nhikoylari"),
    ("13","Stories:\nHafta recap\nyaxshi kontent"),
    ("14","Karusel:\nMFO vs Bank\nfarqi"),
]
week3 = [
    ("15","Reels:\nAKSIYA!\nIyun Bonusi"),
    ("16","Post:\nShartlar &\nfoiz stavka"),
    ("17","LIVE:\nMutaxassis\nbilan suhbat"),
    ("18","Reels:\nBefore/After\nkredit"),
    ("19","Karusel:\nMijoz\nhikoylari"),
    ("20","Stories:\nCountdown\n10 kun qoldi"),
    ("21","Reels:\nAriza qanday\nberish"),
]

slides.append(slide_xml(cal_slide("HAFTA 1-2-3 (1-21 IYUN)", [week1, week2, week3])))


# ═══════════════════════════════════════════
# SLIDE 9 — KONTENT KALENDARSI HAFTA 4 + JAMI
# ═══════════════════════════════════════════
col_w = 1.88
shapes9 = [
    rect_xml(0,0,13.33,1.05,RED,2),
    rect_xml(0,1.05,13.33,0.07,GOLD,3),
    txb_xml(0.4,0.18,12,0.7,"KONTENT KALENDARSI — HAFTA 4 (22-30 IYUN)",24,True,WHITE,"l",idx=10),
]
days9 = ["DUSHANBA","SESHANBA","CHORSHANBA","PAYSHANBA","JUMA","SHANBA","YAKSHANBA"]
for i,day in enumerate(days9):
    shapes9.append(rect_xml(0.07+i*col_w,1.25,col_w-0.05,0.45,"252540",20+i))
    shapes9.append(txb_xml(0.07+i*col_w,1.28,col_w-0.05,0.4,day,10,True,GOLD,"ctr",idx=30+i))

week4 = [
    ("22","Reels:\nOy oxirgi\nhafta aksiya!"),
    ("23","Post:\nMijoz sharhi\nsitata"),
    ("24","Stories:\nCountdown:\n6 kun qoldi"),
    ("25","Reels:\nJasur do'kon\nochdi"),
    ("26","Karusel:\nIyul tizer\nanons"),
    ("27","Stories:\nHafta natija\nPoll"),
    ("28","Reels:\nRahmat!\nIyul kutib qoling"),
]
for ci,(day_n,cont) in enumerate(week4):
    shapes9.append(rect_xml(0.07+ci*col_w,1.77,col_w-0.05,1.62,"1A2A1A",100+ci))
    shapes9.append(txb_xml(0.1+ci*col_w,1.82,0.4,0.35,day_n,14,True,GOLD,"l",idx=200+ci))
    shapes9.append(txb_xml(0.07+ci*col_w,2.22,col_w-0.07,1.1,cont,9.5,False,WHITE,"ctr",idx=300+ci))

# 29-30 June
shapes9 += [
    rect_xml(0.07,3.55,6.0,1.5,"351010",140),
    txb_xml(0.2,3.62,5.7,0.42,"29-IYUN — YAKSHANBA",13,True,GOLD,"l",idx=400),
    txb_xml(0.2,4.1,5.7,0.8,"Reels: Iyun eng yaxshi momentlar montaj\nStories: '30 ta yangi mijoz' katta e'lon",12,False,WHITE,"l",idx=401),
    rect_xml(6.4,3.55,6.8,1.5,"101035",141),
    txb_xml(6.55,3.62,6.5,0.42,"30-IYUN — DUSHANBA",13,True,GOLD,"l",idx=402),
    txb_xml(6.55,4.1,6.5,0.8,"Karusel: Iyun oyining yakunlari + statistika\nLIVE: Iyul rejasi e'lon + savol-javob",12,False,WHITE,"l",idx=403),
]
# Summary
shapes9 += [
    rect_xml(0.07,5.25,12.3,2.0,"22223A",150),
    txb_xml(0.3,5.35,12.0,0.4,"IYUN OYI JAMI KONTENT STATISTIKASI",15,True,GOLD,"l",idx=500),
    txb_xml(0.3,5.82,5.5,1.3,
        "Reels: 13 ta\nKarusel post: 10 ta\nStories: 90+ ta (har kuni 3ta)\nLive efir: 2 ta",
        13,False,WHITE,"l",idx=501),
    txb_xml(6.5,5.82,5.5,1.3,
        "Posting vaqti: 09:00 | 13:00 | 19:00\nMaqsad followers: 500+\nAriza maqsadi: 50+ ta\nByudjet: 3.5 mln so'm",
        13,False,WHITE,"l",idx=502),
]
slides.append(slide_xml(S(*shapes9)))


# ═══════════════════════════════════════════
# SLIDE 10 — REELS STSENARIYLAR 1-4
# ═══════════════════════════════════════════
reels_data = [
    ("REEL #1 | 1-IYUN","KIM BIZ? TANISHUV",
     "Hook (0-3 sek): 'Kredit olishni istasangiz,\nlekin qayerdan boshlashni bilmasangiz...'\n\nMuammo: Bank talablari qiyin\nYechim: Alfa Mikromoliya\nOfis, xodimlar, brend ko'rinishi\n\nCTA: 'Bio dagi linkka bosing!'\nDavomiylik: 30-45 sek\nMusiqa: Motivatsion, O'zbek"),
    ("REEL #2 | 4-IYUN","ARIZA 3 QADAM",
     "Hook: 'Kredit olish shu qadar oson!'\n\nQadam 1: Aloqaga chiqing\nQadam 2: Hujjatlarni bering\nQadam 3: 24 soat — pul qo'lingizda!\n\nAnimatsiya yoki text overlay\nCTA: 'Hozir ariza bering!'\nDavomiylik: 20-30 sek\nMusiqa: Tez temp, energik"),
    ("REEL #3 | 7-IYUN","MIJOZ HIKOYA #1",
     "Hook: 'Men ham shunday o'ylardim...'\n\nMijoz yuz/ovoz (ruxsat bilan)\nMuammo: Biznes kapital yo'q edi\nYechim: Alfa 15 mln so'm berdi\nNatija: Do'kon ochildi!\nXursand emosiya ko'rsatish\n\nCTA: 'Siz ham qo'ng'iroq qiling'\nDavomiylik: 45-60 sek"),
    ("REEL #4 | 9-IYUN","FOIZ HISOBLASH",
     "Hook: 'Yiliga qancha to'laysiz?'\n\nGrafik bilan foiz ko'rsatish\nAlfa foizi: Eng qulay shartlar\nBoshqa joylar bilan taqqos\n\nCTA: 'Hisoblang va bog'laning'\nDavomiylik: 30-45 sek\nUslub: Whiteboard/infografika"),
]
shapes = [
    rect_xml(0,0,13.33,1.05,RED,2),
    rect_xml(0,1.05,13.33,0.07,GOLD,3),
    txb_xml(0.4,0.18,12,0.7,"REELS STSENARIYLAR — 1-4 (IYUN 1-9)",26,True,WHITE,"l",idx=10),
]
for i,(title,theme,script) in enumerate(reels_data):
    x = 0.25+i*3.27
    idx0 = 20+i*4
    shapes += [
        rect_xml(x,1.3,3.1,5.85,"1E1E35",idx0),
        rect_xml(x,1.3,3.1,0.12,RED,idx0+1),
        txb_xml(x+0.1,1.45,2.9,0.42,title,12,True,GOLD,"l",idx=idx0+2),
        txb_xml(x+0.1,1.9,2.9,0.45,theme,13,True,WHITE,"ctr",idx=idx0+3),
        txb_xml(x+0.1,2.45,2.9,4.55,script,10.5,False,WHITE,"l",idx=idx0+4),
    ]
slides.append(slide_xml(S(*shapes)))


# ═══════════════════════════════════════════
# SLIDE 11 — REELS STSENARIYLAR 5-9
# ═══════════════════════════════════════════
reels2 = [
    ("REEL #5 | 12-IYUN","FERMER HIKOYASI",
     "Hook: 'Mavsumda pul kerak edi...'\n\nFermer Malika hikoyasi\n5 mln so'm kredit olindi\nHosil yaxshi chiqdi\nKredit to'landi + foyda qoldi\n\nCTA: 'Qishloq krediti uchun\nbog'laning'\nDavomiylik: 45-60 sek"),
    ("REEL #6 | 15-IYUN","AKSIYA E'LON!",
     "Hook: 'STOP! Bu sizga tegishli!'\n\nIyun maxsus aksiyasi boshlandi!\nFoiz 2% ga kamaydi!\nMuddat: 30-iyungacha\nJoylar CHEKLANGAN!\n\nCTA: 'Hoziroq ariza bering!'\nDavomiylik: 15-20 sek\nUslub: Super energik, qizil rang"),
    ("REEL #7 | 18-IYUN","BEFORE / AFTER",
     "Hook: 'Kreditdan oldin va keyin...'\n\nBiznes holati taqqoslash:\nOldin: Kichik do'kon\nKeyin: 3 ta filial!\n\nMotivatsion ending\nCTA: 'Sizning hikoyangiz\nqachon boshlanadi?'\nDavomiylik: 30-45 sek"),
    ("REEL #8 | 21-IYUN","ARIZA JARAYONI",
     "Screen recording yoki animatsiya:\n\n1. Telefon raqamga qo'ng'iroq\n2. Ofisga kelish\n3. Hujjatlar topshirish\n4. 24 soatda pul!\n\nCTA: 'Bio dagi linkka bosing'\nDavomiylik: 20-30 sek"),
    ("REEL #9 | 25-IYUN","JASUR HIKOYASI",
     "Hook: 'Ustaxona orzum edi...'\n\nJasur: hunarmand, 28 yosh\nMuammo: Jihozlar yo'q\nAlfa 8 mln berdi\nNatija: 3 ta ishchi,\ntuliq ustaxona!\n\nCTA: 'Siz ham murojaat qiling'\nDavomiylik: 60 sek"),
]
shapes = [
    rect_xml(0,0,13.33,1.05,RED,2),
    rect_xml(0,1.05,13.33,0.07,GOLD,3),
    txb_xml(0.4,0.18,12,0.7,"REELS STSENARIYLAR — 5-9 (IYUN 12-25)",26,True,WHITE,"l",idx=10),
]
for i,(title,theme,script) in enumerate(reels2):
    x = 0.2+i*2.62
    idx0 = 20+i*4
    shapes += [
        rect_xml(x,1.3,2.55,5.85,"1E1E35",idx0),
        rect_xml(x,1.3,2.55,0.12,ACCENT,idx0+1),
        txb_xml(x+0.08,1.45,2.38,0.42,title,11,True,GOLD,"l",idx=idx0+2),
        txb_xml(x+0.08,1.9,2.38,0.42,theme,12,True,WHITE,"ctr",idx=idx0+3),
        txb_xml(x+0.08,2.4,2.38,4.6,script,10,False,WHITE,"l",idx=idx0+4),
    ]
slides.append(slide_xml(S(*shapes)))


# ═══════════════════════════════════════════
# SLIDE 12 — KARUSEL POST STSENARIYLAR
# ═══════════════════════════════════════════
karusels = [
    ("POST #1\n2-IYUN","XIZMATLAR","Slayd 1: Sarlavha\nSlayd 2-4: Har xizmat\nSlayd 5: Shartlar\nSlayd 6: CTA+Tel"),
    ("POST #2\n5-IYUN","5 SABAB ALFA","Slayd 1: Sarlavha\nSlayd 2-6: Har sabab\nSlayd 7: Foyda\nSlayd 8: CTA"),
    ("POST #3\n8-IYUN","KREDIT TURLARI","Biznes kredit\nIste'mol kredit\nQishloq kredit\nTabqoslash"),
    ("POST #4\n11-IYUN","LITSENZIYA","MB litsenziya\nIshonch belgilari\nYillar tajriba\nXodimlar"),
    ("POST #5\n14-IYUN","MFO vs BANK","Tezlik farqi\nHujjat farqi\nSumma farqi\nXulosa"),
    ("POST #6\n16-IYUN","AKSIYA","Aksiya banner\nFoiz stavkasi\nMiqdor & Muddat\nDeadline CTA"),
    ("POST #7\n19-IYUN","MUVAFFAQIYAT","5 ta mijoz\nqisqa hikoyalari\nIsm, soha, natija\n(ruxsat bilan)"),
    ("POST #8\n23-IYUN","MIJOZ SHARHI","5 yulduz\nScreenshot\nsharhlar\nCTA"),
    ("POST #9\n26-IYUN","IYUL TIZER","Yangiliklar\nkelmoqda...\nHint postlar\nFollow CTA"),
    ("POST #10\n30-IYUN","OY YAKUNLARI","Stats infografika\nBerilgan kreditlar\nMijozlar soni\nRahmat!"),
]
shapes = [
    rect_xml(0,0,13.33,1.05,RED,2),
    rect_xml(0,1.05,13.33,0.07,GOLD,3),
    txb_xml(0.4,0.18,12,0.7,"KARUSEL POST STSENARIYLAR (10 TA POST)",26,True,WHITE,"l",idx=10),
]
positions = [(0.2,1.3),(2.65,1.3),(5.1,1.3),(7.55,1.3),(10.0,1.3),
             (0.2,4.35),(2.65,4.35),(5.1,4.35),(7.55,4.35),(10.0,4.35)]
for i,(title,theme,desc) in enumerate(karusels):
    x,y = positions[i]
    idx0 = 20+i*4
    shapes += [
        rect_xml(x,y,2.3,2.85,"1E1E35",idx0),
        rect_xml(x,y,2.3,0.1,RED,idx0+1),
        txb_xml(x+0.07,y+0.12,2.15,0.6,title,11,True,GOLD,"l",idx=idx0+2),
        txb_xml(x+0.07,y+0.75,2.15,0.38,theme,12,True,WHITE,"ctr",idx=idx0+3),
        txb_xml(x+0.07,y+1.18,2.15,1.5,desc,10,False,WHITE,"l",idx=idx0+4),
    ]
slides.append(slide_xml(S(*shapes)))


# ═══════════════════════════════════════════
# SLIDE 13 — STORIES STRATEGIYASI
# ═══════════════════════════════════════════
shapes13 = [
    rect_xml(0,0,13.33,1.05,RED,2),
    rect_xml(0,1.05,13.33,0.07,GOLD,3),
    txb_xml(0.4,0.18,12,0.7,"STORIES STRATEGIYASI — KUN BO'YI REJASI",26,True,WHITE,"l",idx=10),
    rect_xml(0.3,1.3,8.0,5.9,"1A1A2E",11),
    txb_xml(0.5,1.42,7.5,0.45,"KUNLIK STORIES JADVALI",15,True,GOLD,"l",idx=12),
]
daily = [
    ("09:00-10:00  ERTALAB","Yangilik / Motivatsion iqtibos / Bugun nimalar?"),
    ("13:00-14:00  KUNDUZI","Mahsulot eslatma / Mini ta'lim / Poll yoki Quiz"),
    ("19:00-20:00  KECHASI","Mijoz hikoyasi / Story highlight / Countdown"),
]
for j,(time,content) in enumerate(daily):
    shapes13 += [
        rect_xml(0.5,2.05+j*1.55,7.5,1.38,"22223A",30+j),
        txb_xml(0.65,2.15+j*1.55,3.2,0.45,time,13,True,GOLD,"l",idx=40+j),
        txb_xml(0.65,2.65+j*1.55,7.1,0.75,content,12,False,WHITE,"l",idx=50+j),
    ]
shapes13 += [
    txb_xml(0.5,6.9,7.5,0.4,"HIGHLIGHT PAPKALARI: Xizmatlar | Ariza | Sharhlar | Ta'lim | Jamoa | Aloqa",12,True,GOLD,"l",idx=60),
    rect_xml(8.6,1.3,4.5,5.9,"200F0F",13),
    txb_xml(8.8,1.42,4.1,0.45,"STORIES TURLARI",15,True,GOLD,"l",idx=70),
    txb_xml(8.8,2.0,4.1,5.0,
        "POLL: 'Kredit oldingizmi?' (Ha/Yo'q)\n"
        "QUIZ: Foiz savollari — o'yin\n"
        "Q&A: Savol qabul qilish\n"
        "COUNTDOWN: Aksiya muddat\n"
        "SWIPE UP: Ariza linki\n"
        "MENTION: Influencer\n"
        "LOCATION: Ofis manzili\n"
        "REELS REPOST: Top postlar\n"
        "BEFORE/AFTER: Slider\n"
        "\n"
        "Eng ko'p engagement:\n"
        "Poll = +40% reaction\n"
        "Quiz = +55% engagement\n"
        "Countdown = +80% CTA click",
        11,False,WHITE,"l",idx=71),
]
slides.append(slide_xml(S(*shapes13)))


# ═══════════════════════════════════════════
# SLIDE 14 — INFLUENCER STRATEGIYASI
# ═══════════════════════════════════════════
inf_tiers = [
    ("NANO INFLUENCER\n1K - 10K followers",
     "Eng yuqori ishonch\nEngagement 5-8%\nArzon narx\nMahalliy auditoriya\nOyda 2-3 ta\n50K-200K so'm/ta",
     "1A3A1A"),
    ("MICRO INFLUENCER\n10K - 100K followers",
     "Yaxshi engagement\nMahalliy obro'\nNicha auditoriya\nEngagement 3-5%\nOyda 1-2 ta\n200K-500K so'm/ta",
     "1A1A3A"),
    ("MACRO INFLUENCER\n100K+ followers",
     "Keng qamrov\nBrend taniqlilik\nEngagement 1-3%\nYuqori narx\nOyda 1 ta yetarli\n500K-2 mln so'm/ta",
     "3A1A1A"),
]
shapes14 = [
    rect_xml(0,0,13.33,1.05,RED,2),
    rect_xml(0,1.05,13.33,0.07,GOLD,3),
    txb_xml(0.4,0.18,12,0.7,"INFLUENCER MARKETING STRATEGIYASI",26,True,WHITE,"l",idx=10),
]
for i,(title,desc,clr) in enumerate(inf_tiers):
    x = 0.3+i*4.35
    idx0 = 20+i*4
    shapes14 += [
        rect_xml(x,1.3,4.1,5.3,clr,idx0),
        rect_xml(x,1.3,4.1,0.12,GOLD,idx0+1),
        txb_xml(x+0.1,1.44,3.9,0.8,title,16,True,GOLD,"ctr",idx=idx0+2),
        txb_xml(x+0.1,2.35,3.9,4.1,desc,13,False,WHITE,"l",idx=idx0+3),
    ]
shapes14 += [
    rect_xml(0.3,6.82,12.7,0.55,"1E1E35",80),
    txb_xml(0.5,6.88,12.3,0.45,"QAYSI NICHE: Tadbirkorlik | Fermer/Qishloq | Oila & uy | Moliyaviy savodxonlik | Do'kon/Savdo | Hunarmandchilik",12,True,GOLD,"l",idx=81),
]
slides.append(slide_xml(S(*shapes14)))

# ═══════════════════════════════════════════
# SLIDE 15 — TARGETLI REKLAMA (META ADS)
# ═══════════════════════════════════════════
shapes15 = [
    rect_xml(0,0,13.33,1.05,RED,2),
    rect_xml(0,1.05,13.33,0.07,GOLD,3),
    txb_xml(0.4,0.18,12,0.7,"TARGETLI REKLAMA STRATEGIYASI (META ADS)",26,True,WHITE,"l",idx=10),
    rect_xml(0.3,1.3,5.8,5.9,"1A1A2E",11),
    txb_xml(0.5,1.42,5.4,0.45,"BYUDJET TAQSIMOTI — IYUN",15,True,GOLD,"l",idx=12),
    txb_xml(0.5,1.95,5.4,0.38,"HAFTA            MAQSAD                 BYUDJET",11,True,GOLD,"l",idx=13),
]
bud = [
    ("Hafta 1 (1-7)","Profil tanishuv","500K so'm"),
    ("Hafta 2 (8-14)","Engagement","800K so'm"),
    ("Hafta 3 (15-21)","AKSIYA leads","1.5 mln so'm"),
    ("Hafta 4 (22-30)","Remarketing","700K so'm"),
]
for j,(week,goal,amount) in enumerate(bud):
    bg = "22223A" if j%2==0 else "1A1A2E"
    shapes15 += [
        rect_xml(0.4,2.45+j*0.9,5.5,0.85,bg,30+j),
        txb_xml(0.55,2.52+j*0.9,5.1,0.35,week,11,True,WHITE,"l",idx=50+j),
        txb_xml(0.55,2.87+j*0.9,5.1,0.35,goal+" | "+amount,11,False,GOLD,"l",idx=60+j),
    ]
shapes15 += [
    txb_xml(0.5,6.28,5.5,0.4,"JAMI: 3.5 mln so'm  (~$270 USD)",14,True,GOLD,"l",idx=70),
    rect_xml(6.5,1.3,6.5,5.9,"1E0F0F",12),
    txb_xml(6.7,1.42,6.1,0.45,"META ADS SOZLAMALARI",15,True,GOLD,"l",idx=71),
    txb_xml(6.7,2.0,6.1,5.0,
        "LOCATION: O'zbekiston barcha viloyatlar\n\n"
        "YOSH: 22-55 yosh\n\n"
        "QIZIQISHLAR:\n"
        "  -> Biznes, Tadbirkorlik\n"
        "  -> Moliya, Kredit, Bank\n"
        "  -> Qishloq xo'jaligi\n"
        "  -> Kichik biznes\n\n"
        "REKLAMALAR TURI:\n"
        "  -> Reels Ads (eng samarali)\n"
        "  -> Story Ads (tez CTA)\n"
        "  -> Feed Post Boost\n\n"
        "CTA TUGMALARI:\n"
        "  -> 'Hozir ariza bering'\n"
        "  -> 'Telefon qiling'\n"
        "  -> 'Ko'proq bilib oling'",
        11,False,WHITE,"l",idx=72),
]
slides.append(slide_xml(S(*shapes15)))


# ═══════════════════════════════════════════
# SLIDE 16 — SYOMKA KUNLARI
# ═══════════════════════════════════════════
shoots_data = [
    ("1-IYUN\nPAYSHANBA","SYOMKA #1",
     "Joyi: Alfa Mikromoliya ofisi\nVaqt: 10:00-14:00\n\nKontent:\n* Tanishuv Reels (#1)\n* Ofis, xodimlar foto\n* Stories material\n\nKiyim: Korporativ/rasmiy\nJihozlar: Telefon + tripod\n+ ring light"),
    ("7-IYUN\nYAKSHANBA","SYOMKA #2",
     "Joyi: Mijoz joyi\n(do'kon/ferma)\nVaqt: 10:00-13:00\n\nKontent:\n* Mijoz hikoyasi (#3)\n* Mijoz portret foto\n* Ruxsatnoma olish!\n\nTayyorgarlik:\nSavol-javob skripti\nJihozlar: + mikrofon"),
    ("14-IYUN\nSHANBA","SYOMKA #3",
     "Joyi: Alfa ofisi\nVaqt: 09:00-15:00\n\nKontent:\n* Aksiya Reels (#6)\n* Foiz Reels (#4)\n* Infografika video\n* Live dekor tayyorlash\n\nJihozlar:\n+ Backdrop/banner\n+ Yaxshi aparat"),
    ("17-IYUN\nCHORSHANBA","LIVE EFIR",
     "Joyi: Ofis / Pro joyi\nVaqt: 19:00-20:00\n\nKontent:\n* LIVE efir\n* Mutaxassis suhbat\n\nTayyorgarlik:\nSavollar ro'yxati\nPromo Stories\n\nTexnik:\nYaxshi internet\nKo'rinish va ovoz"),
]
shapes16 = [
    rect_xml(0,0,13.33,1.05,RED,2),
    rect_xml(0,1.05,13.33,0.07,GOLD,3),
    txb_xml(0.4,0.18,12,0.7,"SYOMKA KUNLARI VA PRODUCTION REJASI",26,True,WHITE,"l",idx=10),
]
for i,(date_txt,title,desc) in enumerate(shoots_data):
    x = 0.2+i*3.27
    idx0 = 20+i*4
    shapes16 += [
        rect_xml(x,1.3,3.1,5.85,"1A1A2E",idx0),
        rect_xml(x,1.3,3.1,0.12,RED,idx0+1),
        txb_xml(x+0.1,1.44,2.9,0.72,date_txt,14,True,GOLD,"ctr",idx=idx0+2),
        txb_xml(x+0.1,2.2,2.9,0.42,title,13,True,WHITE,"ctr",idx=idx0+3),
        txb_xml(x+0.1,2.72,2.9,4.3,desc,11,False,WHITE,"l",idx=idx0+4),
    ]
shapes16.append(txb_xml(0.2,7.15,12.9,0.28,
    "Qo'shimcha: 22, 25-iyun — Iyul batch syomkasi  |  Jihozlar: iPhone 13+/Samsung S22+, Ring light, Tripod, Mikrofon",
    10,False,GOLD,"l",idx=80))
slides.append(slide_xml(S(*shapes16)))


# ═══════════════════════════════════════════
# SLIDE 17 — KPI VA MAQSADLAR
# ═══════════════════════════════════════════
shapes17 = [
    rect_xml(0,0,13.33,1.05,RED,2),
    rect_xml(0,1.05,13.33,0.07,GOLD,3),
    txb_xml(0.4,0.18,12,0.7,"KPI VA O'LCHOV MEZONLARI (IYUN MAQSADLAR)",26,True,WHITE,"l",idx=10),
]
headers17 = ["METRIKA","HAFTA 1","HAFTA 2","HAFTA 3","HAFTA 4","OY MAQSAD"]
col_x = [0.3,2.9,5.15,7.4,9.65,11.4]
col_w17 = [2.55,2.2,2.2,2.2,1.7,1.85]
shapes17.append(rect_xml(0.3,1.32,12.7,0.5,"800000",20))
for ci,(h,x17,w17) in enumerate(zip(headers17,col_x,col_w17)):
    shapes17.append(txb_xml(x17+0.05,1.37,w17-0.1,0.42,h,12,True,WHITE,"ctr",idx=30+ci))

kpi_rows = [
    ("FOLLOWERS","Hafta 1:\n+100","Hafta 2:\n+200","Hafta 3:\n+150","Hafta 4:\n+50","500+\njami"),
    ("ENGAGEMENT","1-2%","2-3%","3-4%","4-5%","3-5%\nortacha"),
    ("REACH / POST","1K+","2K+","3K+","4K+","10K+\noyda jami"),
    ("ARIZA (DM)","5-10","10-15","15-20","10-15","50+\nariza"),
    ("REELS VIEWS","500+","1K+","2K+","3K+","5K+\neng yaxshi"),
    ("LEAD CONV","—","2-3%","4-6%","6-8%","15+\nlead/oy"),
]
for ri,row in enumerate(kpi_rows):
    bg = "22223A" if ri%2==0 else "1A1A30"
    shapes17.append(rect_xml(0.3,1.88+ri*0.82,12.7,0.8,bg,50+ri))
    for ci,(val,x17,w17) in enumerate(zip(row,col_x,col_w17)):
        fc = GOLD if ci==len(row)-1 else WHITE
        shapes17.append(txb_xml(x17+0.05,1.93+ri*0.82,w17-0.1,0.72,val,11,
                                (ci==0 or ci==len(row)-1),fc,"ctr",idx=60+ri*10+ci))

shapes17.append(txb_xml(0.4,7.0,12.5,0.38,
    "KPI haftalik nazorat qilinadi. Maqsadga erishilmasa — kontent strategiya tuzatiladi!",
    12,True,GOLD,"l",idx=100))
slides.append(slide_xml(S(*shapes17)))


# ═══════════════════════════════════════════
# SLIDE 18 — BONUS TIZIMI
# ═══════════════════════════════════════════
bonus = [
    ("STANDART\n(Bronze)","Base darajasi",
     "Oyda 20-30 ta ariza\n500+ yangi follower\nBarcha postlar vaqtida\nEngagement 2%+",
     "Asosiy maosh\n+ 10% bonus","CD7F32"),
    ("YAXSHI\n(Silver)","Silver darajasi",
     "Oyda 30-50 ta ariza\n1000+ yangi follower\nReels views 5K+\nEngagement 3.5%+",
     "Asosiy maosh\n+ 20% bonus","C0C0C0"),
    ("A'LO\n(Gold)","Gold darajasi",
     "Oyda 50+ ta ariza\n2000+ yangi follower\nViral post (10K+ views)\nEngagement 5%+",
     "Asosiy maosh\n+ 35% bonus","FFD700"),
    ("CHAMPION\n(Elite)","Elite darajasi",
     "Oyda 100+ ta ariza\n5000+ yangi follower\nBrend taniqlilik oshdi\nMedia'da chiqish",
     "Asosiy maosh\n+ 50% bonus\n+ Sovg'a!","FFD700"),
]
shapes18 = [
    rect_xml(0,0,13.33,1.05,RED,2),
    rect_xml(0,1.05,13.33,0.07,GOLD,3),
    txb_xml(0.4,0.18,12,0.7,"MARKETOLOG & SMM BONUS TIZIMI",26,True,WHITE,"l",idx=10),
    rect_xml(0.3,1.3,12.7,0.5,"302000",11),
    txb_xml(0.45,1.38,12.3,0.38,"BONUS = KO'P MIJOZ = KO'P DAROMAD! Quyidagi KPI'larga erishish bonus olish imkonini beradi:",
            13,True,GOLD,"l",idx=12),
]
for i,(tier,sub,criteria,reward,clr) in enumerate(bonus):
    x = 0.3+i*3.26
    idx0 = 20+i*5
    shapes18 += [
        rect_xml(x,2.0,3.1,5.3,"1A1A2E",idx0),
        rect_xml(x,2.0,3.1,0.12,clr,idx0+1),
        txb_xml(x+0.1,2.15,2.9,0.75,tier,16,True,clr,"ctr",idx=idx0+2),
        txb_xml(x+0.1,2.93,2.9,0.38,sub,11,False,"CCCCCC","ctr",idx=idx0+3),
        txb_xml(x+0.1,3.38,2.9,2.1,criteria,11,False,WHITE,"l",idx=idx0+4),
        txb_xml(x+0.1,5.62,2.9,1.55,reward,12,True,clr,"ctr",idx=idx0+5),
    ]
slides.append(slide_xml(S(*shapes18)))

# ═══════════════════════════════════════════
# SLIDE 19 — RAQOBATCHILAR TAHLILI
# ═══════════════════════════════════════════
competitors = [
    ("O'ZBEKISTON\nBANKLARI","Ko'p hujjat talab\nUzoq jarayon\nYuqori foiz stavka\nQattiq mezonlar\nFaqat katta summalar","QIYIN","351515"),
    ("BOSHQA\nMFO-LAR","Ko'p raqobat 132+\nKam digital marketing\nZaif brend identitet\nCheklangan aksiyalar\nStandart xizmat","O'RTA","151535"),
    ("ALFA\nMIKROMOLIYA","Tez qaror: 24 soat\nMinimal hujjat\nProfessional SMM\nShaffof shartlar\nYaqin muloqot","ENG YAXSHI!","103010"),
]
shapes19 = [
    rect_xml(0,0,13.33,1.05,RED,2),
    rect_xml(0,1.05,13.33,0.07,GOLD,3),
    txb_xml(0.4,0.18,12,0.7,"RAQOBATCHILAR TAHLILI VA FARQLASH",26,True,WHITE,"l",idx=10),
]
for i,(name,features,verdict,clr) in enumerate(competitors):
    x = 0.3+i*4.35
    idx0 = 20+i*5
    verdict_c = GOLD if i==2 else "FF8888"
    shapes19 += [
        rect_xml(x,1.3,4.1,5.85,clr,idx0),
        rect_xml(x,1.3,4.1,0.12,GOLD if i==2 else RED,idx0+1),
        txb_xml(x+0.1,1.45,3.9,0.72,name,18,True,GOLD,"ctr",idx=idx0+2),
        txb_xml(x+0.1,2.28,3.9,3.6,features,13,False,WHITE,"l",idx=idx0+3),
        txb_xml(x+0.1,5.75,3.9,0.5,verdict,16,True,verdict_c,"ctr",idx=idx0+4),
    ]
shapes19.append(txb_xml(0.3,7.05,12.7,0.35,
    "ALFA USP: TEZLIK + SHAFFOFLIK + DIGITAL MULOQOT = Raqobatchilardan ustunlik!",
    12,True,GOLD,"l",idx=80))
slides.append(slide_xml(S(*shapes19)))


# ═══════════════════════════════════════════
# SLIDE 20 — HASHTAG STRATEGIYASI
# ═══════════════════════════════════════════
shapes20 = [
    rect_xml(0,0,13.33,1.05,RED,2),
    rect_xml(0,1.05,13.33,0.07,GOLD,3),
    txb_xml(0.4,0.18,12,0.7,"HASHTAG STRATEGIYASI VA SEO",26,True,WHITE,"l",idx=10),
    rect_xml(0.3,1.3,3.95,5.95,"1E1E35",11),
    txb_xml(0.5,1.42,3.6,0.42,"BRENDGA OID (10 ta)",14,True,GOLD,"l",idx=12),
    txb_xml(0.5,1.92,3.6,5.1,
        "#AlfaMikromoliya\n#AlfaKredit\n#AlfaMCH\n#AlfaFinance\n#Alfa_uz\n"
        "#AlfaPul\n#AlfaBiznes\n#AlfaQarz\n#AlfaBank\n#AlfaMikrokredit",
        13,False,"E84040","l",idx=13),
    rect_xml(4.55,1.3,4.05,5.95,"1A1A2E",14),
    txb_xml(4.75,1.42,3.7,0.42,"UMUMIY (15 ta)",14,True,GOLD,"l",idx=15),
    txb_xml(4.75,1.92,3.7,5.1,
        "#mikromoliya\n#mikrokredit\n#kredit\n#uzbekistan\n#moliya\n"
        "#biznes\n#tadbirkorlik\n#kreditolish\n#mikrokredituz\n#bank\n"
        "#pul\n#qarz\n#korxona\n#investitsiya\n#moliyaviy",
        12,False,WHITE,"l",idx=16),
    rect_xml(8.85,1.3,4.2,5.95,"200F0F",17),
    txb_xml(9.05,1.42,3.9,0.42,"NICHE (10 ta)",14,True,GOLD,"l",idx=18),
    txb_xml(9.05,1.92,3.9,5.1,
        "#kichikbiznes\n#fermerkredit\n#qishloqxojaligi\n#uyxojaligi\n"
        "#tadbirkor\n#hunarmand\n#uzbekbiznes\n#startupuz\n"
        "#bizneskapitali\n#moliyaviyerkinlik",
        12,False,"FFAAAA","l",idx=19),
    txb_xml(0.3,7.45,12.7,0.38,
        "POST FORMULA: 5 brend + 8 umumiy + 5 niche = 18 hashtag  |  Stories: 5-8 ta  |  Reels: 15-20 ta",
        11,True,GOLD,"l",idx=20),
]
slides.append(slide_xml(S(*shapes20)))


# ═══════════════════════════════════════════
# SLIDE 21 — POST CAPTION NAMUNALARI
# ═══════════════════════════════════════════
captions = [
    ("MAHSULOT POST","Kichik biznes uchun katta imkoniyat!\n\nBiznesingizni kengaytirmoqchimisiz?\nAlfa Mikromoliya bilan bu orzuni\nhaqiqatga aylantiring!\n\n1 mln — 50 mln so'm\nFoiz: oyiga 2.5% dan\nMuddat: 6-24 oy\nAriza: 24 soat ichida\n\nAriza berish uchun bio linkka bosing!\n#AlfaMikromoliya #kredit #biznes","1A1A2E"),
    ("REELS CAPTION","Kredit olish bu qadar oson!\n\n3 ta qadam, 24 soat —\nva pul qo'lingizda!\n\nAlfa Mikromoliya —\nishonchli sherigingiz!\n\nAriza link bio'da\n#mikromoliya #kredit #pul","1E0E0E"),
    ("MIJOZ HIKOYA","Jasurning hikoyasi bizni\nilhomlantirdi\n\n'Ustaxona ochish orzum edi,\nlekin pul yo'q edi. Alfa 8 mln\nso'm berdi. Endi 3 ta ishchim bor!'\n\n— Jasur, Toshkent, 2026\n\nSiz ham o'z hikoyangizni yarating!\n+998 XX XXX-XX-XX","0A1A0A"),
    ("AKSIYA CAPTION","DIQQAT! FAQAT 15 KUN!\n\nIyun aksiyasi boshlandi!\n\nFoiz 2% ga kamaydi!\nAriza: 12 soatda javob!\nReferral bonus: 100K so'm!\n\nJoylar CHEKLANGAN!\nHozir ariza bering - Bio link\n#AlfaMikromoliya #aksiya","200A35"),
]
shapes21 = [
    rect_xml(0,0,13.33,1.05,RED,2),
    rect_xml(0,1.05,13.33,0.07,GOLD,3),
    txb_xml(0.4,0.18,12,0.7,"POST CAPTION ANDOZALARI (NAMUNALAR)",26,True,WHITE,"l",idx=10),
]
pos21 = [(0.2,1.3),(6.75,1.3),(0.2,4.35),(6.75,4.35)]
for i,(title,cap,clr) in enumerate(captions):
    x,y = pos21[i]
    idx0 = 20+i*3
    shapes21 += [
        rect_xml(x,y,6.3,2.85,clr,idx0),
        rect_xml(x,y,6.3,0.1,RED,idx0+1),
        txb_xml(x+0.1,y+0.12,6.1,0.4,title,13,True,GOLD,"l",idx=idx0+2),
        txb_xml(x+0.1,y+0.58,6.1,2.1,cap,10.5,False,WHITE,"l",idx=idx0+3),
    ]
slides.append(slide_xml(S(*shapes21)))


# ═══════════════════════════════════════════
# SLIDE 22 — WHATSAPP & TELEGRAM
# ═══════════════════════════════════════════
shapes22 = [
    rect_xml(0,0,13.33,1.05,RED,2),
    rect_xml(0,1.05,13.33,0.07,GOLD,3),
    txb_xml(0.4,0.18,12,0.7,"WHATSAPP & TELEGRAM MARKETING",26,True,WHITE,"l",idx=10),
    rect_xml(0.3,1.3,5.9,5.9,"0A2A0A",11),
    txb_xml(0.5,1.42,5.5,0.45,"WHATSAPP STRATEGIYASI",15,True,"25D366","l",idx=12),
    txb_xml(0.5,1.95,5.5,5.0,
        "WhatsApp Business akkount ochish\n"
        "  -> Katalog: Kredit mahsulotlar\n"
        "  -> Auto-javob: 'Salom! Qanday yordam?'\n"
        "  -> Away xabar: ish vaqtidan tashqari\n\n"
        "WhatsApp Broadcast guruh:\n"
        "  -> Haftalik yangilik\n"
        "  -> Aksiya xabarlari\n"
        "  -> Yangi kontent link\n\n"
        "Bot ulash (ixtiyoriy):\n"
        "  -> Ariza qabul qilish\n"
        "  -> FAQ javoblari\n"
        "  -> Operator bilan ulash\n\n"
        "Instagram bio -> WhatsApp link\n"
        "  (wa.me/998XXXXXXXXX)",
        12,False,WHITE,"l",idx=13),
    rect_xml(6.5,1.3,6.5,5.9,"0A1535",14),
    txb_xml(6.7,1.42,6.1,0.45,"TELEGRAM STRATEGIYASI",15,True,"339CFF","l",idx=15),
    txb_xml(6.7,1.95,6.1,5.0,
        "Telegram kanal ochish:\n"
        "  -> Nomi: Alfa Mikromoliya\n"
        "  -> Tavsif: Tez kredit | Ariza\n\n"
        "Kontent jadvali:\n"
        "  -> Dushanba: Hafta yangiliklari\n"
        "  -> Chorshanba: Foydali maslahat\n"
        "  -> Juma: Aksiya / Taklif\n\n"
        "Cross-promotion:\n"
        "  -> Instagram -> Telegram\n"
        "  -> Post linklarini share qilish\n\n"
        "Telegram ustunliklari:\n"
        "  -> 100% delivery rate\n"
        "  -> Ariza blankasini yuborish\n"
        "  -> Ko'p o'zbekistonlik ishlatadi",
        12,False,WHITE,"l",idx=16),
]
slides.append(slide_xml(S(*shapes22)))


# ═══════════════════════════════════════════
# SLIDE 23 — HAFTALIK ISH JADVALI
# ═══════════════════════════════════════════
sched = [
    ("DUSHANBA","Hafta tahlili\nKPI ko'rish\nRaqobat monitoring\nHafta rejasi tuzish\nMenejer meeting"),
    ("SESHANBA","Kontent yozish\nPost caption\nHashtag tanlash\nGrafika tayyorlash\nNavbatdagi post"),
    ("CHORSHANBA","Syomka (agar kerak)\nVideo montaj\nReels tahrirlash\nSubtitl qo'shish\nStories kontent"),
    ("PAYSHANBA","Jadval to'ldirish\nPost scheduling\nStories tayyorlash\nDM javoblari\nInfluencer aloqa"),
    ("JUMA","Hafta eng yaxshi post\nAnalytics ko'rish\nReklama optimallashtir\nHisobot tayyorlash\nG'oya brainstorm"),
    ("SHANBA","Batch syomka\nKontent zaxira\nKeyingi hafta reja\nEslatmalar yozish\nDam olish!"),
]
shapes23 = [
    rect_xml(0,0,13.33,1.05,RED,2),
    rect_xml(0,1.05,13.33,0.07,GOLD,3),
    txb_xml(0.4,0.18,12,0.7,"HAFTALIK ISH JADVALI — SMM MUTAXASSIS",26,True,WHITE,"l",idx=10),
]
cw23 = 2.18
for i,(day,tasks) in enumerate(sched):
    x = 0.22+i*cw23
    shapes23 += [
        rect_xml(x,1.3,cw23-0.06,0.45,"800000",20+i),
        txb_xml(x,1.35,cw23-0.06,0.4,day,11,True,WHITE,"ctr",idx=30+i),
    ]
    task_list = tasks.split("\n")
    for j,task in enumerate(task_list):
        bg = "1E1E35" if j%2==0 else "22223A"
        shapes23 += [
            rect_xml(x,1.82+j*0.97,cw23-0.06,0.92,bg,50+i*6+j),
            txb_xml(x+0.08,1.89+j*0.97,cw23-0.18,0.82,task,10.5,False,WHITE,"l",idx=100+i*6+j),
        ]
shapes23.append(txb_xml(0.3,7.1,12.7,0.35,
    "VAQT: Kontent 40% | Postlash 20% | DM javob 20% | Tahlil 10% | Influencer 10%",
    11,True,GOLD,"l",idx=200))
slides.append(slide_xml(S(*shapes23)))


# ═══════════════════════════════════════════
# SLIDE 24 — XULOSA VA KEYINGI QADAMLAR
# ═══════════════════════════════════════════
shapes24 = [
    rect_xml(0,0,0.35,7.5,RED,2),
    rect_xml(0,6.8,13.33,0.7,RED,3),
    rect_xml(0.5,0.38,11.8,0.08,GOLD,4),
    txb_xml(0.6,0.55,12,0.7,"XULOSA VA KEYINGI QADAMLAR",30,True,WHITE,"l",idx=10),
    txb_xml(0.6,1.3,12,0.48,"Alfa Mikromoliya MCH — Iyun 2026 Marketing Strategiyasi",18,False,GOLD,"l",True,idx=11),
    rect_xml(0.5,1.95,12.3,4.65,"1A1A2E",12),
    txb_xml(0.7,2.05,11.8,0.45,"DARHOL BAJARILISHI KERAK (1-7 IYUN):",15,True,GOLD,"l",idx=13),
    txb_xml(0.7,2.58,11.8,3.9,
        "1. Instagram profilini to'liq sozlang (@alfa.mikromoliyaa) — bio, highlight, link\n"
        "2. Canva Pro'da brendlash shablonini yarating (qizil rang + shrift)\n"
        "3. 1-chi syomka kunini rejalang (1-iyun): tanishuv Reels, ofis foto\n"
        "4. WhatsApp Business ni instagram bio'ga ulang\n"
        "5. Meta Business Manager'da reklama kabinet oching\n"
        "6. 3 ta nano-influencer aniqlang va ularga murojaat qiling\n"
        "7. Kontent kalendarini Trello yoki Google Sheets'ga kiriting\n"
        "8. Pinlangan post tayyorlang: 'Kim biz? Nima qilamiz?'\n"
        "9. Iyun aksiyasi shartlarini menejer bilan kelishib oling\n"
        "10. Haftalik KPI jadvalini boshlang (har Dushanba tahlil)",
        13,False,WHITE,"l",idx=14),
    txb_xml(0.6,6.9,12.0,0.38,
        "MAQSAD: Oyda 50+ ariza | 500+ follower | Alfa Mikromoliya brendi kuchayadi!",
        14,True,WHITE,"l",idx=15),
]
slides.append(slide_xml(S(*shapes24)))

# ─────────────────────────────────────────────────────────────
# PPTX STRUCTURE
# ─────────────────────────────────────────────────────────────
print(f"Building PPTX with {len(slides)} slides...")

# ─── OOXML boilerplate files ──────────────────────────────────
THEME_XML = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Alfa Theme">
  <a:themeElements>
    <a:clrScheme name="Alfa">
      <a:dk1><a:srgbClr val="1A1A2E"/></a:dk1>
      <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="C00000"/></a:dk2>
      <a:lt2><a:srgbClr val="F5F5F5"/></a:lt2>
      <a:accent1><a:srgbClr val="FFD700"/></a:accent1>
      <a:accent2><a:srgbClr val="E84040"/></a:accent2>
      <a:accent3><a:srgbClr val="4472C4"/></a:accent3>
      <a:accent4><a:srgbClr val="ED7D31"/></a:accent4>
      <a:accent5><a:srgbClr val="70AD47"/></a:accent5>
      <a:accent6><a:srgbClr val="FFC000"/></a:accent6>
      <a:hlink><a:srgbClr val="0563C1"/></a:hlink>
      <a:folHlink><a:srgbClr val="954F72"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="Alfa Fonts">
      <a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Office">
      <a:fillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
      </a:fillStyleLst>
      <a:lnStyleLst>
        <a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
        <a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
        <a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
      </a:lnStyleLst>
      <a:effectStyleLst>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
      </a:effectStyleLst>
      <a:bgFillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
      </a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>'''


SLIDE_LAYOUT_XML = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
             xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
             type="blank" preserve="1">
  <p:cSld name="Blank"><p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>
    <a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
  </p:spTree></p:cSld>
  <p:clrMapOvr><a:masterClr/></p:clrMapOvr>
</p:sldLayout>'''

SLIDE_MASTER_XML = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
             xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>
      <a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1"
            accent2="accent2" accent3="accent3" accent4="accent4"
            accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
  <p:txStyles>
    <p:titleStyle><a:lstStyle/></p:titleStyle>
    <p:bodyStyle><a:lstStyle/></p:bodyStyle>
    <p:otherStyle><a:lstStyle/></p:otherStyle>
  </p:txStyles>
</p:sldMaster>'''

def prs_xml(n_slides):
    slide_id_list = ""
    for i in range(n_slides):
        slide_id_list += f'<p:sldId id="{256+i}" r:id="rId{i+2}"/>\n'
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                saveSubsetFonts="1">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst>
    {slide_id_list}
  </p:sldIdLst>
  <p:sldSz cx="{SW}" cy="{SH}" type="custom"/>
  <p:notesSz cx="{emu(7.5)}" cy="{emu(10)}"/>
</p:presentation>'''

def prs_rels_xml(n_slides):
    rels = '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>\n'
    for i in range(n_slides):
        rels += f'<Relationship Id="rId{i+2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{i+1}.xml"/>\n'
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
{rels}
</Relationships>'''

def slide_rels_xml():
    return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>'''

SLIDE_LAYOUT_RELS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>'''

SLIDE_MASTER_RELS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>'''

CONTENT_TYPES = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  {slide_overrides}
</Types>'''

ROOT_RELS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>'''


# ─────────────────────────────────────────────────────────────
# Write PPTX (ZIP)
# ─────────────────────────────────────────────────────────────
n = len(slides)
slide_overrides = "\n  ".join(
    f'<Override PartName="/ppt/slides/slide{i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
    for i in range(n)
)

with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as z:
    z.writestr("[Content_Types].xml", CONTENT_TYPES.replace("{slide_overrides}", slide_overrides))
    z.writestr("_rels/.rels", ROOT_RELS)
    z.writestr("ppt/presentation.xml", prs_xml(n))
    z.writestr("ppt/_rels/presentation.xml.rels", prs_rels_xml(n))
    z.writestr("ppt/theme/theme1.xml", THEME_XML)
    z.writestr("ppt/slideMasters/slideMaster1.xml", SLIDE_MASTER_XML)
    z.writestr("ppt/slideMasters/_rels/slideMaster1.xml.rels", SLIDE_MASTER_RELS)
    z.writestr("ppt/slideLayouts/slideLayout1.xml", SLIDE_LAYOUT_XML)
    z.writestr("ppt/slideLayouts/_rels/slideLayout1.xml.rels", SLIDE_LAYOUT_RELS)
    for i, sld in enumerate(slides):
        z.writestr(f"ppt/slides/slide{i+1}.xml", sld)
        z.writestr(f"ppt/slides/_rels/slide{i+1}.xml.rels", slide_rels_xml())

size_kb = os.path.getsize(OUT) // 1024
print(f"SUCCESS! PPTX yaratildi: {OUT}")
print(f"Jami slaydlar: {n} ta")
print(f"Fayl hajmi: {size_kb} KB")
