"""Builds the short main document of the Tallinna Pae Gümnaasium loovtööde juhend.

Type-specific requirements live in the LiaScript course pages; this document links to them.
Run: python3 build/pohijuhend.py  (from the repository root)
"""
import os
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.opc.constants import RELATIONSHIP_TYPE as RT

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "Tallinna_Pae_Gumnaasiumi_loovtoode_juhend.docx")
LOGO = os.path.join(ROOT, "logo.png")
FONT = "Times New Roman"
NAVY, ORANGE, ORANGE_D = "002959", "E67E42", "B85A1E"
ZEBRA, LINE = "F4F6FA", "8C9FB8"
TITLE = "Tallinna Pae Gümnaasiumi loovtööde juhend"

RAW = "https://raw.githubusercontent.com/maialust/loovtoode-juhend/main/"
LIA = "https://liascript.github.io/course/?" + RAW
DL = "https://github.com/maialust/loovtoode-juhend/raw/main/"

LIIGID = [
    ("A", "Õpilasuurimus", "Uurimus ja järeldused", "Kirjalik töö (PDF)", "A_opilasuurimus.md"),
    ("B", "Praktiline või loominguline töö", "Ese, teos, sündmus või õppematerjal", "Kirjalik aruanne (PDF)", "B_praktiline_too.md"),
    ("C", "Digiloovtöö", "Digilahendus (PRÕK lisa 10)", "Projekti wiki", "C_digiloovtoo.md"),
    ("D", "Minifirma (JA Eesti)", "Õppeaasta tegutsenud minifirma", "Tegevusaruanne ja eneseanalüüs (PDF)", "D_minifirma.md"),
    ("E", "Teaduskooli osalusformaat", "TÜ teaduskooli kursuse ülesanne", "Aruanne (PDF)", "E_teaduskool.md"),
    ("F", "Ainevõistluse või konkursi töö", "Võistlusel esitatud töö", "Võistlustöö ja tõend", "F_voistlustoo.md"),
    ("G", "Klassi ühisprojekt", "Õppekäikude või sündmuste sari", "Portfoolio ja isiklik osa (PDF)", "G_klassiprojekt.md"),
    ("H", "Huvikooli kursus", "Huvikoolis valminud tööd või esitus", "Aruanne ja portfoolio (PDF)", "H_huvikool.md"),
]
LISAD = [
    (1, "Tiitellehe näidis (kõik kirjalikud tööd)", "Lisa_1_Tiitellehe_naidis.docx"),
    (2, "Õpilasuurimuse struktuur (A)", "Lisa_2_Opilasuurimuse_struktuur.docx"),
    (3, "Praktilise töö aruande struktuur (B)", "Lisa_3_Praktilise_too_aruanne.docx"),
    (4, "Loovtöö kokkulepe, ajakava ja päevik", "Lisa_4_Kokkulepe_ajakava_paevik.docx"),
    (5, "Juhendaja hinnanguleht", "Lisa_5_Juhendaja_hinnanguleht.docx"),
    (6, "Kaitsmiskomisjoni hinnanguleht", "Lisa_6_Kaitsmiskomisjoni_hinnanguleht.docx"),
    (7, "Kaitsmisettekande ülesehitus ja meelespea", "Lisa_7_Kaitsmisettekande_meelespea.docx"),
    (8, "Tehisaru kasutamise kirjeldus", "Lisa_8_Tehisaru_kasutamise_kirjeldus.docx"),
    (9, "Digiloovtöö juhend informaatika ainekava järgi (C)", "Lisa_9_Digiloovtoo_juhend.docx"),
]


# ---------------- styling ----------------
def font(style_or_run, size=None, bold=None, color=None, italic=None):
    f = style_or_run.font
    f.name = FONT
    el = style_or_run.element if hasattr(style_or_run, "element") else style_or_run._r
    rpr = el.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts"); rpr.append(rf)
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rf.set(qn(a), FONT)
    for a in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
        if rf.get(qn(a)) is not None:
            del rf.attrib[qn(a)]
    if size: f.size = Pt(size)
    if bold is not None: f.bold = bold
    if italic is not None: f.italic = italic
    if color: f.color.rgb = RGBColor.from_string(color)


def setup(doc):
    n = doc.styles["Normal"]
    font(n, 12, color="000000")
    pf = n.paragraph_format
    pf.line_spacing = 1.15; pf.space_before = Pt(0); pf.space_after = Pt(6)
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    for name, size, col in (("Heading 1", 14, NAVY), ("Heading 2", 12, ORANGE_D)):
        s = doc.styles[name]
        font(s, size, bold=True, color=col, italic=False)
        s.font.all_caps = False
        p = s.paragraph_format
        p.space_before = Pt(14 if name == "Heading 1" else 8); p.space_after = Pt(6)
        p.keep_with_next = True; p.line_spacing = 1.0
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        if name == "Heading 1":
            ppr = s.element.get_or_add_pPr()
            bdr = OxmlElement("w:pBdr"); b = OxmlElement("w:bottom")
            for k, v in (("w:val", "single"), ("w:sz", "8"), ("w:space", "2"), ("w:color", ORANGE)):
                b.set(qn(k), v)
            bdr.append(b); ppr.append(bdr)
    sec = doc.sections[0]
    sec.page_height = Cm(29.7); sec.page_width = Cm(21.0)
    sec.left_margin = Cm(3); sec.right_margin = Cm(2); sec.top_margin = Cm(2.5); sec.bottom_margin = Cm(2)
    # header: logo + title, orange rule
    sec.different_first_page_header_footer = True
    hp = sec.header.paragraphs[0]
    hp.paragraph_format.tab_stops.add_tab_stop(Cm(16), WD_TAB_ALIGNMENT.RIGHT)
    hp.add_run().add_picture(LOGO, height=Cm(0.9))
    r = hp.add_run("\t" + TITLE); font(r, 9, color=NAVY)
    ppr = hp._p.get_or_add_pPr(); bdr = OxmlElement("w:pBdr"); b = OxmlElement("w:bottom")
    for k, v in (("w:val", "single"), ("w:sz", "6"), ("w:space", "4"), ("w:color", ORANGE)):
        b.set(qn(k), v)
    bdr.append(b); ppr.append(bdr)
    for footer in (sec.footer, sec.first_page_footer):
        fp = footer.paragraphs[0]; fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = fp.add_run(); font(r, 10)
        for tag, val in (("begin", None), ("instr", "PAGE"), ("separate", None), ("t", "1"), ("end", None)):
            if tag == "instr":
                el = OxmlElement("w:instrText"); el.set(qn("xml:space"), "preserve"); el.text = val
            elif tag == "t":
                el = OxmlElement("w:t"); el.text = val
            else:
                el = OxmlElement("w:fldChar"); el.set(qn("w:fldCharType"), tag)
            r._r.append(el)


def link(par, text, url, bold=False):
    rid = par.part.relate_to(url, RT.HYPERLINK, is_external=True)
    h = OxmlElement("w:hyperlink"); h.set(qn("r:id"), rid)
    r = OxmlElement("w:r"); rpr = OxmlElement("w:rPr")
    rf = OxmlElement("w:rFonts")
    for a in ("w:ascii", "w:hAnsi", "w:cs"):
        rf.set(qn(a), FONT)
    rpr.append(rf)
    c = OxmlElement("w:color"); c.set(qn("w:val"), NAVY); rpr.append(c)
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single"); rpr.append(u)
    if bold:
        rpr.append(OxmlElement("w:b"))
    r.append(rpr)
    t = OxmlElement("w:t"); t.text = text; t.set(qn("xml:space"), "preserve"); r.append(t)
    h.append(r); par._p.append(h)


def para(doc, *parts, align=None, after=6):
    """parts: str, or ('link', text, url), or ('b', text)."""
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(after)
    if align is not None:
        p.alignment = align
    for part in parts:
        if isinstance(part, tuple) and part[0] == "link":
            link(p, part[1], part[2])
        elif isinstance(part, tuple) and part[0] == "b":
            r = p.add_run(part[1]); font(r, bold=True)
        else:
            r = p.add_run(part); font(r)
    return p


def point(doc, num, *parts):
    p = para(doc, num + "\t", *parts)
    p.paragraph_format.left_indent = Cm(0.9); p.paragraph_format.first_line_indent = Cm(-0.9)
    p.paragraph_format.tab_stops.add_tab_stop(Cm(0.9))
    return p


def shade(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    s = OxmlElement("w:shd"); s.set(qn("w:val"), "clear"); s.set(qn("w:color"), "auto"); s.set(qn("w:fill"), fill)
    tcPr.append(s)


def table(doc, rows, widths):
    t = doc.add_table(rows=len(rows), cols=len(widths))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    tblPr = t._tbl.tblPr
    b = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{edge}"); e.set(qn("w:val"), "single"); e.set(qn("w:sz"), "4"); e.set(qn("w:color"), LINE)
        b.append(e)
    tblPr.append(b)
    lay = OxmlElement("w:tblLayout"); lay.set(qn("w:type"), "fixed"); tblPr.append(lay)
    tw = tblPr.find(qn("w:tblW"))
    if tw is None:
        tw = OxmlElement("w:tblW"); tblPr.append(tw)
    tw.set(qn("w:w"), str(int(sum(widths) * 567))); tw.set(qn("w:type"), "dxa")
    for gc, w in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), widths):
        gc.set(qn("w:w"), str(int(w * 567)))
    for i, row in enumerate(rows):
        tr = t.rows[i]
        if i == 0:
            trPr = tr._tr.get_or_add_trPr(); h = OxmlElement("w:tblHeader"); h.set(qn("w:val"), "true"); trPr.append(h)
        for j, val in enumerate(row):
            c = tr.cells[j]; c.width = Cm(widths[j])
            p = c.paragraphs[0]
            p.paragraph_format.space_after = Pt(1); p.paragraph_format.line_spacing = 1.0
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            if isinstance(val, tuple):
                link(p, val[0], val[1])
            else:
                r = p.add_run(val); font(r, 10.5)
                if i == 0:
                    font(r, bold=True, color="FFFFFF")
            if i == 0:
                shade(c, NAVY)
            elif i % 2 == 0:
                shade(c, ZEBRA)
    doc.add_paragraph().paragraph_format.space_after = Pt(0)
    return t


def h1(doc, text):
    doc.add_paragraph(text, style="Heading 1")


# ---------------- content ----------------
doc = Document()
setup(doc)

p = para(doc, "KINNITATUD direktori ……….. 2026 käskkirjaga nr …….", align=WD_ALIGN_PARAGRAPH.RIGHT, after=12)
font(p.runs[0], 10)
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.add_run().add_picture(LOGO, width=Cm(5.5))
p = para(doc, TITLE.upper(), align=WD_ALIGN_PARAGRAPH.CENTER, after=2)
font(p.runs[0], 18, bold=True, color=NAVY)
p = para(doc, "Põhikooli III kooliaste", align=WD_ALIGN_PARAGRAPH.CENTER, after=12)
font(p.runs[0], 12, color=ORANGE_D)

h1(doc, "1. Üldsätted")
point(doc, "1.1.", "Juhend sätestab Tallinna Pae Gümnaasiumi põhikooli III kooliastme loovtöö korralduse, juhendamise, kaitsmise ja hindamise. Juhend kehtib alates 2026/2027. õppeaastast ja asendab 2022. aasta loovtööde juhendi.")
point(doc, "1.2.", "Loovtöö tegemine on põhikooli lõpetamise tingimus (põhikooli riiklik õppekava § 15 lg 8 ja § 23 lg 1). Loovtöö teema märgitakse põhikooli lõputunnistusele. Lihtsustatud õppe õpilase loovtööd hinnatakse mitteeristavalt ja see ei ole lõpetamise tingimus (põhikooli lihtsustatud riiklik õppekava § 2 lg 2).")
point(doc, "1.3.", "Loovtöö on juhendatud õppeprotsess, mille käigus õpilane lahendab üksi või rühmas läbivast teemast lähtuva või õppeaineid lõimiva ülesande ja esitleb tulemust kaitsmisel. Loovtöö tehakse üldjuhul 8. klassis.")
point(doc, "1.4.", "Selles dokumendis on kõigile loovtöödele ühised nõuded. Iga loovtöö liigi nõuded, töö ülesehitus, vormistus, ajakava erisused ja hindamiskriteeriumid on liigijuhendis, mille link on punktis 2.1.")

h1(doc, "2. Loovtöö liigid")
point(doc, "2.1.", "Õpilane valib ühe kaheksast loovtöö liigist. Liigi nimi tabelis on link selle liigi juhendile.")
table(doc, [("Liik", "Mis valmib", "Kuidas dokumenteeritakse")] +
      [((f"{k}. {n}", LIA + f), v, dok) for k, n, v, dok, f in LIIGID], [5.4, 5.6, 5.0])
point(doc, "2.2.", "Kõigi liikide ülevaade on veebis: ", ("link", "Tallinna Pae Gümnaasiumi loovtööde juhend", LIA + "00_alusta.md"), ".")
point(doc, "2.3.", "Loovtööd võib teha üksi või rühmas. Rühmatöös peab iga liikme panus olema eristatav ja iga liiget hinnatakse eraldi. Lubatud rühma suurus on liigijuhendis.")

h1(doc, "3. Korraldus ja ajakava")
point(doc, "3.1.", "Loovtöö ühine ajakava:")
table(doc, [("Tähtaeg", "Tegevus", "Vastutaja"),
            ("30. september", "Loovtöö liikide, teemavaldkondade ja juhendajate tutvustamine", "Klassijuhataja, õppejuht"),
            ("20. oktoober", "Liik, teema ja juhendaja valitud; kokkulepe (Lisa 4) allkirjastatud ja teema registreeritud", "Õpilane, juhendaja"),
            ("15. detsember", "1. vahekokkuvõte", "Õpilane, juhendaja"),
            ("28. veebruar", "2. vahekokkuvõte", "Õpilane, juhendaja"),
            ("Märtsi viimane tööpäev", "Lõplik töö (digiloovtöös wiki) ja esitlus esitatud", "Õpilane, juhendaja"),
            ("5. aprill", "Juhendaja hinnang (Lisa 5) ja kaitsmisele lubamine", "Juhendaja"),
            ("Aprill", "Kaitsmine", "Kaitsmiskomisjon"),
            ("Mai", "Järelkaitsmine", "Kaitsmiskomisjon")], [3.6, 8.6, 3.8])
point(doc, "3.2.", "Liigi erisused (nt minifirma kaitsmine mais, Teaduskooli ja huvikooli kursuse alustamine) on liigijuhendis. Kui tähtaeg langeb puhkepäevale, kehtib järgmine tööpäev. Kaitsmise ja järelkaitsmise kuupäevad kinnitab direktor käskkirjaga.")
point(doc, "3.3.", "Juhendaja registreerib teema ja kokkuleppe kooli Google Drive'i kaustas nr 18 „Uurimistöö gümnaasiumis ja loovtöö põhikoolis“ [VERIFY: kausta nimi]. Samasse kausta salvestatakse lõplik töö või digiloovtöö wiki koopia ning hindamislehed.")

h1(doc, "4. Juhendamine ja vastutus")
point(doc, "4.1.", "Juhendaja on kooli õpetaja. Väline kaasjuhendaja (nt JA Eesti mentor, Teaduskooli õppejõud, huvikooli õpetaja) on lubatud. Üks õpetaja juhendab õppeaastas kuni viit loovtööd [VERIFY: kooli otsus].")
point(doc, "4.2.", "Õpilane valib liigi, teema ja juhendaja, peab kinni ajakavast, peab tööpäevikut, teavitab juhendajat raskustest ja esitab töö tähtaegselt.")
point(doc, "4.3.", "Juhendaja registreerib teema, aitab koostada ajakava, kohtub õpilasega vähemalt neli korda õppeaastas, annab tagasisidet, otsustab kaitsmisele lubamise ja täidab Lisa 5. Juhendaja ei ole töö autor ega kuulu oma juhendatava töö kaitsmiskomisjoni.")
point(doc, "4.4.", "Klassijuhataja tutvustab loovtöö liike ja kontrollib 20. oktoobril, et igal õpilasel on teema ja juhendaja. Õppejuht koordineerib loovtöid ja korraldab kaitsmise. Direktor kinnitab kaitsmis- ja apellatsioonikomisjoni.")

h1(doc, "5. Akadeemiline ausus, andmekaitse ja tehisaru")
point(doc, "5.1.", "Võõrastele mõtetele, andmetele, piltidele ja koodile viidatakse APA 7 lihtsustatud kujul. Plagiaadi korral ei lubata tööd kaitsmisele enne selle parandamist.")
point(doc, "5.2.", "Uuringus osalemine on vabatahtlik. Küsimustiku või intervjuu kava kooskõlastab juhendaja. Isikuandmeid kogutakse ainult vältimatul juhul ja tuvastatavaid fotosid kasutatakse ainult nõusolekul, alaealise puhul ka vanema nõusolekul.")
point(doc, "5.3.", "Tehisaru kasutamine on lubatud juhendaja teadmisel ja see kirjeldatakse (Lisa 8). Tehisaru loodud teksti ei esitata enda omana; õpilane peab oskama selgitada iga oma töö osa.")

h1(doc, "6. Kaitsmine")
point(doc, "6.1.", "Kaitsmine on avalik ettekanne kaitsmiskomisjoni ees: üksi tehtud töö puhul kuni 5 minutit, rühmatöö puhul kuni 8 minutit, millele järgneb kuni 5 minutit küsimusi. Rühmatöös esineb iga liige.")
point(doc, "6.2.", "Esitluse vorm ja liigi erisused on liigijuhendis, ettekande soovituslik ülesehitus Lisas 7.")

h1(doc, "7. Hindamine")
point(doc, "7.1.", "Loovtööd hinnatakse mitteeristavalt (arvestatud / mittearvestatud) kahes etapis:")
table(doc, [("Etapp", "Hindaja", "Mida hinnatakse", "Punktid"),
            ("1", "Juhendaja (Lisa 5)", "Töö valmimise protsess; kirjalik töö (digiloovtöös wiki)", "20 + 20"),
            ("2", "Kaitsmiskomisjon (Lisa 6)", "Töö sisu ja tulemus; esitlus ja küsimustele vastamine", "20 + 20")], [1.6, 4.4, 7.4, 2.6])
point(doc, "7.2.", "Töö on arvestatud, kui õpilane saab nii juhendajalt kui ka kaitsmiskomisjonilt vähemalt 20 punkti 40-st ehk kokku vähemalt 40 punkti 80-st.")
point(doc, "7.3.", "Võistlustöö (liik F) puhul punkte ei anta. Kaitsmiskomisjon otsustab diplomi või tõendi ja võistlustöö alusel, kas töö on arvestatud.")
point(doc, "7.4.", "Rühmatöös hinnatakse iga liiget eraldi. Tulemus kantakse kooli infosüsteemi ja arvestatud loovtöö teema märgitakse põhikooli lõputunnistusele.")

h1(doc, "8. Apellatsioon ja järelkaitsmine")
point(doc, "8.1.", "Hindamisega mittenõustumisel esitab õpilane või vanem kirjaliku apellatsiooni kaitsmiskomisjoni esimehele 3 tööpäeva jooksul. Direktori moodustatud apellatsioonikomisjon teeb otsuse 5 tööpäeva jooksul.")
point(doc, "8.2.", "Mittearvestatud või kaitsmata töö puhul määrab juhendaja parandustähtaja ja töö kaitstakse järelkaitsmisel mais. Viimane kaitsmisvõimalus on 9. klassis.")

h1(doc, "9. Lisad")
point(doc, "9.1.", "Lisad on täidetavad Word-failid. Pealkiri on allalaadimislink.").paragraph_format.keep_with_next = True
for n, name, f in LISAD:
    p = para(doc, f"Lisa {n}. ", ("link", name, DL + f), after=2)
    p.paragraph_format.left_indent = Cm(0.9)
    p.paragraph_format.keep_with_next = n < len(LISAD)

doc.core_properties.title = TITLE
doc.core_properties.author = ""
doc.save(OUT)
print("saved", OUT)
