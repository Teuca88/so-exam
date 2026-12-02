# -*- coding: utf-8 -*-
"""Generează documentul proiectului (DOCX), apoi se convertește în DOC cu LibreOffice.
Rulare (din folderul proiect-crp): python3 scripts/genereaza_document.py
"""
import os
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_COLOR_INDEX
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import docx.opc.constants

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
IMG = os.path.join(BASE, "imagini")

CLIP_URL = "https://www.youtube.com/watch?v=-G5cpPLVdk0"
CLIP_TITLU = "Onboard: Bianca Benchea, Dacia Logan - West Competition Racing Cup"
CANAL_URL = "https://www.youtube.com/@romaniaculturecars3742/videos"
FONT = "Times New Roman"

doc = Document()
for s in doc.sections:
    s.top_margin = s.bottom_margin = Cm(2.5)
    s.left_margin = Cm(3)
    s.right_margin = Cm(2)


def set_font(style, size=12, bold=None, color=None):
    style.font.name = FONT
    style.font.size = Pt(size)
    rpr = style.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(a), FONT)
    for a in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
        if rfonts.get(qn(a)) is not None:
            del rfonts.attrib[qn(a)]
    if bold is not None:
        style.font.bold = bold
    if color is not None:
        style.font.color.rgb = color


set_font(doc.styles["Normal"], 12)
doc.styles["Normal"].paragraph_format.space_after = Pt(6)
doc.styles["Normal"].paragraph_format.line_spacing = 1.15
for name, size in (("Title", 22), ("Heading 1", 16), ("Heading 2", 14), ("Heading 3", 12)):
    set_font(doc.styles[name], size, bold=True, color=RGBColor(0x1B, 0x1B, 0x2F))
for name in ("List Bullet", "List Number", "Caption"):
    set_font(doc.styles[name], 12 if name != "Caption" else 10)
doc.styles["Caption"].font.italic = True
doc.styles["Caption"].font.color.rgb = RGBColor(0x40, 0x40, 0x40)


# ---------- utilitare ----------
def add_runs(p, parts):
    """parts: str sau listă de (text, tip). tip: None | 'b' | 'i' | 'ph' (placeholder) | ('link', url)"""
    if isinstance(parts, str):
        parts = [(parts, None)]
    for text, kind in parts:
        if isinstance(kind, tuple) and kind[0] == "link":
            add_link(p, text, kind[1])
            continue
        r = p.add_run(text)
        if kind == "b":
            r.bold = True
        elif kind == "i":
            r.italic = True
        elif kind == "bi":
            r.bold = r.italic = True
        elif kind == "ph":
            r.bold = True
            r.font.highlight_color = WD_COLOR_INDEX.YELLOW
    return p


def para(parts, align=None, style=None):
    p = doc.add_paragraph(style=style)
    if align == "j":
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    elif align == "c":
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    return add_runs(p, parts)


def bullet(parts):
    return para(parts, style="List Bullet")


def ph(text):
    return (f"[DE COMPLETAT: {text}]", "ph")


def add_link(p, text, url):
    part = p.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    h = OxmlElement("w:hyperlink")
    h.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    rf = OxmlElement("w:rFonts")
    for a in ("w:ascii", "w:hAnsi", "w:cs"):
        rf.set(qn(a), FONT)
    rpr.append(rf)
    c = OxmlElement("w:color")
    c.set(qn("w:val"), "0563C1")
    rpr.append(c)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rpr.append(u)
    new_run.append(rpr)
    t = OxmlElement("w:t")
    t.text = text
    t.set(qn("xml:space"), "preserve")
    new_run.append(t)
    h.append(new_run)
    p._p.append(h)
    return h


def link(url, text=None):
    return (text or url, ("link", url))


def h1(text, new_page=True):
    if new_page:
        doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
    return doc.add_heading(text, level=1)


def h2(text):
    return doc.add_heading(text, level=2)


def h3(text):
    return doc.add_heading(text, level=3)


FIG = [0]


def image(path, width_cm, caption):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(path, width=Cm(width_cm))
    FIG[0] += 1
    c = doc.add_paragraph(f"Figura {FIG[0]}. {caption}", style="Caption")
    c.alignment = WD_ALIGN_PARAGRAPH.CENTER


def placeholder_box(text, height_lines=6):
    """Casetă (tabel cu o celulă) pentru o captură de ecran care trebuie inserată."""
    t = doc.add_table(rows=1, cols=1)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = t.rows[0].cells[0]
    cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    for _ in range(height_lines // 2):
        cell.add_paragraph()
    p = cell.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_runs(p, [ph(text)])
    for _ in range(height_lines // 2):
        cell.add_paragraph()
    FIG[0] += 1
    c = doc.add_paragraph(f"Figura {FIG[0]}. {text.split(' (')[0]}", style="Caption")
    c.alignment = WD_ALIGN_PARAGRAPH.CENTER


def table(header, rows, widths=None):
    t = doc.add_table(rows=1, cols=len(header))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(header):
        c = t.rows[0].cells[i]
        c.paragraphs[0].add_run(h).bold = True
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:fill"), "D9D9E8")
        c._tc.get_or_add_tcPr().append(shd)
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            add_runs(cells[i].paragraphs[0], v if isinstance(v, list) else [(v, None)] if isinstance(v, str) else [v])
    if widths:
        fix_widths(t, widths)
    # rândul de antet se repetă pe pagina următoare
    trpr = t.rows[0]._tr.get_or_add_trPr()
    th = OxmlElement("w:tblHeader")
    th.set(qn("w:val"), "true")
    trpr.append(th)
    doc.add_paragraph()
    return t


def fix_widths(t, widths):
    t.autofit = False
    grid = t._tbl.tblGrid
    for i, gc in enumerate(grid.findall(qn("w:gridCol"))):
        gc.set(qn("w:w"), str(int(widths[i] * 567)))
    for row in t.rows:
        for i, w in enumerate(widths):
            row.cells[i].width = Cm(w)


# =====================================================================
# PAGINA DE TITLU
# =====================================================================
para([("ACADEMIA DE STUDII ECONOMICE DIN BUCUREȘTI", "b")], "c")
para([("Disciplina: Comunicare și Relații Publice (CRP)", None)], "c")
para([("Program de master: ", None), ph("programul de master")], "c")
for _ in range(5):
    doc.add_paragraph()
para([("PROIECT 2 – PROIECT INDIVIDUAL", "b")], "c")
t = doc.add_paragraph(style="Title")
t.alignment = WD_ALIGN_PARAGRAPH.CENTER
t.add_run("„PR Creativ pentru promovarea unui clip YouTube”")
para([("Clipul promovat: ", "b"), link(CLIP_URL, CLIP_TITLU)], "c")
para([("Canal: Romania Culture Cars", "i")], "c")
for _ in range(6):
    doc.add_paragraph()
para([("Masterand(ă): ", "b"), ph("Nume, Prenume")], "c")
para([("Grupa: ", "b"), ph("grupa")], "c")
para([("Data susținerii la seminar: ", "b"), ph("data seminarului")], "c")
for _ in range(4):
    doc.add_paragraph()
para([("București, 2026", None)], "c")

# =====================================================================
# CUPRINS
# =====================================================================
h1("Cuprins")
for line in [
    "1. Introducere",
    "2. Rolul masterandului de PR",
    "3. Analiza contextului",
    "4. Obiective de comunicare",
    "5. Activități practice (A. Promovare digitală; B. Conținut creativ; C. Interacțiune cu publicul; "
    "D. Materiale vizuale; E. Networking și mass-media)",
    "6. Evaluarea rezultatelor",
    "7. Propuneri și recomandări",
    "Bibliografie și resurse",
]:
    para(line)

# =====================================================================
# 1. INTRODUCERE
# =====================================================================
h1("1. Introducere")
h2("1.1. Alegerea clipului")
para("Clipul primit pentru campania de relații publice este:", "j")
bullet([("Titlu: ", "b"), (CLIP_TITLU, None)])
bullet([("Link: ", "b"), link(CLIP_URL)])
bullet([("Canal: ", "b"), link(CANAL_URL, "Romania Culture Cars")])
bullet([("Durată: ", "b"), ("2:17 minute (conform listării YouTube)", None)])
bullet([("Data publicării: ", "b"), ("YouTube o afișează ca „acum 9 luni” la data de 02.12.2026; data exactă: ", None),
        ph("data exactă a publicării, de sub clip")])
bullet([("Format: ", "b"), ("„onboard”, adică înregistrare cu o cameră montată în mașina de concurs, care arată pista "
        "și acțiunile pilotei din perspectiva ei.", None)])
para([("Clipul a fost alocat prin grupul de WhatsApp al seriei, conform regulii „Primul venit, primul servit”: ", None),
      ph("data mesajului / confirmarea alocării")], "j")

h2("1.2. Prezentarea temei")
para("Clipul prezintă, timp de 2 minute și 17 secunde, o secvență de concurs filmată din habitaclul unui Dacia Logan "
     "de curse condus de Bianca Benchea, pilot al echipei West Competition Racing, în competiția numită în titlu "
     "„West Competition Racing Cup”. Descrierea clipului, așa cum apare în rezultatele de căutare YouTube, este "
     "scurtă și în limba engleză: „Hello guys and welcome to another video. Here we have an onboard with Bianca "
     "Benchea in Dacia Logan. Let's see how it goes!”", "j")
para("Tema clipului este motorsportul de circuit accesibil, ilustrat prin clasa Logan Cup. Seria Logan Cup a pornit "
     "în Germania, dintr-un concept ADAC, ca soluție de debut pe circuit pentru piloții cu buget redus (Turații, "
     "2006). Revista germană AUTO BILD descria Logan-ul de Cupă drept cea mai ieftină mașină de curse de circuit din "
     "Germania (2008). În România, Logan Cup se aleargă pe Motorpark România și pe Transilvania Motor Ring, "
     "iar vârsta minimă de participare este de 13 ani (auto motor und sport, 2025).", "j")
para("Pilota din clip are rezultate în sezonul 2026. În Sprint Series, Bianca Benchea a terminat pe locul 2 la Logan "
     "Cup în etapa 1, pe Motorpark România, după coechipierul ei Mark Sipoș. A făcut, de asemenea, dubla echipei "
     "West Competition Racing în etapa 2 și a urcat pe podiumul final în etapa 4 (RPM Racing Ro, 2026). Canalul "
     "Romania Culture Cars i-a dedicat și un interviu în seria „Female Racing Drivers” (episodul 26).", "j")
para([("Ce se vede în clip: ", "b"),
      ph("după vizionare, 3–5 rânduri: circuitul, numărul de tururi, momente-cheie (depășiri, frânări, lupte "
         "roată la roată), condițiile (uscat/ploaie), finalul secvenței")], "j")
para([("Notă metodologică: ", "i"),
      ("titlul, durata și începutul descrierii provin din listările publice YouTube. Pagina clipului nu a putut fi "
       "citită automat, așa că descrierea secvenței propriu-zise se completează după vizionare. Nu am putut "
       "confirma din surse dacă „West Competition Racing Cup” este numele unei etape din Sprint Series sau al unui "
       "eveniment separat.", "i")], "j")

h2("1.3. Situația inițială a clipului (înainte de campanie)")
para("Capturile de ecran de mai jos documentează punctul de pornire al campaniei și sunt baza evaluării din "
     "capitolul 6.", "j")
placeholder_box("Captura de ecran 1 – numărul de vizualizări înainte de campanie (cu data și ora vizibile)")
placeholder_box("Captura de ecran 2 – like-uri, dislike-uri și comentarii înainte de campanie")
table(["Indicator", "Valoare inițială", "Data și ora capturii"], [
    ["Vizualizări (views)", [ph("nr.")], [ph("data/ora")]],
    ["Like-uri", [ph("nr.")], [ph("data/ora")]],
    ["Dislike-uri", [ph("nr. (YouTube nu mai afișează public dislike-urile; dacă nu apar, scrie „indisponibil public”)")], [ph("data/ora")]],
    ["Comentarii", [ph("nr.")], [ph("data/ora")]],
], widths=[5, 6, 5])

# =====================================================================
# 2. ROLUL MASTERANDULUI DE PR
# =====================================================================
h1("2. Rolul masterandului de PR")
h2("2.1. PR personal al clipului")
para("În cadrul proiectului, masterandul devine PR personal al clipului primit: planifică, creează și "
     "difuzează mesajele, monitorizează reacțiile publicului și evaluează rezultatele.", "j")
h2("2.2. Definirea misiunii")
para([("Misiunea campaniei: ", "b"),
      ("creșterea vizibilității clipului „Onboard: Bianca Benchea, Dacia Logan – West Competition Racing Cup” și "
       "informarea publicului despre motorsportul de circuit accesibil din România (Logan Cup), prin creșterea "
       "indicatorilor de audiență cu ", None),
      ("minimum 100 de vizualizări, precum și a numărului de like-uri și comentarii", "b"),
      (", într-o perioadă de promovare de ", None), ph("nr. de zile, de ex. 7–10 zile"), (".", None)], "j")
para("Avantajul clipului este durata scurtă (2:17), deci un cost mic de atenție pentru privitor. Dezavantajul este "
     "lipsa unei povești explicite. Campania compensează prin context: cine conduce, ce mașină este și de ce "
     "contează.", "j")
h2("2.3. Analiza publicului-țintă")
table(["Segment", "Profil", "Ce îl motivează", "Canale prioritare"], [
    ["Tineri 16–25 de ani (public primar)", "Liceeni și studenți pasionați de mașini, sim-racing, jocuri de curse",
     "Senzația de viteză, perspectiva „din cockpit”, faptul că poți începe de la 13 ani", "TikTok, Instagram, WhatsApp"],
    ["Șoferi de Dacia / Logan", "Proprietari de Logan, membri ai cluburilor de marcă",
     "Curiozitatea de a vedea „mașina pe care o știu” la limită pe circuit", "Grupuri de Facebook, forumuri"],
    ["Comunitatea de motorsport", "Fani și participanți la Sprint Series, RES, track-day-uri",
     "Piloți și echipe pe care îi cunosc, rezultate naționale", "Grupuri de Facebook, Instagram"],
    ["Fete și femei interesate de sport", "Tinere care urmăresc sporturi „atipice”",
     "Un exemplu concret de pilotă pe podium", "Instagram, Facebook"],
    ["Mediul academic și profesional", "Colegi de master, rețeaua LinkedIn",
     "Comunicare, marketing sportiv, egalitate de gen", "LinkedIn"],
], widths=[3.5, 4.5, 4.5, 3.5])
para("Mesajul-cheie, valabil pentru toate segmentele: „Urcă la bord: 2 minute la limită într-un Dacia Logan.” "
     "Tonul este energic și accesibil. Accentul cade pe experiența onboard și pe ideea că motorsportul de circuit "
     "nu e rezervat celor cu bugete mari.", "j")

# =====================================================================
# 3. ANALIZA CONTEXTULUI
# =====================================================================
h1("3. Analiza contextului")
para("Subiectul este relevant din trei motive. Primul: Dacia Logan este una dintre cele mai cunoscute mașini din "
     "România, iar transformarea ei în mașină de curse creează un contrast atractiv. Al doilea: Logan Cup este o "
     "clasă de acces în motorsportul de circuit, prezentă în competițiile naționale de anduranță și sprint "
     "(Newsweek România, 2021; 100% Sport, 2021; RPM Racing Ro, 2026). Al treilea: o pilotă pe podium într-o "
     "clasă mixtă se leagă de dezbaterea internațională despre femeile din motorsport. Potrivit lui Susie Wolff, "
     "participarea femeilor pe pistă nu a depășit niciodată 5% (Autosport, 2025).", "j")
para("Formatul onboard are propriul public, pentru că oferă perspectiva pilotului, imposibil de obținut din tribună. "
     "De aceea, Formula 1 folosește nouă camere pe fiecare monopost (Motor1, 2024).", "j")

h2("3.1. Videoclipuri similare din România și din străinătate")
para("Datele de publicare sunt cele afișate de YouTube (relative) la data consultării, 02.12.2026.", "j")
table(["Videoclip", "Canal / țară", "Publicat", "Relevanță"], [
    [[link("https://www.youtube.com/watch?v=I-bPuoDrW1E", "Official Track Record – Dacia Logan Cup – Motorpark Romania Clockwise – Mark Sipos")],
     "West Competition Racing / România", "acum ~2 săpt.", "Onboard din aceeași echipă și clasă, cu tur record; poate fi folosit pentru cross-promovare."],
    [[link("https://www.youtube.com/watch?v=fQUtNe-GzGs", "Onboard Hotlap: Dacia Logan Cup at MotorPark Romania 2:11.541")],
     "Alex Cascatau / România", "acum ~5 ani", "Același format (tur onboard), același circuit."],
    [[link("https://www.youtube.com/watch?v=dGhMyPuPICE", "David Nicolaie – Onboard Logan Cup | Track Day Târgu Mureș (2025)")],
     "davidnicolaie.racing / România", "acum ~1 an", "Onboard Logan Cup cu un pilot de 14 ani; arată accesul tinerilor."],
    [[link("https://www.youtube.com/watch?v=qdyLlWGrjs4", "Female Racing Drivers: Episode 26 – Benchea Bianca")],
     "Romania Culture Cars / România", "acum ~1 an", "Interviul cu aceeași pilotă; completează onboard-ul cu povestea ei."],
    [[link("https://www.youtube.com/watch?v=uOk6qGss6mE", "Dacia Logan Cup 87ps Onboard Oschersleben")],
     "Luca Alpert / Germania", "acum ~7 ani", "Onboard din seria germană Logan Cup, cu un pilot de 16 ani."],
    [[link("https://www.youtube.com/watch?v=Gx5o-m0UGC8", "Dacia Logan – „Romanian dance” on Grobnik circuit (onboard)")],
     "Davor Sertić Racing / Croația", "acum ~6 ani", "Logan de circuit în străinătate, același format onboard."],
], widths=[5.5, 3.5, 2.5, 4.5])

h2("3.2. Articole din surse credibile")
arts = [
    ("Dacia Logan Cup in Romania", "Turații.ro", "30.11.2006",
     "https://www.turatii.ro/2006/11/30/dacia-logan-cup-in-romania/",
     "Prezintă conceptul ADAC: Logan 1.6 MPI de 90 CP, preț de 11.500 euro (circuit), minimum 20 de mașini pe cursă, "
     "curse de patru ore cu echipe de 2–4 piloți."),
    ("LIVE FOTO: Cupa Dacia Logan, prima cursa", "AutoMarket.ro", "23.08.2008",
     "https://www.automarket.ro/stiri/live-foto-cupa-dacia-logan-prima-cursa-14250.html",
     "Prima cursă a Cupei Dacia Logan la Bucharest Challenge 2008, cu mulți piloți români și numeroase depășiri."),
    ("LIVE FOTO: Spectacol de zile mari in Cupa Logan", "AutoMarket.ro", "24.08.2008",
     "https://www.automarket.ro/stiri/live-foto-spectacol-de-zile-mari-in-cupa-logan-14267.html",
     "Ultima cursă Logan Cup de la Bucharest Challenge 2008; pe grilă a fost și Roxana Ciuhulescu."),
    ("Iulian Bontea, fiului lui Chef Sorin Bontea, campion național de anduranță în „Logan Cup”", "Newsweek România", "15.11.2021",
     "https://newsweek.ro/sport/iulian-bontea-fiului-lui-chef-sorin-bontea-campion-national-de-anduranta-in-logan-cup",
     "Confirmă Logan Cup ca clasă a Campionatului Național de Anduranță (RES); format nou în 2021."),
    ("West Competition Racing câștigă prima etapă RES Touring din istorie", "100% Sport", "22.04.2021",
     "https://100sport.ro/2021/04/22/west-competition-racing-castiga-prima-etapa-res-touring-din-istorie",
     "Prezintă echipa din clip (fondată de Alexandru Șiclovan) și lupta celor șapte mașini Logan Cup pe Motorpark România."),
    ("Sprint Series 2026, Rezumat Etapa 1 – Motorpark România", "RPM Racing Ro (blog de specialitate)", "23.03.2026",
     "https://rpmracingro.wordpress.com/2026/03/23/sprint-series-2026-rezumat-etapa-1-motorpark-romania/",
     "La Logan Cup, Mark Sipoș (West Competition Racing) câștigă toate cele 4 manșe, iar Bianca Benchea termină pe locul 2."),
    ("Sprint Series 2026, Rezumat Etapa 2 – Motorpark România", "RPM Racing Ro (blog de specialitate)", "28.05.2026",
     "https://rpmracingro.wordpress.com/2026/05/28/sprint-series-2026-rezumat-etapa-2-motorpark-romania/",
     "Dublă West Competition Racing la Logan Cup, prin Mark Sipoș și Bianca Benchea."),
    ("Sprint Series 2026, Rezumat Etapa 4 – Motorpark România", "RPM Racing Ro (blog de specialitate)", "09.08.2026",
     "https://rpmracingro.wordpress.com/2026/08/09/sprint-series-2026-rezumat-etapa-4-motorpark-romania/",
     "Bianca Benchea urcă pe podiumul final la Logan Cup."),
    ("Tracktest: Dacia Logan Cup, die flotte Sparbüchse", "AUTO BILD (Germania)", "22.08.2008",
     "https://www.autobild.de/artikel/tracktest-dacia-logan-cup-769519.html",
     "Test pe circuitul Oschersleben: cea mai ieftină mașină de curse de circuit din Germania, aproximativ 87 CP, "
     "11.841 euro gata de cursă, vârsta minimă 16 ani."),
    ("Dacia im Motorsport: Was sonst außer 24h Nürburgring?", "auto motor und sport (Germania)", "20.07.2025",
     "https://www.auto-motor-und-sport.de/formel-1/dacia-motorsport-logan-nuerburgring-rallye-dakar/",
     "Prezintă programele Dacia în motorsport; Logan Cup în România: șapte evenimente pe sezon, Motorpark România și "
     "Transilvania Motor Ring, de la 13 ani."),
    ("Feeling the effects – the impact of F1 Academy", "Autosport (Marea Britanie)", "18.03.2025",
     "https://www.autosport.com/F1-Academy/news/feeling-the-effects-the-impact-of-f1-academy/10704601/",
     "Susie Wolff: participarea femeilor pe pistă nu a depășit niciodată 5%."),
    ("The Science Behind Formula 1 Onboard Cameras Is Fascinating", "Motor1.com (internațional)", "17.08.2024",
     "https://www.motor1.com/news/730221/f1-onboard-cameras-explained/",
     "Explică tehnologia camerelor onboard: nouă camere pe fiecare monopost de F1, inclusiv în casca pilotului."),
]
table(["Articol", "Sursă", "Data", "Idee principală"],
      [[[link(u, t)], s, d, idee] for t, s, d, u, idee in arts], widths=[5, 3, 2.6, 5.4])
para("Concluzie: presa românească tratează Logan Cup ca pe o clasă de acces cu tradiție (din 2006–2008 până în "
     "prezent), iar presa internațională confirmă formula „motorsport ieftin” și interesul pentru perspectiva "
     "onboard. Campania va folosi trei unghiuri: experiența (urcă la bord), accesibilitatea (de la 13 ani, buget "
     "redus) și performanța pilotei (podium în 2026).", "j")

# =====================================================================
# 4. OBIECTIVE
# =====================================================================
h1("4. Obiective de comunicare")
h2("4.1. Obiectivul 1 – Creșterea vizibilității")
para([("Creșterea numărului de vizualizări ale clipului cu ", None), ("minimum 100", "b"),
      (" față de valoarea inițială și obținerea de distribuiri ale postărilor de promovare, în perioada ", None),
      ph("data de început – data de final a promovării"), (".", None)], "j")
para("Indicatori: vizualizări (captură înainte/după), distribuiri ale postărilor proprii, vizualizări ale "
     "story-urilor și ale clipului TikTok.", "j")
h2("4.2. Obiectivul 2 – Creșterea nivelului de informare și a interacțiunii")
para("Informarea publicului despre Logan Cup ca formă accesibilă de motorsport și despre performanța pilotei, plus "
     "stimularea comentariilor sub clip (de exemplu, prin întrebarea „Ce timp pe tur crezi că face un Logan de "
     "curse?”), astfel încât interesul să se extindă și la alte persoane din audiența potențială.", "j")
para("Indicatori: like-uri și comentarii pe YouTube, voturi la sondaj, reacții și comentarii la postări și în grupuri.", "j")
h2("4.3. Obiective SMART – sinteză")
table(["Obiectiv", "Indicator", "Țintă", "Termen"], [
    ["Vizibilitate", "Vizualizări YouTube", "+100 (minim)", [ph("data finală")]],
    ["Vizibilitate", "Distribuiri ale postărilor", [ph("țintă proprie, de ex. 10")], [ph("data finală")]],
    ["Interacțiune", "Like-uri YouTube", [ph("țintă proprie, de ex. +20")], [ph("data finală")]],
    ["Interacțiune", "Comentarii YouTube", [ph("țintă proprie, de ex. +10")], [ph("data finală")]],
    ["Informare", "Voturi la sondaj", [ph("țintă proprie, de ex. 30")], [ph("data finală")]],
], widths=[3, 4.5, 4.5, 4])

# =====================================================================
# 5. ACTIVITĂȚI PRACTICE
# =====================================================================
h1("5. Activități practice")
h2("A. Promovare digitală")
h3("A.1. Plan de distribuire pe rețele")
table(["Rețea", "Format", "Mesaj / unghi", "Moment recomandat"], [
    ["Instagram", "Postare (poster) + story cu sticker de link, quiz și sondaj", "Experiență: „Urcă la bord”",
     "Ziua 1, seara (19:00–21:00)"],
    ["TikTok", "Clip vertical 9:16 (cadrul de story + text pe ecran)", "Hook: „Ai stat vreodată la volanul unui Logan de curse?”",
     "Ziua 2, seara"],
    ["Facebook (profil)", "Postare cu poster + link", "Informativ: ce este Logan Cup, cine e pilota", "Ziua 1"],
    ["Facebook (grupuri)", "Mesaj de distribuire + link", "Nișă: Logan pe circuit, motorsport românesc", "Zilele 2–5"],
    ["LinkedIn", "Postare educativă + infografic", "Motorsport accesibil; proiect de master", "Ziua 3, dimineața"],
    ["WhatsApp", "Mesaj direct + status", "Personal: „2 minute, un view și un comentariu?”", "Ziua 1 și ziua 4 (reamintire)"],
], widths=[3, 4.5, 5, 3.5])
para([("Rețele folosite efectiv și data postării: ", "b"), ph("lista rețelelor + data fiecărei postări + linkul postării")], "j")
h3("A.2. Posterul digital")
para("Posterul transmite mesajul-cheie, linkul scurt al clipului și un cod QR care duce direct la clip. Elementele "
     "grafice (volan sport, steag în carouri, linii de viteză) sunt desenate vectorial, fără logo-uri de branduri "
     "și fără imagini cu persoane reale.", "j")
image(os.path.join(IMG, "poster.png"), 11.5, "Poster digital al campaniei, cu mesaj-cheie, link și cod QR spre clip (realizare proprie)")
h3("A.3. Story Instagram / TikTok (9:16)")
para("Cadrul vertical pornește de la o întrebare adresată direct privitorului și lasă loc stickerului de link de pe "
     "Instagram. Pe TikTok, același cadru poate fi folosit ca fundal pentru un clip scurt, cu text animat sau, cu "
     "acordul canalului, cu câteva secunde din onboard.", "j")
image(os.path.join(IMG, "story.png"), 7.5, "Cadru vertical 9:16 pentru story Instagram / TikTok (realizare proprie)")
placeholder_box("Captura de ecran cu story-ul publicat și numărul de vizualizări ale story-ului")

h2("B. Conținut creativ")
h3("B.1. Slogan pentru campanie")
para("Au fost formulate trei variante:", "j")
bullet([("„Urcă la bord: 2 minute la limită într-un Dacia Logan.” ", "b"), ("(VARIANTA ALEASĂ)", "b")])
bullet("„Mașina pe care o știi. Viteza pe care n-o știi.”")
bullet("„Pe pistă nu contează cine ești, ci cum conduci.”")
para("Varianta aleasă este prima, pentru că descrie exact ce primește privitorul (o experiență onboard scurtă), "
     "conține un îndemn la acțiune și numește mașina pe care toată lumea o recunoaște. A doua variantă stă la baza "
     "vizualului educativ, iar a treia este folosită în postarea despre pilotă.", "j")
h3("B.2. Mini-comunicat de presă")
para([("COMUNICAT DE PRESĂ", "b")], "c")
para([("Pentru difuzare imediată · București, ", "i"), ph("data")], "c")
para([("Urcă la bord într-un Dacia Logan de curse: onboard cu Bianca Benchea, pilot West Competition Racing", "b")], "c")
para([("Canalul YouTube Romania Culture Cars a publicat clipul „Onboard: Bianca Benchea, Dacia Logan – West "
       "Competition Racing Cup”, o secvență de 2 minute și 17 secunde filmată din habitaclul mașinii de concurs. "
       "Privitorii văd circuitul prin ochii pilotei: ", None), ph("1–2 momente-cheie din clip"), (".", None)], "j")
para("Bianca Benchea concurează în clasa Logan Cup pentru echipa West Competition Racing. În sezonul 2026 al Sprint "
     "Series a terminat pe locul 2 în etapa de deschidere de la Motorpark România și a urcat din nou pe podium în "
     "etapele următoare.", "j")
para("Logan Cup este una dintre cele mai accesibile clase din motorsportul de circuit. Seria a pornit în 2006 dintr-un "
     "concept ADAC, iar în România se poate concura de la 13 ani, pe Motorpark România și Transilvania Motor Ring.", "j")
para([("Clipul poate fi urmărit gratuit aici: ", None), link(CLIP_URL)], "j")
para([("Despre Romania Culture Cars: ", "b"),
      ("canal YouTube dedicat motorsportului românesc, cu serii precum „Romanian Checkered Flag”, „Female Racing "
       "Drivers”, „Next Generation” și clipuri onboard din competițiile naționale.", None)], "j")
para([("Contact: ", "b"), ph("Nume Prenume, masterand(ă) ASE – PR al campaniei, e-mail")], "j")

h3("B.3. Postări pentru social media")
posts = [
    ("Postarea 1 – informativă (Facebook / LinkedIn)",
     "🏁 Știai că Dacia Logan are și o variantă de curse, cu campionat propriu?\n\n"
     "În clasa Logan Cup din România concurează piloți de toate vârstele, inclusiv Bianca Benchea de la West "
     "Competition Racing, care a urcat pe podium în Sprint Series 2026.\n\n"
     "Romania Culture Cars a publicat un onboard de 2:17 cu ea la volan. Urcă la bord: 👇\n" + CLIP_URL + "\n\n"
     "#motorsport #LoganCup #DaciaLogan #RomaniaCultureCars #onboard #motorsportromania"),
    ("Postarea 2 – emoțională (Instagram / TikTok)",
     "Mașina pe care o știi. Viteza pe care n-o știi. 😮💨\n\n"
     "Pune căștile, dă fullscreen și urcă în locul pilotei: 2 minute și 17 secunde la limită într-un Logan de curse, "
     "cu Bianca Benchea la volan 🏁\n\n"
     "Link în bio / în story 🎥\n"
     "La ce viraj ai fi frânat tu? Spune-mi în comentarii 👇\n\n"
     "#onboard #racing #girlswhodrive #DaciaLogan #LoganCup #fyp"),
    ("Postarea 3 – educativă (Instagram carusel / LinkedIn)",
     "Știai că în Logan Cup din România poți concura de la 13 ani? 🤔 (auto motor und sport, 2025)\n\n"
     "Seria a pornit în 2006 dintr-un concept ADAC, ca soluție ieftină de debut pe circuit. Revista germană AUTO BILD "
     "spunea în 2008 că e cea mai ieftină mașină de curse de circuit din Germania.\n\n"
     "Iar pe pistă nu contează cine ești, ci cum conduci: Bianca Benchea a terminat pe locul 2 la Logan Cup în prima "
     "etapă a Sprint Series 2026. Vezi onboard-ul ei aici:\n" + CLIP_URL + "\n\n"
     "#stiaica #motorsport #LoganCup #educatie #sport #egalitateingen"),
]
for title, text in posts:
    para([(title, "b")])
    tb = doc.add_table(rows=1, cols=1)
    tb.style = "Table Grid"
    tb.rows[0].cells[0].paragraphs[0].add_run(text)
    doc.add_paragraph()

h2("C. Interacțiune cu publicul")
para("Sondajul se publică în story-uri Instagram (stickere „Quiz” / „Sondaj”) sau ca sondaj Facebook, înainte de "
     "distribuirea linkului, ca să stârnească curiozitatea. Răspunsul corect apare în story-ul următor, împreună "
     "cu linkul spre clip.", "j")
quiz = [
    ("1. Știai că Dacia Logan are o variantă de curse, cu o clasă proprie în campionatele naționale (Logan Cup)?",
     ["Da, știam", "Nu, habar n-aveam"], None),
    ("2. De la ce vârstă poți concura în Logan Cup din România?",
     ["13 ani", "18 ani", "21 de ani"], "13 ani (auto motor und sport, 2025)"),
    ("3. În ce an a apărut conceptul Logan Cup (în Germania)?",
     ["2006", "2012", "2020"], "2006 (Turații, 2006)"),
    ("4. Ți-ar plăcea să încerci un track day cu un Logan de curse?",
     ["Da, oricând!", "Poate", "Prefer să mă uit"], None),
]
for q, opts, ans in quiz:
    para([(q, "b")])
    for o in opts:
        bullet(o)
    if ans:
        para([("Răspuns corect: ", "i"), (ans, "i")])
para([("Rezultatele sondajului: ", "b"), ph("nr. total de voturi și procentul pentru fiecare variantă + captură de ecran")], "j")
placeholder_box("Captura de ecran cu rezultatele sondajului")
para([("Persoane cu care s-a interacționat direct (mesaje, comentarii, răspunsuri): ", "b"), ph("număr și exemple")], "j")

h2("D. Materiale vizuale")
h3("D.1. Infografic")
para("Infograficul sintetizează patru informații-cheie despre clip și despre clasa Logan Cup, cu sursa fiecăreia.", "j")
image(os.path.join(IMG, "infografic.png"), 12, "Infografic: „Logan Cup în 4 repere” (realizare proprie)")
h3("D.2. Vizual educativ (meme „Același model de mașină”)")
para("Vizualul folosește formatul „cum îl știi tu / cum îl știe ea” pentru a contrasta Logan-ul de zi cu zi cu cel de "
     "circuit, apoi transmite o informație verificată: în Logan Cup din România se poate concura de la 13 ani.", "j")
image(os.path.join(IMG, "meme.png"), 12, "Vizual educativ „Același model de mașină” (realizare proprie)")
para("Instrumente: imaginile au fost realizate în HTML/CSS și randate ca PNG cu Playwright, iar codul QR a fost generat "
     "cu biblioteca Python „qrcode”. Siluetele de mașină și volanul sunt desene generice, fără logo-uri de branduri "
     "și fără imagini cu persoane reale.", "j")

h2("E. Networking și mass-media")
h3("E.1. Comunități relevante identificate")
table(["Comunitate", "Tip", "De ce este relevantă", "Rezultat (după postare)"], [
    [[ph("grup Facebook al proprietarilor de Dacia Logan / club Dacia din România – numele exact")], "Grup Facebook",
     "Cel mai mare public care cunoaște mașina; contrastul „Logan de zi cu zi vs. Logan de curse” funcționează aici.",
     [ph("like-uri / comentarii / distribuiri")]],
    [[ph("grup Facebook de track day / Motorpark România / circuit")], "Grup Facebook",
     "Oameni care merg pe circuit și apreciază un onboard bun.", [ph("reacții")]],
    [[ph("grup Facebook de fani ai motorsportului românesc (Sprint Series, RES)")], "Grup Facebook",
     "Publicul care urmărește competițiile naționale și cunoaște piloții.", [ph("reacții")]],
    [[ph("comunitate de sim-racing din România (Facebook / Discord)")], "Grup / server",
     "Tineri pasionați de curse virtuale; onboard-ul seamănă cu ce văd în joc.", [ph("reacții")]],
    [[ph("grupul seriei de master / colegi ASE")], "Grup Facebook / WhatsApp",
     "Rețea proprie, cu potențial de vizualizări rapide.", [ph("reacții")]],
], widths=[4.5, 2.8, 5.2, 3.5])
para([("Notă: ", "i"), ("numele exacte ale grupurilor se aleg după o căutare pe Facebook, verificând că grupul este activ "
      "și că regulile lui permit linkuri.", "i")], "j")
para([("Cross-promovare recomandată: ", "b"),
      ("un mesaj politicos către echipa West Competition Racing și către pilotă, cu rugămintea de a distribui "
       "posterul sau story-ul, plus un comentariu sub interviul „Female Racing Drivers – Episode 26” care trimite "
       "spre onboard. Răspuns primit: ", None), ph("da/nu + captură")], "j")
h3("E.2. Mesajul de distribuire în grupuri")
tb = doc.add_table(rows=1, cols=1)
tb.style = "Table Grid"
tb.rows[0].cells[0].paragraphs[0].add_run(
    "Salutare! 🏁 Pentru cine e curios cum arată un Logan pe circuit, la limită: Romania Culture Cars are un onboard de "
    "2:17 cu Bianca Benchea (West Competition Racing) în Logan Cup.\n" + CLIP_URL + "\n"
    "Voi ați condus vreodată un Logan pe circuit? Ce timp pe tur credeți că face unul de curse?")
doc.add_paragraph()
placeholder_box("Capturi de ecran cu postările din grupuri și reacțiile primite")

# =====================================================================
# 6. EVALUAREA REZULTATELOR
# =====================================================================
h1("6. Evaluarea rezultatelor")
h2("6.1. Indicatori YouTube: înainte și după")
table(["Indicator", "Înainte (data)", "După (data)", "Diferență", "Țintă atinsă?"], [
    ["Vizualizări", [ph("nr. / dată")], [ph("nr. / dată")], [ph("după − înainte")], [ph("DA/NU (țintă +100)")]],
    ["Like-uri", [ph("nr.")], [ph("nr.")], [ph("dif.")], [ph("DA/NU")]],
    ["Dislike-uri", [ph("nr. sau „indisponibil”")], [ph("nr.")], [ph("dif.")], "–"],
    ["Comentarii", [ph("nr.")], [ph("nr.")], [ph("dif.")], [ph("DA/NU")]],
], widths=[3, 3.3, 3.3, 3.2, 3.2])
placeholder_box("Captura de ecran 3 – numărul de vizualizări după campanie")
placeholder_box("Captura de ecran 4 – like-uri și comentarii după campanie")
h2("6.2. Indicatori pe rețelele proprii")
table(["Canal", "Postare / acțiune", "Reacții", "Comentarii", "Distribuiri / vizualizări"], [
    ["Instagram", "Postare + story", [ph("nr.")], [ph("nr.")], [ph("nr.")]],
    ["TikTok", "Clip vertical", [ph("nr.")], [ph("nr.")], [ph("nr. vizualizări")]],
    ["Facebook", "Postare + grupuri", [ph("nr.")], [ph("nr.")], [ph("nr.")]],
    ["LinkedIn", "Postare educativă", [ph("nr.")], [ph("nr.")], [ph("nr. afișări")]],
    ["WhatsApp", "Mesaje directe + status", "–", [ph("nr. răspunsuri")], [ph("nr. vizualizări status")]],
    ["Sondaj", "Story / sondaj Facebook", [ph("nr. voturi")], "–", "–"],
], widths=[2.6, 3.8, 3, 3, 3.6])
h2("6.3. Persoane cu care s-a interacționat direct")
para([ph("numărul de persoane contactate direct (mesaje private, WhatsApp, discuții) și câte au confirmat vizionarea")], "j")
h2("6.4. Impact personal")
para([("Ce a funcționat: ", "b"), ph("ce postare, rețea sau mesaj a adus cele mai multe reacții și de ce credeți că a funcționat")], "j")
para([("Ce nu a funcționat: ", "b"), ph("ce canal sau mesaj a avut rezultate slabe și o explicație posibilă")], "j")
para([("Lecții învățate: ", "b"), ph("2–3 concluzii personale despre PR-ul digital")], "j")

# =====================================================================
# 7. PROPUNERI ȘI RECOMANDĂRI
# =====================================================================
h1("7. Propuneri și recomandări")
h2("7.1. Cum își poate crește canalul Romania Culture Cars vizibilitatea online")
for b in [
    [("Titluri și descrieri în limba română, cu context. ", "b"),
     ("Titlul actual nu spune unde și când a fost filmat clipul. O variantă mai bună: „Onboard Logan Cup – "
      "[circuit, etapă, an] – Bianca Benchea, West Competition Racing”. Descrierea ar putea include circuitul, etapa, "
      "rezultatul și linkuri spre interviul cu pilota.", None)],
    [("Onboard-uri cu suprapunere de date. ", "b"),
     ("Timpul pe tur, viteza și o hartă a circuitului afișate peste imagine fac un clip onboard mai ușor de urmărit "
      "pentru publicul larg.", None)],
    [("YouTube Shorts din onboard-uri. ", "b"),
     ("Fragmente verticale de 15–30 de secunde (o depășire, o frânare târzie), cu trimitere spre clipul complet.", None)],
    [("Colaborări încrucișate cu piloții și echipele. ", "b"),
     ("Fiecare pilot filmat primește un kit (poster, story, text) ca să distribuie clipul; canalul echipei West "
      "Competition Racing publică deja onboard-uri din aceeași clasă.", None)],
    [("Playlisturi tematice ", "b"), ("(„Onboard Logan Cup”, „Female Racing Drivers”) și ecrane de final care leagă "
      "onboard-ul de interviul cu același pilot.", None)],
    [("Calendar constant și fila Comunitate ", "b"), ("(sondaje de tipul „Ghicește timpul pe tur”).", None)],
]:
    bullet(b)
h2("7.2. Propuneri de video-uri noi")
for b in [
    [("Alte sporturi cu motor: ", "b"), ("karting pentru copii, motociclism (enduro, motocross), sim-racing comparat cu "
      "pista reală (același circuit, în joc și în realitate).", None)],
    [("Nautică: ", "b"), ("onboard pe o barcă cu motor sau pe un jet-ski de concurs, cu explicarea regulilor.", None)],
    [("Aeronautică: ", "b"), ("„Onboard în aer”: zbor cu un pilot de aviație sportivă, paralela între reflexele unui "
      "pilot de curse și ale unui pilot de avion.", None)],
    [("Q&A live: ", "b"), ("transmisiune în care un pilot comentează live propriul onboard și răspunde la întrebările "
      "publicului.", None)],
    [("Podcast: ", "b"), ("episoade audio cu piloții din Logan Cup despre costuri, primul an de concurs și pregătire.", None)],
    [("Seria „Cât costă să fii pilot?”: ", "b"), ("ghid transparent pentru tinerii care vor să înceapă în Logan Cup sau "
      "pe track-day-uri.", None)],
]:
    bullet(b)
h2("7.3. Idei creative pentru implicarea tinerilor și a pacienților")
para([("Tineri:", "b")])
for b in [
    "Provocarea „Bate timpul Biancăi”: tinerii încearcă același circuit în simulator și postează timpul cu un hashtag al campaniei; cei mai buni primesc un tur de circuit ca pasageri.",
    "Ziua porților deschise la boxe: elevi și studenți vizitează echipele din Logan Cup la o etapă și află cum se pregătește o mașină de curse.",
    "Caravana „De la 13 ani pe circuit”: prezentări în licee despre drumul de la karting la Logan Cup, cu accent pe diferența dintre pistă și drumul public.",
    "Mentorat: pilotele din Logan Cup devin mentore pentru fete care vor să înceapă în motorsport.",
]:
    bullet(b)
para([("Pacienți:", "b")])
for b in [
    "„Onboard pentru un zâmbet”: proiecții ale onboard-urilor cu ochelari VR în secții de pediatrie, ca experiență de evadare pentru copiii internați pe termen lung.",
    "Simulatoare de curse aduse în centre de recuperare, folosite ca exercițiu de coordonare și motivație, în parteneriat cu asociații de pacienți.",
    "Ture demonstrative în siguranță (taxi-ride) pentru pacienți în remisie și familiile lor, la etapele de campionat.",
    "Strângeri de fonduri: spațiu pe mașinile de Logan Cup sau căști semnate, licitate în scop caritabil.",
]:
    bullet(b)

# =====================================================================
# BIBLIOGRAFIE
# =====================================================================
h1("Bibliografie și resurse")
h2("Clipul analizat")
para([("Romania Culture Cars. ", None), (CLIP_TITLU + ". ", "i"), ("YouTube. ", None), link(CLIP_URL),
      (" (consultat la 02.12.2026)", None)])
para([("Romania Culture Cars – pagina canalului: ", None), link(CANAL_URL)])
h2("Articole și surse consultate")
for t_, s, d, u, _ in arts:
    para([(f"{s} ({d}). ", None), (t_ + ". ", "i"), link(u), (" (consultat la 02.12.2026)", None)])
h2("Videoclipuri similare")
for u, t_, c in [
    ("https://www.youtube.com/watch?v=I-bPuoDrW1E", "Official Track Record - Dacia Logan Cup - Motorpark Romania Clockwise - Mark Sipos", "West Competition Racing"),
    ("https://www.youtube.com/watch?v=fQUtNe-GzGs", "Onboard Hotlap: Dacia Logan Cup at MotorPark Romania 2:11.541", "Alex Cascatau"),
    ("https://www.youtube.com/watch?v=dGhMyPuPICE", "David Nicolaie – Onboard Logan Cup | Track Day Târgu Mureș (2025)", "davidnicolaie.racing"),
    ("https://www.youtube.com/watch?v=qdyLlWGrjs4", "Female Racing Drivers: Episode 26 - Benchea Bianca", "Romania Culture Cars"),
    ("https://www.youtube.com/watch?v=uOk6qGss6mE", "Dacia Logan Cup 87ps Onboard Oschersleben", "Luca Alpert"),
    ("https://www.youtube.com/watch?v=Gx5o-m0UGC8", "Dacia Logan - \"Romanian dance\" on Grobnik circuit (onboard)", "Davor Sertić Racing"),
]:
    para([(f"{c}. ", None), (t_ + ". ", "i"), ("YouTube. ", None), link(u)])
h2("Instrumente folosite")
for b in [
    [("Playwright (randare HTML → PNG): ", None), link("https://playwright.dev")],
    [("Biblioteca Python qrcode (generare cod QR): ", None), link("https://pypi.org/project/qrcode/")],
    [("python-docx și LibreOffice (redactarea și conversia documentului): ", None), link("https://www.libreoffice.org")],
    [("Rețele folosite în campanie: Instagram, TikTok, Facebook, LinkedIn, WhatsApp; ", None), ph("alte instrumente folosite efectiv, de ex. Canva, CapCut")],
]:
    bullet(b)

import datetime
cp = doc.core_properties
cp.author = cp.last_modified_by = ""
cp.comments = ""
cp.title = "PR Creativ pentru promovarea unui clip YouTube"
cp.created = cp.modified = datetime.datetime.now()
out = os.path.join(BASE, "Proiect_CRP_PR_Creativ_YouTube.docx")
doc.save(out)
print("salvat:", out)
