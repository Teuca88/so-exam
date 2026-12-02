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

CLIP_URL = "https://www.youtube.com/watch?v=EDFsCuGVJ5U"
CLIP_TITLU = "Female Racing Drivers: Episode 33 - Teodora Merlă"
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
# CUPRINS (manual)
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
para("Clipul ales pentru campania de relații publice este:", "j")
bullet([("Titlu: ", "b"), (CLIP_TITLU, None)])
bullet([("Link: ", "b"), link(CLIP_URL)])
bullet([("Canal: ", "b"), link(CANAL_URL, "Romania Culture Cars")])
bullet([("Durată: ", "b"), ("21:04 minute (conform listării YouTube)", None)])
bullet([("Data publicării: ", "b"), ("listat de YouTube ca publicat „acum o lună” la data de 02.12.2026; data exactă: ", None),
        ph("data exactă a publicării, de sub clip")])
bullet([("Seria: ", "b"), ("„Female Racing Drivers”, episodul 33, o serie de interviuri cu femei pilot din motorsportul românesc "
        "(pe canal există și episoade anterioare, de exemplu cu Annelise Bîrloiu, Roxana Florescu, Ștefania Băncilă, "
        "Alessia Pătru sau Denisa Epure).", None)])
para([("Clipul a fost rezervat conform regulii „Primul venit, primul servit”, prin mesaj în grupul de WhatsApp al seriei: ", None),
      ph("confirmarea / data mesajului din grupul de WhatsApp")], "j")

h2("1.2. Prezentarea temei")
para("Episodul 33 al seriei „Female Racing Drivers” este dedicat Teodorei Merlă, pilot de rallycross din campionatul "
     "național. Formatul seriei este cel de interviu-portret: invitata își prezintă parcursul în motorsport, "
     "motivația, dificultățile și obiectivele, oferind publicului o perspectivă din interior asupra unei lumi "
     "percepute adesea ca fiind exclusiv masculine.", "j")
para("Din presa sportivă reiese că Teodora Merlă a debutat în rallycross în 2021, încurajată de tatăl ei, și că, "
     "în septembrie 2023, la 17 ani, avea deja 12 etape de rallycross și 6 etape de slalom paralel. La etapa a "
     "patra a campionatului de rallycross, desfășurată la Băbana, mașina ei s-a răsturnat de trei ori, iar pilota "
     "a terminat totuși cursa (Știripesurse, 12.09.2023; Gândul, 15.09.2023). Acest episod de reziliență constituie "
     "un unghi narativ puternic pentru campania de PR.", "j")
para([("Rezumatul conținutului clipului (temele discutate în interviu): ", "b"),
      ph("după vizionare, 4–6 rânduri despre ce povestește Teodora în clip: cum a început, mașina, momente-cheie, "
         "obiective, mesajul pentru alte fete")], "j")
para([("Notă metodologică: ", "i"),
      ("descrierea de mai sus folosește titlul, durata și seria clipului, preluate din pagina canalului, împreună cu "
       "informații din presă. Pagina clipului nu a putut fi citită automat, de aceea rezumatul propriu-zis al "
       "interviului se completează după vizionare.", "i")], "j")

h2("1.3. Situația inițială a clipului (înainte de campanie)")
para("Capturile de ecran de mai jos documentează punctul de pornire al campaniei și servesc drept bază pentru "
     "evaluarea din capitolul 6.", "j")
placeholder_box("Captura de ecran 1 – numărul de vizualizări înainte de campanie (cu data și ora vizibile)")
placeholder_box("Captura de ecran 2 – like-uri, dislike-uri și comentarii înainte de campanie")
table(["Indicator", "Valoare inițială", "Data și ora capturii"], [
    ["Vizualizări (views)", [ph("nr.")], [ph("data/ora")]],
    ["Like-uri", [ph("nr.")], [ph("data/ora")]],
    ["Dislike-uri", [ph("nr. (YouTube nu mai afișează public dislike-urile; se notează „indisponibil public” dacă nu apar)")], [ph("data/ora")]],
    ["Comentarii", [ph("nr.")], [ph("data/ora")]],
], widths=[5, 6, 5])

# =====================================================================
# 2. ROLUL MASTERANDULUI DE PR
# =====================================================================
h1("2. Rolul masterandului de PR")
h2("2.1. PR personal al clipului")
para("În cadrul acestui proiect, masterandul preia rolul de PR personal al clipului ales: planifică, creează și "
     "difuzează mesajele, monitorizează reacțiile publicului și evaluează rezultatele obținute.", "j")
h2("2.2. Definirea misiunii")
para([("Misiunea campaniei: ", "b"),
      ("creșterea vizibilității episodului „Female Racing Drivers: Episode 33 – Teodora Merlă” și informarea "
       "publicului despre prezența și performanța femeilor în motorsportul românesc, prin creșterea indicatorilor "
       "de audiență ai clipului cu ", None),
      ("minimum 100 de vizualizări, precum și a numărului de like-uri și comentarii", "b"),
      (", într-o perioadă de promovare de ", None), ph("nr. de zile, de ex. 7–10 zile"), (".", None)], "j")
h2("2.3. Analiza publicului-țintă")
table(["Segment", "Profil", "Ce îl motivează", "Canale prioritare"], [
    ["Tineri 16–25 de ani (public primar)", "Liceeni și studenți pasionați de mașini, gaming de curse, sim-racing",
     "Adrenalină, povești autentice, modele de vârsta lor", "Instagram, TikTok, WhatsApp"],
    ["Tinere și femei interesate de sport", "Fete care practică sau ar vrea să practice un sport „atipic”",
     "Exemple feminine de curaj și reușită, depășirea stereotipurilor", "Instagram, Facebook"],
    ["Comunitatea auto/motorsport", "Membri ai cluburilor auto, fani ai raliurilor, rallycross, karting",
     "Informație de nișă, piloți români, competiții naționale", "Grupuri de Facebook, forumuri auto"],
    ["Părinți", "Părinți de copii pasionați de mașini", "Siguranța, disciplina și educația prin sport",
     "Facebook, WhatsApp"],
    ["Mediul academic și profesional", "Colegi de master, cunoștințe din LinkedIn",
     "Teme de egalitate de gen, comunicare, sport ca industrie", "LinkedIn"],
], widths=[3.5, 4.5, 4.5, 3.5])
para("Mesajul-cheie, adaptat pentru toate segmentele: „Pe pistă nu contează cine ești, ci cum conduci.” "
     "Tonul este pozitiv, inspirațional, fără victimizare. Accentul cade pe curaj, pasiune și performanță.", "j")

# =====================================================================
# 3. ANALIZA CONTEXTULUI
# =====================================================================
h1("3. Analiza contextului")
para("Subiectul este relevant deoarece prezența femeilor în motorsport a devenit o temă constantă în presa "
     "internațională și românească. Formula 1 a lansat în 2023 campionatul exclusiv feminin F1 Academy, iar "
     "Netflix a dedicat acestuia seria documentară „F1: The Academy” (2025). În România, piloți precum Cristiana "
     "Oprea (prima româncă în WRC) sau Zoe Florescu Potolea (prima româncă în F1 Academy, 2026) au generat "
     "un interes mediatic crescut. Cu toate acestea, participarea femeilor pe pistă rămâne sub 5%, potrivit lui "
     "Susie Wolff, directoarea F1 Academy (Autosport, 2025). Episoadele „Female Racing Drivers” umplu un gol "
     "de vizibilitate pentru pilotele din competițiile naționale.", "j")

h2("3.1. Videoclipuri similare din România și din străinătate")
para("Datele de publicare sunt cele afișate de YouTube (relative) la data consultării, 02.12.2026.", "j")
table(["Videoclip", "Canal / țară", "Publicat", "Relevanță"], [
    [[link("https://www.youtube.com/watch?v=xPxS6dmqpLQ", "Povestea Cristianei Oprea, prima femeie pilot din România în WRC")],
     "G4 Media / România", "acum ~10 luni", "Portret video al unei femei pilot de raliuri; format similar de interviu."],
    [[link("https://www.youtube.com/watch?v=f1vDiW3wCgk", "Cristiana Oprea, pilot de raliuri: Fetelor, aveți încredere în voi!")],
     "Europa Liberă România / România", "acum ~3 ani", "Interviu lung despre stereotipuri și încurajarea fetelor în motorsport."],
    [[link("https://www.youtube.com/watch?v=QLnWddeWkos", "F1: The Academy | Official Trailer")],
     "Netflix / internațional", "acum ~1 an", "Trailerul seriei documentare despre F1 Academy, campionatul feminin al F1."],
    [[link("https://www.youtube.com/watch?v=_1xpfy1YWDQ", "Follow The Rookies | Episode 1 2026 | F1 ACADEMY")],
     "F1 Academy / internațional", "acum ~7 luni", "Serie video de tip portret a pilotelor debutante; model de storytelling."],
    [[link("https://www.youtube.com/watch?v=4nSWLfROST0", "Female Racing Drivers: Episode 1 – Annelise Bîrloiu")],
     "Romania Culture Cars / România", "acum ~2 ani", "Primul episod al aceleiași serii; util pentru comparația audiențelor."],
], widths=[5.5, 3.5, 2.5, 4.5])

h2("3.2. Articole din surse credibile")
arts = [
    ("Fata care iubește adrenalina: s-a răsturnat cu mașina de 3 ori într-o singură cursă!", "Știripesurse.ro", "12.09.2023",
     "https://www.stiripesurse.ro/fata-care-iubeste-adrenalina-s-a-rasturnat-cu-masina-de-3-ori-intr-o-singura-cursa_3064558.html",
     "Prezintă direct protagonista clipului: Teodora Merlă, 17 ani, pilot de rallycross din 2021, s-a răsturnat de trei ori la "
     "etapa de la Băbana și a terminat cursa."),
    ("Pilotul care s-a răsturnat cu mașina de trei ori într-o singură CURSĂ! Cum s-a încheiat etapa", "Gândul", "15.09.2023",
     "https://www.gandul.ro/sport/pilotul-care-s-a-rasturnat-cu-masina-de-trei-ori-intr-o-singura-cursa-cum-s-a-incheiat-etapa-20055105",
     "Confirmă informațiile despre Teodora Merlă (12 etape de rallycross, 6 de slalom paralel) și prezintă etapa a 5-a a "
     "campionatului, pe circuitul „La Eleșteu” din Schitu Golești, organizată sub autoritatea FRAS."),
    ("Zoe Florescu Potolea, prima femeie-pilot din România în F1 Academy", "AutoMarket.ro", "19.05.2026",
     "https://www.automarket.ro/motorsport/zoe-florescu-potolea-prima-femeie-pilot-din-romnia-n-f1-academy-127181.html",
     "O pilotă română de 17 ani concurează ca wild card în F1 Academy, la Zandvoort, semn al vizibilității în creștere a "
     "pilotelor românce."),
    ("Cristiana Oprea, prima femeie pilot din România în WRC, explică pentru G4Media de ce lipsesc femeile din Formula 1",
     "G4Media", "05.01.2026",
     "https://www.g4media.ro/cristiana-oprea-prima-femeie-pilot-din-romania-in-wrc-explica-de-ce-lipsesc-femeile-din-formula-1.html",
     "Analizează barierele întâlnite de femeile pilot și prezintă palmaresul Cristianei Oprea (Cupa Dacia, ERC, WRC – "
     "Raliul Croației 2022)."),
    ("De 8 martie am pregătit o listă cu 10 femei celebre în motorsport", "AutoMarket.ro", "08.03.2023",
     "https://www.automarket.ro/stiri/de-8-martie-am-pregatit-o-lista-cu-10-femei-celebre-in-motorsport-112763.html",
     "Context istoric: Michèle Mouton, Lella Lombardi, Maria Teresa de Filippis, Jutta Kleinschmidt, Jamie Chadwick etc."),
    ("Femei celebre din lumea sportului cu motor", "Autovit.ro (blog)", "03.03.2016",
     "https://www.autovit.ro/blog/femei-celebre-din-lumea-sportului-cu-motor",
     "Prezintă pilote internaționale (Susie Wolff, Danica Patrick, Michèle Mouton, Tatiana Calderón ș.a.)."),
    ("Feeling the effects – the impact of F1 Academy", "Autosport (Marea Britanie)", "18.03.2025",
     "https://www.autosport.com/F1-Academy/news/feeling-the-effects-the-impact-of-f1-academy/10704601/",
     "Efectul F1 Academy asupra participării feminine; Susie Wolff: participarea femeilor pe pistă nu a depășit niciodată 5%."),
    ("Everything you know about F1 Academy is wrong", "Motorsport.com (internațional)", "editat 30.04.2025",
     "https://www.motorsport.com/f1-academy/news/f1-academy-women-motorsport-netflix/10717791/",
     "Analiză critică: F1 Academy ca punct de pornire și instrument de vizibilitate; un sondaj More Than Equal arată că 49% "
     "dintre fani nu știau că femeile pot concura în F1."),
]
table(["Articol", "Sursă", "Data", "Idee principală"],
      [[[link(u, t)], s, d, idee] for t, s, d, u, idee in arts], widths=[5, 3, 2.6, 5.4])
para("Concluzie: tema clipului este de actualitate atât în România, cât și internațional. Presa tratează "
     "subiectul în două registre: povestea personală de curaj și dezbaterea despre bariere și reprezentare. "
     "Campania va folosi ambele registre: emoția (cele 3 răsturnări) și informația (sub 5% femei pe pistă).", "j")

# =====================================================================
# 4. OBIECTIVE
# =====================================================================
h1("4. Obiective de comunicare")
h2("4.1. Obiectivul 1 – Creșterea vizibilității")
para([("Creșterea numărului de vizualizări ale clipului cu ", None), ("minimum 100", "b"),
      (" față de valoarea inițială și obținerea de distribuiri (share-uri) ale postărilor de promovare, în perioada ", None),
      ph("data de început – data de final a promovării"), (".", None)], "j")
para("Indicatori: numărul de vizualizări (captură înainte/după), numărul de distribuiri ale postărilor proprii, "
     "numărul de vizualizări ale story-urilor.", "j")
h2("4.2. Obiectivul 2 – Creșterea nivelului de informare și a interacțiunii")
para("Informarea publicului despre prezența femeilor în motorsportul românesc și stimularea discuțiilor sub clip, "
     "prin creșterea numărului de like-uri și de comentarii, astfel încât interesul să se extindă și la alte "
     "persoane din audiența potențială.", "j")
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
    ["Instagram", "Postare (poster) + story cu sticker de link și sondaj", "Emoțional: „3 răsturnări, o cursă terminată”",
     "Ziua 1, seara (19:00–21:00)"],
    ["TikTok", "Clip vertical 9:16 (cadrul de story + text pe ecran)", "Hook: „Ai termina o cursă după 3 răsturnări?”",
     "Ziua 2, seara"],
    ["Facebook (profil)", "Postare cu poster + link", "Informativ: prezentarea episodului", "Ziua 1"],
    ["Facebook (grupuri auto)", "Mesaj de distribuire + link", "Nișă: rallycross, pilote românce", "Zilele 2–5"],
    ["LinkedIn", "Postare educativă + infografic", "Egalitatea de gen în sport; proiect de master", "Ziua 3, dimineața"],
    ["WhatsApp", "Mesaj direct + status", "Personal: „Mă ajuți cu un view și un comentariu?”", "Ziua 1 și ziua 4 (reamintire)"],
], widths=[3, 4.5, 5, 3.5])
para([("Rețele folosite efectiv și data postării: ", "b"), ph("lista rețelelor + data fiecărei postări + linkul postării")], "j")
h3("A.2. Posterul digital")
para("Posterul transmite mesajul-cheie al campaniei, linkul scurt al clipului și un cod QR care duce direct la "
     "episod. Elementele grafice (cască stilizată, steag în carouri) sunt desenate vectorial, fără logo-uri de "
     "branduri și fără imagini cu persoane reale.", "j")
image(os.path.join(IMG, "poster.png"), 11.5, "Poster digital al campaniei, cu mesaj-cheie, link și cod QR spre clip (realizare proprie)")
h3("A.3. Story Instagram / TikTok (9:16)")
para("Cadrul vertical de story pornește de la cel mai puternic moment narativ (cele trei răsturnări) și lasă loc "
     "pentru stickerul de link de pe Instagram. Pe TikTok, același cadru poate fi folosit ca fundal pentru un clip "
     "scurt, cu fragmente din episod (cu acordul canalului) sau cu text animat.", "j")
image(os.path.join(IMG, "story.png"), 7.5, "Cadru vertical 9:16 pentru story Instagram / TikTok (realizare proprie)")
placeholder_box("Captura de ecran cu story-ul publicat și numărul de vizualizări ale story-ului")

h2("B. Conținut creativ")
h3("B.1. Slogan pentru campanie")
para("Au fost formulate trei variante:", "j")
bullet([("„Pe pistă nu contează cine ești, ci cum conduci.” ", "b"), ("(VARIANTA ALEASĂ)", "b")])
bullet("„Casca nu are gen. Viteza nici atât.”")
bullet("„Ea pilotează. Tu urmărești?”")
para("Varianta aleasă este prima, deoarece formulează un principiu pozitiv și universal (meritul), poate fi "
     "înțeleasă de toate segmentele de public și nu are un ton conflictual. A doua variantă este folosită ca "
     "replică secundară în vizualul educativ, iar a treia ca îndemn (call-to-action) în postări.", "j")
h3("B.2. Mini-comunicat de presă")
para([("COMUNICAT DE PRESĂ", "b")], "c")
para([("Pentru difuzare imediată · București, ", "i"), ph("data")], "c")
para([("„Female Racing Drivers”, episodul 33: povestea Teodorei Merlă, pilota de rallycross care a terminat o cursă după trei răsturnări", "b")], "c")
para([("Canalul YouTube Romania Culture Cars a publicat episodul 33 al seriei „Female Racing Drivers”, dedicat "
      "Teodorei Merlă, pilot de rallycross în campionatul național. În cele 21 de minute ale interviului, "
      "pilota vorbește despre ", None), ph("2–3 teme din clip"), (".", None)], "j")
para("Teodora a debutat în rallycross în 2021, încurajată de tatăl ei. Presa sportivă a remarcat-o în 2023, când, "
     "la etapa de la Băbana, mașina ei s-a răsturnat de trei ori, iar ea a dus cursa la capăt.", "j")
para("Seria „Female Racing Drivers” aduce în prim-plan femeile care concurează în motorsportul românesc, un "
     "domeniu în care, la nivel internațional, participarea feminină pe pistă nu a depășit niciodată 5% "
     "(Susie Wolff, F1 Academy, citată de Autosport, 2025).", "j")
para([("Episodul poate fi urmărit gratuit aici: ", None), link(CLIP_URL)], "j")
para([("Despre Romania Culture Cars: ", "b"),
      ("canal YouTube dedicat motorsportului românesc, cu serii precum „Romanian Checkered Flag”, „Motorsport People”, "
       "„Next Generation” și „Female Racing Drivers”.", None)], "j")
para([("Contact: ", "b"), ph("Nume Prenume, masterand(ă) ASE – PR al campaniei, e-mail")], "j")

h3("B.3. Postări pentru social media")
posts = [
    ("Postarea 1 – informativă (Facebook / LinkedIn)",
     "🏁 Episod nou în seria „Female Racing Drivers” de pe Romania Culture Cars!\n\n"
     "Episodul 33 o are ca invitată pe Teodora Merlă, pilot de rallycross în campionatul național. "
     "A început în 2021 și, în doar câțiva ani, a strâns zeci de etape de rallycross și slalom paralel.\n\n"
     "21 de minute despre curaj, pasiune și viața la volan, aici: 👇\n" + CLIP_URL + "\n\n"
     "#motorsport #rallycross #FemaleRacingDrivers #RomaniaCultureCars #femeiinmotorsport #pilotiromani"),
    ("Postarea 2 – emoțională (Instagram / TikTok)",
     "3 răsturnări. O singură cursă. Și ea a terminat-o. 💪\n\n"
     "Teodora Merlă avea 17 ani când mașina ei s-a dat peste cap de trei ori la etapa de rallycross de la Băbana. "
     "N-a abandonat.\n\n"
     "Povestea ei e în episodul 33 din „Female Racing Drivers” 🎥 Link în bio / în story.\n"
     "Tu ce ai fi făcut în locul ei? Spune-mi în comentarii 👇\n\n"
     "#rallycross #curaj #girlswhodrive #motorsportromania #FemaleRacingDrivers #fyp"),
    ("Postarea 3 – educativă (Instagram carusel / LinkedIn)",
     "Știai că participarea femeilor pe pistă în motorsport nu a depășit niciodată 5%? 🤔 (Susie Wolff, F1 Academy, pentru Autosport)\n\n"
     "Totuși, în raliuri și rallycross femeile concurează în aceleași clase cu bărbații. Pe pistă contează "
     "cronometrul, nu genul.\n\n"
     "În România, tot mai multe pilote își fac loc în competiții. Una dintre ele este Teodora Merlă, invitata "
     "episodului 33 din „Female Racing Drivers”:\n" + CLIP_URL + "\n\n"
     "Pe pistă nu contează cine ești, ci cum conduci. 🏁\n\n"
     "#stiaica #egalitateingen #sport #motorsport #rallycross #educatie"),
]
for title, text in posts:
    para([(title, "b")])
    t = doc.add_table(rows=1, cols=1)
    t.style = "Table Grid"
    cell = t.rows[0].cells[0]
    cell.paragraphs[0].add_run(text)
    doc.add_paragraph()

h2("C. Interacțiune cu publicul")
para("Sondajul se publică în story-uri Instagram (stickere „Quiz” / „Sondaj”) sau ca sondaj Facebook, înainte de "
     "distribuirea linkului, pentru a stârni curiozitatea. Răspunsul corect este dezvăluit în story-ul următor, "
     "împreună cu linkul spre clip.", "j")
quiz = [
    ("1. Știai că în raliuri și rallycross femeile concurează în aceleași clase cu bărbații?",
     ["Da, știam", "Nu, credeam că au clase separate"], None),
    ("2. Știai că participarea femeilor pe pistă în motorsport nu a depășit niciodată...?",
     ["5%", "15%", "30%"], "5% (Susie Wolff, Autosport, 2025)"),
    ("3. De câte ori s-a răsturnat mașina Teodorei Merlă într-o singură cursă, la Băbana?",
     ["O dată", "De două ori", "De trei ori"], "de trei ori, și a terminat cursa"),
    ("4. Ai urmări mai multe episoade despre femei pilot din România?",
     ["Da, sigur!", "Poate", "Nu prea"], None),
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
para("Infograficul sintetizează patru informații-cheie despre episod și despre context. Datele despre pilotă "
     "provin din presa citată (Știripesurse, Gândul) și se verifică cu ce spune ea în clip.", "j")
image(os.path.join(IMG, "infografic.png"), 12, "Infografic: „Teodora Merlă în 4 repere” (realizare proprie)")
h3("D.2. Vizual educativ (meme „Mit vs. Realitate”)")
para("Vizualul folosește formatul „mit vs. realitate”, popular pe rețelele sociale, pentru a demonta stereotipul "
     "conform căruia motorsportul ar fi doar pentru bărbați. Replica finală reia sloganul secundar al campaniei.", "j")
image(os.path.join(IMG, "meme.png"), 12, "Vizual educativ „Mit vs. Realitate” (realizare proprie)")
para("Instrumente: imaginile au fost realizate în HTML/CSS și randate ca PNG cu Playwright; codul QR a fost generat "
     "cu biblioteca Python „qrcode”. Nu s-au folosit logo-uri de branduri și nici imagini cu persoane reale.", "j")

h2("E. Networking și mass-media")
h3("E.1. Comunități relevante identificate")
table(["Comunitate", "Tip", "De ce este relevantă", "Rezultat (după postare)"], [
    [[ph("numele exact al grupului de Facebook de rallycross / autocross din România")], "Grup Facebook",
     "Publicul cel mai apropiat de disciplina pilotei; membrii o pot cunoaște din competiții.", [ph("like-uri / comentarii / distribuiri")]],
    [[ph("grup Facebook de fani ai raliurilor / motorsportului românesc")], "Grup Facebook",
     "Fani ai competițiilor naționale (CNR, Super Rally, Coastă), interesați de piloții români.", [ph("reacții")]],
    [[ph("comunitate „Femei în Motorsport” (platforma fondată de Cristiana Oprea) – pagină / grup")], "Pagină / comunitate",
     "Promovează femeile din motorsportul românesc; tema episodului se potrivește exact.", [ph("reacții")]],
    [[ph("grup de sim-racing / gaming de curse din România")], "Grup Facebook / Discord",
     "Tineri pasionați de curse, publicul primar al campaniei.", [ph("reacții")]],
    [[ph("grup de studenți ASE / grupul seriei de master")], "Grup Facebook / WhatsApp",
     "Rețea proprie, cu potențial mare de vizualizări rapide.", [ph("reacții")]],
], widths=[4.5, 2.8, 5.2, 3.5])
para([("Notă: ", "i"), ("numele exacte ale grupurilor se aleg după căutarea pe Facebook, verificând că grupul este activ "
      "și că regulile lui permit distribuirea de linkuri.", "i")], "j")
h3("E.2. Mesajul de distribuire în grupuri")
t = doc.add_table(rows=1, cols=1)
t.style = "Table Grid"
t.rows[0].cells[0].paragraphs[0].add_run(
    "Salutare! 🏁 Vă recomand episodul 33 din seria „Female Racing Drivers” (Romania Culture Cars), cu Teodora Merlă, "
    "pilot de rallycross. E un interviu de 21 de minute despre cum a ajuns în motorsport și despre ce înseamnă să "
    "concurezi ca fată în campionatul național (inclusiv despre etapa de la Băbana, unde s-a răsturnat de 3 ori și a "
    "terminat cursa).\n" + CLIP_URL + "\n"
    "Mi-ar plăcea să aflu ce părere aveți: cunoașteți și alte pilote din România care ar merita un episod?")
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
    [("Titluri și miniaturi în limba română, orientate spre beneficiu sau curiozitate. ", "b"),
     ("De exemplu: „A terminat cursa după 3 răsturnări – Teodora Merlă | Female Racing Drivers #33”. Titlurile actuale încep "
      "cu numele seriei, nu cu povestea.", None)],
    [("YouTube Shorts din fiecare episod. ", "b"),
     ("2–3 fragmente verticale de 30–60 de secunde, cu subtitrări, care trimit spre episodul complet.", None)],
    [("Colaborări încrucișate cu invitații. ", "b"),
     ("Fiecare pilot intervievat distribuie episodul pe rețelele proprii; canalul îi oferă un kit cu poster, story și text gata de postat.", None)],
    [("Descrieri optimizate (SEO) și capitole. ", "b"),
     ("Cuvinte-cheie (rallycross, campionatul național, pilot român), marcaje de timp pe teme și linkuri spre episoadele înrudite.", None)],
    [("Playlisturi tematice ", "b"), ("(„Female Racing Drivers”, „Next Generation”) și ecrane de final care trimit spre episodul următor.", None)],
    [("Calendar constant de publicare ", "b"), ("și postări în fila Comunitate (sondaje, întrebări pentru următorul invitat).", None)],
    [("Parteneriate cu organizatorii de competiții și cu FRAS ", "b"), ("pentru proiectarea clipurilor la etape și distribuirea pe paginile oficiale.", None)],
]:
    bullet(b)
h2("7.2. Propuneri de video-uri noi")
for b in [
    [("Alte sporturi cu motor: ", "b"), ("karting pentru copii, motociclism (enduro, motocross), sim-racing și e-sport.", None)],
    [("Nautică: ", "b"), ("„O zi pe apă” – curse de bărci cu motor și jet-ski pe lacurile din România, cu explicarea regulamentelor.", None)],
    [("Aeronautică: ", "b"), ("episoade cu piloți de aviație sportivă și acrobatică; paralela „pilot de curse vs. pilot de avion” (reflexe, antrenament, siguranță).", None)],
    [("Q&A live: ", "b"), ("transmisiuni live lunare în care publicul pune întrebări unei pilote sau unui pilot invitat, cu întrebările strânse dinainte prin sondaje.", None)],
    [("Podcast: ", "b"), ("versiune audio a interviurilor (Spotify), plus un format „Garajul de luni” cu rezumatul weekendului de competiții.", None)],
    [("Seria „Prima mea cursă”: ", "b"), ("ghid pas cu pas pentru un tânăr care vrea să se apuce de motorsport (licență, costuri, cluburi, echipament).", None)],
]:
    bullet(b)
h2("7.3. Idei creative pentru implicarea tinerilor și a pacienților")
para([("Tineri:", "b")])
for b in [
    "Concurs „Întreabă un pilot”: cele mai bune întrebări primite în comentarii intră în episodul următor, iar autorii primesc acces în paddock la o etapă.",
    "Provocare TikTok #PrimaMeaCursă: tinerii povestesc primul lor contact cu mașinile (karting, simulator, curse urmărite).",
    "Caravana în licee și universități: proiecții ale episoadelor urmate de discuții cu pilotele, cu accent pe siguranța rutieră și pe diferența dintre pistă și drumul public.",
    "Mentorat „Next Generation”: pilotele din serie devin mentore pentru fete care vor să înceapă kartingul.",
]:
    bullet(b)
para([("Pacienți:", "b")])
for b in [
    "„Pe pistă pentru un zâmbet”: zile speciale în care copiii aflați în tratament de lungă durată (de exemplu, în centre de oncologie pediatrică) primesc vizita pilotelor, cu simulatoare de curse aduse în spital.",
    "Ture demonstrative în siguranță (taxi-ride) pentru pacienți în recuperare și familiile lor, în parteneriat cu asociații de pacienți și cu organizatorii de competiții.",
    "Episoade dedicate pilotelor și piloților care au revenit în competiție după accidentări, ca mesaj de motivație pentru persoanele aflate în recuperare.",
    "Strângeri de fonduri la etapele de campionat: spații pe mașini sau pe căști, licitate în scop caritabil.",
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
for t, s, d, u, _ in arts:
    para([(f"{s} ({d}). ", None), (t + ". ", "i"), link(u), (" (consultat la 02.12.2026)", None)])
h2("Videoclipuri similare")
for u, t, c in [
    ("https://www.youtube.com/watch?v=xPxS6dmqpLQ", "Povestea Cristianei Oprea, prima femeie pilot din România în WRC", "G4 Media"),
    ("https://www.youtube.com/watch?v=f1vDiW3wCgk", "Cristiana Oprea, pilot de raliuri: Fetelor, aveți încredere în voi! Ce greșeli fac șoferii români", "Europa Liberă România"),
    ("https://www.youtube.com/watch?v=QLnWddeWkos", "F1: The Academy | Official Trailer | Netflix", "Netflix"),
    ("https://www.youtube.com/watch?v=_1xpfy1YWDQ", "Follow The Rookies | Episode 1 2026 | F1 ACADEMY", "F1 Academy"),
    ("https://www.youtube.com/watch?v=4nSWLfROST0", "Female Racing Drivers: Episode 1 - Annelise Bîrloiu", "Romania Culture Cars"),
]:
    para([(f"{c}. ", None), (t + ". ", "i"), ("YouTube. ", None), link(u)])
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
