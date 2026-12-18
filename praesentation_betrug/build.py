from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from lxml import etree
import os

HERE = os.path.dirname(os.path.abspath(__file__))
IMG = lambda n: os.path.join(HERE, "img", f"{n}.png")

NAVY = RGBColor(0x0B, 0x14, 0x26)
NAVY2 = RGBColor(0x13, 0x20, 0x3A)
CARD = RGBColor(0x18, 0x27, 0x45)
TEAL = RGBColor(0x2D, 0xD4, 0xBF)
AMBER = RGBColor(0xF5, 0xB8, 0x41)
RED = RGBColor(0xF0, 0x60, 0x6A)
GREEN = RGBColor(0x34, 0xD3, 0x7A)
GREY = RGBColor(0x8A, 0x96, 0xAD)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
SOFT = RGBColor(0xC9, 0xD3, 0xE3)
FONT = "Inter"

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
W, H = prs.slide_width, prs.slide_height
BLANK = prs.slide_layouts[6]


def bg(slide, color=NAVY):
    f = slide.background.fill
    f.solid()
    f.fore_color.rgb = color


def rect(slide, x, y, w, h, color, shape=MSO_SHAPE.RECTANGLE, line=None, radius=None):
    s = slide.shapes.add_shape(shape, x, y, w, h)
    s.fill.solid()
    s.fill.fore_color.rgb = color
    if line:
        s.line.color.rgb = line
        s.line.width = Pt(1.25)
    else:
        s.line.fill.background()
    s.shadow.inherit = False
    if radius is not None and shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        s.adjustments[0] = radius
    return s


def gradient_overlay(slide, x, y, w, h, angle=0, stops=((0, NAVY, 0), (100000, NAVY, 100000))):
    """Rectangle with a linear gradient incl. alpha. stops: (pos, color, alpha 0..100000)."""
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, w, h)
    s.line.fill.background()
    s.shadow.inherit = False
    spPr = s._element.spPr
    for tag in ("a:solidFill", "a:gradFill", "a:noFill"):
        for el in spPr.findall(qn(tag)):
            spPr.remove(el)
    grad = etree.SubElement(spPr, qn("a:gradFill"), rotWithShape="1")
    gs_lst = etree.SubElement(grad, qn("a:gsLst"))
    for pos, col, alpha in stops:
        gs = etree.SubElement(gs_lst, qn("a:gs"), pos=str(pos))
        c = etree.SubElement(gs, qn("a:srgbClr"), val=str(col))
        etree.SubElement(c, qn("a:alpha"), val=str(alpha))
    etree.SubElement(grad, qn("a:lin"), ang=str(angle * 60000), scaled="0")
    # gradFill must come before a:ln
    ln = spPr.find(qn("a:ln"))
    if ln is not None:
        spPr.remove(grad)
        ln.addprevious(grad)
    return s


def text(slide, x, y, w, h, runs, size=18, color=WHITE, bold=False, align=PP_ALIGN.LEFT,
         anchor=MSO_ANCHOR.TOP, spacing=1.1, font=FONT):
    """runs: str, or list of paragraphs; a paragraph is str or list of (text, dict) tuples."""
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = 0
    tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    paras = runs if isinstance(runs, list) else [runs]
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = spacing
        parts = para if isinstance(para, list) else [(para, {})]
        for t, o in parts:
            r = p.add_run()
            r.text = t
            f = r.font
            f.name = o.get("font", font)
            f.size = Pt(o.get("size", size))
            f.bold = o.get("bold", bold)
            f.color.rgb = o.get("color", color)
        if isinstance(para, list) and para and "space_after" in para[0][1]:
            p.space_after = Pt(para[0][1]["space_after"])
    return tb


def kicker(slide, label, num):
    text(slide, Inches(0.7), Inches(0.5), Inches(8), Inches(0.35),
         [[(f"{num:02d}  ", {"color": TEAL, "bold": True}), (label.upper(), {"color": GREY})]],
         size=12)


def title(slide, t, y=Inches(0.85), w=Inches(11.5), size=36):
    text(slide, Inches(0.7), y, w, Inches(1.2), t, size=size, bold=True)


def footer(slide, n):
    text(slide, Inches(0.7), Inches(7.05), Inches(8), Inches(0.3),
         "LoLo · Betrugsprävention (B5) · BIS-239", size=10, color=GREY)
    text(slide, Inches(11.6), Inches(7.05), Inches(1.0), Inches(0.3), f"{n}", size=10,
         color=GREY, align=PP_ALIGN.RIGHT)


def pill(slide, x, y, w, label, color, txt=NAVY, h=Inches(0.36), size=11):
    s = rect(slide, x, y, w, h, color, MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.5)
    tf = s.text_frame
    tf.margin_left = tf.margin_right = Inches(0.08)
    tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = label
    r.font.size = Pt(size)
    r.font.bold = True
    r.font.name = FONT
    r.font.color.rgb = txt
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    return s


def notes(slide, t):
    slide.notes_slide.notes_text_frame.text = t


n = 0

# ---------------------------------------------------------------- 1 Titel
s = prs.slides.add_slide(BLANK); n += 1
bg(s)
s.shapes.add_picture(IMG(0), 0, 0, W, H)
gradient_overlay(s, 0, 0, Inches(9), H, angle=0,
                 stops=((0, NAVY, 100000), (55000, NAVY, 85000), (100000, NAVY, 0)))
rect(s, Inches(0.7), Inches(2.1), Inches(0.9), Emu(60000), TEAL)
text(s, Inches(0.7), Inches(2.35), Inches(7.5), Inches(0.4), "ABSCHLUSSPRÄSENTATION · BIS-239 · TEAM B1 (LOLO)",
     size=13, color=TEAL, bold=True)
text(s, Inches(0.7), Inches(2.85), Inches(7.8), Inches(2.2),
     [[("Punkte, die man", {})], [("sich ", {}), ("verdienen", {"color": TEAL}), (" muss.", {})]],
     size=54, bold=True, spacing=1.0)
text(s, Inches(0.7), Inches(4.85), Inches(7.2), Inches(0.9),
     "Betrugsprävention und Sicherheit im LoLo-Punktesystem", size=22, color=SOFT)
text(s, Inches(0.7), Inches(6.35), Inches(7), Inches(0.4),
     [[("Ahmad Slieman", {"bold": True, "color": WHITE}), ("   ·   Rolle B5 Betrugsprävention   ·   Dezember 2026", {"color": GREY})]],
     size=13)
notes(s, "Einstieg: Ein Punktesystem ist nur so viel wert wie das Vertrauen darin. "
         "Wenn sich Punkte erschummeln lassen, zahlen am Ende Händler und ehrliche Nutzer. "
         "Mein Teil: dafür sorgen, dass jeder Punkt wirklich verdient ist.")

# ---------------------------------------------------------------- 2 Leitfrage + Zahlen
s = prs.slides.add_slide(BLANK); n += 1
bg(s)
kicker(s, "Leitfrage", 1)
text(s, Inches(0.7), Inches(1.0), Inches(11.8), Inches(1.8),
     [[("Was muss die Plattform konkret umsetzen, damit das Betrugskonzept im MVP ", {}),
       ("funktioniert", {"color": TEAL}), (", und wie prüfen wir, dass es ", {}), ("wirkt", {"color": TEAL}), ("?", {})]],
     size=32, bold=True, spacing=1.05)
stats = [("12", "Missbrauchs-\nszenarien", "S1–S12 analysiert", RED),
         ("7", "Tabellen mit\nSicherheitsfeldern", "für Bereich A", TEAL),
         ("16", "Wenn-Dann-\nRegeln", "alle Low-Code-fähig", AMBER),
         ("12", "Testfälle", "decken alle Szenarien ab", GREEN)]
cw, gap, y0 = Inches(2.8), Inches(0.2), Inches(3.35)
for i, (num, lab, sub, col) in enumerate(stats):
    x = Inches(0.7) + i * (cw + gap)
    rect(s, x, y0, cw, Inches(3.1), CARD, MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.06)
    rect(s, x, y0, cw, Emu(55000), col)
    text(s, x + Inches(0.3), y0 + Inches(0.3), cw, Inches(1.3), num, size=72, bold=True, color=col)
    text(s, x + Inches(0.3), y0 + Inches(1.55), cw - Inches(0.5), Inches(0.9), lab, size=18, bold=True)
    text(s, x + Inches(0.3), y0 + Inches(2.5), cw - Inches(0.5), Inches(0.4), sub, size=12, color=GREY)
footer(s, n)
notes(s, "Kernaussage in einem Satz: Sieben Tabellen, 16 Regeln, zwölf Testfälle. "
         "Alles passt in eine Low-Code-Plattform, nur vier Regeln brauchen Zeitjobs oder eine atomare Statusänderung.")

# ---------------------------------------------------------------- 3 Bedrohungen
s = prs.slides.add_slide(BLANK); n += 1
bg(s)
s.shapes.add_picture(IMG(1), Inches(6.2), 0, Inches(7.133), H)
gradient_overlay(s, Inches(6.2), 0, Inches(3), H, angle=0,
                 stops=((0, NAVY, 100000), (100000, NAVY, 0)))
kicker(s, "Bedrohungsanalyse", 2)
title(s, "Zwölf Wege, das System\nauszutricksen", w=Inches(6))
threats = [("S1", "Fake-Upload"), ("S2", "Mehrfach-Einstellung"), ("S3", "Kategorie-Manipulation"),
           ("S4", "Mehrfach-Accounts"), ("S5", "Empfehlungsmissbrauch"), ("S6", "Händler-Kollusion"),
           ("S7", "Partner-Kollusion"), ("S8", "Screenshot-Weitergabe"), ("S9", "Account-Handel"),
           ("S10", "Insider (Admin)"), ("S11", "Verschenken-Schleife"), ("S12", "Rückgabe-Schleife")]
top = {"S1", "S3", "S4", "S8", "S10"}
for i, (k, v) in enumerate(threats):
    col, row = divmod(i, 6)
    x = Inches(0.7) + col * Inches(2.85)
    y = Inches(2.55) + row * Inches(0.66)
    c = RED if k in top else NAVY2
    pill(s, x, y, Inches(0.62), k, c, txt=WHITE if k not in top else NAVY, size=11)
    text(s, x + Inches(0.75), y + Inches(0.04), Inches(2.1), Inches(0.35), v, size=14, color=SOFT)
pill(s, Inches(0.7), Inches(6.55), Inches(0.62), "", RED, h=Inches(0.22))
text(s, Inches(1.45), Inches(6.52), Inches(5), Inches(0.3), "Top-Risiken: werden zuerst getestet", size=11, color=GREY)
footer(s, n)
notes(s, "Die zwölf Szenarien kommen aus der Bedrohungsanalyse (LB-27). "
         "Rot markiert: die fünf Top-Risiken, die wir im Prototyp zuerst testen.")

# ---------------------------------------------------------------- 4 Lebenszyklus
s = prs.slides.add_slide(BLANK); n += 1
bg(s)
kicker(s, "Kernprinzip", 3)
title(s, "Ein Punkt wird erst wertvoll,\nwenn ein Mensch ihn bestätigt hat")
steps = [("Vorgemerkt", "Inserat angelegt\n(T1)", GREY),
         ("Bestätigt", "Partner scannt &\nnimmt an (T5)", TEAL),
         ("Haltefrist 48 h", "Zeit für Prüfungen\n& Stichproben", AMBER),
         ("Einlösbar", "nur ohne offenen\nPrüffall (T7)", GREEN)]
bw, bh, by = Inches(2.55), Inches(1.75), Inches(3.0)
for i, (h1, sub, col) in enumerate(steps):
    x = Inches(0.7) + i * Inches(3.15)
    rect(s, x, by, bw, bh, CARD, MSO_SHAPE.ROUNDED_RECTANGLE, line=col, radius=0.1)
    text(s, x + Inches(0.25), by + Inches(0.25), bw - Inches(0.4), Inches(0.5), f"{i+1}", size=14, bold=True, color=col)
    text(s, x + Inches(0.25), by + Inches(0.6), bw - Inches(0.4), Inches(0.5), h1, size=20, bold=True)
    text(s, x + Inches(0.25), by + Inches(1.1), bw - Inches(0.4), Inches(0.6), sub, size=12, color=SOFT)
    if i < 3:
        a = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, x + bw + Inches(0.12), by + Inches(0.7), Inches(0.36), Inches(0.36))
        a.fill.solid(); a.fill.fore_color.rgb = GREY; a.line.fill.background()
# branch
rect(s, Inches(3.85), Inches(5.2), Inches(5.6), Inches(1.15), RGBColor(0x2A, 0x16, 0x22), MSO_SHAPE.ROUNDED_RECTANGLE, line=RED, radius=0.12)
text(s, Inches(4.1), Inches(5.33), Inches(5.2), Inches(0.9),
     [[("Partner lehnt ab  →  ", {"bold": True, "color": RED}), ("Buchung storniert", {"bold": True})],
      [("Artikel 7 Tage nicht neu einstellbar (T6) · schließt S1 und S12", {"color": SOFT, "size": 13})]],
     size=16)
c = s.shapes.add_connector(1, Inches(4.98), by + bh, Inches(4.98), Inches(5.2))
c.line.color.rgb = RED; c.line.width = Pt(1.5); c.line.dash_style = 4
footer(s, n)
notes(s, "Das ist der wichtigste Gedanke: Punkte sind zuerst nur vorgemerkt. "
         "Erst der Partner-Befund bei der Übergabe macht sie echt, und nach 48 Stunden ohne Auffälligkeit sind sie einlösbar. "
         "Ein Fake-Upload bringt damit nie einlösbare Punkte.")

# ---------------------------------------------------------------- 5 Übergabe
s = prs.slides.add_slide(BLANK); n += 1
bg(s)
s.shapes.add_picture(IMG(2), 0, 0, Inches(6.4), H)
gradient_overlay(s, Inches(3.6), 0, Inches(2.81), H, angle=0,
                 stops=((0, NAVY, 0), (100000, NAVY, 100000)))
text(s, Inches(6.9), Inches(0.5), Inches(6), Inches(0.35),
     [[("04  ", {"color": TEAL, "bold": True}), ("VERTRAUENSANKER", {"color": GREY})]], size=12)
text(s, Inches(6.9), Inches(0.85), Inches(6), Inches(1.4), "Die Übergabe ist der\nMoment der Wahrheit", size=34, bold=True)
items = [("Kein Befund ohne Scan", "Der Partner kann nur bewerten, was er vorher per QR gescannt hat. Pflichtfeld in der Plattform (T4).", "S7"),
         ("10 % Zufalls-Stichprobe", "Jeder zehnte Befund wird zusätzlich geprüft. Absprachen werden riskant (T8).", "S7"),
         ("Partner bestimmt die Kategorie", "Punktesatz nach Partner-Befund, nicht nach Nutzer-Angabe. Korrekturquote wird beobachtet (T5).", "S3")]
for i, (h1, d, tag) in enumerate(items):
    y = Inches(2.55) + i * Inches(1.45)
    rect(s, Inches(6.9), y, Emu(45000), Inches(1.15), TEAL)
    text(s, Inches(7.2), y, Inches(4.6), Inches(0.4), h1, size=19, bold=True)
    pill(s, Inches(11.75), y, Inches(0.7), tag, NAVY2, txt=TEAL, size=11)
    text(s, Inches(7.2), y + Inches(0.45), Inches(5.3), Inches(0.8), d, size=13, color=SOFT)
footer(s, n)
notes(s, "Die Übergabe an den Partner ist unser Vertrauensanker. Ohne Scan kein Befund, "
         "und jede zehnte Übergabe wird zufällig nachgeprüft.")

# ---------------------------------------------------------------- 6 Einlöse-Code
s = prs.slides.add_slide(BLANK); n += 1
bg(s)
s.shapes.add_picture(IMG(3), Inches(6.2), 0, Inches(7.133), H)
gradient_overlay(s, Inches(6.2), 0, Inches(3), H, angle=0,
                 stops=((0, NAVY, 100000), (100000, NAVY, 0)))
kicker(s, "Einlösung beim Händler", 5)
title(s, "Ein Code, der nach\n60 Sekunden stirbt", w=Inches(6))
big = [("60 s", "gültig, dann\nverfällt er (T11)"), ("1×", "nur einmal\neinlösbar"), ("atomar", "Entwertung in einem\nSchritt (T10)")]
for i, (b, d) in enumerate(big):
    x = Inches(0.7) + i * Inches(1.9)
    text(s, x, Inches(2.6), Inches(1.8), Inches(0.8), b, size=34, bold=True, color=TEAL)
    text(s, x, Inches(3.35), Inches(1.8), Inches(0.8), d, size=12, color=SOFT)
text(s, Inches(0.7), Inches(4.45), Inches(5.5), Inches(0.4), "Händler-Anzeige", size=14, bold=True, color=GREY)
for i, (lab, d, col) in enumerate([("GRÜN", "gültig → Rabatt geben", GREEN),
                                     ("ROT", "abgelaufen / bereits eingelöst", RED),
                                     ("GRAU", "keine Verbindung → keine Einlösung", GREY)]):
    y = Inches(4.9) + i * Inches(0.55)
    pill(s, Inches(0.7), y, Inches(0.95), lab, col, txt=NAVY, size=11)
    text(s, Inches(1.85), y + Inches(0.05), Inches(4.3), Inches(0.4), d, size=14, color=SOFT)
text(s, Inches(0.7), Inches(6.6), Inches(5.6), Inches(0.35),
     "Schützt gegen S8 Screenshot-Weitergabe · keine Offline-Einlösung", size=11, color=GREY)
footer(s, n)
notes(s, "Die Einlösung ist ein Rabatt beim Händler, kein Gutschein. "
         "Der Code lebt 60 Sekunden und wird in einer einzigen Datenbankoperation entwertet, nur wenn er noch offen ist. "
         "Ein weitergeschickter Screenshot ist damit wertlos.")

# ---------------------------------------------------------------- 7 Datenmodell
s = prs.slides.add_slide(BLANK); n += 1
bg(s)
p = s.shapes.add_picture(IMG(4), 0, 0, W, H)
gradient_overlay(s, 0, 0, W, H, angle=90, stops=((0, NAVY, 80000), (100000, NAVY, 97000)))
kicker(s, "Übergabe an Bereich A · Datenmodell", 6)
title(s, "Sieben Tabellen tragen das Sicherheitskonzept")
tables = [("nutzer", "telefon_verifiziert · sanktionsstufe · gesperrt_bis", "1 Konto je Nummer, Sanktionen"),
          ("artikel", "qr_id · fotos · ki_konfidenz · seriennummer", "Duplikate & Plausibilität"),
          ("uebergabe", "gescannt_von · partner_befund · stichprobe", "Vertrauensanker"),
          ("punkte_buchung", "status · haltefrist_bis · geaendert_von", "Punktestatus & Rückbuchung"),
          ("einloese_token", "kurzcode · gueltig_bis · status", "einmalige Einlösung"),
          ("pruef_fall", "regel_nr · zweitpruefer_id · frist_bis", "Prüfqueue & Einspruch"),
          ("audit_log", "alter_wert · neuer_wert · freigeber_id", "Vier-Augen, nur anfügbar")]
cw, chh = Inches(2.85), Inches(1.95)
for i, (name, fields, why) in enumerate(tables):
    col, row = i % 4, i // 4
    x = Inches(0.7) + col * (cw + Inches(0.18))
    y = Inches(2.3) + row * (chh + Inches(0.2))
    rect(s, x, y, cw, chh, CARD, MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.07)
    text(s, x + Inches(0.25), y + Inches(0.22), cw, Inches(0.4), name, size=17, bold=True, color=TEAL, font="DejaVu Sans Mono")
    text(s, x + Inches(0.25), y + Inches(0.7), cw - Inches(0.45), Inches(0.75), fields, size=11, color=SOFT)
    text(s, x + Inches(0.25), y + Inches(1.5), cw - Inches(0.45), Inches(0.35), why, size=12, bold=True)
x = Inches(0.7) + 3 * (cw + Inches(0.18)); y = Inches(2.3) + chh + Inches(0.2)
rect(s, x, y, cw, chh, NAVY2, MSO_SHAPE.ROUNDED_RECTANGLE, line=AMBER, radius=0.07)
text(s, x + Inches(0.25), y + Inches(0.25), cw - Inches(0.45), Inches(1.6),
     [[("DSGVO-Speicherdauern", {"bold": True, "color": AMBER, "size": 14})],
      [("Fotos 90 Tage · Buchungen 24 Monate · Prüffälle & Audit-Log 3 Jahre", {"color": SOFT, "size": 12})]],
     size=12, spacing=1.2)
footer(s, n)
notes(s, "Jedes Feld verweist auf den Task, aus dem es kommt. So kann Bereich A nachvollziehen, warum es nötig ist. "
         "Speicherdauern sind Annahmen und werden noch von B4 bestätigt.")

# ---------------------------------------------------------------- 8 Regeln
s = prs.slides.add_slide(BLANK); n += 1
bg(s)
kicker(s, "Regelwerk", 7)
title(s, "16 Wenn-Dann-Regeln, alle Low-Code-fähig")
rules = [("T1", "Inserat → Punkte vormerken"), ("T2", ">5/Tag oder >15/Woche → Prüffall"),
         ("T3", "Duplikat → Prüffall"), ("T4", "Befund nur nach Scan"),
         ("T5", "Annahme → bestätigt + 48 h"), ("T6", "Ablehnung → Storno + 7 Tage"),
         ("T7", "Haltefrist vorbei → einlösbar"), ("T8", "10 % Stichprobe"),
         ("T9", "Token nur bei erfüllten Limits"), ("T10", "Scan → atomar eingelöst"),
         ("T11", "Ablauf → Token verfällt"), ("T12", "Täglich Schwellen prüfen"),
         ("T13", "Missbrauch → Rückbuchung + Sanktion"), ("T14", "Einspruch ≤14 Tage, Zweitprüfer"),
         ("T15", ">200 Punkte → Freigabe nötig"), ("T16", "Empfehlungsbonus nur ohne Adress-Treffer")]
special = {"T7", "T10", "T11", "T12"}
cw, chh = Inches(2.85), Inches(0.92)
for i, (k, d) in enumerate(rules):
    col, row = i % 4, i // 4
    x = Inches(0.7) + col * (cw + Inches(0.18))
    y = Inches(1.95) + row * (chh + Inches(0.15))
    sp = k in special
    rect(s, x, y, cw, chh, CARD, MSO_SHAPE.ROUNDED_RECTANGLE, line=AMBER if sp else None, radius=0.12)
    text(s, x + Inches(0.2), y + Inches(0.14), Inches(0.7), Inches(0.4), k, size=15, bold=True, color=AMBER if sp else TEAL)
    text(s, x + Inches(0.85), y + Inches(0.14), cw - Inches(1.0), Inches(0.7), d, size=12, color=WHITE)
rect(s, Inches(0.7), Inches(6.3), Emu(250000), Emu(250000), CARD, line=AMBER)
text(s, Inches(1.05), Inches(6.27), Inches(11.5), Inches(0.6),
     [[("Brauchen Zeitjobs oder atomare Änderung. ", {"bold": True, "color": AMBER}),
       ("Ersatz, falls die Plattform es nicht kann: tägliche Admin-Freigabe bzw. Gutschein mit Händlerbestätigung und Nachkontrolle.", {"color": SOFT})]],
     size=12)
footer(s, n)
notes(s, "Jede Regel ist Auslöser, Bedingung, Aktion. Zwölf davon sind Standard. "
         "Die vier gelben brauchen zeitgesteuerte Jobs oder eine atomare Änderung, und für jede gibt es eine Ersatzlösung.")

# ---------------------------------------------------------------- 9 Kontrolle & Fairness
s = prs.slides.add_slide(BLANK); n += 1
bg(s)
s.shapes.add_picture(IMG(5), Inches(6.2), 0, Inches(7.133), H)
gradient_overlay(s, Inches(6.2), 0, Inches(3), H, angle=0,
                 stops=((0, NAVY, 100000), (100000, NAVY, 0)))
kicker(s, "Monitoring & Fallback", 8)
title(s, "Streng zu Betrügern,\nfair zu allen anderen", w=Inches(6))
blocks = [("Prüfqueue statt Auto-Sperre", "Auffälligkeiten erzeugen einen Prüffall, ein Mensch entscheidet (T2, T3, T12)."),
          ("Abgestufte Sanktionen", "Rückbuchung nach Tabelle, Sanktionsstufe und Sperre bis (T13)."),
          ("Einspruch in 14 Tagen", "Immer ein anderer Prüfer als beim ersten Mal (T14)."),
          ("Vier-Augen-Prinzip", "Korrekturen über 200 Punkte oder am eigenen Konto brauchen einen zweiten Admin. Audit-Log nur anfügbar (T15, S10).")]
for i, (h1, d) in enumerate(blocks):
    y = Inches(2.45) + i * Inches(1.08)
    pill(s, Inches(0.7), y + Inches(0.03), Inches(0.42), str(i + 1), TEAL, size=12)
    text(s, Inches(1.3), y, Inches(4.8), Inches(0.4), h1, size=17, bold=True)
    text(s, Inches(1.3), y + Inches(0.38), Inches(4.8), Inches(0.65), d, size=12, color=SOFT)
footer(s, n)
notes(s, "Wichtig für die Nutzererfahrung: Ein Treffer heißt nicht automatisch Betrug. "
         "Es entsteht ein Prüffall, es gibt Einspruch, und auch Admins kontrollieren sich gegenseitig.")

# ---------------------------------------------------------------- 10 Testkatalog
s = prs.slides.add_slide(BLANK); n += 1
bg(s)
kicker(s, "Qualitätssicherung", 9)
title(s, "Zwölf Testfälle, jeder binär prüfbar")
tests = [("TF1", "S1", "Stockfoto, Partner lehnt ab", "nie einlösbar"),
         ("TF2", "S2", "Gleicher Pullover 2× in 30 Tagen", "→ Prüfqueue"),
         ("TF3", "S3", "Recycling als Wiederverkauf", "Satz Recycling"),
         ("TF4", "S4", "2. Konto, gleiche Nummer", "abgelehnt"),
         ("TF5", "S5", "Werber = gleiche Adresse", "kein Bonus"),
         ("TF6", "S6", "5. Einlösung beim selben Händler", "kein Token"),
         ("TF7", "S7", "Befund ohne Scan", "nicht möglich"),
         ("TF8", "S8", "Token nach 61 s / 2× scannen", "abgelehnt"),
         ("TF9", "S9", "Nummer ändern, sofort einlösen", "72 h gesperrt"),
         ("TF10", "S10", "Admin +300 am eigenen Konto", "braucht Freigabe"),
         ("TF11", "S11", "Artikel 2× verschenken", "keine Punkte"),
         ("TF12", "S12", "Abgelehnten Artikel neu einstellen", "7 Tage gesperrt")]
toptf = {"TF1", "TF3", "TF4", "TF8", "TF10"}
cw = Inches(5.85)
for i, (tf_, sc, step, res) in enumerate(tests):
    col, row = divmod(i, 6)
    x = Inches(0.7) + col * (cw + Inches(0.25))
    y = Inches(1.95) + row * Inches(0.72)
    rect(s, x, y, cw, Inches(0.62), CARD, MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.18)
    istop = tf_ in toptf
    text(s, x + Inches(0.2), y + Inches(0.15), Inches(0.75), Inches(0.35), tf_, size=13, bold=True, color=AMBER if istop else TEAL)
    text(s, x + Inches(0.95), y + Inches(0.15), Inches(3.2), Inches(0.35), step, size=12, color=SOFT)
    text(s, x + Inches(4.15), y + Inches(0.15), Inches(1.55), Inches(0.35), res, size=12, bold=True, color=WHITE, align=PP_ALIGN.RIGHT)
text(s, Inches(0.7), Inches(6.4), Inches(12), Inches(0.4),
     [[("● ", {"color": AMBER}), ("Top-Risiken zuerst: TF1, TF3, TF4, TF8, TF10.  ", {"bold": True}),
       ("Durchführung, sobald der Prototyp (A5) steht. Protokoll je Fall mit Datum, Tester und Bildschirmfoto.", {"color": SOFT})]],
     size=12)
footer(s, n)
notes(s, "Ehrlicher Stand: Die Testfälle sind geschrieben, aber noch nicht durchgeführt, weil der Prototyp noch nicht fertig ist. "
         "Sobald er steht, testen wir zuerst die fünf Top-Risiken.")

# ---------------------------------------------------------------- 11 Ausblick
s = prs.slides.add_slide(BLANK); n += 1
bg(s)
s.shapes.add_picture(IMG(6), 0, 0, W, H)
gradient_overlay(s, 0, 0, W, H, angle=0, stops=((0, NAVY, 97000), (60000, NAVY, 80000), (100000, NAVY, 30000)))
kicker(s, "Ausblick · bewusst nicht im MVP", 10)
title(s, "Was kommt, wenn Regeln\nnicht mehr reichen", w=Inches(7))
fut = [("Geräteerkennung", "S4 Mehrfach-Accounts", "mittel"),
       ("Bildabgleich per Hash", "S1, S2 Fake & Duplikate", "mittel"),
       ("Lernendes Anomalie-Modell", "weniger Fehlalarme", "hoch"),
       ("Standortabgleich bei Übergabe", "S7 Scheinannahmen", "mittel"),
       ("Identitätsprüfung ab hohem Guthaben", "S9 Account-Handel", "hoch")]
for i, (m, nut, auf) in enumerate(fut):
    y = Inches(2.55) + i * Inches(0.78)
    rect(s, Inches(0.7), y, Inches(7.2), Inches(0.66), CARD, MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.18)
    text(s, Inches(0.95), y + Inches(0.17), Inches(3.6), Inches(0.35), m, size=14, bold=True)
    text(s, Inches(4.4), y + Inches(0.18), Inches(2.3), Inches(0.35), nut, size=12, color=SOFT)
    pill(s, Inches(6.85), y + Inches(0.15), Inches(0.85), auf, AMBER if auf == "hoch" else TEAL, size=10, h=Inches(0.34))
text(s, Inches(0.7), Inches(6.5), Inches(7.2), Inches(0.4),
     "Nur wenn die Testphase zeigt, dass die regelbasierten Kontrollen nicht reichen. Jede Maßnahme braucht eine eigene DSGVO-Prüfung.",
     size=11, color=GREY)
footer(s, n)
notes(s, "Diese fünf Maßnahmen haben wir bewusst rausgelassen: mehr Aufwand, mehr Datenschutzfragen. "
         "Sie kommen nur, wenn die Tests zeigen, dass die Regeln nicht reichen.")

# ---------------------------------------------------------------- 12 Fazit
s = prs.slides.add_slide(BLANK); n += 1
bg(s)
kicker(s, "Fazit", 11)
title(s, "Drei Dinge zum Mitnehmen")
take = [("Punkte erst nach Bestätigung", "Vorgemerkt → bestätigt → 48 h → einlösbar. Fake-Uploads bringen nichts.", TEAL),
        ("Einfach umsetzbar", "16 Regeln im Format Auslöser–Bedingung–Aktion, Ersatzlösung für jede kritische Funktion.", AMBER),
        ("Prüfbar statt behauptet", "12 binäre Testfälle decken alle 12 Szenarien ab.", GREEN)]
for i, (h1, d, col) in enumerate(take):
    x = Inches(0.7) + i * Inches(4.0)
    rect(s, x, Inches(2.0), Inches(3.75), Inches(2.4), CARD, MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.07)
    text(s, x + Inches(0.3), Inches(2.25), Inches(1), Inches(0.6), f"0{i+1}", size=28, bold=True, color=col)
    text(s, x + Inches(0.3), Inches(2.95), Inches(3.2), Inches(0.5), h1, size=18, bold=True)
    text(s, x + Inches(0.3), Inches(3.45), Inches(3.2), Inches(0.9), d, size=12, color=SOFT)
text(s, Inches(0.7), Inches(4.75), Inches(6), Inches(0.4), "Nächste Schritte", size=15, bold=True, color=GREY)
nxt = ["A4 / A5: Felder und T1–T16 gegen die Plattform (Supabase) prüfen, v. a. T7, T10, T11, T12",
       "A5: Prototyp bereitstellen, dann Testfälle durchführen",
       "B4: Speicherdauern bestätigen · B3/B4: Kapitel gegenlesen"]
text(s, Inches(0.7), Inches(5.15), Inches(7.4), Inches(1.5),
     [[("→  ", {"color": TEAL, "bold": True}), (t, {"color": SOFT})] for t in nxt], size=13, spacing=1.35)
text(s, Inches(8.6), Inches(4.9), Inches(4.0), Inches(1.6),
     [[("Danke.", {"size": 54, "bold": True})], [("Fragen?", {"size": 30, "color": TEAL, "bold": True})]],
     align=PP_ALIGN.RIGHT, spacing=1.0)
footer(s, n)
notes(s, "Zusammenfassung in drei Punkten, dann offene Punkte ehrlich nennen und in die Fragerunde gehen.")

out = os.path.join(HERE, "LoLo_Betrugspraevention_Abschlusspraesentation.pptx")
prs.save(out)
print(out, n, "Folien")
