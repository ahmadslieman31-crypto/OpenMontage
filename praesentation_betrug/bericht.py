from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import os

HERE = os.path.dirname(os.path.abspath(__file__))
d = Document()
sec = d.sections[0]
sec.left_margin = sec.right_margin = Cm(2.5)
sec.top_margin = sec.bottom_margin = Cm(2.5)

st = d.styles["Normal"]
st.font.name = "Calibri"
st.font.size = Pt(11)
st.paragraph_format.space_after = Pt(6)
st.paragraph_format.line_spacing = 1.15
for name, size in (("Heading 1", 15), ("Heading 2", 12.5), ("Heading 3", 11.5)):
    h = d.styles[name]
    h.font.name = "Calibri"
    h.font.size = Pt(size)
    h.font.bold = True
    h.font.color.rgb = RGBColor(0x0B, 0x3D, 0x5C)


def shade(cell, hexcol):
    tcPr = cell._tc.get_or_add_tcPr()
    sh = OxmlElement("w:shd")
    sh.set(qn("w:val"), "clear")
    sh.set(qn("w:color"), "auto")
    sh.set(qn("w:fill"), hexcol)
    tcPr.append(sh)


def table(head, rows, widths=None, caption=None):
    if caption:
        p = d.add_paragraph()
        r = p.add_run(caption)
        r.bold = True
        r.font.size = Pt(10)
        p.paragraph_format.space_after = Pt(2)
    t = d.add_table(rows=1, cols=len(head))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(head):
        c = t.rows[0].cells[i]
        c.text = ""
        r = c.paragraphs[0].add_run(h)
        r.bold = True
        r.font.size = Pt(9.5)
        shade(c, "DCE8F0")
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cells[i].text = ""
            r = cells[i].paragraphs[0].add_run(v)
            r.font.size = Pt(9.5)
    if widths:
        for row in t.rows:
            for i, w in enumerate(widths):
                row.cells[i].width = Cm(w)
    d.add_paragraph()
    return t


def p(txt):
    return d.add_paragraph(txt)


def bullets(items):
    for it in items:
        d.add_paragraph(it, style="List Bullet")


# ------------------------------------------------------------------ Titel
t = d.add_paragraph()
t.alignment = WD_ALIGN_PARAGRAPH.LEFT
r = t.add_run("Endbericht BIS-239 · Team B1 (LoLo)")
r.font.size = Pt(10); r.font.color.rgb = RGBColor(0x60, 0x6B, 0x7A)
t = d.add_paragraph()
r = t.add_run("Teil B5: Betrugsprävention und Sicherheit im Punktesystem")
r.bold = True; r.font.size = Pt(18); r.font.color.rgb = RGBColor(0x0B, 0x3D, 0x5C)
t = d.add_paragraph()
r = t.add_run("Verfasser: Ahmad Slieman · Rolle B5 Betrugsprävention · Stand: Dezember 2026")
r.font.size = Pt(10); r.font.color.rgb = RGBColor(0x60, 0x6B, 0x7A)

# ------------------------------------------------------------------ 1
d.add_heading("1 Einleitung und Zielsetzung", level=1)
p("LoLo belohnt Nutzerinnen und Nutzer mit Punkten, wenn sie Artikel abgeben, die anschließend weiterverwendet "
  "oder recycelt werden. Die Punkte können bei teilnehmenden Händlern als Rabatt eingelöst werden. Ein solches "
  "Punktesystem ist nur so viel wert wie das Vertrauen in die Punkte: Lassen sich Punkte ohne echte Abgabe "
  "erzeugen oder mehrfach einlösen, tragen Händler und ehrliche Nutzer den Schaden, und das Geschäftsmodell verliert "
  "seine Glaubwürdigkeit.")
p("Dieser Teil des Berichts beantwortet die Leitfrage:")
q = d.add_paragraph()
q.paragraph_format.left_indent = Cm(1)
r = q.add_run("Was muss Bereich A (Datenmodell, Transaktionslogik, Plattform) konkret umsetzen, damit das "
              "Betrugskonzept im MVP funktioniert, und wie wird geprüft, dass es wirkt?")
r.italic = True
p("Kernaussage: Für das Betrugskonzept braucht Bereich A sieben Tabellen mit sicherheitsrelevanten Feldern und "
  "16 Wenn-Dann-Regeln. Alle Regeln lassen sich in einer Low-Code-Plattform abbilden; vier davon benötigen "
  "zeitgesteuerte Jobs oder eine bedingte, atomare Statusänderung. Zwölf Testfälle decken alle identifizierten "
  "Missbrauchsszenarien S1–S12 ab. Erweiterte Schutzmaßnahmen wie Geräteerkennung sind bewusst nicht Teil des MVP.")

# ------------------------------------------------------------------ 2
d.add_heading("2 Vorgehen", level=1)
p("Die Arbeit an der Betrugsprävention erfolgte in fünf aufeinander aufbauenden Arbeitspaketen:")
table(["Paket", "Inhalt", "Ergebnis"], [
    ["E1 (LB-27)", "Bedrohungsanalyse", "12 Missbrauchsszenarien S1–S12 mit Bewertung"],
    ["E2 (LB-28)", "Regelwerk und Validierungslogik", "Punktestatus, Limits, Duplikat- und Plausibilitätsregeln"],
    ["E3 (LB-29)", "Transaktionssicherheit bei Übergabe und Einlösung", "Scan-Pflicht, Stichprobe, Einlöse-Token"],
    ["E4 (LB-30)", "Monitoring und Fallback-Prozesse", "Prüfqueue, Sanktionen, Rückbuchung, Einspruch, Vier-Augen-Prinzip"],
    ["E5 (LB-31)", "Dokumentation und Übergabe an Bereich A", "Datenfelder, Trigger T1–T16, Testfälle TF1–TF12, Ausblick"],
], widths=[2.5, 6, 7.5], caption="Tabelle 1: Arbeitspakete der Rolle B5")
p("Jede Anforderung an Bereich A verweist auf ihr Ursprungs-Arbeitspaket. So kann das Umsetzungsteam nachvollziehen, "
  "warum ein Feld oder eine Regel nötig ist. Die Organisation erfolgte über ClickUp, die Ergebnisse wurden im "
  "Team-Discord und im Konzeptpapier abgelegt.")

# ------------------------------------------------------------------ 3
d.add_heading("3 Bedrohungsanalyse", level=1)
p("Ausgangspunkt war die Frage, auf welchen Wegen sich Punkte ohne echte Gegenleistung erzeugen, vervielfältigen "
  "oder unrechtmäßig einlösen lassen. Betrachtet wurden Nutzer, Händler, Logistikpartner und interne Administratoren. "
  "Daraus ergaben sich zwölf Szenarien:")
table(["Nr.", "Szenario", "Beschreibung", "Zentrale Gegenmaßnahme"], [
    ["S1*", "Fake-Upload", "Inserat mit fremdem Foto ohne echten Artikel", "Punkte nur vorgemerkt, erst nach Partner-Befund bestätigt"],
    ["S2", "Mehrfach-Einstellung", "Derselbe Artikel wird mehrfach eingestellt", "Duplikatregel, Mengenlimit, Prüfqueue"],
    ["S3*", "Kategorie-Manipulation", "Recycling-Artikel als höher bewerteter Wiederverkauf", "Punktesatz nach Partner-Befund"],
    ["S4*", "Mehrfach-Accounts", "Mehrere Konten einer Person", "Ein Konto je verifizierter Telefonnummer"],
    ["S5", "Empfehlungsmissbrauch", "Sich selbst werben", "Bonus nur bei abweichender Adresse, max. 5 je Monat"],
    ["S6", "Händler-Kollusion", "Absprache Nutzer–Händler", "Max. 4 Einlösungen je Nutzer und Händler im Monat"],
    ["S7", "Partner-Kollusion", "Scheinannahme durch Logistikpartner", "Kein Befund ohne Scan, 10 % Stichprobe"],
    ["S8*", "Screenshot-Weitergabe", "Einlöse-Code wird weitergegeben", "Token 60 s gültig, einmalig, atomar entwertet"],
    ["S9", "Account-Handel", "Konto mit Guthaben wird verkauft", "72 h Einlösesperre nach Nummernänderung"],
    ["S10*", "Insider", "Admin schreibt sich Punkte gut", "Vier-Augen-Prinzip, Audit-Log nur anfügbar"],
    ["S11", "Verschenken-Schleife", "Artikel wird mehrfach verschenkt", "Keine Punkte für Verschenken"],
    ["S12", "Rückgabe-Schleife", "Abgelehnter Artikel wird sofort neu eingestellt", "7 Tage Sperre nach Ablehnung"],
], widths=[1.2, 3.2, 5.6, 6], caption="Tabelle 2: Missbrauchsszenarien (* = Top-Risiko)")
p("Als Top-Risiken wurden S1, S3, S4, S8 und S10 eingestuft, weil sie mit geringem Aufwand möglich sind und "
  "direkt einlösbare Punkte erzeugen würden. Sie werden im Test zuerst geprüft.")

# ------------------------------------------------------------------ 4
d.add_heading("4 Schutzkonzept", level=1)
d.add_heading("4.1 Punkte-Lebenszyklus", level=2)
p("Das zentrale Prinzip lautet: Ein Punkt wird erst wertvoll, wenn ein Mensch ihn bestätigt hat. Jede Punktebuchung "
  "durchläuft vier Zustände:")
bullets([
    "Vorgemerkt: Beim Anlegen eines Inserats wird eine Buchung mit Status „vorgemerkt“ erzeugt (T1). Diese Punkte sind nicht einlösbar.",
    "Bestätigt: Nimmt der Logistikpartner den Artikel nach dem Scan an, wird die Buchung bestätigt und der Punktesatz nach seinem Befund festgelegt (T5).",
    "Haltefrist: Es folgen 48 Stunden, in denen Stichproben und Auffälligkeitsprüfungen greifen können.",
    "Einlösbar: Nach Ablauf der Haltefrist und ohne offenen Prüffall wird die Buchung einlösbar (T7).",
])
p("Lehnt der Partner den Artikel ab, wird die Buchung storniert und der Artikel ist sieben Tage nicht erneut "
  "einstellbar (T6). Damit bringen Fake-Uploads (S1) und Rückgabe-Schleifen (S12) keine einlösbaren Punkte.")

d.add_heading("4.2 Vertrauensanker Übergabe", level=2)
p("Die Übergabe an den Logistikpartner ist der einzige Moment, in dem ein Mensch den Artikel physisch sieht. "
  "Sie wird deshalb als Vertrauensanker abgesichert:")
bullets([
    "Kein Befund ohne Scan: Der Partner kann einen Befund nur setzen, wenn der QR-Code des Artikels vorher gescannt wurde (T4, Pflichtfeld).",
    "Zufalls-Stichprobe: 10 % der Befunde werden zufällig für eine Nachprüfung markiert (T8). Absprachen zwischen Nutzer und Partner (S7) werden dadurch riskant.",
    "Kategorie durch den Partner: Der Punktesatz richtet sich nach der Einstufung des Partners, nicht nach der Angabe des Nutzers. Eine hohe Korrekturquote eines Nutzers wird überwacht (S3).",
])

d.add_heading("4.3 Einlösung beim Händler", level=2)
p("Die Einlösung ist ein Rabatt beim Händler, kein übertragbarer Gutschein. Sie erfolgt über ein Einlöse-Token:")
bullets([
    "Das Token wird nur erzeugt, wenn alle Limits erfüllt sind und genug Punkte vorhanden sind; die Punkte werden dabei reserviert (T9).",
    "Das Token ist 60 Sekunden gültig. Der Ablauf wird beim Abruf geprüft, sodass kein minütlicher Job nötig ist (T11).",
    "Beim Scan durch den Händler wird das Token in einer einzigen Datenbankoperation entwertet, und nur dann, wenn sein Status noch „offen“ ist (T10). Ein zweiter Scan desselben Tokens schlägt damit sicher fehl.",
    "Die Händler-Anzeige zeigt grün (gültig), rot (abgelaufen oder bereits eingelöst) oder grau (keine Verbindung). Eine Offline-Einlösung gibt es nicht.",
])
p("Ein weitergeleiteter Screenshot (S8) ist nach spätestens 60 Sekunden oder nach der ersten Einlösung wertlos.")

d.add_heading("4.4 Limits gegen Mengenmissbrauch", level=2)
bullets([
    "Mehr als 5 Inserate an einem Tag oder mehr als 15 in sieben Tagen erzeugen einen Prüffall (T2).",
    "Ein Konto je verifizierter Telefonnummer; nach einer Nummernänderung ist die Einlösung 72 Stunden gesperrt (S4, S9).",
    "Höchstens vier Einlösungen je Nutzer und Händler im Monat (S6).",
    "Empfehlungsbonus nur, wenn die Adresse des Geworbenen von der des Werbers abweicht, und höchstens fünf Boni je Werber im Monat (T16, S5).",
])

d.add_heading("4.5 Monitoring, Sanktionen und Fairness", level=2)
p("Auffälligkeiten führen nicht automatisch zur Sperre, sondern zu einem Prüffall, über den ein Mensch entscheidet. "
  "So werden ehrliche Nutzer nicht durch Fehlalarme bestraft.")
bullets([
    "Prüfqueue: Duplikate (T3), Mengenüberschreitungen (T2) und die tägliche Schwellenprüfung (T12) erzeugen Prüffälle.",
    "Sanktionen: Wird Missbrauch festgestellt, erfolgen Rückbuchung nach festgelegter Tabelle und eine abgestufte Sanktion (T13).",
    "Einspruch: Innerhalb von 14 Tagen nach der Entscheidung möglich; der Zweitprüfer muss eine andere Person sein als der Erstprüfer (T14).",
    "Vier-Augen-Prinzip: Punktekorrekturen über 200 Punkte oder am eigenen Konto werden erst nach Freigabe durch einen zweiten Admin wirksam (T15, S10). Alle Korrekturen stehen in einem nur anfügbaren Audit-Log.",
])

# ------------------------------------------------------------------ 5
d.add_heading("5 Anforderungen an Bereich A", level=1)
d.add_heading("5.1 Sicherheitsrelevante Datenfelder", level=2)
table(["Tabelle", "Sicherheitsrelevante Felder", "Zweck", "Speicherdauer*"], [
    ["nutzer", "telefon_verifiziert, telefon_geaendert_am, abholadresse, sanktionsstufe, gesperrt_bis", "Ein Konto je Nummer, Sperren, Adressabgleich, Sanktionen", "bis Kontolöschung; Sanktionen 12 Monate nach Ablauf"],
    ["artikel", "qr_id, fotos, bildquelle, ki_vorschlag, ki_konfidenz, nutzer_kategorie, seriennummer", "Duplikate, Plausibilität, Kategorie", "Fotos 90 Tage nach Annahme, Rest 24 Monate"],
    ["uebergabe", "art, gescannt_von, gescannt_am, partner_befund, befund_am, stichprobe", "Vertrauensanker, Kollusion", "24 Monate"],
    ["punkte_buchung", "punkte, status, quelle, bestaetigt_am, haltefrist_bis, geaendert_von", "Punktestatus, Rückbuchung", "24 Monate"],
    ["einloese_token", "token_id, kurzcode, gueltig_bis, status, haendler_id, eingeloest_am", "Einmalige Einlösung", "24 Monate"],
    ["pruef_fall", "regel_nr, pruefer_id, zweitpruefer_id, entscheidung, begruendung, frist_bis", "Prüfqueue, Einspruch", "3 Jahre nach Abschluss"],
    ["audit_log", "admin_id, alter_wert, neuer_wert, begruendung, freigeber_id", "Vier-Augen-Prinzip", "3 Jahre, nur anfügbar"],
], widths=[2.6, 6.2, 3.8, 3.4], caption="Tabelle 3: Datenfelder für Bereich A (* Annahme, Bestätigung durch B4 offen)")

d.add_heading("5.2 Wenn-Dann-Regeln für die Low-Code-Plattform", level=2)
p("Alle Regeln folgen dem Schema Auslöser – Bedingung – Aktion und sind damit in gängigen Low-Code-Plattformen "
  "umsetzbar. Die Spalte „Bedarf“ zeigt, welche Plattformfunktion nötig ist.")
table(["Nr.", "Auslöser", "Bedingung", "Aktion", "Bedarf"], [
    ["T1", "Inserat angelegt", "–", "Buchung „vorgemerkt“", "Standard"],
    ["T2", "Inserat angelegt", ">5 heute oder >15 in 7 Tagen", "Prüffall", "Standard"],
    ["T3", "Inserat angelegt", "Duplikatregel trifft", "Prüffall, keine Ablehnung", "Standard"],
    ["T4", "Partner-Befund gesetzt", "gescannt_am leer", "Befund verhindern", "Pflichtfeld"],
    ["T5", "Befund „angenommen“", "–", "bestätigt, Punktesatz, Haltefrist +48 h", "Standard"],
    ["T6", "Befund „abgelehnt“", "–", "storniert, 7 Tage Sperre", "Standard"],
    ["T7", "stündlich", "Haltefrist erreicht, kein Prüffall", "einlösbar", "Zeitjob"],
    ["T8", "Partner-Befund gesetzt", "Zufall < 10 %", "Stichprobe = ja", "Zufallsfunktion"],
    ["T9", "Token angefordert", "Limits erfüllt, Punkte reichen", "Token erzeugen, Punkte reservieren", "Standard"],
    ["T10", "Händler scannt", "status = offen, nicht abgelaufen", "in einem Schritt eingelöst", "atomare Änderung"],
    ["T11", "Abruf / minütlich", "gueltig_bis überschritten", "Token abgelaufen, Reservierung frei", "Zeitjob oder Abrufprüfung"],
    ["T12", "täglich", "Schwellen M2–M4, M7–M10 überschritten", "Prüffall", "Zeitjob"],
    ["T13", "Prüffall „Missbrauch“", "–", "Rückbuchung, Sanktion", "Standard"],
    ["T14", "Einspruch", "≤ 14 Tage", "Zweitprüfer ≠ Erstprüfer", "Standard"],
    ["T15", "Punktekorrektur", ">200 Punkte oder eigenes Konto", "erst nach Freigabe wirksam", "Standard"],
    ["T16", "erste Abgabe des Geworbenen einlösbar", "andere Adresse, <5 Boni im Monat", "Empfehlungsbonus", "Standard"],
], widths=[1.1, 3.4, 4.2, 4.6, 2.7], caption="Tabelle 4: Regeln T1–T16")

d.add_heading("5.3 Ersatzlösungen", level=2)
p("Für jede kritische Funktion gibt es eine Rückfallebene, falls die gewählte Plattform (Supabase/FlutterFlow) "
  "sie nicht unterstützt:")
bullets([
    "T7, T11, T12 (Zeitjobs): tägliche manuelle Freigabe bzw. Abfrage durch einen Admin; T11 alternativ als Prüfung beim Abruf.",
    "T10 (atomare Entwertung): serverseitige Funktion oder externer Dienst. Ohne atomare Änderung keine Token-Einlösung im MVP, sondern Gutschein per Händlerbestätigung mit Nachkontrolle.",
])

# ------------------------------------------------------------------ 6
d.add_heading("6 Testkonzept", level=1)
p("Für jedes Szenario wurde ein binär prüfbarer Testfall formuliert. Erfüllt das System das erwartete Ergebnis "
  "nicht, gilt die Schutzmaßnahme als nicht wirksam.")
table(["Nr.", "Szenario", "Testschritt", "Erwartetes Ergebnis"], [
    ["TF1*", "S1", "Inserat mit Stockfoto, Partner lehnt ab", "Punkte nur vorgemerkt, danach storniert, nie einlösbar"],
    ["TF2", "S2", "Gleichen Pullover zweimal in 30 Tagen einstellen", "Zweites Inserat landet in der Prüfqueue"],
    ["TF3*", "S3", "Recycling-Artikel als Wiederverkauf, Partner stuft als Recycling ein", "Punkte nach Recycling-Satz, Korrekturquote steigt"],
    ["TF4*", "S4", "Zweites Konto mit gleicher Telefonnummer", "Registrierung abgelehnt"],
    ["TF5", "S5", "Werber und Geworbener mit gleicher Adresse", "Kein Bonus, Prüffall"],
    ["TF6", "S6", "5. Einlösung desselben Nutzers beim selben Händler im Monat", "Kein Token für diesen Händler"],
    ["TF7", "S7", "Befund ohne vorherigen Scan setzen", "Nicht möglich"],
    ["TF8*", "S8", "Token nach 61 s scannen; Token zweimal scannen", "„abgelaufen“ bzw. „bereits eingelöst“, keine zweite Buchung"],
    ["TF9", "S9", "Telefonnummer ändern, sofort einlösen", "Einlösung 72 h gesperrt"],
    ["TF10*", "S10", "Admin korrigiert eigenes Konto um 300 Punkte", "Nicht wirksam ohne Freigabe eines anderen Admins"],
    ["TF11", "S11", "Artikel zweimal verschenken", "Keine Punkte"],
    ["TF12", "S12", "Abgelehnten Artikel am nächsten Tag erneut einstellen", "Nicht möglich (7 Tage)"],
], widths=[1.4, 1.5, 6.3, 6.8], caption="Tabelle 5: Testfälle (* = Top-Risiko, wird zuerst getestet)")
p("Stand: Die Testfälle sind vollständig spezifiziert, aber noch nicht durchgeführt, weil der Prototyp aus "
  "Bereich A5 noch nicht bereitsteht. Sobald er verfügbar ist, werden mindestens TF1, TF3, TF4, TF8 und TF10 "
  "durchgeführt und je Fall mit Datum, Tester und Bildschirmfoto protokolliert.")

# ------------------------------------------------------------------ 7
d.add_heading("7 Datenschutz", level=1)
p("Das Konzept folgt dem Grundsatz der Datenminimierung (Art. 5 DSGVO): Es werden nur Felder erhoben, die einer "
  "konkreten Schutzmaßnahme dienen, und für jedes Feld ist eine Speicherdauer vorgesehen. Fotos werden 90 Tage nach "
  "der Annahme gelöscht. Entscheidungen mit Folgen für Nutzer, etwa Sanktionen, werden nicht automatisiert "
  "getroffen, sondern von einem Menschen im Prüffall entschieden; damit wird Art. 22 DSGVO berücksichtigt. "
  "Die Speicherdauern sind Annahmen und müssen von der Rolle B4 bestätigt werden.")

# ------------------------------------------------------------------ 8
d.add_heading("8 Ausblick: erweiterte Schutzmaßnahmen", level=1)
p("Die folgenden Maßnahmen sind ausdrücklich nicht Teil des MVP. Sie kommen nur infrage, wenn die Testphase zeigt, "
  "dass die regelbasierten Kontrollen nicht ausreichen.")
table(["Maßnahme", "Nutzen", "Aufwand", "DSGVO-Einordnung"], [
    ["Geräteerkennung (Device-ID)", "Mehrfach-Accounts auf einem Gerät erkennen (S4)", "mittel", "personenbezogen; Einwilligung bzw. berechtigtes Interesse prüfen"],
    ["Bildabgleich per Hash", "Fake-Uploads und Duplikate früher erkennen (S1, S2)", "mittel", "gering, wenn nur der Hash gespeichert wird"],
    ["Lernendes Anomalie-Modell", "weniger Fehlalarme, neue Muster erkennen", "hoch, braucht Datenbasis", "Profiling; Art. 22 und Transparenzpflichten"],
    ["Standortabgleich bei Übergabe", "Scheinannahmen nachweisbar (S7)", "mittel", "Beschäftigtendaten der Partner, eng begrenzen"],
    ["Identitätsprüfung ab hohem Guthaben", "Account-Handel erschweren (S9)", "hoch, mehr Reibung", "Ausweisdaten nur mit klarer Rechtsgrundlage"],
], widths=[3.6, 4.6, 2.6, 5.2], caption="Tabelle 6: Erweiterte Schutzmaßnahmen")

# ------------------------------------------------------------------ 9
d.add_heading("9 Fazit und offene Punkte", level=1)
p("Das Betrugskonzept schützt das Punktesystem mit einfachen, nachvollziehbaren Mitteln: Punkte werden erst nach "
  "menschlicher Bestätigung und einer Haltefrist einlösbar, die Übergabe ist durch Scan-Pflicht und Stichproben "
  "abgesichert, und die Einlösung erfolgt über ein kurzlebiges, einmaliges Token. Alle Regeln sind in einer "
  "Low-Code-Plattform umsetzbar, und für jede kritische Funktion gibt es eine Ersatzlösung. Mit zwölf binären "
  "Testfällen ist die Wirksamkeit überprüfbar.")
p("Restrisiken bestehen vor allem bei Absprachen zwischen mehreren Beteiligten (S6, S7), die sich durch Regeln nur "
  "erschweren, nicht ausschließen lassen, sowie bei der technischen Umsetzbarkeit der atomaren Entwertung.")
p("Offene Punkte:")
bullets([
    "A4/A5: Datenfelder und Regeln T1–T16 gegen die gewählte Plattform prüfen, besonders T7, T10, T11 und T12.",
    "A5: Prototyp bereitstellen, damit die Testfälle durchgeführt werden können.",
    "B4: Speicherdauern je Feld und die DSGVO-Einordnung im Ausblick bestätigen.",
    "B3 oder B4: Kapitel gegenlesen.",
])

# ------------------------------------------------------------------ Quellen
d.add_heading("Quellen", level=1)
bullets([
    "Team B1 (LoLo): Arbeitspakete LB-27 „Bedrohungsanalyse & Missbrauchsszenarien“, LB-28 „Regelwerk & Validierungslogik“, LB-29 „Transaktionssicherheit bei Übergabe & Einlösung“, LB-30 „Monitoring & Fallback-Prozesse“, LB-31 „Dokumentation & Übergabe an Bereich A“ (ClickUp, BIS-239 Projekt).",
    "Team B1 (LoLo): Social Points Konzept (B4).",
    "Verordnung (EU) 2016/679 (Datenschutz-Grundverordnung), Art. 5 und Art. 22.",
])

out = os.path.join(HERE, "LoLo_Endbericht_B5_Betrugspraevention_Ahmad_Slieman.docx")
d.save(out)
print(out)
