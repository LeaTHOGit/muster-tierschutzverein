"""Erzeugt die leere Tabelle für einen neuen Verein: python generator/make_sheet.py
Gelb = muss ausgefüllt werden. Grau = kann leer bleiben oder hat schon einen sinnvollen Wert."""
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

MUST, SECTION = PatternFill("solid", fgColor="FFF1C9"), PatternFill("solid", fgColor="1E4634")
# (Feld, Vorgabe, Pflicht, Erklärung)
VEREIN = [
 ("1. Wer ihr seid", [
  ("name", "", True, "Name wie im Vereinsregister"),
  ("email", "", True, "Hier kommen Anfragen an"),
  ("hero_titel", "", True, "Große Überschrift, ein kurzer Satz"),
  ("hero_text", "", True, "Zwei Sätze: was ihr tut"),
  ("mission_1_titel", "Retten", False, "Euer Auftrag in drei Teilen. Ohne Text wird der Teil nicht gezeigt"), ("mission_1_text", "", False, "Ein bis zwei Sätze"),
  ("mission_2_titel", "Versorgen", False, ""), ("mission_2_text", "", False, ""),
  ("mission_3_titel", "Vermitteln", False, ""), ("mission_3_text", "", False, ""),
  ("hero_eyebrow", "", False, "Z. B. Tierschutz aus Rumänien"),
  ("hero_foto", "", False, "Breites Titelfoto, Motiv rechts. Leer = ein Hundefoto"),
  ("spenden_foto", "", False, "Breites Foto neben dem Spendenaufruf"), ("banner_text", "", False, "Ein Satz zum Spendenaufruf"),
  ("hunde_intro", "", False, "Kurzer Text über der Hundeliste"),
  ("geschichte_text", "", False, "Wie alles begann"), ("geschichte_name", "", False, ""),
  ("geschichte_rolle", "", False, ""), ("geschichte_foto", "", False, "Google-Drive-Link")]),
 ("2. Geld und Spenden", [
  ("iban", "", True, "Wird geprüft"), ("kontoinhaber", "", True, ""), ("bic", "", False, ""),
  ("verwendungszweck", "Spende", False, ""), ("spenden_intro", "", False, "Wofür Spenden gebraucht werden"),
  ("paypal_link", "", False, "https://www.paypal.me/..."), ("spenden_betraege", "10,25,50", False, "Nur mit paypal.me"),
  ("quittung_text", "", False, "Hinweis zur Spendenquittung, selbst prüfen")]),
 ("3. Kontakt und Mitmachen", [
  ("anfrage_formular", "", False, "Vorausgefüllter Formular-Link mit HUND. Leer = E-Mail"),
  ("patenschaft_formular", "", False, "Formular-Link für Patenschaften, mit HUND. Leer = keine E-Mail, nur Hinweis"),
  ("telefon", "", False, ""), ("whatsapp", "", False, "Z. B. 4917012345678"),
  ("instagram", "", False, ""), ("facebook", "", False, ""), ("kontakt_text", "", False, "Z. B. wie schnell ihr antwortet"),
  ("besuch_text", "", False, ""), ("pflege_text", "", False, "Leer = kein Pflegestellen-Aufruf"),
  ("mitglied_text", "", False, "Leer = kein Mitglied-Block"), ("mitglied_link", "", False, ""),
  ("sachspenden_text", "", False, ""), ("wunschliste_link", "", False, ""),
  ("einkaufen_text", "", False, ""), ("einkaufen_link", "", False, ""),
  ("ehrenamt_text", "", False, "Leer = kein Ehrenamt-Block"), ("ehrenamt_link", "", False, "Anmeldeformular. Leer = E-Mail"),
  ("wirkung_1_betrag", "", False, "Z. B. 10. Nur eigene, ehrliche Angaben"), ("wirkung_1_text", "", False, "Was dieser Betrag bewirkt"),
  ("wirkung_2_betrag", "", False, ""), ("wirkung_2_text", "", False, ""),
  ("wirkung_3_betrag", "", False, ""), ("wirkung_3_text", "", False, "")]),
 ("6. Aussehen", [
  ("logo", "", False, "Bild-Link. Leer = Pfote"), ("hero_layout", "foto", False, "foto / text"),
  ("farbe_haupt", "", False, "Knöpfe und Flächen, z. B. #AE5526"), ("farbe_akzent", "", False, "Z. B. #5F6638"),
  ("farbe_hintergrund", "", False, "Hell, z. B. #FBF1E4"), ("farbe_text", "", False, "Dunkel, z. B. #4A2C20")]),
 ("4. Rechtliches", [
  ("anschrift_strasse", "", True, ""), ("anschrift_plz_ort", "", True, ""), ("vertreten_durch", "", True, "Vorstand"),
  ("registergericht", "", True, ""), ("registernummer", "", True, "VR ..."), ("verantwortlich", "", True, "Name und Anschrift"),
  ("hosting_anbieter", "GitHub Inc., 88 Colin P. Kelly Jr. Street, San Francisco, CA 94107, USA (GitHub Pages)", True, ""),
  ("aufsichtsbehoerde", "", False, "Datenschutzbehörde eures Bundeslandes"), ("gemeinnuetzig_text", "", False, ""),
  ("paragraph11_text", "", False, ""), ("domain", "", False, ""),
  ("rechtstexte_geprueft", "nein", True, "Erst auf ja setzen, wenn ihr Impressum und Datenschutz gelesen habt")]),
 ("5. Einstellungen und Überschriften (nur ändern wenn gewünscht)", [
  ("hunde_anzeigen", "ja", False, "ja / nein"), ("senior_ab_jahren", "8", False, "Ab diesem Alter: Senior"),
  ("veraltet_nach_tagen", "60", False, ""), ("veraltet_modus", "hinweis", False, "hinweis / ausblenden")] + [
  (f"text_{k}_titel", "", False, f"Leer = „{v}“") for k, v in (
   ("mission", "Wofür wir uns einsetzen"), ("hunde", "Diese Hunde warten auf dich"), ("angekommen", "Angekommen"), ("adoption", "So läuft die Adoption"),
   ("team", "Die Menschen hinter den Pfoten"), ("pflege", "Wir suchen Pflegestellen"),
   ("teaser", "Auf der Suche nach einem Zuhause"), ("banner", "Gemeinsam können wir etwas bewegen"), ("spenden", "Spenden und Patenschaften"))]),
]
TABS = {
 "Hunde": (["Name", "Geschlecht", "Rasse", "Alter", "Altersgruppe", "Größe", "Land", "Standort", "Status", "Dringend", "Ausreise", "Kinder", "Hunde", "Katzen",
            "Gechippt", "Geimpft", "Kastriert", "Mittelmeertest", "Schutzgebühr", "Kurz", "Beschreibung", "Hinweis", "Foto", "Weitere Fotos", "Video", "Aktualisiert"], []),
 "Vermittelt": (["Name", "Land", "Foto", "Zitat", "Datum"], []),
 "Team": (["Vorname", "Rolle", "Satz", "Foto"], []),
 "Termine": (["Datum", "Titel", "Ort"], []),
 "Ablauf": (["Titel", "Text"], [
   ["Hund kennenlernen", "Schau dir unsere Hunde an und finde einen Hund, der zu dir passt."],
   ["Kontakt aufnehmen", "Fülle unser Anfrageformular aus."],
   ["Kennenlernen", "Sprich mit unserem Team und vereinbare ein Treffen."],
   ["Vorbereitung", "Vorkontrolle, Formalitäten und gegebenenfalls die Reisevorbereitung."],
   ["Gemeinsam ankommen", "Heiße dein neues Familienmitglied willkommen. Wir sind auch danach für dich da."]]),
 "FAQ": (["Frage", "Antwort"], [[q, ""] for q in ("Was kostet die Adoption?", "Kann ich den Hund vorher kennenlernen?",
                                                 "Wie reist der Hund nach Deutschland?", "Was passiert, wenn es nicht passt?")]),
 "Patenschaften": (["Titel", "Rhythmus", "Betrag", "Text"], []),
}
CHOICES = {"Geschlecht": "Hündin,Rüde,unbekannt", "Altersgruppe": "Welpe,Erwachsen,Senior,unbekannt", "Größe": "klein,mittel,groß,unbekannt",
           "Status": "Ausreisebereit,Ausreise geplant,In Deutschland,Reserviert,Vermittelt",
           "Kinder": "ja,nein,unbekannt", "Hunde": "ja,nein,unbekannt", "Katzen": "ja,nein,unbekannt",
           "Gechippt": "ja,nein,unbekannt", "Geimpft": "ja,nein,unbekannt", "Kastriert": "ja,nein,unbekannt"}


def build(out):
    wb = Workbook()
    ws = wb.active
    ws.title = "Verein"
    ws.append(["Feld", "Wert", "Hinweis"])
    for title, rows in VEREIN:
        ws.append([title])
        for c in ws[ws.max_row][:1] + tuple(ws.cell(ws.max_row, i) for i in (2, 3)):
            c.fill, c.font = SECTION, Font(bold=True, color="FFFFFF")
        for key, value, must, hint in rows:
            ws.append([key, value, ("PFLICHT. " if must else "") + hint])
            ws.cell(ws.max_row, 2).number_format = "@"
            if must:
                ws.cell(ws.max_row, 2).fill = MUST
    for col, width in (("A", 30), ("B", 60), ("C", 62)):
        ws.column_dimensions[col].width = width
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    for name, (cols, rows) in TABS.items():
        t = wb.create_sheet(name)
        t.append(cols)
        for r in rows:
            t.append(r)
        for i, col in enumerate(cols, start=1):
            letter = t.cell(1, i).column_letter
            t.column_dimensions[letter].width = 50 if col in ("Beschreibung", "Text", "Antwort") else 18
            for n in range(2, 101):
                t.cell(n, i).number_format = "@"
            if col in CHOICES and name == "Hunde":
                dv = DataValidation(type="list", formula1=f'"{CHOICES[col]}"', allow_blank=True)
                t.add_data_validation(dv)
                dv.add(f"{letter}2:{letter}200")
    for t in wb.worksheets:
        t.freeze_panes = "A2"
        for c in t[1]:
            c.font = Font(bold=True)
    wb.save(out)


if __name__ == "__main__":
    out = Path(__file__).resolve().parent.parent / "Vorlage-Tierschutzverein.xlsx"
    build(out)
    print("Geschrieben:", out)
