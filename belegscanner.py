# -*- coding: utf-8 -*-
"""
Belegscanner - liest Fotos von Belegen offline aus und erstellt eine Excel-Tabelle.

Texterkennung: eingebaute Windows-Texterkennung (Windows 10/11), kein Internet noetig.
Erkannt werden: Titel (Haendler), Datum, Gesamtbetrag. Unsichere Werte werden
in der Tabelle gelb markiert.

Aufruf:  python belegscanner.py              -> Oberflaeche
         python belegscanner.py <Ordner>     -> ohne Oberflaeche, direkt Excel
"""
import asyncio
import datetime as dt
import os
import re
import sys
import tempfile
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

BILD_ENDUNGEN = {".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff",
                 ".heic", ".heif", ".webp"}

# ---------------------------------------------------------------------------
# Auswertung des erkannten Textes (plattformunabhaengig)
# ---------------------------------------------------------------------------

MONATE = {"jan": 1, "feb": 2, "mär": 3, "mae": 3, "mar": 3, "apr": 4,
          "mai": 5, "may": 5, "jun": 6, "jul": 7, "aug": 8, "sep": 9,
          "okt": 10, "oct": 10, "nov": 11, "dez": 12, "dec": 12}

RE_DATUM_NUM = re.compile(
    r"(?<!\d)(\d{1,2})\s?([./-])\s?(\d{1,2})\s?\2\s?(\d{4}|\d{2})(?!\d)")
RE_DATUM_ISO = re.compile(r"(?<!\d)(\d{4})-(\d{1,2})-(\d{1,2})(?!\d)")
RE_DATUM_TEXT = re.compile(
    r"(?<!\d)(\d{1,2})\.?\s*(jan|feb|mär|mae|mar|apr|mai|may|jun|jul|aug|"
    r"sep|okt|oct|nov|dez|dec)[a-zäöü]*\.?\s*(\d{4})", re.IGNORECASE)
RE_DATUM_LOCKER = re.compile(
    r"(?<!\d)(\d{1,2})[\s.,:/-]+(\d{1,2})[\s.,:/-]*(\d{2,5})(?!\d)")
RE_UHRZEIT = re.compile(r"(?<!\d)\d{1,2}:\d{2}(:\d{2})?(?!\d)")
RE_PROZENT = re.compile(r"\d+(?:[.,]\d+)?\s?%")
RE_BETRAG = re.compile(
    r"(?<![\d,.])(-?(?:\d{1,3}(?:[.']\d{3})+|\d+))\s?[,.]\s?(\d{2})(?![\d%])")

# Schluesselwoerter fuer den Gesamtbetrag (Punktzahl = wie sicher)
SCHLUESSEL = [
    (4, r"zu\s*zahlen|zahlbetrag|endpreis|endbetrag|endsumme|gesamtbetrag|"
        r"gesamtsumme|rechnungsbetrag|rechnungssumme|rechnungsendbetrag|"
        r"\btotal\b"),
    (3, r"summe|gesamt(?!preis)|betrag\s*eur"),
    (2, r"girocard|ec[\s-]*karte|kartenzahlung|karte|visa|mastercard|"
        r"maestro|kreditkarte|paypal|brutto|zahlung|betrag"),
    (1, r"\bbar\b|\beur\b|€"),
]
AUSSCHLUSS = re.compile(
    r"zwischen|netto|mwst|mw\.?\s?st|\bust\b|ust\.?-?id|steuer|rückgeld|rueckgeld|zurück|"
    r"zurueck|gegeben|rabatt|pfand|nachlass|coupon|gutschein|punkte|payback|"
    r"ersparnis|gespart|sie sparen", re.IGNORECASE)

TITEL_SKIP = re.compile(
    r"www\.|http|@|\btel\b|telefon|\bfax\b|str\.|straße|strasse|platz\b|"
    r"\bweg\b|\d{5}|ust|steuer|datum|uhrzeit|kasse|\bbon\b|beleg|"
    r"rechnung|quittung|willkommen|herzlich|danke|filiale|markt\s*nr|"
    r"öffnungszeit|kundenbeleg|kopie|original", re.IGNORECASE)

GENERISCHER_DATEINAME = re.compile(
    r"^(img|pxl|dsc|dscn|dcim|photo|foto|bild|image|scan|screenshot|"
    r"whatsapp|signal|telegram|cam|camera|pic|p\d|\d)", re.IGNORECASE)


def _datum_gueltig(tag, monat, jahr):
    if jahr < 100:
        jahr += 2000
    heute = dt.date.today()
    if not (2000 <= jahr <= heute.year + 1):
        return None
    try:
        return dt.date(jahr, monat, tag)
    except ValueError:
        return None


def finde_datum(zeilen):
    """Erstes plausibles Datum, das nicht in der Zukunft liegt."""
    kandidaten = []
    for zeile in zeilen:
        for m in RE_DATUM_NUM.finditer(zeile):
            d = _datum_gueltig(int(m.group(1)), int(m.group(3)), int(m.group(4)))
            if d:
                kandidaten.append(d)
        for m in RE_DATUM_ISO.finditer(zeile):
            d = _datum_gueltig(int(m.group(3)), int(m.group(2)), int(m.group(1)))
            if d:
                kandidaten.append(d)
        for m in RE_DATUM_TEXT.finditer(zeile):
            monat = MONATE.get(m.group(2).lower()[:3])
            if monat:
                d = _datum_gueltig(int(m.group(1)), monat, int(m.group(3)))
                if d:
                    kandidaten.append(d)
    heute = dt.date.today()
    for d in kandidaten:
        if d <= heute:
            return d, True
    if kandidaten:
        return kandidaten[0], True
    # Notloesung: Zeilen mit "Datum", Trennzeichen fehlen oder sind verlesen
    for zeile in zeilen:
        if not re.search(r"datum|start", zeile, re.IGNORECASE):
            continue
        for m in RE_DATUM_LOCKER.finditer(zeile):
            jahr = m.group(3)
            jahr = jahr[-4:] if len(jahr) >= 4 else jahr[-2:]
            d = _datum_gueltig(int(m.group(1)), int(m.group(2)), int(jahr))
            if d and d <= heute:
                return d, False
    return None, False


def _bereinige(zeile):
    zeile = RE_DATUM_NUM.sub(" ", zeile)
    zeile = RE_DATUM_ISO.sub(" ", zeile)
    zeile = RE_UHRZEIT.sub(" ", zeile)
    zeile = RE_PROZENT.sub(" ", zeile)
    return zeile


def betraege_in(zeile):
    werte = []
    for m in RE_BETRAG.finditer(_bereinige(zeile)):
        ganz = m.group(1).replace(".", "").replace("'", "")
        negativ = ganz.startswith("-")
        wert = int(ganz.lstrip("-") or 0) + int(m.group(2)) / 100
        werte.append(-wert if negativ else wert)
    return [w for w in werte if 0 < w < 1_000_000]


def finde_betrag(zeilen):
    """Liefert (Betrag, sicher?)."""
    treffer = []  # (punkte, betrag)
    for i, zeile in enumerate(zeilen):
        if AUSSCHLUSS.search(zeile):
            continue
        punkte = 0
        for p, muster in SCHLUESSEL:
            if re.search(muster, zeile, re.IGNORECASE):
                punkte = p
                break
        if not punkte:
            continue
        werte = betraege_in(zeile)
        if not werte:
            # Betrag steht evtl. in der naechsten Zeile
            for folgezeile in zeilen[i + 1:i + 3]:
                if AUSSCHLUSS.search(folgezeile):
                    break
                werte = betraege_in(folgezeile)
                if werte:
                    break
        if werte:
            treffer.append((punkte, werte[-1]))
    if treffer:
        beste = max(p for p, _ in treffer)
        # Endbetraege stehen meist unter Zwischensummen -> letzte Fundstelle
        betrag = [w for p, w in treffer if p == beste][-1]
        return round(betrag, 2), beste >= 2
    # Notloesung: groesster Betrag auf dem Beleg
    alle = [w for z in zeilen if not AUSSCHLUSS.search(z) for w in betraege_in(z)]
    if alle:
        return round(max(alle), 2), False
    return None, False


BEKANNTE_HAENDLER = [
    "Media Markt", "Saturn", "Amazon", "Rewe", "Edeka", "Aldi", "Lidl",
    "Kaufland", "Penny", "Norma", "dm-drogerie", "Rossmann", "Müller",
    "Obi", "Bauhaus", "Hornbach", "Toom", "Hagebau", "Ikea", "Fressnapf",
    "Decathlon", "Thalia", "Hugendubel", "Conrad", "Cyberport", "Apple",
    "Fielmann", "Apollo", "Aral", "Shell", "Esso", "Deutsche Bahn",
    "Peek & Cloppenburg", "Uniqlo", "Zalando", "About You", "Otto",
    "H&M", "Zara", "C&A", "Breuninger", "Galeria", "Tchibo", "eBay",
    "Saal Digital", "CEWE", "Telekom", "Vodafone", "HandyParken", "MVG",
    "Douglas", "Expert", "Euronics", "Notebooksbilliger", "Alternate",
    "BayWa", "Raiffeisen", "Maschinenring", "SVLFG", "Stihl", "Husqvarna",
    "Landi", "Agravis", "Kramp",
]
RE_RECHTSFORM = re.compile(
    r"\b(GmbH|mbH|AG|KG|OHG|UG|GbR|e\.\s?K\.|e\.\s?V\.|SE)\b")
RE_ADRESSE = re.compile(
    r"(str\.|straße|strasse|weg|platz|allee|gasse|ring)\s*\d|\b\d{5}\b",
    re.IGNORECASE)
RE_ANREDE = re.compile(r"^(herrn?|frau|familie|firma)\b", re.IGNORECASE)
RE_SAUBER = re.compile(r"^[A-Za-zÄÖÜäöüß0-9 .&'+-]+$")


def _titel_kandidat(zeile):
    text = re.sub(r"\s{2,}", " ", zeile.strip(" .,:;-_*#|=+~'\""))
    buchstaben = sum(c.isalpha() for c in text)
    if buchstaben < 3 or buchstaben < 0.6 * len(text.replace(" ", "")):
        return None
    if not RE_SAUBER.match(text) or TITEL_SKIP.search(text):
        return None
    return text


def _schoen(text):
    return text.title() if text.isupper() and len(text) > 3 else text


def _firma_aus_zeile(zeile):
    """'Saal Digital Fotoservice GmbH | Zeppelinstr. 36' -> 'Saal Digital Fotoservice GmbH'"""
    teil = re.split(r"[|•·,]|\s[-–]\s", zeile)
    for t in teil:
        m = RE_RECHTSFORM.search(t)
        if m:
            name = t[:m.end()].strip(" .:;-")
            name = re.sub(r"^\W+", "", name)
            vorne = t[:m.start()]
            if sum(c.isalpha() for c in vorne) >= 5 and len(name) <= 60:
                return name
    return None


def finde_aussteller(zeilen):
    gesamt = " ".join(zeilen)
    for name in BEKANNTE_HAENDLER:
        kern = re.escape(name).replace(r"\ ", r"\s*")
        # lange Namen auch innerhalb verlesener Woerter (z.B. "wwwuniQlo.com")
        muster = (kern if len(name) >= 5 else r"\b" + kern) + r"\b"
        if re.search(muster, gesamt, re.IGNORECASE):
            return name
    kopf = zeilen[:15]
    # Empfaengerblock (eigener Name ueber der Adresse) erkennen
    empfaenger = set()
    for i, zeile in enumerate(kopf):
        if RE_ANREDE.match(zeile.strip()):
            empfaenger.update({i, i + 1})
        # Name direkt ueber einer Adresse (erst ab Zeile 3, oben steht der Absender)
        if i > 2 and RE_ADRESSE.search(zeile) and not RE_RECHTSFORM.search(zeile):
            empfaenger.add(i - 1)
    # Firmenname mit Rechtsform (GmbH, AG, KG ...)
    for i, zeile in enumerate(kopf):
        if i not in empfaenger:
            firma = _firma_aus_zeile(zeile)
            if firma:
                return firma
    for i, zeile in enumerate(kopf[:10]):
        if i in empfaenger or RE_ADRESSE.search(zeile):
            continue
        text = _titel_kandidat(zeile)
        if not text:
            continue
        # Einzelnes Wort (z.B. "STADT") mit der Folgezeile ergaenzen
        if len(text.split()) == 1 and i + 1 < len(kopf) \
                and i + 1 not in empfaenger:
            folge = _titel_kandidat(kopf[i + 1])
            if folge and len(folge.split()) <= 2:
                text = f"{text} {folge}"
        return _schoen(text)
    return None


def lade_titel_regeln(text):
    """Zeilen der Form 'Suchbegriff1, Suchbegriff2 = Titel | Kategorie'."""
    regeln = []
    for zeile in text.splitlines():
        zeile = zeile.strip()
        if zeile.startswith("[") and zeile.endswith("]"):
            break  # ab hier folgen andere Abschnitte (z.B. [Händler])
        if not zeile or zeile.startswith("#") or "=" not in zeile:
            continue
        links, rechts = zeile.split("=", 1)
        titel, _, kategorie = rechts.partition("|")
        begriffe = [b.strip().lower() for b in links.split(",") if b.strip()]
        if begriffe and titel.strip():
            regeln.append((begriffe, titel.strip(), kategorie.strip()))
    return regeln


TITEL_REGELN = []

STANDARD_REGELN = '''\
# Titel-Regeln für den Belegscanner
# =================================
# Format:   Suchbegriff1, Suchbegriff2 = Titel | Steuer-Kategorie
#
# - Kommt einer der Suchbegriffe im Beleg vor, wird der Titel verwendet.
# - Passen mehrere Regeln, werden die Titel mit " / " verbunden.
#   Die Steuer-Kategorie kommt von der ersten passenden Regel (Reihenfolge zählt).
# - Groß-/Kleinschreibung ist egal. Gesucht wird nach Wortteilen:
#   "kopfh" findet auch "Kopfhörer". Zu kurze Begriffe vermeiden
#   ("Hort" würde auch in "Boxershorts" gefunden).
# - Passt keine Regel, wird der Händler als Titel genommen.
# - Händler stehen ganz unten im Abschnitt [Händler].
# - Die Kategorien sind nur eine Vorsortierung, keine Steuerberatung.
#   "(prüfen)" heißt: nur absetzbar, wenn beruflich bzw. unter Bedingungen.

# ---------------------------------------------------------------------------
# WERBUNGSKOSTEN – Arbeitsmittel
# ---------------------------------------------------------------------------
Notebook, Laptop, Ultrabook, MacBook, ThinkPad = Laptop | Werbungskosten – Arbeitsmittel (prüfen)
Tablet, iPad = Tablet | Werbungskosten – Arbeitsmittel (prüfen)
Smartphone, Mobiltelefon, iPhone, Galaxy S = Smartphone | Werbungskosten – Arbeitsmittel (prüfen)
Monitor, Bildschirm, Display-Port = Monitor | Werbungskosten – Arbeitsmittel (prüfen)
Drucker, Multifunktionsgerät, Scanner = Drucker / Scanner | Werbungskosten – Arbeitsmittel (prüfen)
Toner, Druckerpatrone, Tintenpatrone, Kopierpapier, Druckerpapier = Druckerzubehör | Werbungskosten – Arbeitsmittel (prüfen)
Tastatur, Keyboard = Tastatur | Werbungskosten – Arbeitsmittel (prüfen)
Computermaus, Funkmaus, Wireless Mouse, Maus = Maus | Werbungskosten – Arbeitsmittel (prüfen)
Headset, Headphones, Kopfhörer, Kopfh, Earbuds = Kopfhörer / Headset | Werbungskosten – Arbeitsmittel (prüfen)
Webcam = Webcam | Werbungskosten – Arbeitsmittel (prüfen)
Dockingstation, Docking Station, USB-Hub, USB-C Hub = Dockingstation | Werbungskosten – Arbeitsmittel (prüfen)
Festplatte, SSD, USB-Stick, Speicherkarte = Datenspeicher | Werbungskosten – Arbeitsmittel (prüfen)
Router, WLAN-Repeater = Router / Netzwerk | Werbungskosten – Arbeitsmittel (prüfen)
Software, Softwarelizenz, Lizenzschlüssel, Microsoft 365, Office 365, Adobe Creative Cloud = Software | Werbungskosten – Arbeitsmittel (prüfen)
Schreibtisch, Stehpult, Höhenverstellbar = Schreibtisch | Werbungskosten – Arbeitsmittel (prüfen)
Bürostuhl, Schreibtischstuhl, Drehstuhl = Bürostuhl | Werbungskosten – Arbeitsmittel (prüfen)
Aktenschrank, Rollcontainer, Bücherregal = Büromöbel | Werbungskosten – Arbeitsmittel (prüfen)
Schreibtischlampe, Arbeitsplatzleuchte = Schreibtischlampe | Werbungskosten – Arbeitsmittel (prüfen)
Fachbuch, Fachliteratur, Fachzeitschrift, Lehrbuch = Fachliteratur | Werbungskosten – Arbeitsmittel (prüfen)
Aktentasche, Laptoptasche, Notebooktasche, Laptoprucksack = Arbeitstasche | Werbungskosten – Arbeitsmittel (prüfen)
Taschenrechner, Büromaterial, Ordner A4, Kugelschreiber = Büromaterial | Werbungskosten – Arbeitsmittel (prüfen)
Werkzeugkoffer, Werkzeugset, Messgerät, Multimeter = Werkzeug | Werbungskosten – Arbeitsmittel (prüfen)

# ---------------------------------------------------------------------------
# WERBUNGSKOSTEN – Arbeitskleidung
# ---------------------------------------------------------------------------
Arbeitsschuhe, Sicherheitsschuhe, S3 Schuh, S1P = Arbeitsschuhe | Werbungskosten – Arbeitskleidung
Arbeitshose, Arbeitsjacke, Latzhose, Bundhose = Arbeitskleidung | Werbungskosten – Arbeitskleidung
Schutzkleidung, Warnweste, Schutzbrille, Gehörschutz, Schutzhandschuhe = Schutzausrüstung | Werbungskosten – Arbeitskleidung
Uniform, Dienstkleidung, Kittel, Berufsbekleidung = Berufskleidung | Werbungskosten – Arbeitskleidung
Reinigung Arbeitskleidung, Textilreinigung = Reinigung Berufskleidung | Werbungskosten – Arbeitskleidung (prüfen)

# ---------------------------------------------------------------------------
# WERBUNGSKOSTEN – Fortbildung
# ---------------------------------------------------------------------------
Seminar, Weiterbildung, Fortbildung, Lehrgang, Schulung, Workshop = Fortbildung | Werbungskosten – Fortbildung
Kursgebühr, Teilnahmegebühr, Lehrgangsgebühr = Kursgebühr | Werbungskosten – Fortbildung
Prüfungsgebühr, IHK-Prüfung, Zertifizierungsprüfung = Prüfung / Zertifikat | Werbungskosten – Fortbildung
Studiengebühr, Semesterbeitrag, Fernstudium, Hochschule = Studium | Werbungskosten – Fortbildung (prüfen)
Sprachkurs, Sprachschule = Sprachkurs | Werbungskosten – Fortbildung (prüfen)
Meisterkurs, Meisterschule, Technikerschule = Meister-/Technikerschule | Werbungskosten – Fortbildung
Fachkongress, Fachmesse, Kongress, Tagungsgebühr = Fachtagung | Werbungskosten – Fortbildung

# ---------------------------------------------------------------------------
# WERBUNGSKOSTEN – Fahrten, Reisen, Doppelte Haushaltsführung
# ---------------------------------------------------------------------------
Fahrkarte, Fahrschein, Bahnticket, Online-Ticket, Sparpreis, Flexpreis = Fahrkarte | Fahrt / Reise (prüfen)
Bahncard, BahnCard = BahnCard | Fahrt / Reise (prüfen)
Deutschlandticket, Jobticket, Monatskarte, Jahreskarte, Abo-Ticket = Monats-/Jahresticket | Fahrt / Reise (prüfen)
Sitzplatzreservierung, Platzreservierung = Sitzplatzreservierung | Fahrt / Reise (prüfen)
Flugticket, Boarding, Flugbuchung, Lufthansa, Eurowings, Ryanair, Condor = Flug | Fahrt / Reise (prüfen)
Übernachtung, Hotelrechnung, Zimmerrechnung, Beherbergung = Übernachtung | Fahrt / Reise (prüfen)
Taxi, Taxiquittung, FreeNow = Taxi | Fahrt / Reise (prüfen)
Mietwagen, Autovermietung, Sixt, Europcar = Mietwagen | Fahrt / Reise (prüfen)
Parkschein, HandyParken, Parkgebühr, Parkhaus, Parkticket, EasyPark = Parkgebühr | Fahrt / Reise (prüfen)
Maut, Vignette, Autobahngebühr = Maut / Vignette | Fahrt / Reise (prüfen)
Zweitwohnung, Doppelte Haushaltsführung = Zweitwohnung | Werbungskosten – Doppelte Haushaltsführung

# ---------------------------------------------------------------------------
# WERBUNGSKOSTEN – Sonstiges
# ---------------------------------------------------------------------------
Bewerbungsfoto, Bewerbungsmappe, Bewerbungsunterlagen = Bewerbungskosten | Werbungskosten – Bewerbung
Gewerkschaft, IG Metall, ver.di, IG BCE, Mitgliedsbeitrag Berufsverband = Gewerkschaft / Berufsverband | Werbungskosten – Beiträge
Kontoführungsgebühr, Kontoführungsentgelt = Kontoführung | Werbungskosten – Kontoführung
Internetanschluss, DSL-, Glasfaser, Internet-Flat, Festnetz = Internet / Telefon | Werbungskosten – Telekommunikation (prüfen)
Mobilfunk, Handyvertrag, Mobilfunkrechnung, Telekom Deutschland, Vodafone GmbH, Telefónica = Mobilfunk | Werbungskosten – Telekommunikation (prüfen)
Umzugsunternehmen, Spedition, Umzugskarton, Umzugswagen = Umzug | Umzugskosten (prüfen)
Steuerberater, Steuerberatung, Lohnsteuerhilfe, Lohnsteuerhilfeverein = Steuerberatung | Steuerberatungskosten
Steuersoftware, WISO Steuer, SteuerSparErklärung, Taxfix, Smartsteuer = Steuersoftware | Steuerberatungskosten
Rechtsanwalt Arbeitsrecht, Arbeitsgericht = Arbeitsrechtsstreit | Werbungskosten – Rechtskosten (prüfen)

# ---------------------------------------------------------------------------
# SONDERAUSGABEN
# ---------------------------------------------------------------------------
Spende, Spendenquittung, Zuwendungsbestätigung, Spendenbescheinigung = Spende | Sonderausgaben – Spende
Mitgliedsbeitrag Partei, Parteispende = Parteispende | Sonderausgaben – Parteispende
Kirchensteuer, Kirchgeld = Kirchensteuer | Sonderausgaben – Kirchensteuer
Kindergarten, Kita-Gebühr, Kita Beitrag, Kinderkrippe, Kinderhort, Tagesmutter, Tagespflege, Kinderbetreuung, Ganztagsbetreuung = Kinderbetreuung | Sonderausgaben – Kinderbetreuung
Schulgeld, Privatschule = Schulgeld | Sonderausgaben – Schulgeld
Haftpflichtversicherung, Privathaftpflicht = Haftpflichtversicherung | Sonderausgaben – Versicherung
Unfallversicherung = Unfallversicherung | Sonderausgaben – Versicherung (ggf. teilw. Werbungskosten)
Berufsunfähigkeit, BU-Versicherung = Berufsunfähigkeitsversicherung | Sonderausgaben – Versicherung
Risikolebensversicherung, Lebensversicherung = Lebensversicherung | Sonderausgaben – Versicherung
Krankenversicherung, Krankenzusatzversicherung, Pflegeversicherung, Zahnzusatzversicherung = Kranken-/Pflegeversicherung | Sonderausgaben – Vorsorge
Riester, Rürup, Basisrente = Altersvorsorge | Sonderausgaben – Vorsorge
Rechtsschutzversicherung = Rechtsschutzversicherung | Versicherung (ggf. teilw. Werbungskosten)

# ---------------------------------------------------------------------------
# AUSSERGEWÖHNLICHE BELASTUNGEN – Krankheit
# ---------------------------------------------------------------------------
Zahnarzt, Zahnersatz, Zahnreinigung, Kieferorthopäd, Zahnklinik = Zahnarzt | Außergewöhnliche Belastung – Krankheit
Brillenglas, Brillengläser, Gläser, Brillenfassung, Gleitsicht, Kontaktlinse = Brille / Sehhilfe | Außergewöhnliche Belastung – Krankheit (prüfen)
Hörgerät, Hörakustik = Hörgerät | Außergewöhnliche Belastung – Krankheit
Physiotherapie, Krankengymnastik, Physio, Ergotherapie, Logopädie, Manuelle Therapie = Therapie | Außergewöhnliche Belastung – Krankheit
Heilpraktiker, Osteopath = Heilpraktiker / Osteopathie | Außergewöhnliche Belastung – Krankheit (prüfen)
Apotheke, Rezeptgebühr, Zuzahlung, Privatrezept = Apotheke / Zuzahlung | Außergewöhnliche Belastung – Krankheit
Arztrechnung, Privatrechnung, Liquidation, GOÄ, Praxis Dr = Arztrechnung | Außergewöhnliche Belastung – Krankheit
Krankenhaus, Klinikum, Krankenhausaufenthalt = Krankenhaus | Außergewöhnliche Belastung – Krankheit
Orthopädietechnik, Einlagen, Bandage, Sanitätshaus = Hilfsmittel | Außergewöhnliche Belastung – Krankheit
Pflegedienst, Pflegeheim, Pflegeleistung = Pflege | Außergewöhnliche Belastung / Haushaltsnah (prüfen)
Bestattung, Beerdigung, Grabstein = Bestattung | Außergewöhnliche Belastung (prüfen)

# ---------------------------------------------------------------------------
# LAND- UND FORSTWIRTSCHAFT (Anlage L – Betriebsausgaben)
# Hinweis: Wird der Forst-Gewinn pauschal nach § 51 EStDV ermittelt,
# sind einzelne Forst-Ausgaben in der Regel bereits abgegolten (prüfen).
# ---------------------------------------------------------------------------

# Pflanzenbau: Saatgut, Dünger, Pflanzenschutz
Saatgut, Saatkartoffel, Saatmais, Saatweizen, Saatgerste, Zwischenfrucht, Gründüngung, Grassamen, Kleegras = Saatgut | Land-/Forstwirtschaft – Pflanzenbau
Mineraldünger, Düngemittel, Volldünger, Kalkammonsalpeter, Harnstoffdünger, Kornkali, Kieserit, Düngekalk, Kohlensaurer Kalk, Branntkalk, Phosphatdünger = Dünger | Land-/Forstwirtschaft – Pflanzenbau
Pflanzenschutzmittel, Fungizid, Herbizid, Insektizid, Akarizid, Spritzmittel, Netzmittel, Beizmittel, Wachstumsregler = Pflanzenschutzmittel | Land-/Forstwirtschaft – Pflanzenbau
Bodenuntersuchung, Bodenprobe, Nmin-Untersuchung = Bodenuntersuchung | Land-/Forstwirtschaft – Pflanzenbau
Siliermittel, Silofolie, Unterziehfolie, Stretchfolie, Netzwickel, Pressengarn, Bindegarn, Siloschutzgitter = Silage- / Erntematerial | Land-/Forstwirtschaft – Pflanzenbau
Hagelversicherung, Vereinigte Hagel, Ernteversicherung, Mehrgefahrenversicherung = Hagel- / Ernteversicherung | Land-/Forstwirtschaft – Versicherung

# Hopfenbau (Hallertau)
Aufleitdraht, Steigdraht, Hopfendraht, Hopfengerüst, Gerüstanker, Gerüstreparatur, Ankerdraht = Hopfengerüst / Draht | Land-/Forstwirtschaft – Hopfenbau
Hopfenfechser, Hopfenpflanzen, Hopfenrebe, Hopfensetzling = Hopfenpflanzgut | Land-/Forstwirtschaft – Hopfenbau
Hopfendarre, Hopfentrocknung, Darrheizöl, Hopfenpresse, Hopfensack, Ballentuch = Hopfentrocknung / Verpackung | Land-/Forstwirtschaft – Hopfenbau
Hopfenpflückmaschine, Pflückmaschine, Reißmaschine, Hopfenschlepper, Gebläsespritze = Hopfentechnik | Land-/Forstwirtschaft – Hopfenbau
Hopfenpflanzerverband, Hopfenring, HVG Hopfenverwertung, Gesellschaft für Hopfenforschung = Hopfen-Verbände | Land-/Forstwirtschaft – Beiträge

# Maschinen, Treibstoff, Werkstatt
Schlepper, Traktor, Landmaschine, Landtechnik, Agrartechnik, Fendt, John Deere, Claas, Deutz-Fahr, Massey Ferguson, Case IH, New Holland, Steyr Traktor = Landmaschine / Schlepper | Land-/Forstwirtschaft – Maschinen
Hydrauliköl, Hydraulikschlauch, Getriebeöl, Zapfwelle, Gelenkwelle, Oberlenker, Unterlenker, Mähmesser, Zinken, Kreiselegge, Grubber, Sämaschine, Pflugschar, Mähwerk, Kreiselheuer, Schwader, Ladewagen, Güllefass = Landmaschinen-Ersatzteile | Land-/Forstwirtschaft – Maschinen
Agrardiesel, Agrardieselrückvergütung, Hoftankstelle = Agrardiesel | Land-/Forstwirtschaft – Maschinen
Lohnunternehmer, Lohnarbeiten, Mähdrusch, Drescharbeiten, Häckseln, Ballenpressen, Gülleausbringung, Schleppschlauch, Maisernte = Lohnunternehmer | Land-/Forstwirtschaft – Dienstleistungen
Maschinenring, Betriebshilfe, Maschinenmiete = Maschinenring / Betriebshilfe | Land-/Forstwirtschaft – Dienstleistungen

# Tierhaltung
Futtermittel, Mineralfutter, Kraftfutter, Milchleistungsfutter, Kälberfutter, Milchaustauscher, Ferkelfutter, Legehennenfutter, Lecksteine, Viehsalz = Futtermittel | Land-/Forstwirtschaft – Tierhaltung
Tierarztrechnung, Tierärztliche Leistung, Bestandsbetreuung, Klauenpflege, Besamung, Rinderbesamung, Trächtigkeitsuntersuchung = Tierarzt / Tiergesundheit | Land-/Forstwirtschaft – Tierhaltung (prüfen)
Ohrmarke, HIT-Datenbank, Tierseuchenkasse, Tierkörperbeseitigung, Milchleistungsprüfung, LKV = Tierkennzeichnung / Tierseuchenkasse | Land-/Forstwirtschaft – Tierhaltung
Melkzeug, Zitzenbecher, Zitzendip, Melkanlage, Milchfilter, Euterpflege, Stalldesinfektion, Einstreu, Stroh-Pellets, Liegeboxenmatte = Stall- / Melkbedarf | Land-/Forstwirtschaft – Tierhaltung
Weidezaun, Weidezaungerät, Litze, Weidezaunpfahl, Viehtränke, Weidetränke = Weidezaun / Tränke | Land-/Forstwirtschaft – Tierhaltung

# Forstwirtschaft
Motorsäge, Kettensäge, Sägekette, Führungsschiene, Kettenöl, Sägekettenöl, Sonderkraftstoff, Alkylatbenzin, Aspen = Motorsäge / Zubehör | Land-/Forstwirtschaft – Forst
Schnittschutzhose, Schnittschutzjacke, Schnittschutz, Forsthelm, Forstschutzhelm, Helmkombination, Forststiefel, Schnittschutzstiefel, Signaljacke = Forst-Schutzausrüstung | Land-/Forstwirtschaft – Forst
Fällheber, Spaltaxt, Spalthammer, Fällkeil, Wendehaken, Sappie, Forstseilwinde, Seilwinde, Rückewagen, Holzspalter, Brennholzsäge, Wippsäge = Forstwerkzeug / Forsttechnik | Land-/Forstwirtschaft – Forst
Forstpflanzen, Forstbaumschule, Waldpflanzen, Setzlinge, Wuchshülle, Verbissschutz, Fegeschutz, Wildschutzzaun, Kulturzaun, Pflanzhaue = Forstpflanzen / Waldschutz | Land-/Forstwirtschaft – Forst
Rückearbeiten, Holzrücken, Harvester, Forwarder, Forstunternehmer, Holzeinschlag, Holzaufarbeitung, Käferholz, Borkenkäfer, Polterschutz = Holzernte / Forstunternehmer | Land-/Forstwirtschaft – Forst
Waldbesitzervereinigung, Forstbetriebsgemeinschaft, Forstliche Vereinigung, Waldbauernvereinigung = WBV / FBG | Land-/Forstwirtschaft – Beiträge
Forstwegebau, Wegeinstandsetzung, Waldweg, Schotter Forstweg = Forstwegebau | Land-/Forstwirtschaft – Forst

# Betrieb allgemein: Beiträge, Versicherungen, Pacht, Gebäude
SVLFG, Landwirtschaftliche Berufsgenossenschaft, Alterskasse für Landwirte, Landwirtschaftliche Krankenkasse, Beitragsbescheid SVLFG = SVLFG-Beitrag | Land-/Forstwirtschaft – Beiträge (prüfen)
Bauernverband, Bayerischer Bauernverband, BBV-Beitrag, Erzeugergemeinschaft, Erzeugerring, Wasser- und Bodenverband, Jagdgenossenschaft = Verbands- / Mitgliedsbeitrag | Land-/Forstwirtschaft – Beiträge
Landpacht, Pachtzins, Pachtvertrag, Flächenpacht, Jagdpacht = Pacht | Land-/Forstwirtschaft – Pacht
Grundsteuer A = Grundsteuer A | Land-/Forstwirtschaft – Grundbesitz
Maschinenversicherung, Gebäudeversicherung Hof, Betriebshaftpflicht, Tierhalterhaftpflicht, Waldbrandversicherung = Betriebsversicherung | Land-/Forstwirtschaft – Versicherung
Landwirtschaftliche Buchstelle, Buchstelle, Agrarbuchführung, Landwirtschaftsberatung, Pflanzenschutz-Sachkunde = Buchstelle / Beratung | Land-/Forstwirtschaft – Beratung
Maschinenhalle, Stallbau, Fahrsilo, Güllegrube, Gärrestlager, Hallentor, Stalltür = Betriebsgebäude | Land-/Forstwirtschaft – Gebäude (prüfen)

# ---------------------------------------------------------------------------
# KFZ (privat; nur bei beruflicher Nutzung relevant)
# ---------------------------------------------------------------------------
Fahrzeugrechnung, Fahrzeugpreis = Fahrzeugkauf | Kfz (prüfen)
Bremssattel, Bremsbel, Bremsscheibe, Ölwechsel, Auspuff, Kupplung, Zahnriemen, Stoßdämpfer = Kfz-Reparatur | Kfz (prüfen)
Inspektion lt. Herstellervorgabe, Fahrzeuginspektion = Kfz-Inspektion | Kfz (prüfen)
Reifenwechsel, Sommerreifen, Winterreifen, Allwetterreifen, Räderwechsel = Reifen | Kfz (prüfen)
Hauptuntersuchung, HU/AU, TÜV-Gebühr, Abgasuntersuchung = Hauptuntersuchung | Kfz (prüfen)
Super E10, Super E5, SuperPlus, Diesel, Kraftstoff, Tankstelle = Tanken | Kfz (prüfen)
Ladesäule, Ladevorgang, kWh Laden = Laden E-Auto | Kfz (prüfen)
Kfz-Versicherung, Kfz-Haftpflicht, Teilkasko, Vollkasko = Kfz-Versicherung | Sonderausgaben – Versicherung (nur Haftpflichtanteil)
Waschanlage, Autowäsche = Autowäsche | Kfz (prüfen)

# ---------------------------------------------------------------------------
# HANDWERKERLEISTUNGEN (§ 35a EStG – nur Arbeitskosten, unbar bezahlt)
# ---------------------------------------------------------------------------
Malerarbeiten, Malerbetrieb, Tapezier, Lackierarbeiten = Malerarbeiten | Handwerkerleistung
Fliesenleger, Fliesenarbeiten, Fliesen verlegen = Fliesenarbeiten | Handwerkerleistung
Sanitär, Installateur, Badsanierung, Rohrreinigung = Sanitärarbeiten | Handwerkerleistung
Heizungswartung, Heizungsbauer, Heizungsreparatur, Thermenwartung, Brennerwartung = Heizung | Handwerkerleistung
Elektroinstallation, Elektriker, Elektrobetrieb, E-Check = Elektroarbeiten | Handwerkerleistung
Dachdecker, Dachreparatur, Dachrinne, Spengler = Dacharbeiten | Handwerkerleistung
Schornsteinfeger, Kaminkehrer, Feuerstättenschau = Schornsteinfeger | Handwerkerleistung
Schreinerei, Tischlerei, Zimmerei, Schreinerarbeiten = Schreiner / Zimmerer | Handwerkerleistung
Schlüsseldienst, Schlosserei = Schlüsseldienst / Schlosser | Handwerkerleistung
Bodenleger, Parkett, Laminat verlegen, Teppichboden verlegen = Bodenarbeiten | Handwerkerleistung
Fensterbau, Fenstermontage, Rollladen, Jalousien Montage = Fenster / Rollläden | Handwerkerleistung
Gerätereparatur, Waschmaschinenreparatur, Kundendienst vor Ort, Anfahrtspauschale = Reparatur vor Ort | Handwerkerleistung (prüfen)
Pflasterarbeiten, Gartenbau, Landschaftsbau, Zaunbau = Garten- / Pflasterarbeiten | Handwerkerleistung
Montage, Aufbauservice, Küchenmontage = Montage | Handwerkerleistung (prüfen)

# ---------------------------------------------------------------------------
# HAUSHALTSNAHE DIENSTLEISTUNGEN (§ 35a EStG)
# ---------------------------------------------------------------------------
Reinigungskraft, Haushaltshilfe, Putzhilfe, Haushaltsreinigung = Haushaltshilfe | Haushaltsnahe Dienstleistung
Gebäudereinigung, Treppenhausreinigung, Fensterreinigung, Glasreinigung = Gebäudereinigung | Haushaltsnahe Dienstleistung
Winterdienst, Schneeräumung, Streudienst = Winterdienst | Haushaltsnahe Dienstleistung
Hausmeister, Hausmeisterservice = Hausmeister | Haushaltsnahe Dienstleistung
Gartenpflege, Rasenmähen, Heckenschnitt, Baumpflege, Grünpflege = Gartenpflege | Haushaltsnahe Dienstleistung
Hundesitter, Tierbetreuung, Gassi-Service = Tierbetreuung | Haushaltsnahe Dienstleistung
Nebenkostenabrechnung, Betriebskostenabrechnung, Hausgeldabrechnung = Nebenkostenabrechnung | Haushaltsnah / Handwerker (Anteile prüfen)

# ---------------------------------------------------------------------------
# PRIVAT (in der Regel nicht absetzbar)
# ---------------------------------------------------------------------------
Personalausweis = Gebühr Personalausweis | Privat
Reisepass = Gebühr Reisepass | Privat
Führerschein = Gebühr Führerschein | Privat
Schuhe, Sneaker, Stiefel = Schuhe | Privat
Hemd, Pullover, Boxershorts, T-Shirt, Hose, Jacke, Mantel, Bluse, Socken = Kleidung | Privat
Wandkalender, Fotokalender, Fotobuch, Fotoabzüge = Fotokalender / Fotobuch | Privat
Fernseher, Smart TV, OLED, Soundbar, Spielkonsole, PlayStation, Xbox, Nintendo = Unterhaltungselektronik | Privat
Lebensmittel, Supermarkt, Getränke = Lebensmittel | Privat
Restaurant, Bewirtung, Speisen und Getränke = Restaurant / Bewirtung | Privat (beruflich prüfen)
Kino, Konzert, Eintrittskarte, Ticketmaster, Eventim = Freizeit / Tickets | Privat
Fitnessstudio, Mitgliedsbeitrag Fitness = Fitnessstudio | Privat
Netflix, Spotify, Disney+, Amazon Prime, DAZN = Streaming-Abo | Privat

# ---------------------------------------------------------------------------
# HÄNDLER
# Bekannte Händler werden als „Aussteller“ erkannt, auch wenn ihr Logo
# schlecht lesbar ist. Ein Name pro Zeile. Der Händler bestimmt nur die
# Spalte „Aussteller“, nicht Titel oder Kategorie.
# Kurze Namen (unter 5 Zeichen) müssen als eigenes Wort vorkommen.
# ---------------------------------------------------------------------------
[Händler]
Media Markt
Saturn
Amazon
Rewe
Edeka
Aldi
Lidl
Kaufland
Penny
Norma
dm-drogerie
Rossmann
Müller
Obi
Bauhaus
Hornbach
Toom
Hagebau
Ikea
Fressnapf
Decathlon
Thalia
Hugendubel
Conrad
Cyberport
Apple
Fielmann
Apollo
Aral
Shell
Esso
Deutsche Bahn
Peek & Cloppenburg
Uniqlo
Zalando
About You
Otto
H&M
Zara
C&A
Breuninger
Galeria
Tchibo
eBay
Saal Digital
CEWE
Telekom
Vodafone
HandyParken
MVG
Douglas
Expert
Euronics
Notebooksbilliger
Alternate
BayWa
Raiffeisen
Maschinenring
SVLFG
Stihl
Husqvarna
Landi
Agravis
Kramp
'''


def titel_aus_regeln(zeilen):
    """Liefert (Titel, Kategorie). Ein Treffer, der nur innerhalb eines
    laengeren Treffers einer anderen Regel liegt (z.B. 'schuhe' in
    'Arbeitsschuhe'), zaehlt nicht."""
    text = " ".join(zeilen).lower()
    treffer = []  # (regel_nr, start, ende)
    for nr, (begriffe, _, _) in enumerate(TITEL_REGELN):
        for b in begriffe:
            start = text.find(b)
            while start != -1:
                treffer.append((nr, start, start + len(b)))
                start = text.find(b, start + 1)
    gueltig = set()
    for nr, a, e in treffer:
        umschlossen = any(n2 != nr and a2 <= a and e <= e2 and (e2 - a2) > (e - a)
                          for n2, a2, e2 in treffer)
        if not umschlossen:
            gueltig.add(nr)
    titel, kategorie = [], ""
    for nr in sorted(gueltig):
        _, t, k = TITEL_REGELN[nr]
        if t not in titel:
            titel.append(t)
        if not kategorie and k:
            kategorie = k
    return (" / ".join(titel) or None), kategorie


ALLGEMEINE_WOERTER = {
    "rechnung", "rechnungen", "beleg", "belege", "quittung", "kassenbon",
    "kassenzettel", "bon", "scan", "scanned", "dokument", "document", "doc",
    "foto", "bild", "image", "img", "neu", "new", "kopie", "copy", "seite",
    "page", "nr", "no", "test", "receipt", "invoice", "datei", "file",
}


def titel_aus_dateiname(pfad):
    """Dateiname nur als Titel nehmen, wenn er mehr als 'Rechnung 1' sagt."""
    stamm = pfad.stem
    if GENERISCHER_DATEINAME.match(stamm):
        return None
    woerter = re.findall(r"[A-Za-zÄÖÜäöüß]+", stamm)
    sinnvoll = [w for w in woerter
                if w.lower() not in ALLGEMEINE_WOERTER and len(w) > 1]
    if not sinnvoll:
        return None
    return re.sub(r"[_]+", " ", stamm).strip() or None


def werte_aus(pfad, zeilen_varianten):
    """zeilen_varianten: Liste von Zeilenlisten (zuerst die beste Variante)."""
    hinweise = []
    alle_zeilen = [z for v in zeilen_varianten for z in v]

    zeilen0 = zeilen_varianten[0] if zeilen_varianten else []
    aussteller = finde_aussteller(zeilen0) or ""
    regel_titel, kategorie = titel_aus_regeln(alle_zeilen)
    titel = titel_aus_dateiname(pfad) or regel_titel or aussteller
    if not titel:
        titel = pfad.stem
        hinweise.append("Titel nicht erkannt")

    datum, datum_sicher = finde_datum(alle_zeilen)
    if not datum:
        hinweise.append("Datum nicht erkannt")
    elif not datum_sicher:
        hinweise.append("Datum unsicher")

    betrag, sicher = None, False
    for variante in zeilen_varianten:
        betrag, sicher = finde_betrag(variante)
        if betrag is not None and sicher:
            break
    if any(re.search(r"übertrag|uebertrag|ubertrag", z, re.IGNORECASE)
           for z in alle_zeilen):
        hinweise.append("Übertrag gefunden - Folgeseite fehlt?")
    if betrag is None:
        hinweise.append("Betrag nicht erkannt")
    elif not sicher:
        hinweise.append("Betrag unsicher")

    return {"titel": titel, "kategorie": kategorie, "aussteller": aussteller,
            "datum": datum, "betrag": betrag,
            "hinweis": ", ".join(hinweise)}


# ---------------------------------------------------------------------------
# Texterkennung mit Windows OCR
# ---------------------------------------------------------------------------

class WindowsOcr:
    def __init__(self):
        from winrt.windows.media.ocr import OcrEngine
        from winrt.windows.globalization import Language

        self.engine = None
        for tag in ("de-DE", "de"):
            try:
                sprache = Language(tag)
                if OcrEngine.is_language_supported(sprache):
                    self.engine = OcrEngine.try_create_from_language(sprache)
                    break
            except Exception:
                pass
        if self.engine is None:
            self.engine = OcrEngine.try_create_from_user_profile_languages()
        if self.engine is None:
            raise RuntimeError(
                "Keine Windows-Texterkennung verfuegbar. Bitte unter "
                "Einstellungen > Zeit und Sprache > Sprache das Sprachpaket "
                "'Deutsch' installieren.")
        try:
            self.max_dim = int(OcrEngine.max_image_dimension)
        except Exception:
            self.max_dim = 2600

    async def _erkenne_datei(self, png_pfad):
        from winrt.windows.storage import StorageFile, FileAccessMode
        from winrt.windows.graphics.imaging import BitmapDecoder

        datei = await StorageFile.get_file_from_path_async(str(png_pfad))
        stream = await datei.open_async(FileAccessMode.READ)
        try:
            decoder = await BitmapDecoder.create_async(stream)
            bitmap = await decoder.get_software_bitmap_async()
            return await self.engine.recognize_async(bitmap)
        finally:
            try:
                stream.close()
            except Exception:
                pass

    @staticmethod
    def _zeilen(ergebnis):
        """(Zeilen nach Bildposition neu zusammengesetzt, Original-Zeilen)."""
        original = [l.text for l in ergebnis.lines]
        woerter = []
        try:
            for zeile in ergebnis.lines:
                for w in zeile.words:
                    r = w.bounding_rect
                    woerter.append((r.y + r.height / 2, r.x, r.height, w.text))
        except Exception:
            return original, original
        if not woerter:
            return [], original
        woerter.sort()
        hoehen = sorted(w[2] for w in woerter)
        median = hoehen[len(hoehen) // 2] or 10
        reihen, aktuell = [], [woerter[0]]
        for w in woerter[1:]:
            mitte = sum(x[0] for x in aktuell) / len(aktuell)
            if abs(w[0] - mitte) <= median * 0.55:
                aktuell.append(w)
            else:
                reihen.append(aktuell)
                aktuell = [w]
        reihen.append(aktuell)
        neu = [" ".join(t for *_, t in sorted(r, key=lambda x: x[1])) for r in reihen]
        return neu, original

    async def erkenne(self, bild, temp_ordner):
        from PIL import Image

        beste = None
        for winkel in (0, 90, 270, 180):
            b = bild.rotate(winkel, expand=True) if winkel else bild
            png = Path(temp_ordner) / f"ocr_{winkel}.png"
            b.save(png)
            ergebnis = await self._erkenne_datei(png.resolve())
            reihen, original = self._zeilen(ergebnis)
            punkte = sum(c.isalnum() for c in " ".join(original))
            if beste is None or punkte > beste[0]:
                beste = (punkte, reihen, original)
            if winkel == 0 and punkte >= 60:
                break  # Bild steht offenbar richtig herum
        return beste[1], beste[2]


def bild_vorbereiten(pfad, max_dim):
    from PIL import Image, ImageOps

    bild = Image.open(pfad)
    bild = ImageOps.exif_transpose(bild)
    bild = bild.convert("L")
    bild = ImageOps.autocontrast(bild, cutoff=1)
    laengste = max(bild.size)
    if laengste < 1600:
        faktor = 1600 / laengste
        bild = bild.resize((int(bild.width * faktor), int(bild.height * faktor)),
                           Image.LANCZOS)
    grenze = min(max_dim, 4000) - 10
    if max(bild.size) > grenze:
        bild.thumbnail((grenze, grenze), Image.LANCZOS)
    return bild


# ---------------------------------------------------------------------------
# Excel-Ausgabe
# ---------------------------------------------------------------------------

def schreibe_excel(ergebnisse, ziel):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    wb = Workbook()
    ws = wb.active
    ws.title = "Belege"
    kopf = ["Nr.", "Titel", "Steuer-Kategorie", "Aussteller", "Datum",
            "Betrag (EUR)", "Datei", "Hinweis"]
    ws.append(kopf)
    kopf_fill = PatternFill("solid", fgColor="1F4E78")
    for zelle in ws[1]:
        zelle.font = Font(bold=True, color="FFFFFF")
        zelle.fill = kopf_fill
        zelle.alignment = Alignment(vertical="center")

    gelb = PatternFill("solid", fgColor="FFF2CC")
    for nr, e in enumerate(ergebnisse, start=1):
        ws.append([nr, e["titel"], e.get("kategorie") or "Nicht zugeordnet",
                   e["aussteller"] or None, e["datum"], e["betrag"],
                   e["pfad"].name, e["hinweis"] or None])
        r = ws.max_row
        ws.cell(r, 5).number_format = "DD.MM.YYYY"
        ws.cell(r, 6).number_format = '#,##0.00 "€"'
        datei = ws.cell(r, 7)
        datei.hyperlink = str(e["pfad"].resolve())
        datei.font = Font(color="0563C1", underline="single")
        if e["hinweis"]:
            for c in range(1, 9):
                ws.cell(r, c).fill = gelb

    letzte = ws.max_row
    ws.append([])
    summe_zeile = ws.max_row + 1
    ws.cell(summe_zeile, 2, "Gesamtsumme")
    ws.cell(summe_zeile, 6, f"=SUM(F2:F{letzte})")
    ws.cell(summe_zeile, 6).number_format = '#,##0.00 "€"'
    linie = Border(top=Side(style="thin"), bottom=Side(style="double"))
    for c in range(2, 7):
        ws.cell(summe_zeile, c).font = Font(bold=True)
        ws.cell(summe_zeile, c).border = linie

    for spalte, breite in zip("ABCDEFGH", (6, 40, 42, 24, 12, 15, 30, 28)):
        ws.column_dimensions[spalte].width = breite
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:H{letzte}"

    # Uebersicht: Summe je Steuer-Kategorie (Formeln, rechnen bei Korrektur mit)
    wsu = wb.create_sheet("Summen je Kategorie", 1)
    wsu.append(["Steuer-Kategorie", "Anzahl", "Summe (EUR)"])
    for zelle in wsu[1]:
        zelle.font = Font(bold=True, color="FFFFFF")
        zelle.fill = kopf_fill
    kategorien = sorted({e.get("kategorie") or "Nicht zugeordnet" for e in ergebnisse})
    for k in kategorien:
        r = wsu.max_row + 1
        wsu.cell(r, 1, k)
        wsu.cell(r, 2, f'=COUNTIF(Belege!$C$2:$C${letzte},A{r})')
        wsu.cell(r, 3, f'=SUMIF(Belege!$C$2:$C${letzte},A{r},Belege!$F$2:$F${letzte})')
        wsu.cell(r, 3).number_format = '#,##0.00 "€"'
    r = wsu.max_row + 1
    wsu.cell(r, 1, "Gesamt").font = Font(bold=True)
    wsu.cell(r, 2, f"=SUM(B2:B{r - 1})").font = Font(bold=True)
    wsu.cell(r, 3, f"=SUM(C2:C{r - 1})").font = Font(bold=True)
    wsu.cell(r, 3).number_format = '#,##0.00 "€"'
    for c in (1, 2, 3):
        wsu.cell(r, c).border = linie
    wsu.cell(r + 2, 1, "Hinweis: Vorsortierung durch Suchbegriffe, keine "
                       "Steuerberatung. \"(prüfen)\" = nur unter Bedingungen absetzbar.")
    wsu.cell(r + 2, 1).font = Font(italic=True, color="666666")
    wsu.column_dimensions["A"].width = 55
    wsu.column_dimensions["B"].width = 10
    wsu.column_dimensions["C"].width = 16

    # Zweites Blatt: erkannter Rohtext zum Nachpruefen
    ws2 = wb.create_sheet("Erkannter Text")
    ws2.append(["Datei", "Erkannter Text"])
    for zelle in ws2[1]:
        zelle.font = Font(bold=True, color="FFFFFF")
        zelle.fill = kopf_fill
    for e in ergebnisse:
        ws2.append([e["pfad"].name, "\n".join(e["text"])[:32000]])
        ws2.cell(ws2.max_row, 2).alignment = Alignment(wrap_text=True,
                                                       vertical="top")
        ws2.cell(ws2.max_row, 1).alignment = Alignment(vertical="top")
    ws2.column_dimensions["A"].width = 30
    ws2.column_dimensions["B"].width = 80

    wb.save(ziel)


# ---------------------------------------------------------------------------
# Hauptprogramm
# ---------------------------------------------------------------------------

def heif_aktivieren():
    try:
        import pillow_heif
        pillow_heif.register_heif_opener()
    except Exception:
        pass


def finde_bilder(ordner):
    return sorted(p for p in Path(ordner).iterdir()
                  if p.is_file() and p.suffix.lower() in BILD_ENDUNGEN)


def lade_haendler(text):
    """Namen aus dem Abschnitt [Händler], ein Name pro Zeile."""
    namen, aktiv = [], False
    for zeile in text.splitlines():
        zeile = zeile.strip()
        if zeile.startswith("[") and zeile.endswith("]"):
            aktiv = zeile[1:-1].strip().lower() in ("händler", "haendler")
            continue
        if aktiv and zeile and not zeile.startswith("#"):
            namen.append(zeile)
    return namen


def lade_regeln():
    """Eingebaute Regeln; liegt eine titel_regeln.txt daneben, wird diese genommen."""
    global TITEL_REGELN
    extern = Path(__file__).with_name("titel_regeln.txt")
    text = (extern.read_text(encoding="utf-8-sig") if extern.is_file()
            else STANDARD_REGELN)
    TITEL_REGELN = lade_titel_regeln(text)
    global BEKANNTE_HAENDLER
    haendler = lade_haendler(text)
    if haendler:  # Liste aus der Datei ersetzt die eingebaute
        BEKANNTE_HAENDLER = haendler


async def lese_beleg(ocr, pfad, tmp):
    """Einen Beleg auslesen -> Dict mit titel, aussteller, datum, betrag, hinweis."""
    try:
        bild = bild_vorbereiten(pfad, ocr.max_dim)
        reihen, original = await ocr.erkenne(bild, tmp)
        werte = werte_aus(pfad, [reihen, original])
        werte["text"] = reihen
    except Exception as fehler:
        werte = {"titel": pfad.stem, "kategorie": "", "aussteller": "", "datum": None,
                 "betrag": None, "hinweis": f"Fehler: {fehler}", "text": []}
    werte["pfad"] = pfad
    return werte


def sortiere(ergebnisse):
    ergebnisse.sort(key=lambda e: (e["datum"] is None, e["datum"] or dt.date.min))
    return ergebnisse


async def verarbeite(ordner):
    heif_aktivieren()
    bilder = finde_bilder(ordner)
    if not bilder:
        print(f"Keine Bilder gefunden in: {ordner}")
        return None

    ocr = WindowsOcr()
    print(f"{len(bilder)} Beleg(e) gefunden. Texterkennung laeuft ...\n")
    ergebnisse = []
    with tempfile.TemporaryDirectory() as tmp:
        for i, pfad in enumerate(bilder, start=1):
            print(f"  [{i}/{len(bilder)}] {pfad.name} ... ", end="", flush=True)
            werte = await lese_beleg(ocr, pfad, tmp)
            ergebnisse.append(werte)
            betrag = f"{werte['betrag']:.2f} EUR" if werte["betrag"] else "?"
            print(f"{betrag}  {'(' + werte['hinweis'] + ')' if werte['hinweis'] else 'ok'}")
    return sortiere(ergebnisse)


def main_konsole(ordner_arg):
    ordner = Path(ordner_arg).resolve()
    if not ordner.is_dir():
        print(f"Ordner nicht gefunden: {ordner}")
        return 1

    lade_regeln()
    ergebnisse = asyncio.run(verarbeite(ordner))
    if not ergebnisse:
        return 1

    zeitstempel = dt.datetime.now().strftime("%Y-%m-%d_%H-%M")
    ziel = ordner.parent / f"Belege_Auswertung_{zeitstempel}.xlsx"
    schreibe_excel(ergebnisse, ziel)

    summe = sum(e["betrag"] or 0 for e in ergebnisse)
    offen = sum(1 for e in ergebnisse if e["hinweis"])
    print(f"\nFertig: {ziel}")
    print(f"Gesamtsumme: {summe:,.2f} EUR".replace(",", "X").replace(".", ",").replace("X", "."))
    if offen:
        print(f"{offen} Beleg(e) gelb markiert - bitte kurz pruefen.")
    try:
        os.startfile(ziel)  # oeffnet die Tabelle (nur Windows)
    except Exception:
        pass
    return 0




# ===========================================================================
# Grafische Oberflaeche (Tkinter)
# ===========================================================================

# Personalisierung
PROGRAMM = "Belege2xlsx"
AUTOR = "Anton Pfaller"
VERSION = "1.0"
UNTERTITEL = "Belegfotos offline auslesen und als Excel-Tabelle ausgeben"
GITHUB = "https://github.com/antonpfaller/Belege2xlsx"
FARBE = "#1F4E78"

SPALTEN = ("titel", "kategorie", "aussteller", "datum", "betrag", "hinweis",
           "datei")
UEBERSCHRIFT = {"titel": "Titel", "kategorie": "Steuer-Kategorie",
                "aussteller": "Aussteller", "datum": "Datum",
                "betrag": "Betrag (EUR)", "hinweis": "Hinweis", "datei": "Datei"}
BREITE = {"titel": 220, "kategorie": 230, "aussteller": 160, "datum": 90, "betrag": 100,
          "hinweis": 220, "datei": 220}
BEARBEITBAR = {"titel", "kategorie", "aussteller", "datum", "betrag"}


def betrag_text(wert):
    if wert is None:
        return ""
    return f"{wert:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def datum_text(wert):
    return wert.strftime("%d.%m.%Y") if wert else ""


def lies_betrag(text):
    text = text.strip().replace("€", "").replace("EUR", "").strip()
    if not text:
        return None
    if "," in text:
        text = text.replace(".", "").replace(",", ".")
    return round(float(text), 2)


def lies_datum(text):
    text = text.strip()
    if not text:
        return None
    for fmt in ("%d.%m.%Y", "%d.%m.%y"):
        try:
            return dt.datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    raise ValueError("Datum bitte als TT.MM.JJJJ eingeben")


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"{PROGRAMM} – von {AUTOR}")
        self.geometry("1300x680")
        self.minsize(800, 400)
        self.ergebnisse = []
        start = Path(__file__).with_name("Belege")
        self.ordner = tk.StringVar(value=str(start if start.is_dir() else Path(__file__).parent))
        self.status = tk.StringVar(value="Ordner wählen und auf „Auswerten“ klicken.")
        self.summe = tk.StringVar(value="Gesamtsumme: 0,00 €")
        self._editor = None
        self._baue_oberflaeche()

    # ------------------------------------------------------------ Aufbau
    def _baue_oberflaeche(self):
        stil = ttk.Style(self)
        try:
            stil.theme_use("vista")
        except tk.TclError:
            pass
        stil.configure("Treeview", rowheight=26, font=("Segoe UI", 10))
        stil.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"))
        stil.configure("Summe.TLabel", font=("Segoe UI", 12, "bold"))

        # Kopfbereich mit Programmname und Autor
        kopf = tk.Frame(self, bg=FARBE)
        kopf.pack(fill="x")
        tk.Label(kopf, text=PROGRAMM, bg=FARBE, fg="white",
                 font=("Segoe UI", 18, "bold")).pack(side="left", padx=(14, 10), pady=10)
        tk.Label(kopf, text=UNTERTITEL, bg=FARBE, fg="#D6E4F0",
                 font=("Segoe UI", 10)).pack(side="left", pady=(16, 10))
        ueber = tk.Label(kopf, text="ⓘ Über", bg=FARBE, fg="white", cursor="hand2",
                         font=("Segoe UI", 10, "underline"))
        ueber.pack(side="right", padx=14)
        ueber.bind("<Button-1>", lambda _: self.ueber_anzeigen())
        tk.Label(kopf, text=f"von {AUTOR}", bg=FARBE, fg="white",
                 font=("Segoe UI", 11, "italic")).pack(side="right", padx=4)

        oben = ttk.Frame(self, padding=10)
        oben.pack(fill="x")
        ttk.Label(oben, text="Ordner mit Belegen:").pack(side="left")
        ttk.Entry(oben, textvariable=self.ordner).pack(
            side="left", fill="x", expand=True, padx=6)
        ttk.Button(oben, text="Ordner wählen …",
                   command=self.ordner_waehlen).pack(side="left")
        self.knopf_auswerten = ttk.Button(oben, text="▶ Auswerten",
                                          command=self.auswerten)
        self.knopf_auswerten.pack(side="left", padx=(6, 0))

        mitte = ttk.Frame(self, padding=(10, 0))
        mitte.pack(fill="both", expand=True)
        self.tabelle = ttk.Treeview(mitte, columns=SPALTEN, show="headings")
        for s in SPALTEN:
            self.tabelle.heading(s, text=UEBERSCHRIFT[s])
            self.tabelle.column(s, width=BREITE[s],
                                anchor="e" if s == "betrag" else "w")
        self.tabelle.tag_configure("pruefen", background="#FFF2CC")
        scroll = ttk.Scrollbar(mitte, orient="vertical",
                               command=self.tabelle.yview)
        self.tabelle.configure(yscrollcommand=scroll.set)
        self.tabelle.pack(side="left", fill="both", expand=True)
        scroll.pack(side="left", fill="y")
        self.tabelle.bind("<Double-1>", self.zelle_bearbeiten)

        ttk.Label(self, text="Tipp: Doppelklick auf Titel, Kategorie, Aussteller, Datum "
                             "oder Betrag zum Korrigieren. Doppelklick auf "
                             "„Datei“ öffnet das Foto.",
                  foreground="#666", padding=(10, 4)).pack(fill="x")

        fuss = ttk.Label(self, text=f"{PROGRAMM} v{VERSION}  ·  © {dt.date.today().year} "
                                    f"{AUTOR}  ·  läuft komplett offline",
                         foreground="#888", font=("Segoe UI", 8), anchor="center")
        fuss.pack(side="bottom", fill="x", pady=(0, 4))

        unten = ttk.Frame(self, padding=10)
        unten.pack(fill="x")
        self.fortschritt = ttk.Progressbar(unten, length=220,
                                           mode="determinate")
        self.fortschritt.pack(side="left")
        ttk.Label(unten, textvariable=self.status).pack(side="left", padx=10)
        self.knopf_excel = ttk.Button(unten, text="💾 Excel speichern & öffnen",
                                      command=self.excel_speichern,
                                      state="disabled")
        self.knopf_excel.pack(side="right")
        ttk.Label(unten, textvariable=self.summe,
                  style="Summe.TLabel").pack(side="right", padx=15)

    # ------------------------------------------------------------ Aktionen
    def ueber_anzeigen(self):
        if messagebox.askyesno(
                f"Über {PROGRAMM}",
                f"{PROGRAMM} – Version {VERSION}\n"
                f"Entwickelt von {AUTOR}\n\n"
                f"{UNTERTITEL}.\n"
                "Texterkennung über die Windows-OCR, keine Daten verlassen den PC.\n\n"
                "Hinweis: Die Steuer-Kategorien sind eine automatische Vorsortierung "
                "und keine Steuerberatung.\n\n"
                "Projektseite auf GitHub öffnen?"):
            import webbrowser
            webbrowser.open(GITHUB)

    def ordner_waehlen(self):
        pfad = filedialog.askdirectory(initialdir=self.ordner.get(),
                                       title="Ordner mit Belegfotos wählen")
        if pfad:
            self.ordner.set(pfad)

    def auswerten(self):
        ordner = Path(self.ordner.get())
        if not ordner.is_dir():
            messagebox.showerror("Belegscanner", f"Ordner nicht gefunden:\n{ordner}")
            return
        heif_aktivieren()
        lade_regeln()
        bilder = finde_bilder(ordner)
        if not bilder:
            messagebox.showinfo("Belegscanner",
                                "In diesem Ordner liegen keine Bilder.")
            return
        try:
            ocr = WindowsOcr()
        except Exception as fehler:
            messagebox.showerror("Belegscanner", str(fehler))
            return

        self.knopf_auswerten.configure(state="disabled")
        self.knopf_excel.configure(state="disabled")
        self.tabelle.delete(*self.tabelle.get_children())
        self.ergebnisse = []
        self.fortschritt.configure(maximum=len(bilder), value=0)

        schleife = asyncio.new_event_loop()
        try:
            with tempfile.TemporaryDirectory() as tmp:
                for i, pfad in enumerate(bilder, start=1):
                    self.status.set(f"Lese Beleg {i} von {len(bilder)}: {pfad.name}")
                    self.update()
                    werte = schleife.run_until_complete(
                        lese_beleg(ocr, pfad, tmp))
                    self.ergebnisse.append(werte)
                    self.fortschritt.configure(value=i)
                    self._zeile_einfuegen(len(self.ergebnisse) - 1)
                    self._summe_aktualisieren()
                    self.update()
        finally:
            schleife.close()

        sortiere(self.ergebnisse)
        self._tabelle_neu()
        offen = sum(1 for e in self.ergebnisse if e["hinweis"])
        self.status.set(f"Fertig: {len(self.ergebnisse)} Beleg(e)"
                        + (f", {offen} gelb markiert – bitte prüfen." if offen else "."))
        self.knopf_auswerten.configure(state="normal")
        self.knopf_excel.configure(state="normal")

    def excel_speichern(self):
        if not self.ergebnisse:
            return
        ordner = Path(self.ordner.get())
        vorschlag = f"Belege_Auswertung_{dt.datetime.now():%Y-%m-%d_%H-%M}.xlsx"
        ziel = filedialog.asksaveasfilename(
            initialdir=ordner.parent, initialfile=vorschlag,
            defaultextension=".xlsx", filetypes=[("Excel-Datei", "*.xlsx")],
            title="Excel-Datei speichern")
        if not ziel:
            return
        try:
            schreibe_excel(self.ergebnisse, ziel)
        except PermissionError:
            messagebox.showerror("Belegscanner",
                                 "Die Datei ist wohl noch in Excel geöffnet. "
                                 "Bitte schließen oder anderen Namen wählen.")
            return
        self.status.set(f"Gespeichert: {Path(ziel).name}")
        try:
            os.startfile(ziel)
        except Exception:
            pass

    # ------------------------------------------------------------ Tabelle
    def _werte_fuer_zeile(self, e):
        return (e["titel"], e.get("kategorie", ""), e["aussteller"],
                datum_text(e["datum"]),
                betrag_text(e["betrag"]), e["hinweis"], e["pfad"].name)

    def _zeile_einfuegen(self, index):
        e = self.ergebnisse[index]
        self.tabelle.insert("", "end", iid=str(index),
                            values=self._werte_fuer_zeile(e),
                            tags=("pruefen",) if e["hinweis"] else ())

    def _tabelle_neu(self):
        self.tabelle.delete(*self.tabelle.get_children())
        for i in range(len(self.ergebnisse)):
            self._zeile_einfuegen(i)

    def _summe_aktualisieren(self):
        summe = sum(e["betrag"] or 0 for e in self.ergebnisse)
        self.summe.set(f"Gesamtsumme: {betrag_text(summe)} €")

    def zelle_bearbeiten(self, event):
        if self.tabelle.identify_region(event.x, event.y) != "cell":
            return
        zeile = self.tabelle.identify_row(event.y)
        spalte_nr = int(self.tabelle.identify_column(event.x)[1:]) - 1
        spalte = SPALTEN[spalte_nr]
        e = self.ergebnisse[int(zeile)]
        if spalte == "datei":
            try:
                os.startfile(e["pfad"])
            except Exception:
                pass
            return
        if spalte not in BEARBEITBAR:
            return
        x, y, w, h = self.tabelle.bbox(zeile, self.tabelle.identify_column(event.x))
        if self._editor:
            self._editor.destroy()
        editor = ttk.Entry(self.tabelle)
        editor.insert(0, self.tabelle.set(zeile, spalte))
        editor.select_range(0, "end")
        editor.place(x=x, y=y, width=w, height=h)
        editor.focus_set()
        self._editor = editor

        def speichern(_=None):
            try:
                if not editor.winfo_exists():
                    return
                text = editor.get()
            except tk.TclError:
                return
            try:
                if spalte == "betrag":
                    e["betrag"] = lies_betrag(text)
                elif spalte == "datum":
                    e["datum"] = lies_datum(text)
                else:
                    e[spalte] = text.strip()
            except ValueError as fehler:
                messagebox.showwarning("Belegscanner",
                                       str(fehler) if spalte == "datum"
                                       else "Betrag bitte wie 12,34 eingeben")
                editor.focus_set()
                return
            e["hinweis"] = ""  # vom Nutzer geprueft
            self.tabelle.item(zeile, values=self._werte_fuer_zeile(e), tags=())
            self._summe_aktualisieren()
            editor.destroy()
            self._editor = None

        editor.bind("<Return>", speichern)
        editor.bind("<FocusOut>", speichern)
        editor.bind("<Escape>", lambda _: (editor.destroy(),
                                           setattr(self, "_editor", None)))




def main():
    if len(sys.argv) > 1:
        return main_konsole(sys.argv[1])
    try:
        App().mainloop()
    except Exception as fehler:  # bei pythonw gibt es keine Konsole
        try:
            messagebox.showerror("Belegscanner - Fehler", repr(fehler))
        except Exception:
            pass
        raise
    return 0


if __name__ == "__main__":
    sys.exit(main())
