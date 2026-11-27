# Belege2Xlsx (Anton Pfaller)

Liest Fotos von Belegen (Kassenbons, Rechnungen, Screenshots) **offline** aus und erstellt eine Excel-Tabelle mit Titel, Steuer-Kategorie, Aussteller, Datum, Betrag und Gesamtsumme – gedacht als Vorbereitung für die Steuererklärung.

## Funktionen

- Texterkennung über die in Windows 10/11 eingebaute OCR – keine Cloud, kein Internet nötig (außer bei der Ersteinrichtung)
- Grafische Oberfläche (Tkinter): Ordner wählen, auswerten, Werte per Doppelklick korrigieren, als Excel speichern
- Erkennung von Datum und Gesamtbetrag (Endbetrag hat Vorrang vor Zwischensummen), unsichere Werte werden gelb markiert
- Titel und Steuer-Kategorie über anpassbare Regeln (`titel_regeln.txt`, ca. 120 Regeln nach Werbungskosten, Sonderausgaben, außergewöhnlichen Belastungen, § 35a usw.)
- Excel mit Summenformel, Blatt „Summen je Kategorie“ und dem erkannten Rohtext zum Nachprüfen

## Voraussetzungen

- Windows 10 oder 11
- [Python](https://www.python.org/downloads/) (bei der Installation „Add python.exe to PATH“ anhaken)
- Beim ersten Start einmal Internet für die Paketinstallation

## Benutzung

1. Repository herunterladen (Code → Download ZIP) und entpacken
2. Doppelklick auf `Belegscanner_starten.bat` – beim ersten Mal wird eine Python-Umgebung eingerichtet
3. In der Oberfläche den Ordner mit den Belegfotos wählen und „Auswerten“ klicken
4. Werte prüfen/korrigieren und „Excel speichern & öffnen“

Ohne Oberfläche: `.venv\Scripts\python.exe belegscanner.py <Ordner>` erzeugt die Excel-Datei direkt.

## Titel-Regeln anpassen

Format in `titel_regeln.txt`:

```
Suchbegriff1, Suchbegriff2 = Titel | Steuer-Kategorie
```

Liegt keine `titel_regeln.txt` neben dem Skript, werden die eingebauten Regeln verwendet.

## Hinweis

Die Kategorien sind eine automatische Vorsortierung über Suchbegriffe und keine Steuerberatung.
