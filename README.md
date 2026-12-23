# Scan-OCR-App

Desktop-App (Windows) zum Stapelscannen mit OCR-Ergebnis als durchsuchbares PDF.

## Funktionen

- Scanner per Drop-Down auswaehlen (alle WIA-Geraete, z. B. Plustek SmartOffice PS283)
- Scaneigenschaften: Farbe / Graustufen / Schwarz-Weiß mit passender Farbtiefe (24 / 8 / 1 Bit)
- Stapel-Scan: "Scannen" / "Weiterscannen" fuer weitere Dokumente, "Fertig" speichert das PDF
- Optionale OCR (Tesseract): PDF mit eingebettetem, durchsuchbarem Text - funktioniert mit der Synology Drive Suche
- Ohne Tesseract: normales Bild-PDF
- Zielordner frei waehlbar (z. B. Synology Drive Ordner)

## Voraussetzungen

- Windows mit Python 3.10+
- Scanner-Treiber (WIA/TWAIN) installiert
- Optional fuer OCR: Tesseract OCR installieren (z. B. UB Mannheim Installer) und den Installationspfad in den PATH aufnehmen: https://github.com/UB-Mannheim/tesseract/wiki

## Installation & Start

```cmd
pip install -r requirements.txt
python scan_ocr_app.py
```

## Ablauf

1. Scanner im Drop-Down waehlen
2. Modus und Farbtiefe einstellen, OCR aktivieren/deaktivieren, Zielordner waehlen
3. Dokument einlegen -> "Scannen"
4. Weitere Stapel -> "Weiterscannen"
5. "Fertig - PDF speichern" -> OCR -> PDF landet im Zielordner
6. Naechster Job beginnt automatisch
