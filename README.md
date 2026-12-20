# DocuFind Professional

Ein schnelles, plattformunabhängiges Desktop-Suchtool mit moderner Benutzeroberfläche (Dark Mode), um lokale Ordner rekursiv nach Begriffen in Tabellen-, Text- und Präsentationsdateien zu durchsuchen.

## Funktionen
- **Unterstützte Formate:** Excel (`.xlsx`, `.xls`, `.xlsm`, `.xlsb`), OpenDocument (`.ods`, `.odt`), CSV (`.csv`), Word (`.docx`), PowerPoint (`.pptx`), PDF-Dateien (`.pdf) und Textdateien (`.txt`).
- **Dateityp-Filter:** Gezielte Suche nach bestimmten Dateikategorien über ein Auswahlmenü.
- **Live-Filter & Suchhistorie:** Sofortiges Filtern der Suchergebnisse und automatische Speicherung der letzten 15 Suchbegriffe.
- **Direktzugriff:** Öffnen gefundener Dateien direkt aus der Ergebnistabelle per Doppelklick.
- **Export:** Speichern der gefilterten Ergebnisse als `.xlsx` oder `.csv`.

## Installation & Start

1. Repository klonen oder herunterladen:
   ```bash
   git clone https://github.com[Uwe Frohn]/docufind-professional.git
   cd docufind-professional
   ```

2. Benötigte Bibliotheken installieren:
   ```bash
   pip install customtkinter pandas openpyxl odfpy pyxlsb
   ```

3. Programm starten:
   ```bash
   python main.py
   ```

## Hinweis zur Entwicklung
Dieses Projekt basiert auf einer MVC-Architektur (Model-View-Controller) und wurde unter Einsatz von KI-gestützten Entwicklungswerkzeugen umgesetzt.

## Lizenz
Dieses Projekt steht unter der **MIT-Lizenz** – siehe die Datei [LICENSE](LICENSE) für Details.
