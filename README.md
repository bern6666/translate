# translate

Ein KI-basiertes Übersetzungstool für Bücher, das die Google Gemini API verwendet. 

## Hauptfunktionen
- Übersetzt lange Textdateien abschnittsweise, um Kontext zu wahren.
- Unterstützt lokale Speicherung des Fortschritts (.state.json), um bei Unterbrechungen an der richtigen Stelle fortzusetzen.
- Optionale Ausgabe in ein tabellarisches Word-Dokument (DOCX) für einen direkten Vergleich von Original und Übersetzung.
- Konfigurierbare Parameter über `config.json` (Sprachen, Modell-Auswahl, Chunk-Größe, etc.).
- Automatische Kostenschätzung basierend auf den verbrauchten API-Tokens.

## Nutzung
1. `config.json` mit den eigenen Präferenzen anpassen.
2. Die zu übersetzenden `.txt` oder `.md` Dateien in den `book/` Ordner legen.
3. Die `.env` Datei mit dem eigenen Google Gemini API Key anlegen (`GEMINI_API_KEY=dein_schluessel`).
4. Script mit `python Trans-Agent.py` starten und Sprache/Modell im Terminal auswählen.
