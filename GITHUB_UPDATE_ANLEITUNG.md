# Anleitung: Das GitHub-Projekt aktualisieren

Sobald du Änderungen an deinem Code machst (z.B. neue Funktionen wie die URL/Medien-Eingabe hinzufügst) und diese wieder auf GitHub sichern möchtest, öffne ein Terminal in deinem Projektordner (`g:\Meine Ablage\Python\AI_project\KDP`).

Führe dann nacheinander diese **drei Schritte (Befehle)** aus:

### 1. Änderungen zur "Bühne" (Staging Area) hinzufügen
Damit sagst du Git, dass es *alle* geänderten, neuen oder gelöschten Dateien (die nicht in der `.gitignore` stehen) für den nächsten Speichervorgang vorbereiten soll.

```bash
git add .
```

### 2. Änderungen als Paket schnüren (Commit)
Hiermit erstellst du einen lokalen Speicherpunkt. Tausche den Text in den Anführungszeichen durch eine kurze Beschreibung aus, *was* du an dem Code geändert hast (z.B. "URL-Eingabe für Gemini hinzugefügt" oder "Bugfix in config.json"). 

```bash
git commit -m "Kurze Beschreibung deiner letzten Änderungen"
```

### 3. Änderungen auf GitHub hochladen (Push)
Dieser Befehl lädt dein neu geschnürtes Paket aus Schritt 2 von deinem Computer direkt auf die GitHub-Server hoch.

```bash
git push
```

---
**Tipp:** Wenn du die automatischen Warnungen von Google Drive ("Datei wird synchronisiert" / "Ein Gerät wurde nicht gefunden") umgehen willst, geht das auch immer problemlos grafisch über den Reiter "Quellcodeverwaltung" in VS Code (das Symbol mit den drei kleinen Kreisen links in der Leiste). Dort klickst du einfach auf das "PLUS" (add), gibst eine Nachricht ein und drückst auf "Commiten" (commit) und dann auf "Änderungen synchronisieren" (push).
