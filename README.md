# Excel-, Access- & Datenhilfe

Statische Portfolio-Website für kleine Excel-, Access- und Datenaufgaben: Tabellen aufräumen, Listen vergleichen, Auswertungen vorbereiten und einfache Automatisierungen umsetzen.

Die Seite richtet sich an Privatpersonen, Selbstständige, kleine Unternehmen und Teams, die keine große Beratung brauchen, sondern ein konkretes Tabellen- oder Datenproblem lösen möchten.

## Projektstruktur

```text
datenhilfe-portfolio/
├── index.html
├── demo-preview.html
├── impressum.html
├── datenschutz.html
├── agb.html
├── widerruf.html
├── styles.css
├── plattform-texte.md
└── demo/
    ├── generate_demo_data.py
    ├── merge_excel_files.py
    ├── requirements.txt
    └── sample_data/
        ├── bestellungen_januar.xlsx
        ├── bestellungen_februar.xlsx
        ├── kunden.xlsx
        ├── produkte.xlsx
        └── bereinigte_bestellungen.xlsx
```

## Lokal starten

Die Website ist statisch. Für die beste lokale Vorschau starte einen kleinen lokalen Server im Projektordner:

```bash
cd datenhilfe-portfolio
python3 -m http.server 8767 --bind 127.0.0.1
```

Dann im Browser öffnen:

```text
http://127.0.0.1:8767/
```

Alternativ kann `index.html` direkt im Browser geöffnet werden. Für Downloads und relative Links ist die Server-Variante zuverlässiger.

## Demo lokal ausführen

```bash
cd demo
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python generate_demo_data.py
python merge_excel_files.py
```

Danach liegt die bereinigte Ergebnisdatei hier:

```text
sample_data/bereinigte_bestellungen.xlsx
```

Die Datei enthält eine Übersicht, die bereinigten Bestellungen, die originalen Kunden-, Produkt- und Bestelldaten sowie ein Blatt mit entfernten Duplikaten. Alle Daten sind fiktive Demo-Daten.

## GitHub Pages veröffentlichen

1. Neues GitHub-Repository erstellen oder ein vorhandenes Repository verwenden.
2. Den Inhalt dieses Ordners in das Repository hochladen.
3. In GitHub unter `Settings` → `Pages` gehen.
4. Als Source `Deploy from a branch` wählen.
5. Branch `main` und Ordner `/ (root)` auswählen.
6. Speichern und warten, bis GitHub Pages die Website veröffentlicht.

Die Startseite ist `index.html`. Alle internen Links sind relativ gehalten, damit sie auf GitHub Pages funktionieren.

## Technische Hinweise

- Keine externen Frameworks
- Keine Datenbank
- Kein Kontaktformular
- Keine Cookies
- Kein Tracking
- Kontakt nur per `mailto:` und Kleinanzeigen-Link
- Die lokale Python-Umgebung `demo/.venv/` ist über `.gitignore` ausgeschlossen und sollte nicht veröffentlicht werden.

## Rechtlicher Hinweis

Die Seiten `impressum.html`, `datenschutz.html`, `agb.html` und `widerruf.html` sind einfache Vorlagen auf Basis der vorhandenen Projektangaben. Vor öffentlicher Nutzung sollten die rechtlichen Inhalte geprüft werden, insbesondere wenn die Dienstleistung regelmäßig, entgeltlich oder gegenüber Verbraucherinnen und Verbrauchern angeboten wird.
