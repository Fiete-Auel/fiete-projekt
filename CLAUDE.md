# Projektregeln – Tix media@home

## Excel-Dateien (Raumbücher, Gerätelisten, Zeiterfassung, …)
**Jede** neue oder überarbeitete Excel-Datei erhält den einheitlichen Tix-Kopf auf **jedem Blatt**:
Zeilen 1–4 Name/Adresse/Kontakt + Logo, Zeile 5 Akzentlinie, Zeile 6 „Kunde | Projekt | Stand“.

Anwendung (Dateien ohne Tabellen-Objekte/RichData):

```bash
python tools/tix_kopf.py EINGABE.xlsx AUSGABE.xlsx --kunde "Name" --projekt "Projekt" --stand "TT.MM.JJJJ (vX)"
```

oder in Python: `from tix_kopf import apply_tix_header` (siehe `tools/tix_kopf.py`).
Neue Dateien: von `Vorlage_Tix_Kopf.xlsx` ausgehen. Logo: `assets/tix_logo.png`.
Der Kopf verschiebt Filter, Fixierung, Druckwiederholzeilen, Druckbereich und Dropdowns automatisch.

## Ablage
Je Kunde/Projekt ein Ordner im Repo-Hauptverzeichnis (z. B. `Stoll Essen/`, `Huf Handtuchheizung/`).
