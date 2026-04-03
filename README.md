# fireplan Datenimport Lehrgänge

Python-Programm zum Import von Lehrgangsdaten von e-profvs nach fireplan.

## Schnellstart

1. **Installation:**
   ```bash
   uv venv
   uv pip install -r requirements.txt
   ```

2. **Dateien vorbereiten:**
   - `input/stammdaten_lehrgaenge.xlsx` - Lehrgangskatalog aus e-profvs
   - `input/mitglieder_lehrgaenge.xlsx` - Absolvierte Lehrgänge aus e-profvs
   - `output/Personaldaten - fireplan Datenübernahme Baden-Württemberg.xlsx` - fireplan Vorlage

3. **Import ausführen:**
   ```bash
   # Beide Schritte (Standard)
   uv run python import_lehrgaenge.py
   
   # Nur Lehrgangskatalog
   uv run python import_lehrgaenge.py --katalog
   
   # Nur absolvierte Lehrgänge
   uv run python import_lehrgaenge.py --lehrgaenge
   ```

## Was macht das Programm?

**Schritt 1: Lehrgangskatalog**
- Importiert alle Lehrgänge aus e-profvs
- Löst Voraussetzungs-IDs in Namen auf
- Ergänzt G26.3-Untersuchungen automatisch
- Setzt LFS-Kennzeichen (Landesfeuerwehrschule)

**Schritt 2: Absolvierte Lehrgänge**
- Importiert alle absolvierten und angemeldeten Lehrgänge
- Berechnet AnmeldeStatus automatisch
- Formatiert Datumsangaben (TT.MM.JJJJ)
- Baut Lehrgangsort aus Adressfeldern zusammen

## Datenverarbeitung

### Schritt 1: Lehrgangskatalog

| fireplan | e-profvs | Transformation |
|----------|---------|----------------|
| LFS | LStandort | "Land" → "1", sonst "0" |
| LehrgangsID | LehrgangID | Direkt |
| Name | Lehrgang | Direkt |
| Voraussetzungen | Voraussetzungen + VoraussetzungenUntersuch | IDs → Namen, bei Untersuch="1" → "G26.3" ergänzen |
| Beschreibung | LBem + Dauer | LBem (+ Punkt) + Dauer |

### Schritt 2: Absolvierte Lehrgänge

| fireplan | e-profvs | Transformation |
|----------|---------|----------------|
| PersonalNummer | FFUID | Direkt |
| LehrgangsID | LehrgangID | Direkt |
| DatumMeldung | DatAngemeldet | TT.MM.JJJJ |
| AnmeldeStatus | Absolviert + DatLehrgBeginn + LFS | Berechnet (siehe unten) |
| Teilnehmernr. intern | TNNummer | Optional |
| Datum Abschluss | DatAbsolviert | TT.MM.JJJJ (nur wenn Absolviert="Ja") |
| Ergebnis | TNErfolg | "Ja"→"Bestanden", "Nein"→"Nicht bestanden" |
| Kommentar | Bemerkung | Optional |
| Datum Beginn | DatLehrgBeginn | TT.MM.JJJJ |
| Lehrgangsort | Firma + Strasse + PLZ + Ort | Mit ", " verbunden |

#### AnmeldeStatus-Berechnung

**Wenn Absolviert = "Ja":**
- → `"Abgeschlossen"`

**Wenn Absolviert = "Nein":**
1. Lookup im Lehrgangskatalog → LFS-Flag ermitteln
2. LFS="1" → LFS-Lehrgang, LFS="0" → Amt für Feuerschutz
3. **Mit DatLehrgBeginn:**
   - `"Ang. bei LFS - Datum bekannt"`
   - `"Ang. bei Amt für Feuerschutz - Datum bekannt"`
4. **Ohne DatLehrgBeginn:**
   - `"Ang. bei LFS - Datum nicht bekannt"`
   - `"Ang. bei Amt für Feuerschutz - Datum nicht bekannt"`

## Validierung & Fehlerbehandlung

- FFUID und LehrgangsID müssen vorhanden sein
- LehrgangsID muss im Katalog existieren
- Ungültige IDs werden ignoriert (mit WARNING)
- Alle Fehler werden in Logdatei protokolliert
- Logdatei: `logs/import_lehrgaenge_YYYYMMDD_HHMMSS.log`

## Voraussetzungen

- Python 3.12+
- [uv](https://docs.astral.sh/uv/) Package Manager

**uv installieren:**
```bash
# macOS/Linux
curl -LsSf https://astral.sh/uv/install.sh | sh

# Windows
powershell -c "irm https://astral.sh/uv/install.ps1 | iex"