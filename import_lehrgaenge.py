#!/usr/bin/env python3
"""
Import des Lehrgangskatalogs und der absolvierten Lehrgänge von eprofvs nach fireplan.

Schritt 1: Importiert den Lehrgangskatalog
Schritt 2: Importiert die absolvierten Lehrgänge der Mitglieder
"""

import argparse
import logging
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional
from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet


# Logging-Konfiguration mit Konsole und Datei
def setup_logging() -> str:
    """
    Richtet Logging für Konsole und Datei ein.
    
    Returns:
        Pfad zur erstellten Logdatei
    """
    # Logs-Verzeichnis erstellen
    log_dir = Path("logs")
    log_dir.mkdir(exist_ok=True)
    
    # Logdatei mit Zeitstempel
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    log_file = log_dir / f"import_lehrgaenge_{timestamp}.log"
    
    # Logger konfigurieren
    logger = logging.getLogger(__name__)
    logger.setLevel(logging.INFO)
    
    # Formatter
    formatter = logging.Formatter(
        '%(asctime)s - %(levelname)s - %(message)s',
        datefmt='%Y-%m-%d %H:%M:%S'
    )
    
    # Console Handler
    console_handler = logging.StreamHandler()
    console_handler.setLevel(logging.INFO)
    console_handler.setFormatter(formatter)
    logger.addHandler(console_handler)
    
    # File Handler
    file_handler = logging.FileHandler(log_file, encoding='utf-8')
    file_handler.setLevel(logging.INFO)
    file_handler.setFormatter(formatter)
    logger.addHandler(file_handler)
    
    return str(log_file)


logger = logging.getLogger(__name__)


# Dateipfade
EPROFVS_KATALOG_FILE = Path("input/stammdaten_lehrgaenge.xlsx")
EPROFVS_MITGLIEDER_FILE = Path("input/mitglieder_lehrgaenge.xlsx")
FIREPLAN_FILE = Path("output/Personaldaten - fireplan Datenübernahme Baden-Württemberg.xlsx")
EPROFVS_SHEET = "data"
FIREPLAN_KATALOG_SHEET = "Lehrgangskatalog"
FIREPLAN_LEHRGAENGE_SHEET = "Lehrgänge"


def load_lehrgangskatalog(file_path: Path, sheet_name: str) -> tuple[Worksheet, Dict[int, str]]:
    """
    Lädt den Lehrgangskatalog aus eprofvs Excel und erstellt ID→Name Mapping.
    
    Args:
        file_path: Pfad zur eprofvs Excel-Datei
        sheet_name: Name des Arbeitsblatts
        
    Returns:
        Tuple aus (Worksheet, ID→Name Dictionary)
    """
    logger.info(f"Lade Lehrgangskatalog aus {file_path}, Blatt '{sheet_name}'")
    
    workbook = load_workbook(file_path, data_only=True)
    sheet = workbook[sheet_name]
    
    # ID→Name Mapping für Voraussetzungs-Auflösung erstellen
    # Wird benötigt um Voraussetzungs-IDs in lesbare Namen zu konvertieren
    id_to_name: Dict[int, str] = {}
    
    # Header ist in Zeile 1, Daten ab Zeile 2
    for row in sheet.iter_rows(min_row=2, values_only=True):
        lehrgang_id = row[0]  # Spalte A: LehrgangID
        lehrgang_name = row[9]  # Spalte J: Lehrgang
        
        if lehrgang_id is not None and lehrgang_name:
            try:
                # openpyxl gibt verschiedene Typen zurück, wir konvertieren zu int/str
                id_to_name[int(lehrgang_id)] = str(lehrgang_name)  # type: ignore[arg-type]
            except (ValueError, TypeError):
                logger.warning(f"Ungültige LehrgangID: {lehrgang_id}")
    
    logger.info(f"Lehrgangskatalog geladen: {len(id_to_name)} Lehrgänge gefunden")
    return sheet, id_to_name


def resolve_voraussetzungen(
    voraussetzungen_str: Any,
    voraussetzungen_untersuch: Any,
    id_to_name: Dict[int, str],
    lehrgang_name: str = ""
) -> str:
    """
    Löst Voraussetzungs-IDs in Namen auf und fügt G26.3 bei Bedarf hinzu.
    
    Args:
        voraussetzungen_str: Komma-getrennte IDs aus Spalte G
        voraussetzungen_untersuch: Wert aus Spalte H (1 = G26.3 erforderlich)
        id_to_name: ID→Name Mapping
        lehrgang_name: Name des Lehrgangs (für bessere Fehlermeldungen)
        
    Returns:
        Semikolon-getrennte Voraussetzungsnamen
    """
    resolved_names: List[str] = []
    
    # IDs aus Spalte G auflösen
    if voraussetzungen_str:
        id_strings = str(voraussetzungen_str).split(',')
        
        for id_str in id_strings:
            id_str = id_str.strip()
            
            # Leere Strings ignorieren
            if not id_str:
                continue
            
            # ID "0" mit Warnung ignorieren
            if id_str == "0":
                logger.warning(f"Ungültige Voraussetzungs-ID '0' bei Lehrgang '{lehrgang_name}' ignoriert")
                continue
            
            try:
                lehrgang_id = int(id_str)
                
                if lehrgang_id in id_to_name:
                    resolved_names.append(id_to_name[lehrgang_id])
                else:
                    logger.warning(f"Voraussetzungs-ID {lehrgang_id} nicht im Katalog gefunden (Lehrgang: '{lehrgang_name}')")
            except ValueError:
                logger.warning(f"Ungültige Voraussetzungs-ID: '{id_str}' (Lehrgang: '{lehrgang_name}')")
    
    # G26.3 hinzufügen wenn VoraussetzungenUntersuch = 1
    if voraussetzungen_untersuch == 1 or str(voraussetzungen_untersuch).strip() == "1":
        resolved_names.append("G26.3")
    
    return "; ".join(resolved_names)


def build_beschreibung(lbem: Any, dauer: Any) -> str:
    """
    Baut die Beschreibung aus LBem und Dauer zusammen.
    
    Args:
        lbem: Bemerkung aus Spalte K
        dauer: Dauer aus Spalte I
        
    Returns:
        Zusammengebaute Beschreibung
    """
    parts: List[str] = []
    
    # LBem verarbeiten
    if lbem and str(lbem).strip():
        lbem_text = str(lbem).strip()
        # Punkt anfügen falls nicht vorhanden
        if not lbem_text.endswith('.'):
            lbem_text += '.'
        parts.append(lbem_text)
    
    # Dauer hinzufügen
    if dauer and str(dauer).strip():
        parts.append(str(dauer).strip())
    
    return " ".join(parts)


def import_lehrgangskatalog() -> tuple[Any, Dict[int, str], Dict[int, str]]:
    """
    Schritt 1: Importiert Lehrgangskatalog von eprofvs nach fireplan.
    
    Returns:
        Tuple aus (fireplan_workbook, id_to_name, id_to_lfs)
    """
    logger.info("")
    logger.info("=" * 60)
    logger.info("SCHRITT 1: Import Lehrgangskatalog")
    logger.info("=" * 60)
    
    # Quelldaten laden
    eprofvs_sheet, id_to_name = load_lehrgangskatalog(EPROFVS_KATALOG_FILE, EPROFVS_SHEET)
    
    # Ziel-Excel laden
    logger.info(f"Lade Ziel-Excel: {FIREPLAN_FILE}, Blatt '{FIREPLAN_KATALOG_SHEET}'")
    fireplan_wb = load_workbook(FIREPLAN_FILE)
    fireplan_sheet = fireplan_wb[FIREPLAN_KATALOG_SHEET]
    
    # Alte Lehrgänge löschen (ab Zeile 4, Zeilen 1-3 sind Header)
    logger.info("Lösche bestehende Lehrgänge im Katalog")
    old_row_count = fireplan_sheet.max_row - 3
    if old_row_count > 0:
        fireplan_sheet.delete_rows(4, old_row_count)
        logger.info(f"  {old_row_count} alte Einträge gelöscht")
    
    # Lehrgänge importieren und LFS-Mapping erstellen
    logger.info("Importiere Lehrgänge von eprofvs nach fireplan")
    imported_count = 0
    fireplan_row = 4  # Erste Datenzeile in fireplan
    # LFS-Mapping für AnmeldeStatus-Berechnung in Schritt 2
    id_to_lfs: Dict[int, str] = {}  # LehrgangsID → LFS-Flag ("1"=LFS, "0"=Amt)
    
    # eprofvs: Header in Zeile 1, Daten ab Zeile 2
    for row_num, row in enumerate(eprofvs_sheet.iter_rows(min_row=2, values_only=True), start=2):
        lehrgang_id = row[0]  # Spalte A
        lstandort = row[3]  # Spalte D
        voraussetzungen = row[6]  # Spalte G
        voraussetzungen_untersuch = row[7]  # Spalte H
        dauer = row[8]  # Spalte I
        lehrgang_name = row[9]  # Spalte J
        lbem = row[10]  # Spalte K
        
        # Nur Zeilen mit LehrgangID und Name importieren
        if lehrgang_id is None or not lehrgang_name:
            continue
        
        # LFS-Flag: "1" wenn Landesfeuerwehrschule, sonst "0" (Amt für Feuerschutz)
        lfs = "1" if str(lstandort).strip().lower() == "land" else "0"
        try:
            id_to_lfs[int(lehrgang_id)] = lfs  # type: ignore[arg-type]
        except (ValueError, TypeError):
            logger.warning(f"Konnte LehrgangsID nicht in int konvertieren: {lehrgang_id}")
        
        # Voraussetzungen auflösen
        voraussetzungen_text = resolve_voraussetzungen(
            voraussetzungen,
            voraussetzungen_untersuch,
            id_to_name,
            str(lehrgang_name)
        )
        
        # Beschreibung zusammenbauen
        beschreibung = build_beschreibung(lbem, dauer)
        
        # In fireplan schreiben
        # Spalten: A=ID, B=LFS, C=LehrgangsID, D=Name, E=Voraussetzungen, F=Beschreibung
        fireplan_sheet.cell(row=fireplan_row, column=1, value=imported_count + 1)  # ID (fortlaufend)
        fireplan_sheet.cell(row=fireplan_row, column=2, value=lfs)  # LFS
        fireplan_sheet.cell(row=fireplan_row, column=3, value=lehrgang_id)  # LehrgangsID
        fireplan_sheet.cell(row=fireplan_row, column=4, value=lehrgang_name)  # Name
        fireplan_sheet.cell(row=fireplan_row, column=5, value=voraussetzungen_text)  # Voraussetzungen
        fireplan_sheet.cell(row=fireplan_row, column=6, value=beschreibung)  # Beschreibung
        
        imported_count += 1
        fireplan_row += 1
        
        if imported_count % 50 == 0:
            logger.info(f"  {imported_count} Lehrgänge importiert...")
    
    # Speichern
    logger.info(f"Speichere fireplan Excel mit {imported_count} Lehrgängen im Katalog")
    fireplan_wb.save(FIREPLAN_FILE)
    
    logger.info("=" * 60)
    logger.info(f"Schritt 1 abgeschlossen: {imported_count} Lehrgänge im Katalog importiert")
    logger.info("=" * 60)
    
    # Workbook und Mappings für Schritt 2 zurückgeben
    return fireplan_wb, id_to_name, id_to_lfs


def format_date(date_value: Any) -> str:
    """
    Formatiert ein Datum im Format TT.MM.JJJJ.
    
    Args:
        date_value: Datumswert (datetime, date oder None)
        
    Returns:
        Formatiertes Datum oder leerer String
    """
    if date_value is None:
        return ""
    
    if isinstance(date_value, datetime):
        return date_value.strftime("%d.%m.%Y")
    elif isinstance(date_value, str):
        # Falls bereits als String vorliegt
        return date_value
    
    return ""


def build_lehrgangsort(firma: Any, strasse: Any, plz: Any, ort: Any) -> str:
    """
    Baut den Lehrgangsort aus den Adressfeldern zusammen.
    
    Args:
        firma: Firma/Institution
        strasse: Straße
        plz: PLZ
        ort: Ort
        
    Returns:
        Zusammengebauter Lehrgangsort mit Komma-Trennung
    """
    parts: List[str] = []
    
    for field in [firma, strasse, plz, ort]:
        if field and str(field).strip():
            parts.append(str(field).strip())
    
    return ", ".join(parts)


def calculate_anmelde_status(
    absolviert: Any,
    dat_lehrg_beginn: Any,
    lehrgang_id: int,
    id_to_lfs: Dict[int, str]
) -> str:
    """
    Berechnet den AnmeldeStatus basierend auf Absolviert-Flag und LFS-Status.
    
    Args:
        absolviert: "Ja" oder "Nein"
        dat_lehrg_beginn: Lehrgangsbeginn-Datum
        lehrgang_id: ID des Lehrgangs
        id_to_lfs: Mapping LehrgangsID → LFS-Flag
        
    Returns:
        AnmeldeStatus-String
    """
    # Wenn absolviert, dann abgeschlossen
    if str(absolviert).strip().lower() == "ja":
        return "Abgeschlossen"
    
    # Nicht absolviert: LFS-Status ermitteln
    is_lfs = id_to_lfs.get(lehrgang_id, "0") == "1"
    institution = "LFS" if is_lfs else "Amt für Feuerschutz"
    
    # Datum-Status ermitteln
    has_beginn = dat_lehrg_beginn is not None and str(dat_lehrg_beginn).strip()
    datum_status = "Datum bekannt" if has_beginn else "Datum nicht bekannt"
    
    return f"Ang. bei {institution} - {datum_status}"


def convert_ergebnis(tn_erfolg: Any) -> str:
    """
    Konvertiert TNErfolg in Ergebnis-Text.
    
    Args:
        tn_erfolg: "Ja" oder "Nein"
        
    Returns:
        "Bestanden", "Nicht bestanden" oder leer
    """
    if not tn_erfolg:
        return ""
    
    tn_erfolg_str = str(tn_erfolg).strip().lower()
    
    if tn_erfolg_str == "ja":
        return "Bestanden"
    elif tn_erfolg_str == "nein":
        return "Nicht bestanden"
    
    return ""


def import_absolvierte_lehrgaenge(
    fireplan_wb: Any,
    id_to_name: Dict[int, str],
    id_to_lfs: Dict[int, str]
) -> int:
    """
    Schritt 2: Importiert absolvierte Lehrgänge von eprofvs nach fireplan.
    
    Args:
        fireplan_wb: Geöffnetes fireplan Workbook
        id_to_name: Mapping LehrgangsID → Name
        id_to_lfs: Mapping LehrgangsID → LFS-Flag
        
    Returns:
        Anzahl importierter Lehrgänge
    """
    logger.info("")
    logger.info("=" * 60)
    logger.info("SCHRITT 2: Import absolvierte Lehrgänge")
    logger.info("=" * 60)
    
    # Quelldaten laden
    logger.info(f"Lade absolvierte Lehrgänge aus {EPROFVS_MITGLIEDER_FILE}, Blatt '{EPROFVS_SHEET}'")
    eprofvs_wb = load_workbook(EPROFVS_MITGLIEDER_FILE, data_only=True)
    eprofvs_sheet = eprofvs_wb[EPROFVS_SHEET]
    
    # Ziel-Blatt
    logger.info(f"Öffne Ziel-Blatt '{FIREPLAN_LEHRGAENGE_SHEET}'")
    fireplan_sheet = fireplan_wb[FIREPLAN_LEHRGAENGE_SHEET]
    
    # Alte Einträge löschen (ab Zeile 5, Zeilen 1-4 sind Header)
    logger.info("Lösche bestehende Lehrgänge")
    old_row_count = fireplan_sheet.max_row - 4
    if old_row_count > 0:
        fireplan_sheet.delete_rows(5, old_row_count)
        logger.info(f"  {old_row_count} alte Einträge gelöscht")
    
    # Lehrgänge importieren
    logger.info("Importiere absolvierte Lehrgänge")
    imported_count = 0
    skipped_count = 0
    fireplan_row = 5  # Erste Datenzeile in fireplan
    
    # eprofvs: Header in Zeile 1, Daten ab Zeile 2
    for row_num, row in enumerate(eprofvs_sheet.iter_rows(min_row=2, values_only=True), start=2):
        # Spalten aus eprofvs Excel (0-basierte Indizes)
        # Personendaten
        ffuid = row[1] if len(row) > 1 else None  # B: FFUID (Personalnummer)
        lehrgang_id = row[5] if len(row) > 5 else None  # F: LehrgangID
        
        # Adressdaten für Lehrgangsort
        firma = row[10] if len(row) > 10 else None  # K: Firma
        strasse = row[11] if len(row) > 11 else None  # L: Strasse
        plz = row[12] if len(row) > 12 else None  # M: PLZ
        ort = row[13] if len(row) > 13 else None  # N: Ort
        
        # Lehrgangsdaten
        dat_angemeldet = row[14] if len(row) > 14 else None  # O: DatAngemeldet
        absolviert = row[15] if len(row) > 15 else None  # P: Absolviert (Ja/Nein)
        dat_absolviert = row[16] if len(row) > 16 else None  # Q: DatAbsolviert
        bemerkung = row[17] if len(row) > 17 else None  # R: Bemerkung
        tn_nummer = row[21] if len(row) > 21 else None  # V: TNNummer (Teilnehmernummer)
        dat_lehrg_beginn = row[24] if len(row) > 24 else None  # Y: DatLehrgBeginn
        tn_erfolg = row[27] if len(row) > 27 else None  # AB: TNErfolg (Ja/Nein)
        
        # Validierung: FFUID und LehrgangID müssen vorhanden sein
        if not ffuid or not lehrgang_id:
            skipped_count += 1
            if row_num <= 10:  # Nur erste paar Fehler loggen
                logger.error(f"Zeile {row_num}: FFUID oder LehrgangID fehlt - überspringe")
            continue
        
        # LehrgangsID im Katalog prüfen
        try:
            lehrgang_id_int = int(lehrgang_id)  # type: ignore[arg-type]
        except (ValueError, TypeError):
            logger.error(f"Zeile {row_num}: Ungültige LehrgangsID '{lehrgang_id}' - überspringe")
            skipped_count += 1
            continue
        
        if lehrgang_id_int not in id_to_name:
            logger.warning(f"Zeile {row_num}: LehrgangsID {lehrgang_id_int} nicht im Katalog gefunden - überspringe")
            skipped_count += 1
            continue
        
        # AnmeldeStatus berechnen
        anmelde_status = calculate_anmelde_status(
            absolviert,
            dat_lehrg_beginn,
            lehrgang_id_int,
            id_to_lfs
        )
        
        # Datum Abschluss nur wenn absolviert
        datum_abschluss = ""
        if str(absolviert).strip().lower() == "ja":
            datum_abschluss = format_date(dat_absolviert)
        
        # Ergebnis konvertieren
        ergebnis = convert_ergebnis(tn_erfolg)
        
        # Lehrgangsort zusammenbauen
        lehrgangsort = build_lehrgangsort(firma, strasse, plz, ort)
        
        # In fireplan schreiben
        # Spalten: B=PersonalNummer, C=LehrgangsID, D=DatumMeldung, E=AnmeldeStatus,
        #          F=TeilnehmernummerExtern, G=TeilnehmernummerIntern, H=DatumAbschluss,
        #          I=Ergebnis, J=Kommentar, K=DatumBeginn, L=Lehrgangsort
        fireplan_sheet.cell(row=fireplan_row, column=2, value=ffuid)  # B: PersonalNummer
        fireplan_sheet.cell(row=fireplan_row, column=3, value=lehrgang_id)  # C: LehrgangsID
        fireplan_sheet.cell(row=fireplan_row, column=4, value=format_date(dat_angemeldet))  # D: DatumMeldung
        fireplan_sheet.cell(row=fireplan_row, column=5, value=anmelde_status)  # E: AnmeldeStatus
        fireplan_sheet.cell(row=fireplan_row, column=6, value="")  # F: TeilnehmernummerExtern (leer)
        fireplan_sheet.cell(row=fireplan_row, column=7, value=tn_nummer if tn_nummer else "")  # G: TeilnehmernummerIntern
        fireplan_sheet.cell(row=fireplan_row, column=8, value=datum_abschluss)  # H: DatumAbschluss
        fireplan_sheet.cell(row=fireplan_row, column=9, value=ergebnis)  # I: Ergebnis
        fireplan_sheet.cell(row=fireplan_row, column=10, value=bemerkung if bemerkung else "")  # J: Kommentar
        fireplan_sheet.cell(row=fireplan_row, column=11, value=format_date(dat_lehrg_beginn))  # K: DatumBeginn
        fireplan_sheet.cell(row=fireplan_row, column=12, value=lehrgangsort)  # L: Lehrgangsort
        
        imported_count += 1
        fireplan_row += 1
        
        if imported_count % 100 == 0:
            logger.info(f"  {imported_count} Lehrgänge importiert...")
    
    logger.info("=" * 60)
    logger.info(f"Schritt 2 abgeschlossen: {imported_count} Lehrgänge importiert, {skipped_count} übersprungen")
    logger.info("=" * 60)
    
    return imported_count


def load_existing_katalog() -> tuple[Any, Dict[int, str], Dict[int, str]]:
    """
    Lädt den bestehenden Lehrgangskatalog aus fireplan für Schritt 2.
    
    Returns:
        Tuple aus (fireplan_workbook, id_to_name, id_to_lfs)
    """
    logger.info("Lade bestehenden Lehrgangskatalog aus fireplan")
    
    fireplan_wb = load_workbook(FIREPLAN_FILE)
    katalog_sheet = fireplan_wb[FIREPLAN_KATALOG_SHEET]
    
    id_to_name: Dict[int, str] = {}
    id_to_lfs: Dict[int, str] = {}
    
    # Header in Zeilen 1-3, Daten ab Zeile 4
    for row in katalog_sheet.iter_rows(min_row=4, values_only=True):
        lfs = row[1]  # Spalte B: LFS
        lehrgang_id = row[2]  # Spalte C: LehrgangsID
        lehrgang_name = row[3]  # Spalte D: Name
        
        if lehrgang_id is not None and lehrgang_name:
            try:
                lehrgang_id_int = int(lehrgang_id)  # type: ignore[arg-type]
                id_to_name[lehrgang_id_int] = str(lehrgang_name)
                id_to_lfs[lehrgang_id_int] = str(lfs) if lfs else "0"
            except (ValueError, TypeError):
                logger.warning(f"Ungültige LehrgangID im Katalog: {lehrgang_id}")
    
    logger.info(f"Katalog geladen: {len(id_to_name)} Lehrgänge gefunden")
    return fireplan_wb, id_to_name, id_to_lfs


def main():
    """
    Hauptfunktion: Führt Import-Schritte basierend auf Kommandozeilen-Argumenten aus.
    """
    # Argument-Parser
    parser = argparse.ArgumentParser(
        description="Import von Lehrgangskatalog und absolvierten Lehrgängen von eprofvs nach fireplan"
    )
    parser.add_argument(
        "--katalog",
        action="store_true",
        help="Nur Schritt 1: Lehrgangskatalog importieren"
    )
    parser.add_argument(
        "--lehrgaenge",
        action="store_true",
        help="Nur Schritt 2: Absolvierte Lehrgänge importieren"
    )
    
    args = parser.parse_args()
    
    # Wenn keine Optionen angegeben: beide Schritte ausführen
    run_katalog = args.katalog or (not args.katalog and not args.lehrgaenge)
    run_lehrgaenge = args.lehrgaenge or (not args.katalog and not args.lehrgaenge)
    
    # Logging einrichten
    log_file = setup_logging()
    
    logger.info("=" * 60)
    if run_katalog and run_lehrgaenge:
        logger.info("Start: Import Lehrgangskatalog und absolvierte Lehrgänge")
    elif run_katalog:
        logger.info("Start: Import Lehrgangskatalog (nur Schritt 1)")
    else:
        logger.info("Start: Import absolvierte Lehrgänge (nur Schritt 2)")
    logger.info(f"Logdatei: {log_file}")
    logger.info("=" * 60)
    
    try:
        fireplan_wb = None
        id_to_name: Dict[int, str] = {}
        id_to_lfs: Dict[int, str] = {}
        
        # Schritt 1: Lehrgangskatalog importieren
        if run_katalog:
            fireplan_wb, id_to_name, id_to_lfs = import_lehrgangskatalog()
        
        # Schritt 2: Absolvierte Lehrgänge importieren
        if run_lehrgaenge:
            # Wenn Katalog nicht importiert wurde, aus fireplan laden
            if not run_katalog:
                fireplan_wb, id_to_name, id_to_lfs = load_existing_katalog()
            
            import_absolvierte_lehrgaenge(fireplan_wb, id_to_name, id_to_lfs)
        
        # Speichern
        if fireplan_wb:
            logger.info("")
            logger.info("=" * 60)
            logger.info("Speichere fireplan Excel mit allen Änderungen")
            fireplan_wb.save(FIREPLAN_FILE)
        
        logger.info("=" * 60)
        logger.info("IMPORT ERFOLGREICH ABGESCHLOSSEN")
        logger.info(f"Logdatei gespeichert: {log_file}")
        logger.info("=" * 60)
        
    except Exception as e:
        logger.error(f"Fehler beim Import: {e}", exc_info=True)
        raise


if __name__ == "__main__":
    main()
