"""
test2.py – Script de mise à jour des tableaux
Appelé par app.py avec :
  python test2.py --main <mainFile> --maps <file1> --risque <file2> --ti <file3>
"""

import argparse
import win32com.client as win32
import pandas as pd
from pandas.testing import assert_frame_equal
from tqdm import tqdm
import openpyxl
from openpyxl.utils.dataframe import dataframe_to_rows
import os
import shutil
import numpy as np
import pythoncom
import warnings
import datetime as dt
import dateutil.parser
import sys
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl import load_workbook, Workbook
import json

# forcer stdout en UTF-8 quand possible (évite les UnicodeEncodeError sur Windows)
if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass

warnings.filterwarnings("ignore", category=UserWarning)


# ─────────────────────────────────────────────────────────────────────
# Utilitaires
# ─────────────────────────────────────────────────────────────────────

def is_date_column(series, min_ratio=0.5):
    if pd.api.types.is_datetime64_any_dtype(series):
        return True
    if pd.api.types.is_numeric_dtype(series):
        return False
    nonnull = series.dropna()
    if nonnull.empty:
        return False
    parsed = pd.to_datetime(nonnull.astype(str), format="%d/%m/%Y", errors='coerce')
    if parsed.notna().sum() >= int(min_ratio * len(nonnull)):
        return True
    parsed = pd.to_datetime(nonnull.astype(str), dayfirst=True, errors='coerce')
    return parsed.notna().sum() >= int(min_ratio * len(nonnull))


def extract_sheet_name(filepath):
    base = os.path.basename(filepath)
    name, _ = os.path.splitext(base)
    invalid_chars = r'\/?*[]:'
    sanitized = ''.join(ch for ch in name if ch not in invalid_chars).strip()
    return sanitized if sanitized else "Sheet"


def make_sheet_name(base, suffix):
    maxlen = 31
    if len(base) + len(suffix) > maxlen:
        base = base[:maxlen - len(suffix)]
    return base + suffix


def normalize_dates_and_types(df):
    df = df.copy()
    for col in df.columns:
        s = df[col]
        if is_date_column(s):
            parsed = pd.to_datetime(s.astype(str), dayfirst=True, errors='coerce',
                                    infer_datetime_format=True)
            mask_na = parsed.isna() & s.notna()
            if mask_na.any():
                for idx in s[mask_na].index:
                    txt = str(s.at[idx]).strip()
                    if txt == "" or txt.upper() == "N/A":
                        parsed.at[idx] = pd.NaT
                        continue
                    try:
                        dt_parsed = dateutil.parser.parse(txt, dayfirst=True, fuzzy=True)
                        parsed.at[idx] = pd.Timestamp(dt_parsed)
                    except Exception:
                        parsed.at[idx] = pd.NaT
            df[col] = parsed
        else:
            df[col] = s
    return df


def sanitize_value(v):
    try:
        if v is None:
            return None
        if pd.isna(v):
            return None
    except Exception:
        pass
    if isinstance(v, str) and v.strip().upper() == "N/A":
        return "N/A"
    if isinstance(v, pd.Timestamp):
        dtval = v.to_pydatetime()
        if getattr(dtval, "tzinfo", None) is not None:
            try:
                dtval = dtval.astimezone(dt.timezone.utc).replace(tzinfo=None)
            except Exception:
                dtval = dtval.replace(tzinfo=None)
        return dtval
    if isinstance(v, np.datetime64):
        try:
            dtval = pd.Timestamp(v).to_pydatetime()
            if getattr(dtval, "tzinfo", None) is not None:
                dtval = dtval.astimezone(dt.timezone.utc).replace(tzinfo=None)
            return dtval
        except Exception:
            return None
    if isinstance(v, dt.datetime):
        if getattr(v, "tzinfo", None) is not None:
            try:
                v = v.astimezone(dt.timezone.utc).replace(tzinfo=None)
            except Exception:
                v = v.replace(tzinfo=None)
        return v
    if isinstance(v, dt.date):
        return dt.datetime(v.year, v.month, v.day)
    if isinstance(v, np.integer):
        return int(v)
    if isinstance(v, np.floating):
        return float(v)
    if isinstance(v, (bytes, bytearray)):
        try:
            return v.decode("utf-8", errors="ignore")
        except Exception:
            return str(v)
    return v


def _apply_date_format_from_source_to_dest(source_sheet, dest_sheet, source_range,
                                           dest_start_row, dest_start_col):
    try:
        sr_first_row = int(source_range.Row)
        sr_first_col = int(source_range.Column)
        sr_rows      = int(source_range.Rows.Count)
        sr_cols      = int(source_range.Columns.Count)
        sr_last_row  = sr_first_row + sr_rows - 1

        dest_first_row = int(dest_start_row)
        dest_first_col = int(dest_start_col)
        dest_last_row  = dest_first_row + sr_rows - 1

        for offset in range(sr_cols):
            src_col = sr_first_col + offset
            dst_col = dest_first_col + offset
            nf = None
            try:
                src_data_range = source_sheet.Range(
                    source_sheet.Cells(sr_first_row, src_col),
                    source_sheet.Cells(sr_last_row, src_col))
                nf = src_data_range.NumberFormat
            except Exception:
                try:
                    nf = source_sheet.Columns(src_col).NumberFormat
                except Exception:
                    nf = None

            use_format = False
            if nf and str(nf).strip() and str(nf).strip().lower() != "general":
                use_format = True
            else:
                try:
                    for r in range(sr_first_row, min(sr_first_row + 10, sr_last_row) + 1):
                        try:
                            v = source_sheet.Cells(r, src_col).Value
                        except Exception:
                            v = None
                        if isinstance(v, (int, float)) and 20000 <= v <= 60000:
                            nf = "dd/mm/yyyy"
                            use_format = True
                            break
                except Exception:
                    pass

            if not use_format:
                continue

            try:
                dest_data_range = dest_sheet.Range(
                    dest_sheet.Cells(dest_first_row, dst_col),
                    dest_sheet.Cells(dest_last_row, dst_col))
                dest_data_range.NumberFormat = nf
            except Exception:
                for rr in range(dest_first_row, dest_last_row + 1):
                    try:
                        cell = dest_sheet.Cells(rr, dst_col)
                        try:
                            if getattr(cell, "MergeCells", False):
                                cell.MergeArea.Cells(1, 1).NumberFormat = nf
                            else:
                                cell.NumberFormat = nf
                        except Exception:
                            pass
                    except Exception:
                        pass
    except Exception:
        pass


# ─────────────────────────────────────────────────────────────────────
# Étape 1 : import des données brutes dans les feuilles *copy
# ─────────────────────────────────────────────────────────────────────

def main_tables_import(mainFile, file1, file2, file3):
    maps        = pd.read_csv(file1, sep=";", encoding="cp1252", dtype=str)
    risquescore = pd.read_excel(file2, sheet_name="RisquesScore", dtype=str)
    ti          = pd.read_csv(file3, sep=";", encoding="cp1252", dtype=str)

    maps        = normalize_dates_and_types(maps)
    risquescore = normalize_dates_and_types(risquescore)
    ti          = normalize_dates_and_types(ti)

    nameFile1 = make_sheet_name(extract_sheet_name(file1), "copy")
    nameFile2 = make_sheet_name(extract_sheet_name(file2), "copy")
    nameFile3 = make_sheet_name(extract_sheet_name(file3), "copy")

    print(nameFile1, nameFile2, nameFile3)

    pythoncom.CoInitialize()
    excel = None
    workbook = None

    try:
        with tqdm(total=100, desc="Chargement", bar_format="{l_bar}{bar:20}{r_bar}") as pbar:
            excel = win32.gencache.EnsureDispatch('Excel.Application')
            pbar.update(30)
            excel.Visible = 0
            excel.ScreenUpdating = False
            pbar.update(50)
            workbook = excel.Workbooks.Open(os.path.abspath(mainFile))
            pbar.update(20)

        for sheet_name, df in tqdm([
            (nameFile1, maps),
            (nameFile2, risquescore),
            (nameFile3, ti)
        ], desc="Mise à jour des feuilles"):

            if sheet_name in [s.Name for s in workbook.Sheets]:
                sheet = workbook.Sheets(sheet_name)
                sheet.Cells.Clear()
            else:
                sheet = workbook.Sheets.Add()
                sheet.Name = sheet_name

            headers   = [str(h) for h in df.columns.tolist()]
            date_cols = {j for j, col in enumerate(df.columns)
                         if pd.api.types.is_datetime64_any_dtype(df[col])}
            ncols = len(headers)

            rows = []
            for _, r in df.iterrows():
                row_vals = [sanitize_value(x) for x in r.tolist()]
                row_vals = (row_vals + [None] * ncols)[:ncols]
                rows.append(row_vals)

            full_data = tuple([tuple(headers)] + [tuple(row) for row in rows])
            start_cell = sheet.Cells(1, 1)
            end_cell   = sheet.Cells(len(full_data), ncols)

            try:
                sheet.Range(start_cell, end_cell).Value = full_data
            except Exception as exc:
                try:
                    sheet.Range(sheet.Cells(1, 1), sheet.Cells(1, ncols)).Value = tuple([tuple(headers)])
                    for idx, row in enumerate(rows, start=2):
                        try:
                            sheet.Range(sheet.Cells(idx, 1), sheet.Cells(idx, ncols)).Value = (tuple(row),)
                        except Exception:
                            for c, cell_val in enumerate(row, start=1):
                                try:
                                    sheet.Cells(idx, c).Value = cell_val
                                except Exception:
                                    pass
                except Exception:
                    raise RuntimeError(f"Échec écriture Range.Value : {exc}") from exc

            if date_cols:
                first_row = 2
                last_row  = 1 + len(rows)
                nf = "dd/mm/yyyy hh:mm:ss"
                for j in date_cols:
                    try:
                        sheet.Range(sheet.Cells(first_row, j+1),
                                    sheet.Cells(last_row, j+1)).NumberFormat = nf
                    except Exception:
                        for r_idx in range(first_row, last_row + 1):
                            try:
                                cell = sheet.Cells(r_idx, j+1)
                                if getattr(cell, "MergeCells", False):
                                    cell.MergeArea.Cells(1, 1).NumberFormat = nf
                                else:
                                    cell.NumberFormat = nf
                            except Exception:
                                pass

        workbook.Save()
        # message ASCII (évite problème d'encodage cp1252)
        print("Import terminé avec succès !", flush=True)

    except Exception as e:
        # message ASCII (évite problème d'encodage cp1252)
        print(f"Erreur import : {e}", flush=True)
        import traceback
        traceback.print_exc()
    finally:
        if workbook:
            workbook.Close(False)
        if excel:
            excel.Quit()
        pythoncom.CoUninitialize()


# ─────────────────────────────────────────────────────────────────────
# Étape 2 : suppression et collage dans les feuilles finales
# ─────────────────────────────────────────────────────────────────────

def delete_test(mainFile, caseDepart, nomFeuille):
    pythoncom.CoInitialize()
    try:
        excel    = win32.gencache.EnsureDispatch('Excel.Application')
        excel.Visible = False
        workbook = excel.Workbooks.Open(os.path.abspath(mainFile))
        source_sheet = workbook.Sheets(nomFeuille)
        used_range   = source_sheet.UsedRange
        first_cell   = used_range.Cells(1, 1)
        if first_cell.Row <= 3 and first_cell.Column <= 3:
            start_cell  = source_sheet.Range(caseDepart)
            last_cell   = used_range.SpecialCells(11)
            source_range = source_sheet.Range(start_cell, last_cell)
            source_range.Delete()
        print(f"Contenu supprimé à partir de {caseDepart}.")
        workbook.Save()
        workbook.Close()
        excel.Quit()
    finally:
        pythoncom.CoUninitialize()


def paste_tableur_MAPS(mainFile):
    delete_test(mainFile, "C3", "MAPS")

    excel    = win32.gencache.EnsureDispatch('Excel.Application')
    excel.Visible = False
    workbook = excel.Workbooks.Open(os.path.abspath(mainFile))

    source_sheet = workbook.Sheets("MAPScopy")
    source_range = source_sheet.UsedRange
    source_range.Copy()

    dest_sheet = workbook.Sheets("MAPS")
    dest_sheet.Range("C2").PasteSpecial(Paste=-4163)

    xlUp     = -4162
    last_row = dest_sheet.Cells(dest_sheet.Rows.Count, 3).End(xlUp).Row

    try:
        _apply_date_format_from_source_to_dest(source_sheet, dest_sheet, source_range,
                                               dest_start_row=2, dest_start_col=3)
    except Exception:
        pass

    if last_row > 2:
        src_formulas = dest_sheet.Range("A2:B2")
        dest_fill    = dest_sheet.Range(f"A2:B{last_row}")
        try:
            src_formulas.AutoFill(dest_fill)
        except Exception:
            pass

    print("MAPS : finish")
    workbook.Save()
    workbook.Close()
    excel.Quit()


def paste_tableur_RisqueScore(mainFile):
    delete_test(mainFile, "A3", "RisqueScore")

    excel    = win32.gencache.EnsureDispatch('Excel.Application')
    excel.Visible = False
    workbook = excel.Workbooks.Open(os.path.abspath(mainFile))

    source_sheet = workbook.Sheets("RisquesScorecopy")
    used_range   = source_sheet.UsedRange
    first_cell   = used_range.Cells(1, 1)

    if first_cell.Row <= 2 and first_cell.Column <= 2:
        start_cell   = source_sheet.Range("B2")
        last_cell    = used_range.SpecialCells(11)
        source_range = source_sheet.Range(start_cell, last_cell)
        source_range.Copy()
    else:
        source_range = used_range
        source_range.Copy()

    dest_sheet = workbook.Sheets("RisqueScore")
    dest_sheet.Range("A3").PasteSpecial(Paste=-4163)

    try:
        _apply_date_format_from_source_to_dest(source_sheet, dest_sheet, source_range,
                                               dest_start_row=3, dest_start_col=1)
    except Exception:
        pass

    print("RisqueScore : finish")
    workbook.Save()
    workbook.Close()
    excel.Quit()


def paste_tableur_ti(mainFile):
    delete_test(mainFile, "B3", "ti")

    excel    = win32.gencache.EnsureDispatch('Excel.Application')
    excel.Visible = False
    workbook = excel.Workbooks.Open(os.path.abspath(mainFile))

    source_sheet = workbook.Sheets("ticopy")
    used_range   = source_sheet.UsedRange
    first_cell   = used_range.Cells(1, 1)

    if first_cell.Row <= 2 and first_cell.Column <= 1:
        start_cell   = source_sheet.Range("A2")
        last_cell    = used_range.SpecialCells(11)
        source_range = source_sheet.Range(start_cell, last_cell)
        source_range.Copy()
    else:
        source_range = used_range
        source_range.Copy()

    dest_sheet = workbook.Sheets("ti")
    dest_sheet.Range("B3").PasteSpecial(Paste=-4163)

    xlUp     = -4162
    last_row = dest_sheet.Cells(dest_sheet.Rows.Count, 3).End(xlUp).Row

    try:
        _apply_date_format_from_source_to_dest(source_sheet, dest_sheet, source_range,
                                               dest_start_row=3, dest_start_col=2)
    except Exception:
        pass

    if last_row > 2:
        src_formula = dest_sheet.Range("A2")
        dest_fill   = dest_sheet.Range(f"A2:A{last_row}")
        try:
            src_formula.AutoFill(dest_fill)
        except Exception:
            pass

    print("TI : finish")
    workbook.Save()
    workbook.Close()
    excel.Quit()


def fill_squads_from_maps(mainFile, squads):
    pythoncom.CoInitialize()
    import win32com.client as win32
    MAPS_COL_NOM_SQUAD   = 2
    MAPS_COL_ID_PRODUIT  = 3
    MAPS_COL_NOM_PRODUIT = 4
    MAPS_COL_ID_SOLUTION = 34
    SQUAD_COL_ID_PRODUIT  = 2
    SQUAD_COL_NOM_PRODUIT = 3
    SQUAD_COL_ID_SOLUTION = 4
    SQUAD_FIRST_DATA_ROW  = 6

    excel = None
    workbook = None
    try:
        excel = win32.gencache.EnsureDispatch('Excel.Application')
        excel.Visible = False

        workbook = excel.Workbooks.Open(os.path.abspath(mainFile))
        maps_sheet = workbook.Sheets("MAPS")

        NON_SQUAD_SHEETS = {"MAPS", "ti", "RisqueScore", "MAPScopy", "ticopy", "RisquesScorecopy"}
        squad_sheets = [
            workbook.Sheets(i + 1)
            for i in range(workbook.Sheets.Count)
            if workbook.Sheets(i + 1).Name not in NON_SQUAD_SHEETS
            and not workbook.Sheets(i + 1).Name.endswith("copy")
        ]

        print(f"\n🔄 Feuilles squad détectées : {[s.Name for s in squad_sheets]}")

        maps_used     = maps_sheet.UsedRange
        maps_last_row = maps_used.Row + maps_used.Rows.Count - 1
        maps_last_col = maps_used.Column + maps_used.Columns.Count - 1

        maps_data = maps_sheet.Range(
            maps_sheet.Cells(1, 1),
            maps_sheet.Cells(maps_last_row, maps_last_col)
        ).Value

        # Détection dynamique des en-têtes
        header_row_idx = None
        col_map = {}
        for r_idx, row in enumerate(maps_data):
            if row is None:
                continue
            for c_idx, cell_val in enumerate(row):
                if isinstance(cell_val, str):
                    cv = cell_val.strip().lower()
                    if cv in ("nom squad", "squad", "nom de la squad"):
                        col_map["nom_squad"]   = c_idx
                        header_row_idx = r_idx
                    elif cv in ("identifiant produit", "id produit"):
                        col_map["id_produit"]  = c_idx
                    elif cv in ("nom produit", "nom du produit"):
                        col_map["nom_produit"] = c_idx
                    elif cv in ("id solution", "identifiant solution"):
                        col_map["id_solution"] = c_idx
            if header_row_idx is not None:
                break

        if "nom_squad"   not in col_map: col_map["nom_squad"]   = MAPS_COL_NOM_SQUAD  - 1
        if "id_produit"  not in col_map: col_map["id_produit"]  = MAPS_COL_ID_PRODUIT - 1
        if "nom_produit" not in col_map: col_map["nom_produit"] = MAPS_COL_NOM_PRODUIT - 1
        if "id_solution" not in col_map: col_map["id_solution"] = MAPS_COL_ID_SOLUTION - 1

        data_start = (header_row_idx + 1) if header_row_idx is not None else 1
        print(f"  → En-têtes MAPS trouvées à la ligne {data_start}, colonnes : {col_map}")

        import unicodedata
        def _norm(x):
            if x is None:
                return ""
            return unicodedata.normalize("NFKD", str(x)).encode("ascii", "ignore").decode().lower().strip()

        y = 0
        for squad_ws in squad_sheets:
            squad_name = squad_ws.Name
            real_name  = squads[y] if y < len(squads) else squad_name
            print(f"\n  📌 Traitement squad : '{real_name}'")
            squad_ws.Range("B3").Formula2 = f"{real_name}"

            matched_rows = []
            for row in maps_data[data_start:]:
                if row is None:
                    continue
                cell_val = row[col_map["nom_squad"]]
                if isinstance(cell_val, str) and cell_val.strip() == real_name:
                    matched_rows.append(row)

            if not matched_rows:
                print(f"    ⚠ Aucune ligne trouvée dans MAPS pour '{real_name}', squad ignorée.")
                y += 1
                continue

            # Filtrer les lignes décommissionnées
            remove_indices = []
            for idx, r in enumerate(matched_rows):
                for cell in r:
                    if _norm(cell) in ("décommissionnée", "decommissionnee",
                                       "decommissionné", "decommissionne"):
                        remove_indices.append(idx)
                        break
            for idx in sorted(set(remove_indices), reverse=True):
                matched_rows.pop(idx)

            print(f"    → {len(matched_rows)} ligne(s) trouvée(s) dans MAPS")

            for i, row in enumerate(matched_rows):
                dest_row = SQUAD_FIRST_DATA_ROW + i
                squad_ws.Cells(dest_row, SQUAD_COL_ID_PRODUIT ).Value = row[col_map["id_produit"]]
                squad_ws.Cells(dest_row, SQUAD_COL_NOM_PRODUIT).Value = row[col_map["nom_produit"]]
                squad_ws.Cells(dest_row, SQUAD_COL_ID_SOLUTION).Value = row[col_map["id_solution"]]

            # Formules
            squad_ws.Range("E6").Formula2 = '=IF($D6="","",VLOOKUP($D6,MAPS!$AH:$CS,2,FALSE))'
            squad_ws.Range("F6").Formula2 = '=IF($D6="","",VLOOKUP($D6,MAPS!$AH:$CS,4,FALSE))'
            squad_ws.Range("G6").Formula2 = '=IF($D6="","",VLOOKUP($D6,MAPS!$AH:$CS,5,FALSE))'
            squad_ws.Range("H6").Formula2 = '=VLOOKUP($D6,RisqueScore!C:AH,32,FALSE)'
            squad_ws.Range("I6").Formula2 = '=IF($D6="","",IF(VLOOKUP($D6,MAPS!$AH:$CS,31,FALSE)="","",VLOOKUP($D6,MAPS!$AH:$CS,31,FALSE)))'
            squad_ws.Range("J6").Formula2 = '=IF($D6="","",IF(VLOOKUP($D6,MAPS!$AH:$CS,32,FALSE)="","",VLOOKUP($D6,MAPS!$AH:$CS,32,FALSE)))'
            squad_ws.Range("L6").Formula2 = '=IF($D6="","",IF(VLOOKUP($D6,MAPS!$AH:$CS,23,FALSE)="","",VLOOKUP($D6,MAPS!$AH:$CS,23,FALSE)))'
            squad_ws.Range("N6").Formula2 = '=IF($D6="","",IF(VLOOKUP($D6,MAPS!$AH:$CS,52,FALSE)="","",VLOOKUP($D6,MAPS!$AH:$CS,52,FALSE)))'
            squad_ws.Range("P6").Formula2 = '=IF($D6="","",VLOOKUP($D6,MAPS!$A:$CS,2,FALSE))'
            squad_ws.Range("R6").Formula2 = '=SUM(S6:V6)'
            squad_ws.Range("AB6").Formula2 = '=IF($D6="","",IF(VLOOKUP($D6,MAPS!$AH:$CS,6,FALSE)="","",VLOOKUP($D6,MAPS!$AH:$CS,6,FALSE)))'

            sheet_safe = squad_ws.Name.replace("'", "''")
            try:
                squad_ws.Range("S6").Formula2 = f"=COUNTIF(ti!$A:$A,'{sheet_safe}'!$D6&'{sheet_safe}'!S$5)"
                squad_ws.Range("T6").Formula2 = f"=COUNTIF(ti!$A:$A,'{sheet_safe}'!$D6&'{sheet_safe}'!T$5)"
                squad_ws.Range("U6").Formula2 = f"=COUNTIF(ti!$A:$A,'{sheet_safe}'!$D6&'{sheet_safe}'!U$5)"
                squad_ws.Range("V6").Formula2 = f"=COUNTIF(ti!$A:$A,'{sheet_safe}'!$D6&'{sheet_safe}'!V$5)"
            except Exception:
                squad_ws.Range("S6").Formula2 = f"=COUNTIF(ti!$A:$A,{squad_ws.Name}!$D6&{squad_ws.Name}!S$5)"

            xlUp     = -4162
            last_row = squad_ws.Cells(squad_ws.Rows.Count, 4).End(xlUp).Row

            if last_row > 6:
                cols_to_fill = ["E","F","G","H","I","J","L","N","P","R","S","T","U","V","AB"]
                for col in cols_to_fill:
                    src  = squad_ws.Range(f"{col}6")
                    dest = squad_ws.Range(f"{col}6:{col}{last_row}")
                    src.AutoFill(dest)

            y += 1

        workbook.Save()
        print(f"\n✅ Toutes les squads mises à jour. Fichier sauvegardé.")

    except Exception as e:
        print(f"❌ Erreur : {e}")
        raise

    finally:
        try:
            workbook.Close(SaveChanges=True)
        except Exception:
            pass
        try:
            excel.Quit()
        except Exception:
            pass
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


def format_squad_sheets(mainFile):
    NON_SQUAD_SHEETS = {"MAPS", "ti", "RisqueScore", "MAPScopy", "ticopy", "RisquesScorecopy"}

    # ── Palette ──────────────────────────────────────────────────────────────
    COLOR_HEADER_BG   = "1F3864"
    COLOR_HEADER_FONT = "FFFFFF"
    COLOR_ROW_ODD     = "FFFFFF"
    COLOR_ROW_EVEN    = "DCE6F1"
    COLOR_BORDER      = "8EA9C1"

    # ── Largeurs fixes par colonne (M intentionnellement absent = non modifié) ─
    COL_WIDTHS = {
        "B":  7,   "C": 25,   "D":  7,
        "E": 28,   "F": 17,   "G": 22,
        "H": 10,   "I":  5,   "J":  5,   "K": 10,
        "L": 16,
        "N": 12,   "O": 12,   "P": 10,
        "Q":  8,   "R": 10,   "S": 10,   "T": 10,   "U": 10,   "V": 10,
        "W": 14,   "X": 14,   "Y": 14,   "Z": 16,
    }

    # ── Couleurs RisqueScore colonne H (A=vert … E=rouge, avec variantes *) ──
    RISQUE_BG = {
        "A": "00B050", "A*": "00B050",
        "B": "92D050", "B*": "92D050",
        "C": "FFFF00", "C*": "FFFF00",
        "D": "FF9900", "D*": "FF9900",
        "E": "FF0000", "E*": "FF0000",
    }
    RISQUE_FC = {
        "A": "000000", "A*": "000000",
        "B": "000000", "B*": "000000",
        "C": "000000", "C*": "000000",
        "D": "000000", "D*": "000000",
        "E": "FFFFFF", "E*": "FFFFFF",
    }
    COL_RISQUE = 8   # colonne H

    def risque_style(value):
        """Retourne (PatternFill, Font) pour la colonne RisqueScore, ou (None, None)."""
        if value is None:
            return None, None
        val = str(value).strip().upper()
        bg  = RISQUE_BG.get(val)
        if not bg:
            return None, None
        return (
            PatternFill("solid", fgColor=bg),
            Font(size=9, name="Calibri", bold=True, color=RISQUE_FC.get(val, "000000")),
        )

    # ── Styles communs ───────────────────────────────────────────────────────
    header_fill  = PatternFill("solid", fgColor=COLOR_HEADER_BG)
    header_font  = Font(bold=True, color=COLOR_HEADER_FONT, size=10, name="Calibri")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

    fill_odd     = PatternFill("solid", fgColor=COLOR_ROW_ODD)
    fill_even    = PatternFill("solid", fgColor=COLOR_ROW_EVEN)
    data_font    = Font(size=9, name="Calibri")
    data_align   = Alignment(horizontal="left",   vertical="center", wrap_text=False)
    center_align = Alignment(horizontal="center", vertical="center")

    thin  = Side(style="thin",   color=COLOR_BORDER)
    thick = Side(style="medium", color=COLOR_HEADER_BG)
    border_data   = Border(left=thin,  right=thin,  top=thin,  bottom=thin)
    border_header = Border(left=thick, right=thick, top=thick, bottom=thick)

    # ── Double ouverture : valeurs calculées + formules préservées ───────────
    # data_only=True lit le cache Excel (valeurs résultantes des formules)
    wb_vals = load_workbook(mainFile, data_only=True)
    # Ouverture normale : on travaille dessus pour écrire les styles (formules intactes)
    wb = load_workbook(mainFile)

    squad_sheets = [
        ws for ws in wb.worksheets
        if ws.title not in NON_SQUAD_SHEETS and not ws.title.endswith("copy")
    ]

    print(f"\n🎨 Formatage de {len(squad_sheets)} feuille(s) squad…")

    for ws in squad_sheets:
        max_col = ws.max_column
        max_row = ws.max_row

        if max_row < 6:
            print(f"  ⚠ '{ws.title}' : pas assez de lignes, ignorée.")
            continue

        # ── Ligne 5 : en-tête ────────────────────────────────────────────
        for cell in ws[5]:
            if cell.column > max_col:
                break
            cell.fill      = header_fill
            cell.font      = header_font
            cell.alignment = header_align
            cell.border    = border_header
        ws.row_dimensions[5].height = 30

        # ── Lignes 6+ : données + coloration RisqueScore ─────────────────
        ws_vals = wb_vals[ws.title] if ws.title in wb_vals.sheetnames else None

        for row_idx in range(6, max_row + 1):
            row_fill = fill_odd if (row_idx % 2 == 0) else fill_even

            for cell in ws[row_idx]:
                if cell.column > max_col:
                    break

                if cell.column == COL_RISQUE:
                    # Lire la valeur calculée depuis le workbook data_only
                    calc_val = ws_vals.cell(row=row_idx, column=COL_RISQUE).value if ws_vals else None
                    rf, rft = risque_style(calc_val)
                    cell.fill = rf  if rf  else row_fill
                    cell.font = rft if rft else data_font
                else:
                    cell.fill = row_fill
                    cell.font = data_font

                cell.border    = border_data
                cell.alignment = center_align if cell.column <= 4 else data_align

            ws.row_dimensions[row_idx].height = 18

        # ── Largeurs fixes (M non touché) ─────────────────────────────────
        for col_letter, width in COL_WIDTHS.items():
            ws.column_dimensions[col_letter].width = width

        print(f"  ✓ '{ws.title}' formatée ({max_row - 5} ligne(s) de données)")

    wb.save(mainFile)
    print(f"\n✅ Formatage terminé : {mainFile}")
    wb.close()
    wb_vals.close()


def final_supp(mainFile):
    import win32com.client as win32

    excel    = win32.gencache.EnsureDispatch('Excel.Application')
    excel.Visible = False
    workbook = excel.Workbooks.Open(os.path.abspath(mainFile))

    TO_DELETE = {"MAPScopy", "RisquesScorecopy", "ticopy"}
    sheets_to_delete = [sh.Name for sh in workbook.Sheets if sh.Name in TO_DELETE]

    excel.DisplayAlerts = False
    for name in sheets_to_delete:
        workbook.Sheets(name).Delete()
        print(f"  ✓ Feuille supprimée : '{name}'")
    excel.DisplayAlerts = True

    workbook.Save()
    try:
        workbook.Close(SaveChanges=False)
    except Exception:
        pass
    excel.Quit()


# ─────────────────────────────────────────────────────────────────────
# Point d'entrée : récupération des arguments passés par app.py
# ─────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Mise à jour des tableaux Excel")
    parser.add_argument("--main",   required=True,  help="Chemin du tableau source (.xlsx)")
    parser.add_argument("--maps",   required=False, default="", help="Chemin du CSV MAPS")
    parser.add_argument("--risque", required=False, default="", help="Chemin du fichier RisqueScore (.xlsm)")
    parser.add_argument("--ti",     required=False, default="", help="Chemin du CSV TI")
    parser.add_argument("--squads", default="[]",
                        help="JSON list of squad names")
    parser.add_argument("--tribe", default=None,
                        help="Nom de la tribu (optionnel, accepté pour compatibilité avec app.py)")
    args = parser.parse_args()
    squads = json.loads(args.squads)
    tribe = args.tribe
    if tribe:
        print(f"Tribu fournie : {tribe}")

    main_file = args.main
    file_maps   = args.maps   if args.maps   else None
    file_risque = args.risque if args.risque else None
    file_ti     = args.ti     if args.ti     else None

    # ── Étape 1 : importer les CSV/xlsx dans les feuilles *copy ──────
    if file_maps and file_risque and file_ti:
        main_tables_import(main_file, file_maps, file_risque, file_ti)
    else:
        print("⚠️  Un ou plusieurs fichiers de données manquants — import ignoré.")

    # ── Étape 2 : coller dans les feuilles finales ────────────────────
    paste_tableur_MAPS(main_file)
    paste_tableur_RisqueScore(main_file)
    paste_tableur_ti(main_file)

    fill_squads_from_maps(main_file, squads)
    format_squad_sheets(main_file)
    final_supp(main_file)

    # Optionnel : afficher le chemin du fichier modifié sur stdout
    # pour que app.py puisse proposer le téléchargement
    print(os.path.abspath(main_file))