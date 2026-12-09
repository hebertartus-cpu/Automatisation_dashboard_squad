"""
test.py  —  Script de création de tableaux, appelé par app.py.

Modes :
  python test.py --step1 --tribe <NOM> --squads <JSON> [--maps <path>] [--risque <path>] [--ti <path>]
      → exécute generate_squad_workbook()
      → affiche le chemin absolu du fichier généré sur stdout (première ligne)

  python test.py --step2 --file <path> --tribe <NOM> --squads <JSON>
      → exécute paste_tableur_ALL + fill_squads_from_maps + format_squad_sheets + final_supp
      → affiche le chemin absolu du fichier finalisé sur stdout (première ligne)
"""

import argparse
import sys
import os
import json
import copy
import tempfile
import shutil
import warnings
import datetime as dt

import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

warnings.filterwarnings("ignore", category=UserWarning)

# ─────────────────────────────────────────────────────────────────────
# CONFIGURATION — chemins à adapter à votre environnement
# ─────────────────────────────────────────────────────────────────────
BASE_DIR      = os.path.dirname(os.path.abspath(__file__))
TEMPLATE_FILE = os.path.join(BASE_DIR, "Tableau_TEST.xlsx")
OUTPUT_DIR    = BASE_DIR   # dossier où sera sauvegardé le fichier généré

# ─────────────────────────────────────────────────────────────────────
# Utilitaires noms de feuilles
# ─────────────────────────────────────────────────────────────────────
_INVALID = str.maketrans("", "", r"\/*?[]:")


def safe_sheet_name(name: str, max_len: int = 31) -> str:
    return name.translate(_INVALID).strip()[:max_len]


def unique_sheet_name(name: str, existing: set, max_len: int = 31) -> str:
    base = safe_sheet_name(name, max_len)
    candidate, counter = base, 1
    while candidate in existing:
        suffix = f"_{counter}"
        candidate = base[: max_len - len(suffix)] + suffix
        counter += 1
    existing.add(candidate)
    return candidate


def sheet_name_from_file(filepath: str) -> str:
    name, _ = os.path.splitext(os.path.basename(filepath))
    return safe_sheet_name(name)


# ─────────────────────────────────────────────────────────────────────
# Copie fidèle d'une feuille openpyxl
# ─────────────────────────────────────────────────────────────────────
def copy_sheet_to_workbook(source_ws, target_wb, sheet_title: str):
    target_ws = target_wb.create_sheet(title=sheet_title)
    target_ws.sheet_format     = copy.copy(source_ws.sheet_format)
    target_ws.sheet_properties = copy.copy(source_ws.sheet_properties)
    target_ws.page_margins     = copy.copy(source_ws.page_margins)
    target_ws.page_setup       = copy.copy(source_ws.page_setup)

    for row in source_ws.iter_rows():
        for cell in row:
            tc = target_ws.cell(row=cell.row, column=cell.column)
            tc.value = cell.value
            if cell.has_style:
                tc.font          = copy.copy(cell.font)
                tc.border        = copy.copy(cell.border)
                tc.fill          = copy.copy(cell.fill)
                tc.number_format = cell.number_format
                tc.protection    = copy.copy(cell.protection)
                tc.alignment     = copy.copy(cell.alignment)

    for col_letter, cd in source_ws.column_dimensions.items():
        target_ws.column_dimensions[col_letter].width  = cd.width
        target_ws.column_dimensions[col_letter].hidden = cd.hidden

    for row_num, rd in source_ws.row_dimensions.items():
        target_ws.row_dimensions[row_num].height = rd.height
        target_ws.row_dimensions[row_num].hidden = rd.hidden

    for merge_range in source_ws.merged_cells.ranges:
        target_ws.merge_cells(str(merge_range))

    return target_ws


# ─────────────────────────────────────────────────────────────────────
def df_to_sheet(df: pd.DataFrame, target_wb, sheet_title: str):
    ws = target_wb.create_sheet(title=sheet_title)
    for row in dataframe_to_rows(df, index=False, header=True):
        ws.append(row)
    print(f"  ✓ Feuille données ajoutée : '{sheet_title}'  ({len(df)} lignes × {len(df.columns)} colonnes)")
    return ws


# ─────────────────────────────────────────────────────────────────────
def load_data_file(path: str, read_type: str, sheet_name=None) -> pd.DataFrame:
    if read_type == "csv":
        encodings = ["utf-8-sig", "utf-8", "cp1252", "latin1"]
        for enc in encodings:
            try:
                return pd.read_csv(path, sep=";", encoding=enc, dtype=str)
            except Exception:
                pass
        for enc in encodings:
            try:
                return pd.read_csv(path, sep=None, engine="python", encoding=enc, dtype=str)
            except Exception:
                pass
        raise IOError(f"Impossible de lire le CSV: {path}")
    elif read_type == "excel":
        kwargs = {"dtype": str}
        if sheet_name:
            kwargs["sheet_name"] = sheet_name
        return pd.read_excel(path, **kwargs)
    else:
        raise ValueError(f"Type de lecture inconnu : {read_type}")


# ═════════════════════════════════════════════════════════════════════
# ÉTAPE 1 — generate_squad_workbook
# ═════════════════════════════════════════════════════════════════════
def generate_squad_workbook(tribe_name: str, squads: list,
                            maps_path: str, risque_path: str, ti_path: str) -> str:
    """
    Génère le classeur avec une feuille par squad + feuilles MAPS/ti/RisqueScore.
    Retourne le chemin absolu du fichier généré.
    """
    if not squads:
        raise ValueError(f"La tribu '{tribe_name}' ne contient aucune squad.")

    if not os.path.exists(TEMPLATE_FILE):
        raise FileNotFoundError(f"Modèle introuvable : {TEMPLATE_FILE}")

    output_path = os.path.join(OUTPUT_DIR, f"Tribu_{tribe_name}.xlsx")

    # Chargement du modèle
    template_wb = load_workbook(TEMPLATE_FILE)
    source_ws   = template_wb.active

    # Création du classeur de sortie
    output_wb = Workbook()
    output_wb.remove(output_wb.active)
    used: set = set()

    print(f"\n📋 Création des feuilles squads pour la tribu '{tribe_name}'…")
    for squad in squads:
        tab = unique_sheet_name(squad, used)
        copy_sheet_to_workbook(source_ws, output_wb, sheet_title=tab)
        note = f"  (tronqué → '{tab}')" if tab != squad[:31] else ""
        print(f"  ✓ Squad : {tab}{note}")

    # Feuilles fixes
    maps_ws = output_wb.create_sheet("MAPS")
    maps_ws.cell(row=1, column=1, value="Id Solution")
    maps_ws.cell(row=2, column=1, value="=AH2")
    maps_ws.cell(row=1, column=2, value="Formule DICP")
    maps_ws.cell(row=2, column=2, value='=IF(BF2="","",BF2&","&BG2&","&BH2&","&BI2)')

    ti_ws = output_wb.create_sheet("ti")
    ti_ws.cell(row=1, column=1, value="Solution et risque")
    ti_ws.cell(row=2, column=1, value="=M2&F2")

    output_wb.create_sheet("RisqueScore")

    # Ajout fichiers de données (copies brutes)
    print(f"\n📂 Ajout des feuilles de données…")

    data_files = []
    if maps_path:
        data_files.append({"path": maps_path,   "read": "csv",   "dest": "MAPScopy"})
    if risque_path:
        data_files.append({"path": risque_path, "read": "excel", "dest": "RisquesScorecopy"})
    if ti_path:
        data_files.append({"path": ti_path,     "read": "csv",   "dest": "ticopy"})

    for fi in data_files:
        try:
            df  = load_data_file(fi["path"], fi["read"])
            df_to_sheet(df, output_wb, sheet_title=fi["dest"])
        except FileNotFoundError:
            print(f"  ⚠ Fichier introuvable, ignoré : {fi['path']}")
        except Exception as e:
            print(f"  ⚠ Erreur sur '{os.path.basename(fi['path'])}' : {e}")

    output_wb.save(output_path)
    print(f"\n✅ Fichier généré : {output_path}  ({len(output_wb.sheetnames)} feuille(s))")
    return os.path.abspath(output_path)


# ═════════════════════════════════════════════════════════════════════
# ÉTAPE 2 — paste + fill + format + final_supp
# ═════════════════════════════════════════════════════════════════════
def paste_tableur_ALL(mainFile):
    import win32com.client as win32

    excel    = win32.gencache.EnsureDispatch('Excel.Application')
    excel.Visible = False
    workbook = excel.Workbooks.Open(os.path.abspath(mainFile))

    source_sheet_MAPS  = workbook.Sheets("MAPScopy")
    source_range_MAPS  = source_sheet_MAPS.UsedRange
    source_range_MAPS.Copy()

    dest_sheet_MAPS  = workbook.Sheets("MAPS")
    dest_range_MAPS  = dest_sheet_MAPS.Range("C2")
    dest_range_MAPS.PasteSpecial(Paste=-4163)

    xlUp = -4162
    last_row_MAPS = dest_sheet_MAPS.Cells(dest_sheet_MAPS.Rows.Count, 3).End(xlUp).Row

    if last_row_MAPS > 2:
        src_formulas = dest_sheet_MAPS.Range("A2:B2")
        dest_fill_MAPS = dest_sheet_MAPS.Range(f"A2:B{last_row_MAPS}")
        try:
            src_formulas.AutoFill(dest_fill_MAPS)
        except Exception:
            pass

    print("finish_MAPS")

    source_sheet_RS    = workbook.Sheets("RisquesScorecopy")
    used_range_RS      = source_sheet_RS.UsedRange
    first_cell_RS      = used_range_RS.Cells(1, 1)

    if first_cell_RS.Row <= 1 and first_cell_RS.Column <= 2:
        start_cell_RS = source_sheet_RS.Range("B1")
        last_cell_RS  = used_range_RS.SpecialCells(11)
        source_range_RS = source_sheet_RS.Range(start_cell_RS, last_cell_RS)
    else:
        source_range_RS = used_range_RS

    source_range_RS.Copy()
    dest_sheet_RS = workbook.Sheets("RisqueScore")
    dest_sheet_RS.Range("A2").PasteSpecial(Paste=-4163)
    print("finish_RisqueScore")

    source_sheet_ti  = workbook.Sheets("ticopy")
    used_range_ti    = source_sheet_ti.UsedRange
    first_cell_ti    = used_range_ti.Cells(1, 1)

    if first_cell_ti.Row <= 1 and first_cell_ti.Column <= 1:
        start_cell_ti = source_sheet_ti.Range("A1")
        last_cell_ti  = used_range_ti.SpecialCells(11)
        source_range_ti = source_sheet_ti.Range(start_cell_ti, last_cell_ti)
    else:
        source_range_ti = used_range_ti

    source_range_ti.Copy()
    dest_sheet_ti = workbook.Sheets("ti")
    dest_sheet_ti.Range("B2").PasteSpecial(Paste=-4163)

    xlUp = -4162
    last_row_ti = dest_sheet_ti.Cells(dest_sheet_ti.Rows.Count, 3).End(xlUp).Row
    if last_row_ti > 1:
        src_formula_ti = dest_sheet_ti.Range("A2")
        dest_fill_ti   = dest_sheet_ti.Range(f"A2:A{last_row_ti}")
        try:
            src_formula_ti.AutoFill(dest_fill_ti)
        except Exception:
            pass

    print("finish_ti")
    workbook.Save()
    workbook.Close()
    excel.Quit()


def fill_squads_from_maps(mainFile, squads):
    import win32com.client as win32

    MAPS_COL_NOM_SQUAD   = 2
    MAPS_COL_ID_PRODUIT  = 3
    MAPS_COL_NOM_PRODUIT = 4
    MAPS_COL_ID_SOLUTION = 34

    SQUAD_COL_ID_PRODUIT  = 2
    SQUAD_COL_NOM_PRODUIT = 3
    SQUAD_COL_ID_SOLUTION = 4
    SQUAD_FIRST_DATA_ROW  = 6

    excel    = win32.gencache.EnsureDispatch('Excel.Application')
    excel.Visible = False

    try:
        workbook   = excel.Workbooks.Open(os.path.abspath(mainFile))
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
        excel.Quit()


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


# ═════════════════════════════════════════════════════════════════════
# POINT D'ENTRÉE — appelé par app.py
# ═════════════════════════════════════════════════════════════════════
def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--step1",  action="store_true")
    parser.add_argument("--step2",  action="store_true")

    # step1 args
    parser.add_argument("--tribe",  default="")
    parser.add_argument("--squads", default="[]",
                        help="JSON list of squad names")
    parser.add_argument("--maps",   default="")
    parser.add_argument("--risque", default="")
    parser.add_argument("--ti",     default="")

    # step2 args
    parser.add_argument("--file",   default="")

    args = parser.parse_args()
    squads = json.loads(args.squads)

    if args.step1:
        output = generate_squad_workbook(
            tribe_name  = args.tribe,
            squads      = squads,
            maps_path   = args.maps   if args.maps   else "",
            risque_path = args.risque if args.risque else "",
            ti_path     = args.ti     if args.ti     else "",
        )
        # L'app lit la première ligne de stdout pour récupérer le chemin
        print(output)

    elif args.step2:
        mainFile = args.file
        if not os.path.exists(mainFile):
            print(f"❌ Fichier introuvable : {mainFile}", file=sys.stderr)
            sys.exit(1)

        paste_tableur_ALL(mainFile)
        fill_squads_from_maps(mainFile, squads)
        format_squad_sheets(mainFile)
        final_supp(mainFile)

        # Retourner le chemin finalisé à l'app
        print(os.path.abspath(mainFile))

    else:
        print("Usage : python test.py --step1 ... | --step2 ...", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()