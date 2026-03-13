# core/report_export.py – Excel-Export: TreeSize + Management Report
# merge_cells wird bewusst NICHT verwendet – vermeidet MergedCell read-only Fehler
from __future__ import annotations

import datetime
from collections import defaultdict
from typing import List, Optional

from openpyxl import Workbook
from openpyxl.styles import Font as XLFont, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from core.sharepoint_treesize import SPFolder, SPFile, TreeSizeResult

C_NAVY  = "1F3864"
C_BLUE  = "2E75B6"
C_ALT   = "D9E4F0"
C_SECT  = "BDD7EE"
C_WARN  = "FFE699"
C_RED   = "FFB3B3"
C_GREEN = "C6EFCE"
C_WHITE = "FFFFFF"
C_GOLD  = "FFD700"
C_SILV  = "E8E8E8"
C_BRNZ  = "D4965E"


def _border() -> Border:
    s = Side(style="thin", color="B8CCE4")
    return Border(left=s, right=s, top=s, bottom=s)


def _hdr(cell, text: str, bg: str = C_BLUE, size: int = 10) -> None:
    cell.value = text
    cell.font  = XLFont(name="Arial", bold=True, color=C_WHITE, size=size)
    cell.fill  = PatternFill("solid", fgColor=bg)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = _border()


def _dat(cell, val, fmt: str = None, bg: str = None,
         bold: bool = False, align: str = "left") -> None:
    cell.value = val
    cell.font  = XLFont(name="Arial", size=10, bold=bold)
    cell.alignment = Alignment(horizontal=align, vertical="center")
    cell.border = _border()
    if bg:
        cell.fill = PatternFill("solid", fgColor=bg)
    if fmt:
        cell.number_format = fmt


def _title(ws, text: str, num_cols: int = 7) -> None:
    """Titelzeile ohne merge_cells – alle Spalten gleich formatiert, nur A1 hat Text."""
    for ci in range(num_cols):
        c = ws[f"{get_column_letter(ci+1)}1"]
        c.fill      = PatternFill("solid", fgColor=C_NAVY)
        c.font      = XLFont(name="Arial", bold=True, size=14, color=C_WHITE)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border    = _border()
    ws["A1"].value = text
    ws.row_dimensions[1].height = 32


def _section(ws, row: int, text: str, num_cols: int = 6) -> None:
    """Abschnitts-Header ohne merge_cells."""
    for ci in range(num_cols):
        c = ws[f"{get_column_letter(ci+1)}{row}"]
        c.fill      = PatternFill("solid", fgColor=C_SECT)
        c.font      = XLFont(name="Arial", bold=True, size=11, color=C_NAVY)
        c.alignment = Alignment(horizontal="left", vertical="center")
        c.border    = _border()
    ws[f"A{row}"].value = text
    ws.row_dimensions[row].height = 22


def _parse_date(s: str) -> Optional[datetime.datetime]:
    for fmt in ("%Y-%m-%dT%H:%M:%SZ", "%Y-%m-%dT%H:%M:%S", "%Y-%m-%d"):
        try:
            return datetime.datetime.strptime(s[:19], fmt[:19])
        except Exception:
            pass
    return None


def _set_col_widths(ws, widths: dict) -> None:
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


# ═══════════════════════════════════════════════════════════════════════════════
# EXPORT 1: Rohdaten
# ═══════════════════════════════════════════════════════════════════════════════

def export_treesize_xlsx(path: str, result: TreeSizeResult) -> None:
    wb = Workbook()
    HDR_FILL  = PatternFill("solid", fgColor=C_NAVY)
    ALT_FILL  = PatternFill("solid", fgColor=C_ALT)
    WARN_FILL = PatternFill("solid", fgColor=C_WARN)
    HDR_FONT  = XLFont(bold=True, color=C_WHITE)
    bdr       = _border()
    center    = Alignment(horizontal="center", vertical="center")

    def _sheet(ws, headers, rows, warn_col=None, warn_val=10.0):
        ws.append(headers)
        for c in ws[1]:
            c.font = HDR_FONT; c.fill = HDR_FILL
            c.border = bdr; c.alignment = center
        ws.row_dimensions[1].height = 22
        for i, row in enumerate(rows, 2):
            ws.append(row)
            fill = ALT_FILL if i % 2 == 0 else None
            if warn_col:
                try:
                    if float(ws.cell(i, warn_col).value or 0) >= warn_val:
                        fill = WARN_FILL
                except Exception:
                    pass
            if fill:
                for c in ws[i]: c.fill = fill
            for c in ws[i]:
                c.border = bdr
                c.alignment = Alignment(vertical="center")
        for col in ws.columns:
            w = max((len(str(c.value or "")) for c in col), default=8)
            ws.column_dimensions[col[0].column_letter].width = min(w + 2, 80)
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

    ws1 = wb.active
    ws1.title = "Ordnergroessen"
    _sheet(ws1,
        ["Ordnerpfad","Ordnername","Bibliothek","Ebene",
         "Gesamt Groesse","Gesamt GB","Gesamt inkl. Versionen GB","Gesamt Dateien",
         "Direkt Groesse","Direkt GB","Direkt Dateien"],
        [[f.folder_path,f.folder_name,f.library_name,f.level,
          f.total_size_readable,f.total_size_gb,
          f.total_size_with_ver_gb if f.total_size_with_ver_gb>0 else "",
          f.total_file_count,f.direct_size_readable,f.direct_size_gb,f.direct_file_count]
         for f in sorted(result.folders,key=lambda x:x.total_size_bytes,reverse=True)],
        warn_col=6, warn_val=10.0)

    ws2 = wb.create_sheet("Alle Dateien")
    _sheet(ws2,
        ["Dateiname","Bibliothek","Groesse","Groesse MB","Groesse GB",
         "Zuletzt geaendert","Erstellt","Pfad","Ordner"],
        [[f.file_name,f.library_name,f.size_readable,f.size_mb,f.size_gb,
          f.last_modified,f.created,f.file_path,f.parent_folder]
         for f in result.all_files],
        warn_col=4, warn_val=0.1)

    wb.save(path)


# ═══════════════════════════════════════════════════════════════════════════════
# EXPORT 2: Management Report
# ═══════════════════════════════════════════════════════════════════════════════

def export_management_report(path: str, result: TreeSizeResult) -> bool:
    wb       = Workbook()
    folders  = result.folders
    all_files= result.all_files

    # ── Sheet 1: Übersicht ─────────────────────────────────────────────────────
    ws1 = wb.active
    ws1.title = "Uebersicht"
    _title(ws1, "SharePoint Management Report", num_cols=7)

    root_f      = [f for f in folders if f.level == 0]
    total_gb    = sum(f.total_size_gb         for f in root_f)
    total_ver   = sum(f.total_size_with_ver_gb for f in root_f)
    total_files = sum(f.total_file_count       for f in root_f)
    biggest     = max(folders, key=lambda x: x.total_size_gb).folder_name if folders else "-"
    libs        = len(set(f.library_name for f in folders if f.library_name))

    _section(ws1, 2, "Kennzahlen", num_cols=3)
    kpis = [
        ("Gesamtspeicher",      f"{total_gb:.2f} GB",  C_WARN),
        ("Dateien gesamt",      f"{total_files:,}",    C_GREEN),
        ("Inkl. Versionen",     f"{total_ver:.2f} GB" if total_ver > total_gb*1.05 else "-", C_ALT),
        ("Bibliotheken",        str(libs),             C_ALT),
        ("Verzeichnisse",       str(len(folders)),     C_ALT),
        ("Groesstes Verzeichnis", biggest,             C_ALT),
    ]
    for i, (label, val, vbg) in enumerate(kpis):
        r      = 3 + i
        row_bg = C_ALT if i % 2 == 0 else C_WHITE
        _dat(ws1[f"A{r}"], label, bg=row_bg, bold=True)
        _dat(ws1[f"B{r}"], "",    bg=row_bg)
        _dat(ws1[f"C{r}"], val,   bg=vbg, bold=(i==0), align="center")
        ws1.row_dimensions[r].height = 20

    _section(ws1, 2, "Top 10 Groesste Verzeichnisse", num_cols=7)
    ws1["E2"].value = "Top 10 - Groesste Verzeichnisse"
    for ci, h in enumerate(["Ordner","Gesamt GB","Dateien"]):
        _hdr(ws1[f"{get_column_letter(5+ci)}3"], h)
    for ri, f in enumerate(sorted(folders, key=lambda x: x.total_size_gb, reverse=True)[:10]):
        r  = 4 + ri
        bg = C_ALT if ri % 2 == 0 else C_WHITE
        _dat(ws1[f"E{r}"], f.folder_name, bg=bg)
        _dat(ws1[f"F{r}"], round(f.total_size_gb,2), '0.00" GB"', bg=bg, align="right", bold=True)
        _dat(ws1[f"G{r}"], f.total_file_count, "#,##0", bg=bg, align="right")
        ws1.row_dimensions[r].height = 18

    _set_col_widths(ws1, {"A":22,"B":18,"C":18,"D":4,"E":34,"F":14,"G":14})

    # ── Sheet 2: Nach Größe ────────────────────────────────────────────────────
    ws2 = wb.create_sheet("Nach Groesse")
    _title(ws2, "Verzeichnisse nach Speicherbedarf", num_cols=8)
    for ci, h in enumerate(["Rang","Ordnername","Bibliothek","Ebene",
                             "Gesamt GB","Direkt GB","Dateien","Ordnerpfad"]):
        _hdr(ws2[f"{get_column_letter(ci+1)}2"], h)
    ws2.row_dimensions[2].height = 22

    sorted_f = sorted(folders, key=lambda x: x.total_size_gb, reverse=True)
    for ri, f in enumerate(sorted_f):
        r  = 3 + ri
        bg = C_GOLD if ri==0 else C_SILV if ri==1 else C_BRNZ if ri==2 else (
             C_ALT if ri%2==0 else C_WHITE)
        _dat(ws2[f"A{r}"], ri+1,   bg=bg, bold=(ri<3), align="center")
        _dat(ws2[f"B{r}"], f.folder_name, bg=bg, bold=(ri<3))
        _dat(ws2[f"C{r}"], f.library_name, bg=bg)
        _dat(ws2[f"D{r}"], f.level, bg=bg, align="center")
        _dat(ws2[f"E{r}"], round(f.total_size_gb,4),   '0.00" GB"', bg=bg, align="right", bold=(ri<3))
        _dat(ws2[f"F{r}"], round(f.direct_size_gb,4),  '0.00" GB"', bg=bg, align="right")
        _dat(ws2[f"G{r}"], f.total_file_count, "#,##0", bg=bg, align="right")
        _dat(ws2[f"H{r}"], f.folder_path, bg=bg)
        ws2.row_dimensions[r].height = 16

    _set_col_widths(ws2, {"A":6,"B":34,"C":22,"D":7,"E":14,"F":14,"G":12,"H":60})
    ws2.freeze_panes = "A3"
    ws2.auto_filter.ref = f"A2:H{len(sorted_f)+2}"

    # ── Sheet 3: Bibliothek ────────────────────────────────────────────────────
    ws3 = wb.create_sheet("Bibliothek")
    _title(ws3, "Auswertung nach Bibliothek", num_cols=6)

    bib: dict = defaultdict(lambda: {"gb":0.0,"files":0,"dirs":0,"max_level":0})
    for f in folders:
        lib = f.library_name or "-"
        bib[lib]["gb"]       += f.direct_size_gb
        bib[lib]["files"]    += f.direct_file_count
        bib[lib]["dirs"]     += 1
        bib[lib]["max_level"] = max(bib[lib]["max_level"], f.level)
    bib_sorted = sorted(bib.items(), key=lambda x: x[1]["gb"], reverse=True)

    _section(ws3, 2, "Zusammenfassung nach Bibliothek", num_cols=6)
    for ci, h in enumerate(["Bibliothek","Verzeichnisse","Dateien","Direkt GB","Max. Ebene",""]):
        _hdr(ws3[f"{get_column_letter(ci+1)}3"], h)
    ws3.row_dimensions[3].height = 22
    for ri, (lib, d) in enumerate(bib_sorted):
        r  = 4 + ri
        bg = C_ALT if ri%2==0 else C_WHITE
        _dat(ws3[f"A{r}"], lib,         bg=bg, bold=True)
        _dat(ws3[f"B{r}"], d["dirs"],   "#,##0", bg=bg, align="right")
        _dat(ws3[f"C{r}"], d["files"],  "#,##0", bg=bg, align="right")
        _dat(ws3[f"D{r}"], round(d["gb"],2), '0.00" GB"', bg=bg, align="right", bold=True)
        _dat(ws3[f"E{r}"], d["max_level"], bg=bg, align="center")
        _dat(ws3[f"F{r}"], "", bg=bg)
        ws3.row_dimensions[r].height = 18

    detail_start = len(bib_sorted) + 6
    _section(ws3, detail_start, "Detail: alle Verzeichnisse nach Bibliothek", num_cols=6)
    hdr_r = detail_start + 1
    for ci, h in enumerate(["Bibliothek","Ebene","Ordnername","Gesamt GB","Direkt GB","Dateien"]):
        _hdr(ws3[f"{get_column_letter(ci+1)}{hdr_r}"], h)
    ws3.row_dimensions[hdr_r].height = 22
    for ri, f in enumerate(sorted(folders, key=lambda x: (x.library_name, -x.total_size_gb))):
        r  = hdr_r + 1 + ri
        bg = C_ALT if ri%2==0 else C_WHITE
        _dat(ws3[f"A{r}"], f.library_name, bg=bg)
        _dat(ws3[f"B{r}"], f.level, bg=bg, align="center")
        _dat(ws3[f"C{r}"], "  "*f.level + f.folder_name, bg=bg)
        _dat(ws3[f"D{r}"], round(f.total_size_gb,4),  '0.00" GB"', bg=bg, align="right")
        _dat(ws3[f"E{r}"], round(f.direct_size_gb,4), '0.00" GB"', bg=bg, align="right")
        _dat(ws3[f"F{r}"], f.direct_file_count, "#,##0", bg=bg, align="right")
        ws3.row_dimensions[r].height = 16

    _set_col_widths(ws3, {"A":28,"B":8,"C":40,"D":14,"E":14,"F":14})
    ws3.freeze_panes = f"A{hdr_r+1}"
    ws3.auto_filter.ref = f"A{hdr_r}:F{hdr_r+len(folders)}"

    # ── Sheet 4: Altersanalyse ─────────────────────────────────────────────────
    ws4 = wb.create_sheet("Altersanalyse")
    _title(ws4, "Datei-Altersanalyse - Zuletzt geaendert", num_cols=7)

    files_dated = [(f, _parse_date(f.last_modified)) for f in all_files if f.last_modified]
    files_dated = [(f, d) for f, d in files_dated if d is not None]
    files_dated.sort(key=lambda x: x[1])
    has_dates = bool(files_dated)

    if not has_dates:
        c = ws4["A2"]
        c.value     = ("HINWEIS: Keine Datumsfelder in den Daten. "
                       "Bitte Analyse neu starten – PowerShell-Script liefert jetzt "
                       "lastModifiedDateTime und createdDateTime.")
        c.font      = XLFont(name="Arial", bold=True, size=11, color="C00000")
        c.fill      = PatternFill("solid", fgColor=C_WARN)
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        c.border    = _border()
        ws4.row_dimensions[2].height = 60
        ws4.column_dimensions["A"].width = 100
    else:
        now = datetime.datetime.utcnow()
        buckets    = {"< 3 Monate":0,"3-12 Monate":0,"1-2 Jahre":0,"2-5 Jahre":0,"> 5 Jahre":0}
        bucket_gb  = {k:0.0 for k in buckets}
        for f, d in files_dated:
            age = (now - d).days
            key = ("< 3 Monate" if age<90 else "3-12 Monate" if age<365 else
                   "1-2 Jahre"  if age<730 else "2-5 Jahre"  if age<1825 else "> 5 Jahre")
            buckets[key]   += 1
            bucket_gb[key] += f.size_mb / 1024

        _section(ws4, 2, "Uebersicht nach Altersklasse", num_cols=4)
        for ci, h in enumerate(["Altersklasse","Dateien","Anteil %","Speicher GB"]):
            _hdr(ws4[f"{get_column_letter(ci+1)}3"], h)
        ws4.row_dimensions[3].height = 22
        total_d = len(files_dated)
        bgs = [C_GREEN, C_ALT, C_ALT, C_WARN, C_RED]
        for ri, (bucket, bg) in enumerate(zip(buckets.keys(), bgs)):
            r   = 4 + ri
            cnt = buckets[bucket]
            _dat(ws4[f"A{r}"], bucket, bg=bg, bold=True)
            _dat(ws4[f"B{r}"], cnt, "#,##0", bg=bg, align="right")
            _dat(ws4[f"C{r}"], round(cnt/total_d*100,1) if total_d else 0, '0.0"%"', bg=bg, align="right")
            _dat(ws4[f"D{r}"], round(bucket_gb[bucket],2), '0.00" GB"', bg=bg, align="right")
            ws4.row_dimensions[r].height = 20

        detail_start = 4 + len(buckets) + 2
        _section(ws4, detail_start,
                 "Aelteste Dateien - Archivierungskandidaten (rot > 5 Jahre, orange 2-5 Jahre)",
                 num_cols=7)
        hdr_r = detail_start + 1
        for ci, h in enumerate(["Dateiname","Bibliothek","Groesse MB",
                                 "Zuletzt geaendert","Erstellt","Tage alt","Pfad"]):
            _hdr(ws4[f"{get_column_letter(ci+1)}{hdr_r}"], h)
        ws4.row_dimensions[hdr_r].height = 22

        for ri, (f, d) in enumerate(files_dated[:1000]):
            r   = hdr_r + 1 + ri
            age = (now - d).days
            bg  = (C_RED if age>1825 else C_WARN if age>730 else C_ALT if ri%2==0 else C_WHITE)
            _dat(ws4[f"A{r}"], f.file_name, bg=bg)
            _dat(ws4[f"B{r}"], f.library_name, bg=bg)
            _dat(ws4[f"C{r}"], round(f.size_mb,2), '0.00" MB"', bg=bg, align="right")
            _dat(ws4[f"D{r}"], f.last_modified[:10] if f.last_modified else "", bg=bg, align="center")
            _dat(ws4[f"E{r}"], f.created[:10] if f.created else "", bg=bg, align="center")
            _dat(ws4[f"F{r}"], age, "#,##0", bg=bg, align="right", bold=(age>1825))
            _dat(ws4[f"G{r}"], f.file_path, bg=bg)
            ws4.row_dimensions[r].height = 15

        ws4.freeze_panes = f"A{hdr_r+1}"
        ws4.auto_filter.ref = f"A{hdr_r}:G{hdr_r+min(1000,len(files_dated))}"
        _set_col_widths(ws4, {"A":35,"B":22,"C":12,"D":16,"E":16,"F":10,"G":60})

    wb.save(path)
    return has_dates
