#!/usr/bin/env python3
"""Tix media@home – einheitlicher Excel-Kopfbereich (Logo, Name, Adresse, Kunde/Projekt/Stand).

Aufruf:
    python tools/tix_kopf.py EINGABE.xlsx AUSGABE.xlsx --kunde "Name" --projekt "Projekt" --stand "01.01.2027 (v1)"

In Python:
    from tix_kopf import apply_tix_header
    apply_tix_header(wb, kunde=..., projekt=..., stand=...)

Der Kopf wird als neue Zeilen ganz oben in JEDES Blatt eingefügt (Zeilen 1-4 Kontakt + Logo,
Zeile 5 Akzentlinie, Zeile 6 Kunde | Projekt | Stand). Filter, Fixierung, Druckwiederholzeilen,
Druckbereich, Dropdowns und Zusammenführungen werden mitverschoben.
Nur für Dateien ohne Tabellen-Objekte/RichData (siehe Skill tix-projekt-tabellen).
"""
import argparse
import math
import os
import re

import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.worksheet.cell_range import MultiCellRange

HERE = os.path.dirname(os.path.abspath(__file__))
LOGO = os.path.join(HERE, '..', 'assets', 'tix_logo.png')

NAVY, CYAN, GREY = '1F3864', '00A8C6', '5F6B7A'
CONTACT = [
    ('Tix media@home', dict(size=13, bold=True, color='000000')),
    ('Dipl. Ing. Christoph Tix', dict(size=9, bold=True, color=NAVY)),
    ('Wahlscheiderstraße 60 · 53797 Lohmar', dict(size=9, color=GREY)),
    ('Tel. +49 160 94721039 · info@tix-mediaathome.de', dict(size=9, color=GREY)),
]


def _fill(h):
    return PatternFill('solid', start_color=h, end_color=h)


def _shift(ref, n):
    return re.sub(r'([A-Z]+)(\$?)(\d+)', lambda m: f'{m.group(1)}{m.group(2)}{int(m.group(3)) + n}', ref)


def _find_strip_row(ws, col):
    for r in range(1, 6):
        v = ws.cell(r, col).value
        if isinstance(v, str) and v.strip().startswith('Kunde:'):
            return r
    return None


def apply_tix_header(wb, kunde, projekt, stand, logo=LOGO, restyle_title=False):
    for ws in wb.worksheets:
        ncols = max(ws.max_column, 3)
        contact_col = 2 if (ws.column_dimensions['A'].width or 8.43) < 6 else 1
        strip_row = _find_strip_row(ws, contact_col) or _find_strip_row(ws, 1)
        n = 5 if strip_row else 6

        # --- Zustand sichern ------------------------------------------------
        merges = [str(r) for r in ws.merged_cells.ranges]
        for m in merges:
            ws.unmerge_cells(m)
        heights = {r: d.height for r, d in ws.row_dimensions.items() if d.height}
        dvs = list(ws.data_validations.dataValidation)
        filt = ws.auto_filter.ref
        last_row = ws.max_row
        pane = ws.sheet_view.pane
        xs = int(pane.xSplit or 0) if pane else 0
        ys = int(pane.ySplit or 0) if pane else 0
        title_rows = ws.print_title_rows
        title_cols = ws.print_title_cols
        parea = ws.print_area

        cf_old = [(str(cf.sqref), list(cf.rules)) for cf in ws.conditional_formatting]
        ws.insert_rows(1, n)
        from openpyxl.formatting.formatting import ConditionalFormattingList
        ws.conditional_formatting = ConditionalFormattingList()
        for sq, rules in cf_old:  # bedingte Formatierungen mitverschieben
            for rule in rules:
                ws.conditional_formatting.add(' '.join(_shift(x, n) for x in sq.split()), rule)

        # --- Zustand zurück (um n Zeilen verschoben) -------------------------
        for r in list(ws.row_dimensions.keys()):
            ws.row_dimensions[r].height = None
        for r, h in heights.items():
            ws.row_dimensions[r + n].height = h
        ws.data_validations.dataValidation = []
        for dv in dvs:
            dv.sqref = MultiCellRange(_shift(str(dv.sqref), n))
            ws.data_validations.dataValidation.append(dv)
        ws.auto_filter.ref = _shift(filt, n) if filt else None

        # --- Kopfbereich -----------------------------------------------------
        for r in range(1, 5):
            ws.row_dimensions[r].height = 15
        ws.row_dimensions[5].height = 3
        for r in range(1, n + 1):
            for c in range(1, ncols + 1):
                cell = ws.cell(r, c)
                cell.fill = PatternFill(fill_type=None)
                cell.border = Border()
        for i, (text, f) in enumerate(CONTACT, 1):
            c = ws.cell(i, contact_col)
            c.value = text
            c.font = Font(name='Arial', **f)
            c.alignment = Alignment(vertical='center', horizontal='left')
        for c in range(1, ncols + 1):
            ws.cell(5, c).fill = _fill(CYAN)

        # Kunde / Projekt / Stand
        if strip_row:
            sr = strip_row + n
        else:
            sr = 6
            ws.cell(sr, 1).value = f'Kunde: {kunde}      |      Projekt: {projekt}      |      Stand: {stand}'
        ws.row_dimensions[sr].height = 24
        for c in range(1, ncols + 1):
            cell = ws.cell(sr, c)
            cell.fill = _fill('EEF3F8')
            cell.border = Border(bottom=Side(style='thin', color='C9D3E0'))
        k = ws.cell(sr, 1)
        k.font = Font(name='Arial', size=10, bold=True, color=NAVY)
        k.alignment = Alignment(vertical='center', horizontal='left', indent=1)

        # Logo rechts neben dem Kontaktblock (Text braucht ca. 44 Spaltenbreiten)
        need, cum, col = 44.0, 0.0, contact_col
        while True:
            w = ws.column_dimensions[CL(col)].width or 8.43
            if cum + w >= need:
                break
            cum += w
            col += 1
        off = int((need - cum) * 7 + 12)
        img = XLImage(logo)
        img.width, img.height = 378, 80
        img.anchor = OneCellAnchor(_from=AnchorMarker(col=col - 1, colOff=off * 9525, row=0, rowOff=0),
                                   ext=XDRPositiveSize2D(378 * 9525, 80 * 9525))
        ws.add_image(img)

        # Titel der Tabelle (nur wenn Blatt noch ungestaltet ist)
        if restyle_title and ws.cell(n + 1, 1).value:
            t = ws.cell(n + 1, 1)
            t.font = Font(name='Arial', size=18, bold=True, color=NAVY)
            ws.row_dimensions[n + 1].height = 32

        # Merges zurück
        for m in merges:
            ws.merge_cells(_shift(m, n))

        # Ansicht / Druck
        ws.sheet_view.showGridLines = False
        for s in ws.sheet_view.selection:
            s.activeCell, s.sqref = 'A1', 'A1'
        if xs or ys:
            ws.freeze_panes = f'{CL(xs + 1)}{ys + n + 1}'
        if title_rows:
            a, b = re.findall(r'\d+', title_rows)[:2]
            ws.print_title_rows = f'{int(a) + n}:{int(b) + n}'
        if title_cols:
            ws.print_title_cols = title_cols.replace('$', '')
        if parea:
            a, b = parea.split('!')[-1].replace('$', '').split(':')
            if int(re.findall(r'\d+', a)[0]) != 1:  # Start bei Zeile 1 bleibt, sonst Kopf nicht im Druck
                a = _shift(a, n)
            ws.print_area = f'{a}:{_shift(b, n)}'
        # Kopfzeile im Seitenkopf (altes Logo-Platzhalter &G) entfernen – der Kopf steht jetzt im Blatt
        for h in (ws.oddHeader, ws.evenHeader, ws.firstHeader):
            for part in (h.left, h.center, h.right):
                part.text = None
        if not (ws.oddFooter.left.text or ws.oddFooter.right.text):
            ws.oddFooter.left.text = 'Tix media@home · unter Vorbehalt'
            ws.oddFooter.left.size = 8
            ws.oddFooter.right.text = 'Seite &P von &N'
            ws.oddFooter.right.size = 8
    return wb


if __name__ == '__main__':
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('src')
    ap.add_argument('dst')
    ap.add_argument('--kunde', required=True)
    ap.add_argument('--projekt', required=True)
    ap.add_argument('--stand', required=True)
    ap.add_argument('--restyle-title', action='store_true')
    a = ap.parse_args()
    wb = openpyxl.load_workbook(a.src)
    apply_tix_header(wb, a.kunde, a.projekt, a.stand, restyle_title=a.restyle_title)
    wb.save(a.dst)
    print('gespeichert:', a.dst)
