"""Écriture des classeurs Excel de sortie : une feuille par tableau, en-tête figé, largeurs ajustées."""
from __future__ import annotations

from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill

POLICE = 'Arial'


def ecrire(chemin: str | Path, feuilles: dict[str, pd.DataFrame], notes: dict[str, str] | None = None):
    """feuilles : nom -> tableau ; notes : nom -> phrase de source écrite sous le tableau."""
    chemin = Path(chemin)
    chemin.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(chemin, engine='openpyxl') as xw:
        for nom, df in feuilles.items():
            nom = nom[:31]
            df = df.copy()
            for c in df.columns:
                if pd.api.types.is_datetime64_any_dtype(df[c]):
                    df[c] = df[c].dt.strftime('%Y-%m-%d')
            df.to_excel(xw, sheet_name=nom, index=False)
            ws = xw.sheets[nom]
            for cell in ws[1]:
                cell.font = Font(name=POLICE, bold=True, color='FFFFFF')
                cell.fill = PatternFill('solid', fgColor='1F4E79')
                cell.alignment = Alignment(wrap_text=True, vertical='center')
            for row in ws.iter_rows(min_row=2):
                for cell in row:
                    cell.font = Font(name=POLICE)
                    if isinstance(cell.value, float) and cell.value.is_integer():
                        cell.number_format = '#,##0'
                    elif isinstance(cell.value, (int, float)):
                        cell.number_format = '#,##0' if isinstance(cell.value, int) else '#,##0.0'
            for i, c in enumerate(df.columns, start=1):
                largeur = max([len(str(c))] + [len(str(v)) for v in df[c].head(200)])
                ws.column_dimensions[ws.cell(1, i).column_letter].width = min(max(10, largeur + 2), 60)
            ws.freeze_panes = 'A2'
            if notes and nom in notes:
                ws.cell(len(df) + 3, 1, notes[nom]).font = Font(name=POLICE, italic=True)
    return chemin
