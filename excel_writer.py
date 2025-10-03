
from __future__ import annotations

from pathlib import Path
import pandas as pd
import logging

from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo, TableColumn

from livro_caixa2.config import CONFIG

log = logging.getLogger(__name__)

def salvar_excel_resumo(df: pd.DataFrame, caminho_saida: str | Path) -> str:
    path = Path(caminho_saida)
    if path.exists():
        try:
            df_existente = pd.read_excel(path, sheet_name=CONFIG.default_sheet_name)
            df = pd.concat([df_existente, df], ignore_index=True)
            df = df.drop_duplicates(subset=["Nota"])  # evita sobrescrever mesma NF
        except Exception:
            pass  # se der erro, segue só com df novo

    _gravar_excel_formatado(df, path, mode="w", if_sheet_exists=None)
    return str(path)

def _gravar_excel_formatado(df: pd.DataFrame, path: Path, mode: str = "w", if_sheet_exists: str | None = None) -> None:
    writer_kwargs = dict(engine="openpyxl", mode=mode)
    if if_sheet_exists is not None:
        writer_kwargs["if_sheet_exists"] = if_sheet_exists

    with pd.ExcelWriter(path, **writer_kwargs) as writer:
        df.to_excel(writer, sheet_name=CONFIG.default_sheet_name, index=False)

        wb = writer.book
        ws = wb[CONFIG.default_sheet_name]

        # Ajuste de largura
        for col in ws.columns:
            max_len = max((len(str(c.value)) if c.value is not None else 0) for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(max(12, max_len + 2), 60)

        # Cabeçalho fixo e filtro
        ws.freeze_panes = "A2"
        last_row = ws.max_row
        last_col = ws.max_column
        last_col_letter = get_column_letter(last_col)
        ws.auto_filter.ref = f"A1:{last_col_letter}{last_row}"

        # Formatação BRL em Valor_NF
        col_idx_valor = None
        for cell in ws[1]:
            if str(cell.value).strip().lower() == "valor_nf":
                col_idx_valor = cell.column
                break
        if col_idx_valor:
            for row in range(2, ws.max_row + 1):
                ws.cell(row=row, column=col_idx_valor).number_format = u'R$ #,##0.00'

        # Linha de total + tabela listrada
        ws.append([None] * last_col)
        total_row = ws.max_row

        ref = f"A1:{last_col_letter}{total_row}"
        table = Table(displayName="ResumoNF", ref=ref, totalsRowShown=True)
        style = TableStyleInfo(
            name=CONFIG.table_style_name,
            showFirstColumn=False, showLastColumn=False,
            showRowStripes=True, showColumnStripes=False
        )
        table.tableStyleInfo = style

        columns = []
        valor_idx = None
        for idx, cell in enumerate(ws[1], start=1):
            name = str(cell.value) if cell.value else f"Column{idx}"
            col = TableColumn(id=idx, name=name)
            if idx == 1:
                col.totalsRowLabel = "TOTAL"
            if name.strip().lower() == "valor_nf":
                col.totalsRowFunction = "sum"
                valor_idx = idx
            columns.append(col)

        table.tableColumns = columns
        ws.add_table(table)

        if valor_idx:
            ws.cell(row=total_row, column=valor_idx).number_format = u'R$ #,##0.00'
