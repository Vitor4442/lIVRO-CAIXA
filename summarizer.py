
from __future__ import annotations

import pandas as pd
from typing import List, Dict, Optional

def gerar_resumo_por_nf(registros: List[Dict]) -> Optional[pd.DataFrame]:
    """Gera um DataFrame de resumo por NF com lista de produtos e quantidades."""
    if not registros:
        return None

    df = pd.DataFrame(registros)

    # nomes únicos de produto por NF
    prod_unicos_por_nf = (
        df.groupby("Nota")["xProd"]
          .apply(lambda s: " + ".join(pd.unique([x for x in s if pd.notna(x) and str(x).strip() != ""])) )
          .reset_index(name="Produtos_unicos")
    )

    # produto + soma de quantidades
    qtds = df.groupby(["Nota", "xProd"], as_index=False)["qCom"].sum()

    def fmt_qtd(v):
        try:
            return int(v) if v == int(v) else float(v)
        except Exception:
            return v

    prod_qtd_por_nf = (
        qtds.groupby("Nota", as_index=False)["qCom"].sum()
        .rename(columns={"qCom":"Quantidade_total"})
    )

    base_nf = (
        df.sort_values(["Nota", "Data"])
          .drop_duplicates(subset=["Nota"])
          [["Nota", "Data", "Cliente", "Cidade", "UF", "Valor_NF", "Telefone"]]
    )

    visao = base_nf.merge(prod_unicos_por_nf, on="Nota", how="left")                    .merge(prod_qtd_por_nf, on="Nota", how="left")

    visao["Valor_NF"] = pd.to_numeric(visao["Valor_NF"], errors="coerce")
    cols = ["Data","Quantidade_total","Cliente","Nota","Produtos_unicos","Valor_NF","Cidade","UF","Telefone"]
    return visao[cols]
