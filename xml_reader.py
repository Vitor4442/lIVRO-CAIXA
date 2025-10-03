
from __future__ import annotations

from decimal import Decimal, InvalidOperation
from typing import Iterable, List
from dataclasses import asdict
import logging

import xmltodict

from livro_caixa2.models import RegistroNF

log = logging.getLogger(__name__)

def _ensure_list(x):
    return x if isinstance(x, list) else [x]

def parse_xml_files(file_paths: Iterable[str]) -> list[dict]:
    """Parse a list of NF-e XML files into a list of dicts (rows).
    Keeps dicts to make pandas ingestion straightforward.
    """
    registros: List[dict] = []
    for path in file_paths:
        try:
            with open(path, "rb") as f:
                data = xmltodict.parse(f.read())

            nfe  = data["nfeProc"]["NFe"]["infNFe"]
            ide  = nfe["ide"]
            dest = nfe["dest"]
            ender = dest.get("enderDest", dest)

            # Handle both dhEmi (ISO) and dEmi (YYYY-MM-DD) if present
            dt_raw = ide.get("dhEmi") or ide.get("dEmi")
            data_fmt = _format_date(dt_raw)

            nota   = f"S0{ide['serie']} NF{ide['nNF']}"
            cliente = dest.get("xNome", "") or ""
            cidade  = ender.get("xMun", "") or ""
            uf      = ender.get("UF", "") or ""
            vNF     = nfe["total"]["ICMSTot"]["vNF"]
            tel     = ender.get("fone")

            itens = _ensure_list(nfe["det"])
            for det in itens:
                prod = det["prod"]
                xProd = str(prod.get("xProd", "")).strip()
                qCom  = prod.get("qCom", "0")
                try:
                    qComD = Decimal(str(qCom))
                except InvalidOperation:
                    qComD = Decimal("0")

                try:
                    vnf_dec = Decimal(str(vNF))
                except InvalidOperation:
                    vnf_dec = Decimal("0")

                reg = RegistroNF(
                    nota=nota, data=data_fmt, cliente=cliente, cidade=cidade, uf=uf,
                    xprod=xProd, qcom=qComD, valor_nf=vnf_dec, telefone=tel
                )
                registros.append({
                    "Nota": reg.nota,
                    "Data": reg.data,
                    "Cliente": reg.cliente,
                    "Cidade": reg.cidade,
                    "UF": reg.uf,
                    "xProd": reg.xprod,
                    "qCom": reg.qcom,
                    "Valor_NF": reg.valor_nf,
                    "Telefone": reg.telefone,
                })

        except Exception as e:
            log.exception("Erro no arquivo %s: %s", path, e)
    return registros

def _format_date(dt_str: str | None) -> str:
    """Return dd/mm/YYYY for known NF-e date fields; fallback to raw."""
    if not dt_str:
        return ""
    # Try ISO with timezone: 2024-01-31T12:34:56-03:00
    try:
        from datetime import datetime
        d = datetime.fromisoformat(dt_str)
        return d.strftime("%d/%m/%Y")
    except Exception:
        pass
    # Try YYYY-MM-DD
    try:
        from datetime import datetime
        d = datetime.strptime(dt_str[:10], "%Y-%m-%d")
        return d.strftime("%d/%m/%Y")
    except Exception:
        return dt_str
