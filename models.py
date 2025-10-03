
from __future__ import annotations

from dataclasses import dataclass
from decimal import Decimal
from typing import Optional

@dataclass(slots=True)
class RegistroNF:
    nota: str
    data: str
    cliente: str
    cidade: str
    uf: str
    xprod: str
    qcom: Decimal
    valor_nf: Decimal
    telefone: Optional[str] = None
