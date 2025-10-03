
from __future__ import annotations

from dataclasses import dataclass

@dataclass(frozen=True)
class AppConfig:
    app_title: str = "NF XML → Excel (JVF)"
    window_size: str = "820x560"
    min_size: tuple[int, int] = (780, 520)
    default_sheet_name: str = "Resumo por NF"
    table_style_name: str = "TableStyleMedium9"

CONFIG = AppConfig()
