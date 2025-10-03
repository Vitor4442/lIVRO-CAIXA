
from __future__ import annotations

import logging
from livro_caixa2.gui import App

def configure_logging(level: int = logging.INFO) -> None:
    logging.basicConfig(
        level=level,
        format="%(asctime)s | %(levelname)s | %(name)s | %(message)s"
    )

def main() -> None:
    configure_logging()
    app = App()
    app.mainloop()

if __name__ == "__main__":
    main()
