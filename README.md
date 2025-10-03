
# NF XML → Excel (JVF) — Estrutura modular

Esta versão organiza seu código em módulos para facilitar manutenção:

```
nf_xml_resumo/
├─ nf_xml_resumo/
│  ├─ __init__.py
│  ├─ config.py        # constantes e configurações do app
│  ├─ models.py        # dataclasses e tipos
│  ├─ xml_reader.py    # leitura/parse de XML (camada de dados)
│  ├─ summarizer.py    # transformação/agrupamentos (camada de negócio)
│  ├─ excel_writer.py  # saída/estilos Excel (camada de saída)
│  └─ gui.py           # interface Tkinter (camada de apresentação)
└─ main.py             # ponto de entrada
```

## Como executar
```bash
python -m nf_xml_resumo.main
```

## Manutenção (onde mexer?)
- **Mudar campos ou lógica de parse dos XMLs** → `xml_reader.py`
- **Mudar regras de agrupamento/colunas do resumo** → `summarizer.py`
- **Ajustar estilos, nome da aba, totais do Excel** → `excel_writer.py`
- **Trocar textos de UI, botões, progresso, janela** → `gui.py`
- **Constantes (título, estilo da tabela)** → `config.py`

## Dependências
- `xmltodict`, `pandas`, `openpyxl` (Tkinter é padrão do Python)
