# Excel Merger

Ferramenta para unificar múltiplas planilhas Excel (.xlsx, .xls, .xlsm) em um único arquivo consolidado. Lê todas as abas de cada arquivo e empilha tudo verticalmente, adicionando colunas de rastreio (`_arquivo` e `_aba`).

Disponível em duas versões:
- **Python** (`juntar_planilhas.py`) — via terminal, suporta subpastas recursivamente
- **VBA** (`JuntarPlanilhas.bas`) — macro para rodar direto do Excel

---

## Como usar (Python)

**Pré-requisitos**
```bash
pip install pandas openpyxl
```

**Execução**

Aponte a pasta no `config.txt`:
```
PATH=.\dados
```

Depois rode:
```bash
python juntar_planilhas.py
```

Ou passe a pasta direto:
```bash
python juntar_planilhas.py "C:\minha\pasta\planilhas"
```

O arquivo `planilhas_unificadas.xlsx` é gerado na raiz da pasta varrida.

---

## Como usar (VBA)

1. Importe `JuntarPlanilhas.bas` no editor VBA do Excel (Alt+F11 → Arquivo → Importar)
2. Certifique-se de que `config.txt` está na mesma pasta do arquivo `.xlsm`
3. Execute a macro `JuntarPlanilhas`

---

## Gerar dados de teste

```bash
python gerar_testes.py
```

Cria 15 arquivos Excel com dados fictícios de vendas em `dados/vendas`, `dados/rh` e `dados/financeiro`.

---

## Estrutura

```
excel-merger/
├── juntar_planilhas.py   # Script principal Python
├── JuntarPlanilhas.bas   # Versão VBA
├── gerar_testes.py       # Gerador de dados de teste
└── config.txt            # Configuração da pasta de entrada
```
