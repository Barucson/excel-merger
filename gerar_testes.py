import random
from pathlib import Path
import pandas as pd

random.seed(42)

BASE = Path(__file__).parent
PASTAS = [
    BASE / "dados" / "vendas",
    BASE / "dados" / "rh",
    BASE / "dados" / "financeiro",
]
for p in PASTAS:
    p.mkdir(parents=True, exist_ok=True)

NOMES = ["Ana", "Bruno", "Carlos", "Diana", "Eduardo", "Fernanda", "Gabriel", "Helena"]
PRODUTOS = ["Notebook", "Mouse", "Teclado", "Monitor", "Headset", "Webcam"]
CIDADES = ["São Paulo", "Rio de Janeiro", "Belo Horizonte", "Curitiba", "Porto Alegre"]
DEPARTAMENTOS = ["TI", "Comercial", "Financeiro", "RH", "Marketing"]
MESES = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
         "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]

def df_vendas(n=10, mes="Janeiro", ano=2024):
    return pd.DataFrame({
        "Ano":         [ano] * n,
        "Mês":         [mes] * n,
        "Vendedor":    [random.choice(NOMES) for _ in range(n)],
        "Departamento":[random.choice(DEPARTAMENTOS) for _ in range(n)],
        "Produto":     [random.choice(PRODUTOS) for _ in range(n)],
        "Quantidade":  [random.randint(1, 50) for _ in range(n)],
        "Valor Unitário": [round(random.uniform(50, 3000), 2) for _ in range(n)],
        "Cidade":      [random.choice(CIDADES) for _ in range(n)],
    })

arquivos = [
    (PASTAS[0] / "vendas_jan.xlsx",    {"Janeiro":   df_vendas(10, "Janeiro",   2024)}),
    (PASTAS[0] / "vendas_fev.xlsx",    {"Fevereiro": df_vendas(10, "Fevereiro", 2024)}),
    (PASTAS[0] / "vendas_mar.xlsx",    {"Março":     df_vendas(10, "Março",     2024),
                                        "Metas":     df_vendas(5,  "Março",     2024)}),
    (PASTAS[0] / "vendas_q2.xlsx",     {"Abril":     df_vendas(8,  "Abril",     2024),
                                        "Maio":      df_vendas(8,  "Maio",      2024),
                                        "Junho":     df_vendas(8,  "Junho",     2024)}),
    (PASTAS[0] / "vendas_anual.xlsx",  {"Resumo":    df_vendas(20, "Anual",     2023)}),

    (PASTAS[1] / "vendas_jul.xlsx",    {"Julho":     df_vendas(10, "Julho",     2024)}),
    (PASTAS[1] / "vendas_ago.xlsx",    {"Agosto":    df_vendas(10, "Agosto",    2024)}),
    (PASTAS[1] / "vendas_set.xlsx",    {"Setembro":  df_vendas(10, "Setembro",  2024),
                                        "Revisão":   df_vendas(5,  "Setembro",  2024)}),
    (PASTAS[1] / "vendas_out.xlsx",    {"Outubro":   df_vendas(12, "Outubro",   2024)}),

    (PASTAS[2] / "vendas_nov.xlsx",    {"Novembro":  df_vendas(10, "Novembro",  2024)}),
    (PASTAS[2] / "vendas_dez.xlsx",    {"Dezembro":  df_vendas(10, "Dezembro",  2024)}),
    (PASTAS[2] / "vendas_q1_2023.xlsx",{"Janeiro":   df_vendas(8,  "Janeiro",   2023),
                                        "Fevereiro": df_vendas(8,  "Fevereiro", 2023),
                                        "Março":     df_vendas(8,  "Março",     2023)}),
    (PASTAS[2] / "vendas_q2_2023.xlsx",{"Abril":     df_vendas(8,  "Abril",     2023),
                                        "Maio":      df_vendas(8,  "Maio",      2023)}),
    (PASTAS[2] / "vendas_q3_2023.xlsx",{"Julho":     df_vendas(8,  "Julho",     2023),
                                        "Agosto":    df_vendas(8,  "Agosto",    2023)}),
    (PASTAS[2] / "vendas_q4_2023.xlsx",{"Outubro":   df_vendas(10, "Outubro",   2023),
                                        "Novembro":  df_vendas(10, "Novembro",  2023),
                                        "Dezembro":  df_vendas(10, "Dezembro",  2023)}),
]

for caminho, abas in arquivos:
    with pd.ExcelWriter(caminho, engine="openpyxl") as writer:
        for nome_aba, df in abas.items():
            df.to_excel(writer, sheet_name=nome_aba, index=False)
    print(f"  criado: {caminho.relative_to(BASE)}")

print(f"\n{len(arquivos)} arquivos criados em {BASE / 'dados'}")
