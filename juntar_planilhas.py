import sys
from pathlib import Path

try:
    import pandas as pd
except ImportError:
    print("Instale as dependências: pip install pandas openpyxl")
    sys.exit(1)


def encontrar_excels(pasta: Path) -> list[Path]:
    arquivos = []
    for ext in ("*.xlsx", "*.xls", "*.xlsm"):
        arquivos.extend(pasta.rglob(ext))
    # Ignora arquivos temporários do Excel (começam com ~$)
    return sorted(f for f in arquivos if not f.name.startswith("~$"))


def ler_todas_abas(arquivo: Path) -> pd.DataFrame:
    """Lê todas as abas de um arquivo e empilha verticalmente."""
    frames = []
    try:
        abas = pd.read_excel(arquivo, sheet_name=None, dtype=str)
        for nome_aba, df in abas.items():
            if df.empty:
                continue
            df.insert(0, "_arquivo", arquivo.name)
            df.insert(1, "_aba", nome_aba)
            frames.append(df)
    except Exception as e:
        print(f"  [AVISO] Não foi possível ler {arquivo.name}: {e}")
    return pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()


CONFIG_FILE = Path(__file__).parent / "config.txt"


def ler_config() -> Path:
    if CONFIG_FILE.exists():
        for linha in CONFIG_FILE.read_text(encoding="utf-8").splitlines():
            linha = linha.strip()
            if not linha or linha.startswith("#") or "=" not in linha:
                continue
            chave, valor = linha.split("=", 1)
            if chave.strip().upper() == "PATH":
                return Path(valor.strip())
    return Path.cwd()


def main():
    arquivo_saida = "planilhas_unificadas.xlsx"
    if len(sys.argv) > 1:
        pasta_raiz = Path(sys.argv[1])
    else:
        pasta_raiz = ler_config()
        print(f"(configuração lida de {CONFIG_FILE.name})")

    if not pasta_raiz.is_dir():
        print(f"Pasta não encontrada: {pasta_raiz}")
        sys.exit(1)

    print(f"Varrendo: {pasta_raiz}")
    arquivos = encontrar_excels(pasta_raiz)

    if not arquivos:
        print("Nenhum arquivo Excel encontrado.")
        sys.exit(0)

    print(f"Encontrados {len(arquivos)} arquivo(s). Lendo...\n")

    frames = []
    for arq in arquivos:
        print(f"  -> {arq.relative_to(pasta_raiz)}")
        df = ler_todas_abas(arq)
        if not df.empty:
            frames.append(df)

    if not frames:
        print("\nNenhum dado para combinar.")
        sys.exit(0)

    resultado = pd.concat(frames, ignore_index=True)

    caminho_saida = pasta_raiz / arquivo_saida
    resultado.to_excel(caminho_saida, index=False)

    print(f"\nConcluído! {len(resultado)} linhas salvas em:")
    print(f"  {caminho_saida}")


if __name__ == "__main__":
    main()
