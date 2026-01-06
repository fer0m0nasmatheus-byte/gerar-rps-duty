# libs/csv_to_xlsx.py
import pandas as pd
from pathlib import Path

def convert_csv_to_xlsx(
    input_path: str,
    skip_rows: int = 1,
    sep: str = ";",
    encoding: str = "latin1"
) -> str:
    """
    Converte um CSV em XLSX, pulando as primeiras `skip_rows` linhas.
    Retorna o caminho do arquivo gerado.
    """
    csv_file = Path(input_path)
    xlsx_file = csv_file.with_suffix(".xlsx")
    df = pd.read_csv(
        csv_file,
        skiprows=int(skip_rows),
        sep=sep,
        encoding=encoding,
        engine="python"
    )
    df.to_excel(xlsx_file, index=False, engine="openpyxl")
    return str(xlsx_file)

if __name__ == "__main__":
    # Exemplo de execução direta
    import sys
    if len(sys.argv) > 1:
        path = sys.argv[1]
        out = convert_csv_to_xlsx(path)
        print(f"Arquivo criado: {out}")
    else:
        print("Use: python csv_to_xlsx.py <caminho_para_csv>")
