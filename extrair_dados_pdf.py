import csv
from pathlib import Path

import pdfplumber


PASTA_PDFS = Path(__file__).parent
PASTA_SAIDA = PASTA_PDFS / "dados_extraidos"


def normalizar_celula(celula: str | None) -> str:
    """Converte células vazias em texto vazio e remove quebras de linha."""
    return " ".join((celula or "").split())


def extrair_linhas(caminho_pdf: Path) -> list[dict]:
    """Extrai as linhas das tabelas, mantendo a página e a tabela de origem."""
    registros = []

    with pdfplumber.open(caminho_pdf) as pdf:
        for numero_pagina, pagina in enumerate(pdf.pages, start=1):
            tabelas = pagina.extract_tables() or []
            for numero_tabela, tabela in enumerate(tabelas, start=1):
                for numero_linha, linha in enumerate(tabela, start=1):
                    celulas = [normalizar_celula(celula) for celula in linha]
                    if not any(celulas):
                        continue

                    registros.append(
                        {
                            "arquivo": caminho_pdf.name,
                            "pagina": numero_pagina,
                            "tabela": numero_tabela,
                            "linha": numero_linha,
                            "celulas": celulas,
                        }
                    )

    return registros


def salvar_csv(registros: list[dict], caminho_csv: Path) -> None:
    """Salva todas as tabelas do PDF em um CSV, com uma linha por linha da tabela."""
    quantidade_colunas = max(len(registro["celulas"]) for registro in registros)
    colunas = ["arquivo", "pagina", "tabela", "linha"] + [
        f"coluna_{numero}" for numero in range(1, quantidade_colunas + 1)
    ]

    with caminho_csv.open("w", newline="", encoding="utf-8-sig") as arquivo:
        escritor = csv.DictWriter(arquivo, fieldnames=colunas)
        escritor.writeheader()
        for registro in registros:
            linha_csv = {
                chave: registro[chave]
                for chave in ("arquivo", "pagina", "tabela", "linha")
            }
            linha_csv.update(
                {
                    f"coluna_{numero}": celula
                    for numero, celula in enumerate(registro["celulas"], start=1)
                }
            )
            escritor.writerow(linha_csv)


def main() -> None:
    arquivos_pdf = sorted(
        (caminho for caminho in PASTA_PDFS.iterdir()
         if caminho.is_file() and caminho.suffix.lower() == ".pdf"),
        key=lambda caminho: caminho.name.lower(),
    )

    if not arquivos_pdf:
        print(f"Nenhum PDF encontrado em: {PASTA_PDFS}")
        return

    PASTA_SAIDA.mkdir(exist_ok=True)
    for caminho_pdf in arquivos_pdf:
        registros = extrair_linhas(caminho_pdf)
        if not registros:
            print(f"Nenhuma tabela detectada em: {caminho_pdf.name}")
            continue

        caminho_csv = PASTA_SAIDA / f"{caminho_pdf.stem}.csv"
        salvar_csv(registros, caminho_csv)
        print(f"{caminho_pdf.name}: {len(registros)} linhas salvas em {caminho_csv}")


if __name__ == "__main__":
    main()
