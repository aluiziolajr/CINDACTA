import csv
import re
from collections import defaultdict
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox

import pdfplumber
from rapidfuzz import fuzz

MAX_ARQUIVOS = 5


def selecionar_pdfs(max_arquivos: int = MAX_ARQUIVOS) -> list[Path]:
    """Abre caixa(s) de diálogo para selecionar até max_arquivos PDFs."""
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)

    selecionados: list[Path] = []

    while len(selecionados) < max_arquivos:
        restantes = max_arquivos - len(selecionados)
        caminhos = filedialog.askopenfilenames(
            title=f"Selecione os PDFs (restam até {restantes} de {max_arquivos})",
            filetypes=[("Arquivos PDF", "*.pdf")],
        )

        if not caminhos:
            break

        for c in caminhos:
            caminho_obj = Path(c)
            if caminho_obj not in selecionados:
                if len(selecionados) >= max_arquivos:
                    messagebox.showwarning(
                        "Limite atingido",
                        f"O programa compara no máximo {max_arquivos} PDFs por vez. "
                        "Os arquivos excedentes foram ignorados.",
                    )
                    break
                selecionados.append(caminho_obj)

        if len(selecionados) >= max_arquivos:
            break

        continuar = messagebox.askyesno(
            "Adicionar mais PDFs?",
            f"Você selecionou {len(selecionados)} de {max_arquivos} arquivo(s).\n"
            "Deseja abrir outra janela para adicionar mais PDFs?",
        )
        if not continuar:
            break

    root.destroy()
    return selecionados


def normalizar_texto(texto: str) -> str:
    """Padroniza espaços e caixa alta para facilitar comparações."""
    return re.sub(r"\s+", " ", texto or "").strip().upper()


def extrair_registros_pdf(caminho_pdf: Path) -> list[dict]:
    """
    Extrai linhas de tabelas e linhas de texto com datas de um PDF.
    Retorna uma lista de dicionários com: arquivo, pagina, data, linha, tokens.
    """
    registros = []
    padrao_data = re.compile(r"\b(\d{2}/\d{2}(?:/\d{2,4})?)\b")

    with pdfplumber.open(caminho_pdf) as pdf:
        for num_pag, pagina in enumerate(pdf.pages, start=1):
            # 1) Tenta extrair linhas de tabelas
            tabelas = pagina.extract_tables() or []
            for tabela in tabelas:
                for linha in tabela:
                    if not linha:
                        continue
                    celulas = [normalizar_texto(cel) for cel in linha if cel and cel.strip()]
                    linha_unida = " | ".join(celulas)
                    if not linha_unida:
                        continue
                    datas = padrao_data.findall(linha_unida)
                    registros.append(
                        {
                            "arquivo": caminho_pdf.name,
                            "pagina": num_pag,
                            "datas": datas,
                            "conteudo": linha_unida,
                        }
                    )

            # 2) Fallback: extrai linhas de texto corrido caso não haja tabela estruturada
            if not tabelas:
                texto = pagina.extract_text() or ""
                for linha_raw in texto.splitlines():
                    linha_norm = normalizar_texto(linha_raw)
                    if not linha_norm:
                        continue
                    datas = padrao_data.findall(linha_norm)
                    registros.append(
                        {
                            "arquivo": caminho_pdf.name,
                            "pagina": num_pag,
                            "datas": datas,
                            "conteudo": linha_norm,
                        }
                    )

    return registros


def comparar_documentos(arquivos: list[Path], limiar_similaridade: int = 85) -> list[dict]:
    """
    Compara ocorrências entre os arquivos selecionados.
    Agrupa linhas por data (quando presente) e identifica correspondências ou ausências
    entre os diferentes PDFs.
    """
    dados_por_arquivo: dict[str, list[dict]] = {}
    for arq in arquivos:
        dados_por_arquivo[arq.name] = extrair_registros_pdf(arq)

    nomes_arquivos = [arq.name for arq in arquivos]
    achados = []

    # Indexa registros por data para cruzar escalas e relatórios de etapas
    por_data: dict[str, dict[str, list[str]]] = defaultdict(lambda: defaultdict(list))
    sem_data: list[dict] = []

    for nome_arq, regs in dados_por_arquivo.items():
        for r in regs:
            if r["datas"]:
                for d in r["datas"]:
                    por_data[d][nome_arq].append(r["conteudo"])
            else:
                sem_data.append(r)

    for data_ref in sorted(por_data.keys()):
        arquivos_presentes = [arq for arq in nomes_arquivos if por_data[data_ref].get(arq)]
        arquivos_ausentes = [arq for arq in nomes_arquivos if not por_data[data_ref].get(arq)]

        # Verifica similaridade de conteúdo entre linhas da mesma data em arquivos distintos
        linhas_todas = [
            (arq, linha)
            for arq in arquivos_presentes
            for linha in por_data[data_ref][arq]
        ]

        status = "PRESENTE_EM_TODOS" if len(arquivos_presentes) == len(nomes_arquivos) else "DIVERGENCIA_ENTRE_ARQUIVOS"

        achados.append(
            {
                "data": data_ref,
                "status": status,
                "arquivos_presentes": ", ".join(arquivos_presentes),
                "arquivos_ausentes": ", ".join(arquivos_ausentes) if arquivos_ausentes else "NENHUM",
                "total_linhas_data": len(linhas_todas),
                "amostra_conteudo": " || ".join(linha for _, linha in linhas_todas[:4]),
            }
        )

    return achados


def buscar_nome_nos_pdfs(arquivos: list[Path], termo_busca: str, corte: int = 80) -> list[dict]:
    """Busca aproximada de um nome, matrícula ou posto/nome de guerra entre os PDFs."""
    termo = normalizar_texto(termo_busca)
    resultados = []
    for arq in arquivos:
        for reg in extrair_registros_pdf(arq):
            score = fuzz.partial_ratio(termo, reg["conteudo"])
            if score >= corte:
                resultados.append(
                    {
                        "arquivo": reg["arquivo"],
                        "pagina": reg["pagina"],
                        "similaridade": score,
                        "conteudo": reg["conteudo"],
                    }
                )
    return sorted(resultados, key=lambda x: x["similaridade"], reverse=True)


def exportar_csv(achados: list[dict], caminho_saida: Path) -> None:
    """Salva o resultado da comparação em CSV."""
    if not achados:
        return
    campos = list(achados[0].keys())
    with caminho_saida.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=campos, delimiter=";")
        writer.writeheader()
        writer.writerows(achados)


def main() -> None:
    arquivos = selecionar_pdfs(MAX_ARQUIVOS)
    if len(arquivos) < 2:
        print("Selecione pelo menos 2 arquivos PDF para realizar a comparação.")
        return

    print(f"\nArquivos selecionados ({len(arquivos)}):")
    for idx, arq in enumerate(arquivos, start=1):
        print(f"  {idx}. {arq.name}")

    achados = comparar_documentos(arquivos)
    divergencias = [a for a in achados if a["status"] != "PRESENTE_EM_TODOS"]

    print(f"\nDatas analisadas: {len(achados)}")
    print(f"Datas com divergência entre arquivos: {len(divergencias)}\n")

    for item in divergencias[:15]:
        print(f"[{item['data']}] Presente em: {item['arquivos_presentes']} | Ausente em: {item['arquivos_ausentes']}")

    saida_csv = Path.cwd() / "resultado_comparacao_pdfs.csv"
    exportar_csv(achados, saida_csv)
    print(f"\nRelatório CSV salvo em: {saida_csv}")


if __name__ == "__main__":
    main()