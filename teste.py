import os
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import pdfplumber
from datetime import datetime, timedelta

def selecionar_escala():
    caminho = filedialog.askopenfilename(
        title="Selecione a Escala de Serviço",
        filetypes=[("Arquivos PDF", "*.pdf")]
    )
    if caminho:
        entrada_escala.delete(0, tk.END)
        entrada_escala.insert(0, caminho)

def selecionar_etapas():
    caminho = filedialog.askopenfilename(
        title="Selecione o Relatório de Etapas de Alimentação",
        filetypes=[("Arquivos PDF", "*.pdf")]
    )
    if caminho:
        entrada_etapas.delete(0, tk.END)
        entrada_etapas.insert(0, caminho)

def executar_comparacao():
    caminho_escala = entrada_escala.get().strip()
    caminho_etapas = entrada_etapas.get().strip()

    if not os.path.exists(caminho_escala) or not os.path.exists(caminho_etapas):
        messagebox.showerror("Erro", "Verifique se os dois arquivos PDF foram selecionados corretamente.")
        return

    try:
        # --- AQUI ENTRA A SUA LÓGICA DE LEITURA COM PDFPLUMBER ---
        with pdfplumber.open(caminho_escala) as pdf_esc:
            paginas_esc = len(pdf_esc.pages)

        with pdfplumber.open(caminho_etapas) as pdf_etp:
            paginas_etp = len(pdf_etp.pages)

        resultado = (
            f"Arquivos carregados com sucesso!\n"
            f"- Escala de Serviço: {paginas_esc} página(s)\n"
            f"- Relatório de Etapas: {paginas_etp} página(s)\n\n"
            f"Pronto para aplicar as regras de comparação."
        )

        # Exibe o texto na área de resultados da janela
        area_resultado.config(state=tk.NORMAL)
        area_resultado.delete("1.0", tk.END)
        area_resultado.insert(tk.END, resultado)
        area_resultado.config(state=tk.DISABLED)

    except Exception as e:
        messagebox.showerror("Erro ao ler PDF", f"Ocorreu um erro:\n{str(e)}")

# --- CONFIGURAÇÃO DA JANELA PRINCIPAL ---
janela = tk.Tk()
janela.title("Comparador: Escala x Etapas de Alimentação")
janela.geometry("680x420")
janela.padx = 20

# Campo 1: Escala de Serviço
tk.Label(janela, text="Escala de Serviço (PDF):", font=("Arial", 10, "bold")).pack(anchor="w", padx=20, pady=(15, 2))
frame_escala = tk.Frame(janela)
frame_escala.pack(fill="x", padx=20)

entrada_escala = tk.Entry(frame_escala)
entrada_escala.pack(side="left", fill="x", expand=True, ipady=4)

turnos = int(input("Entre com o número de turnos desejados: "))
legenda = {}
inicio = {}
termino = {}
duracao = {}
for i in range(turnos):
    legenda[i] = input (f"Entre com a legenda para o Turno {i + 1}:")
    inicio[i] = datetime.strptime(input (f"Entre com a hora de início (HH:MM) para o Turno {i + 1}:"), "%H:%M")
    termino[i] = datetime.strptime(input (f"Entre com a hora de término (HH:MM) para o Turno {i + 1}:"), "%H:%M")
    if termino[i] <= inicio[i]:
        termino[i] += timedelta(days=1)
    duracao[i] = termino[i] - inicio[i]
    # Aqui você pode adicionar a lógica para processar cada turno, se necessário
for i in range(turnos):
    print(f"Turno {i + 1}: Legenda = {legenda[i]}, Início = {inicio[i]}, Término = {termino [i]}, Duração = {duracao[i]}")

btn_escala = tk.Button(frame_escala, text="Procurar...", command=selecionar_escala)
btn_escala.pack(side="right", padx=(8, 0))

# Campo 2: Relatório de Etapas
tk.Label(janela, text="Relatório de Etapas de Alimentação (PDF):", font=("Arial", 10, "bold")).pack(anchor="w", padx=20, pady=(15, 2))
frame_etapas = tk.Frame(janela)
frame_etapas.pack(fill="x", padx=20)

entrada_etapas = tk.Entry(frame_etapas)
entrada_etapas.pack(side="left", fill="x", expand=True, ipady=4)

btn_etapas = tk.Button(frame_etapas, text="Procurar...", command=selecionar_etapas)
btn_etapas.pack(side="right", padx=(8, 0))

# Botão Principal
btn_comparar = tk.Button(
    janela,
    text="Executar Comparação",
    command=executar_comparacao,
    bg="#2b6cb0",
    fg="white",
    font=("Arial", 11, "bold"),
    pady=8
)
btn_comparar.pack(fill="x", padx=20, pady=20)

# Área de Resultado
tk.Label(janela, text="Resultado da Comparação:", font=("Arial", 10, "bold")).pack(anchor="w", padx=20)
area_resultado = scrolledtext.ScrolledText(janela, height=10, state=tk.DISABLED, font=("Consolas", 10))
area_resultado.pack(fill="both", expand=True, padx=20, pady=(2, 20))

janela.mainloop()
