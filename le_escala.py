import xlwt
try:
    import pdfplumber  # pyright: ignore[reportMissingImports]
except ImportError as exc:
    raise ImportError("A biblioteca 'pdfplumber' não está instalada. Execute: pip install pdfplumber") from exc
from datetime import datetime, timedelta

def salvar_xls(nome_arquivo, planilhas):
    workbook = xlwt.Workbook()
    estilo_cabecalho = xlwt.easyxf(
        "font: bold on; pattern: pattern solid, fore_colour gray25;"
    )

    for nome_aba, linhas in planilhas:
        sheet = workbook.add_sheet(nome_aba[:31])

        for numero_linha, linha in enumerate(linhas):
            for numero_coluna, valor in enumerate(linha):
                valor = "" if valor is None else valor
                estilo = estilo_cabecalho if numero_linha == 0 else xlwt.Style.default_style
                sheet.write(numero_linha, numero_coluna, valor, estilo)

    workbook.save(nome_arquivo)

def limpa_tabelas(tabela):
    """
    Esta função limpa as células que contenham o tipo None na tabela original.
    Deixando-a somente com os células que contenham dados diferentes de None.
    """

    for i in range(len(tabela)):
        linha_limpa = []
        for celula in tabela[i]:
            if celula is not None:
                linha_limpa.append(celula)
        tabela[i] = linha_limpa


def turnos(lista_turnos):
    # Vefifica a duração dos turnos praticados
    # 1. Por padrão, o SGPO gera a escala com a linha 7(índice 6) contendo
    # os turnos praticados. Como o primeiro elmento da linha (índice 0) se refere ao
    # dia da semana, não interessa para a criação da lista contendo a
    # legenda do turno, os horários de início e fim e a sua duração, portanto
    # esta função gera a lista de turnos já filtrada e sem caracteres desnecessários,
    # como quebras de linha e barras.
    resultado = [['D+1', datetime(1900, 1 , 1 , 0, 0), datetime(1900, 1, 1, 6, 35), '6', '45', 6.75*3600, False],]
    for celula in lista_turnos:
        if not celula or celula.isspace():
            continue

        texto_limpo = celula.replace("\n", " ").replace(" / ", " ")
        partes = texto_limpo.split()

        if len(partes) != 3:
            continue

        sigla, inicio_str, fim_str = partes

        inicio = datetime.strptime(inicio_str, "%H:%M")
        fim = datetime.strptime(fim_str, "%H:%M")

        if fim <= inicio:
            fim += timedelta(days=1)
            flag = True
        else:
            flag = False

        duracao = fim - inicio
        total_segundos = int(duracao.total_seconds())
        horas = total_segundos // 3600
        minutos = (total_segundos % 3600) // 60

        resultado.append([sigla, inicio, fim, horas, minutos, total_segundos, flag])

    return resultado

def operadores(tabela_operadores):
    """
    Retorna:
    [['A', 'FULANO', ['01', 'M'], ['05', 'M', 'N']], ...], onde A é a legenda do operador, FULANO é o nome do operador, e cada sublista representa um dia em que o operador trabalhou, contendo o dia e os turnos em que ele trabalhou naquele dia.
    1. A função percorre a tabela de operadores, procurando a seção "LEGENDA" e extraindo os pares [legenda, nome] dos operadores.
    2. Em seguida, percorre cada dia da escala (linhas 7 até antes de LEGENDA) e verifica se o operador trabalhou em algum turno naquele dia, adicionando os dias e turnos em que ele trabalhou à lista de dados do operador.
    3. Por fim, retorna a lista de operadores com suas respectivas legendas, nomes e dias/turnos trabalhados.
    """
    legenda_operadores = []
    resultado_operadores = []
    indice_legenda = len(tabela_operadores)

    # 1. Encontra onde começa a seção "LEGENDA"
    for i in range(6, len(tabela_operadores)):
        if tabela_operadores[i] and tabela_operadores[i][0] == "LEGENDA":
            indice_legenda = i
            break

    # 2. Extrai pares [legenda, nome] apenas das linhas abaixo de "LEGENDA"
    for j in range(indice_legenda + 1, len(tabela_operadores)):
        if "ESPAÇO RESERVADO" in str(tabela_operadores[j]):
            break
        for celula in tabela_operadores[j]:
            if celula is not None and str(celula).strip() != '':
                legenda_operadores.append(str(celula).strip().replace('\n', ' '))

    # 3. Monta os dados de cada operador
    for g in range(0, len(legenda_operadores) - 1, 2):
        legenda = legenda_operadores[g]
        nome_operador = legenda_operadores[g + 1]
        dados_operador = [legenda, nome_operador]

        # Percorre cada dia da escala (linhas 7 até antes de LEGENDA)
        for j in range(7, indice_legenda):
            dia = str(tabela_operadores[j][0]).strip().replace('\n', ' ')
            dia_trabalho = [dia]  # Inicia a sublista daquele dia

            # Verifica todas as colunas de turno daquele dia
            for k in range(1, len(tabela_operadores[j])):
                celula_escala = str(tabela_operadores[j][k] or "").replace("(", "").replace(")", "").split()
                if legenda in celula_escala: #str(celula_escala).strip() == legenda:
                    if k < len(tabela_operadores[6]):
                        cabecalho_turno = str(tabela_operadores[6][k]).strip()
                        if (cabecalho_turno.split()[0] if cabecalho_turno else "") != 'FOLGA':
                            sigla_turno = cabecalho_turno.split()[0] if cabecalho_turno else ""
                            dia_trabalho.append(sigla_turno)
                    else:
                        continue
                    

            # Só adiciona o dia ao operador se ele tiver trabalhado em pelo menos 1 turno
            if len(dia_trabalho) > 1:
                dados_operador.append(dia_trabalho)
                
                # Se trabalhou 2 ou mais turnos no mesmo dia (ex: ['05', 'M', 'N']),
                # acrescenta o dia seguinte (linha j + 1)
                if len(dia_trabalho) > 2:
                    if j+1 < indice_legenda:
                        dia_seguinte = str(tabela_operadores[j + 1][0]).strip().replace('\n', ' ')
                        dados_operador.append([dia_seguinte, 'D+1'])
                    else:
                        # Caso seja o último dia do mês na tabela (não há linha j + 1)
                        dados_operador.append(['1', 'D+1'])

        resultado_operadores.append(dados_operador)
        for h in range(len(resultado_operadores)):
            if len(resultado_operadores[h]) == 2:
                resultado_operadores[h] += [["Não trabalhou"]]

    return resultado_operadores

def etapas_alimentacao(lista_operadores, lista_turnos):
    """
    Esta função recebe a quantidade de turnos que cada operadoer trabalhou e, de acordo
    com a duração deste turno, retorna qual o tipo de etapa que ele tem que receber pelo
    seu dia trabalhado (1X - turnos <= 8h, 5X - turnos > 8h e <= 24h ou 10X - turnos > 24h).
    """
    etapas = []
    for i in range(len(lista_operadores)):
        etapas_operador = []
        etapa_1x = 0
        etapa_5x = 0
        etapa_10x = 0
        etapas_operador.append(lista_operadores[i][0])
        for j in range(2, len(lista_operadores[i])):
            for k in range(1, len(lista_operadores[i][j]), 2):
                turno = lista_operadores[i][j][k]
                for t in range(len(lista_turnos)):
                    if turno == lista_turnos[t][0]:
                        duracao_turno = lista_turnos[t][5]
                        if duracao_turno <= 8*3600:
                            etapa_1x += 1
                        elif duracao_turno > 8*3600 and duracao_turno < 24*3600:
                            etapa_5x += 1
                        else:
                            etapa_10x += 1
        etapas_operador.append(int(etapa_1x))
        etapas_operador.append(int(etapa_5x))
        etapas_operador.append(int(etapa_10x))
                    
        etapas.append(etapas_operador)
    return etapas

tabela_unica = []

config_tabela = {
    "vertical_strategy": "lines",
    "horizontal_strategy": "lines",
    "snap_tolerance": 8,          # Une linhas próximas que têm pequenas falhas
    "join_tolerance": 8,          # Conecta segmentos verticais/horizontais quebrados
    "intersection_tolerance": 8,  # Tolera cantos onde as linhas não se tocam perfeitamente
}

with pdfplumber.open("/run/media/aluizio/Dados/Programas/Python/Escala/Relatório da escala CHEQ.pdf") as pdf:
    # Lê a primeira página
    for pagina in pdf.pages:
        tabelas = pagina.extract_tables(table_settings=config_tabela)

        for tabela in tabelas:
            tabela_unica.extend(tabela)

    # for pagina in pdf.pages:
    #     tabelas = pagina.extract_tables() # Retorna [tabela_1, tabela_2, ...]
    
    #     for tabela in tabelas:
    #         tabela_unica.extend(tabela)

    # pagina_1 = pdf.pages[0]
    # tabelas = pagina_1.extract_tables()

    tabela_unica[6].insert(1, ' ')

    # for i in range(6,38):
    #     del tabela_unica[i][-2:]
    
with open("saida.txt", "w", encoding="utf-8") as arquivo:
        limpa_tabelas(tabela_unica)
        
        for linha in tabela_unica:
            print(linha, file=arquivo)
        
        """
        Imprime o cabeçalho do documento de saída, exemplo:
        ESCALA CUMPRIDA DE NOVEMBRO DE 2026
        ESCALANTE: RAFAEL ANTÔNIO DE MELO Cap Esp CTA
        CHEFE DO ORGÃO: ALUÍZIO LEITE ARAGÃO JÚNIOR Cap Esp CTA
        CHEFE DA DIVISÃO DE OPERAÇÕES: BRUNO OLIMPIO DE MORAIS STRAFACCI Ten Cel Av
        HT/FUNÇÃO: CHEQ / Operador (OPE)
        """
        print (str(tabela_unica[0][1])[:15] + " DE " + str(tabela_unica[1][1]).replace(" / ", " DE "), file=arquivo)
        print (str(tabela_unica[0][2]) + ": " + str(tabela_unica[1][2]), file=arquivo)
        print (str(tabela_unica[2][3]) + ": " + str(tabela_unica[3][3]), file=arquivo)
        print (str(tabela_unica[4][5]) + ": " + str(tabela_unica[5][5]), file=arquivo)
        print (str(tabela_unica[4][1]) + ": " + str(tabela_unica[5][1]).replace("\n", " ") + "\n", file=arquivo)
        
        print ("COMPARAÇÃO ENTRE ESCALA DE SERVIÇO E RELATÓRIO DE ETAPAS - SGPO\n", file=arquivo)

        dados_turnos = turnos(tabela_unica[6])
        dados_operadores = operadores(tabela_unica)
        dados_etapas = etapas_alimentacao(dados_operadores, dados_turnos)

        print(dados_etapas)

        # Imprime os turnos e durações no seguinte formato: "SIGLA - INÍCIO - FIM - DURAÇÃO"
        print("SIGLA\tINÍCIO\tFIM\t\tDURAÇÃO", file=arquivo)
        for turno in dados_turnos:
            sigla, inicio, fim, horas, minutos, total_segundos, flag = turno
            print(f"{sigla}\t\t{inicio.strftime('%H:%M')}\t{fim.strftime('%H:%M')}\t{horas} h {minutos} min", file=arquivo)
        
        print("\n", file=arquivo)
        saida = [['LEGENDA', 'OPERADORES', 'DIAS E TURNOS TRABALHADOS', '1X', '5X', '10X', 'TOTAL ETAPAS']]
        for x in range(len(dados_operadores)):
            dias_trabalhados = ""
            # tipo_etapa = ""
            # if len(dados_etapas[x]) > 1:
            #     tipo_etapa = dados_etapas[x][1]
            # else:
            #     tipo_etapa = "Não trabalhou no mês."
            total_etapas = dados_etapas[x][1]+dados_etapas[x][2]*5+dados_etapas[x][3]*10 #sum(item for item in dados_etapas[x] if isinstance(item, int))
            for y in range(2, len(dados_operadores[x])):
                dias_trabalhados += f"{dados_operadores[x][y][0]}"
                for w in range(1, len(dados_operadores[x][y])):
                    dias_trabalhados += f"({dados_operadores[x][y][w]}) "
            saida.append([dados_operadores[x][0], dados_operadores[x][1], dias_trabalhados, dados_etapas[x][1], dados_etapas[x][2], dados_etapas[x][3], total_etapas])
        # 1. Descobre a largura máxima de cada coluna (+3 espaços de folga)
        larguras = [max(len(str(item)) for item in coluna) + 3 for coluna in zip(*saida)]

        # 2. Imprime linha por linha alinhada à esquerda (<)
        for i, linha in enumerate(saida):
            linha_formatada = "".join(f"{str(item):<{larguras[col]}}" for col, item in enumerate(linha))
            print(linha_formatada, file=arquivo)
            
            # Adiciona uma linha divisória logo abaixo do cabeçalho
            if i == 0:
                print("-" * sum(larguras), file=arquivo)

saida_CHEQ = [linha[:] for linha in saida]
        #print(f"{dados_operadores[x][0]}\t\t{dados_operadores[x][1]}\t\t\t{dias_trabalhados}\t\t{tipo_etapa}", file=arquivo)

tabela_unica_RRJ = []

config_tabela = {
    "vertical_strategy": "lines",
    "horizontal_strategy": "lines",
    "snap_tolerance": 8,          # Une linhas próximas que têm pequenas falhas
    "join_tolerance": 8,          # Conecta segmentos verticais/horizontais quebrados
    "intersection_tolerance": 8,  # Tolera cantos onde as linhas não se tocam perfeitamente
}

with pdfplumber.open("/run/media/aluizio/Dados/Programas/Python/Escala/Relatório Escala RRJ OPR.pdf") as pdf:
    for pagina in pdf.pages:
        tabelas = pagina.extract_tables(table_settings=config_tabela)

        for tabela in tabelas:
            tabela_unica_RRJ.extend(tabela)

"""
with pdfplumber.open("/run/media/aluizio/Dados/Programas/Python/Escala/Relatório Escala RRJ OPR.pdf") as pdf:
    # Lê a primeira página
    for pagina in pdf.pages:
        tabelas = pagina.extract_tables() # Retorna [tabela_1, tabela_2, ...]
    
        for tabela in tabelas:
            tabela_unica_RRJ.extend(tabela)
"""
    # pagina_1 = pdf.pages[0]
    # tabelas = pagina_1.extract_tables()

tabela_unica_RRJ[6].insert(1, ' ')

    #for i in range(6,38):
     #   del tabela_unica_RRJ[i][-2:]

with open("saida.txt", "a", encoding="utf-8") as arquivo:
        limpa_tabelas(tabela_unica_RRJ)

        """
        for linha in tabela_unica_RRJ:
            print(linha, file=arquivo)
        

        
        Imprime o cabeçalho do documento de saída, exemplo:
        ESCALA CUMPRIDA DE NOVEMBRO DE 2026
        ESCALANTE: RAFAEL ANTÔNIO DE MELO Cap Esp CTA
        CHEFE DO ORGÃO: ALUÍZIO LEITE ARAGÃO JÚNIOR Cap Esp CTA
        CHEFE DA DIVISÃO DE OPERAÇÕES: BRUNO OLIMPIO DE MORAIS STRAFACCI Ten Cel Av
        HT/FUNÇÃO: CHEQ / Operador (OPE)
        """
        print (str(tabela_unica_RRJ[0][1])[:15] + " DE " + str(tabela_unica_RRJ[1][1]).replace(" / ", " DE "), file=arquivo)
        print (str(tabela_unica_RRJ[0][2]) + ": " + str(tabela_unica_RRJ[1][2]), file=arquivo)
        print (str(tabela_unica_RRJ[2][3]) + ": " + str(tabela_unica_RRJ[3][3]), file=arquivo)
        print (str(tabela_unica_RRJ[4][5]) + ": " + str(tabela_unica_RRJ[5][5]), file=arquivo)
        print (str(tabela_unica_RRJ[4][1]) + ": " + str(tabela_unica_RRJ[5][1]).replace("\n", " ") + "\n", file=arquivo)
        
        print ("COMPARAÇÃO ENTRE ESCALA DE SERVIÇO E RELATÓRIO DE ETAPAS - SGPO\n", file=arquivo)

        dados_turnos_RRJ = turnos(tabela_unica_RRJ[6])
        dados_operadores_RRJ = operadores(tabela_unica_RRJ)
        dados_etapas_RRJ = etapas_alimentacao(dados_operadores_RRJ, dados_turnos_RRJ)

        # Imprime os turnos e durações no seguinte formato: "SIGLA - INÍCIO - FIM - DURAÇÃO"
        print("SIGLA\tINÍCIO\tFIM\t\tDURAÇÃO", file=arquivo)
        for turno in dados_turnos_RRJ:
            sigla, inicio, fim, horas, minutos, total_segundos, flag = turno
            print(f"{sigla}\t\t{inicio.strftime('%H:%M')}\t{fim.strftime('%H:%M')}\t{horas} h {minutos} min", file=arquivo)
        
        print("\n", file=arquivo)
        saida = [['LEGENDA', 'OPERADORES', 'DIAS E TURNOS TRABALHADOS', '1X', '5X', '10X', 'TOTAL ETAPAS']]
        for x in range(len(dados_operadores_RRJ)):
            dias_trabalhados = ""
            # tipo_etapa = ""
            # if len(dados_etapas_RRJ[x]) > 1:
            #     tipo_etapa = dados_etapas_RRJ[x][1]
            # else:
            #     tipo_etapa = "Não trabalhou no mês."
            total_etapas_RRJ = dados_etapas_RRJ[x][1]+dados_etapas_RRJ[x][2]*5+dados_etapas_RRJ[x][3]*10 #sum(item for item in dados_etapas_RRJ[x] if isinstance(item, int))
            for y in range(2, len(dados_operadores_RRJ[x])):
                dias_trabalhados += f"{dados_operadores_RRJ[x][y][0]}"
                for w in range(1, len(dados_operadores_RRJ[x][y])):
                    dias_trabalhados += f"({dados_operadores_RRJ[x][y][w]}) "
            saida.append([dados_operadores_RRJ[x][0], dados_operadores_RRJ[x][1], dias_trabalhados, dados_etapas_RRJ[x][1], dados_etapas_RRJ[x][2], dados_etapas_RRJ[x][3], total_etapas_RRJ])
        # 1. Descobre a largura máxima de cada coluna (+3 espaços de folga)
        larguras = [max(len(str(item)) for item in coluna) + 3 for coluna in zip(*saida)]

        # 2. Imprime linha por linha alinhada à esquerda (<)
        for i, linha in enumerate(saida):
            linha_formatada = "".join(f"{str(item):<{larguras[col]}}" for col, item in enumerate(linha))
            print(linha_formatada, file=arquivo)
            
            # Adiciona uma linha divisória logo abaixo do cabeçalho
            if i == 0:
                print("-" * sum(larguras), file=arquivo)
        #print(f"{dados_operadores[x][0]}\t\t{dados_operadores[x][1]}\t\t\t{dias_trabalhados}\t\t{tipo_etapa}", file=arquivo)

saida_RRJ = [linha[:] for linha in saida]

salvar_xls(
    "relatorio_etapas.xls",
    [
        ("CHEQ", saida_CHEQ),
        ("RRJ", saida_RRJ),
    ],
)




# todas_tabelas = []
# with pdfplumber.open("/run/media/aluizio/Dados/Programas/Python/Escala/Relatório Escala RRJ OPR.pdf") as pdf:
#     # Lê a primeira página
#     for pagina in pdf.pages:
#         tabelas_RRJ = pagina.extract_tables()

#         for tabela in tabelas_RRJ:
#             todas_tabelas.append(tabela)

#     # for i in range(6,38):
#     #     del tabelas_RRJ[0][i][-2:]
#     for i in range(len(todas_tabelas)):
#         limpa_tabelas(todas_tabelas[i])

    
#     with open("saida.txt", "a", encoding="utf-8") as arquivo:
#         # Exemplo: percorrendo todas as tabelas encontradas no documento inteiro
#         for tabela in todas_tabelas:
#             for linha in tabela:
#                 print(linha, file=arquivo)

#         resultado = [
#             (i, j, celula)
#             for i, linha in enumerate(todas_tabelas)
#             for j, celula in enumerate(linha)
#             if celula is not None
#         ]