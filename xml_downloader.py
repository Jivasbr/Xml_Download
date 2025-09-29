import os
import pandas as pd
import requests
from tkinter import Tk, filedialog, messagebox, Label, Button, Text, Scrollbar, Frame
from tkinter.filedialog import askdirectory
from concurrent.futures import ThreadPoolExecutor
import time
from threading import Thread

# Variáveis globais para armazenar os caminhos selecionados
caminho_planilha = None
caminho_pasta_destino = None

# Função para validar se a planilha tem as colunas necessárias
def validar_planilha(planilha):
    colunas_necessarias = ["Number", "Series", "XmlUrl", "DateEmitted"]
    validacao = {}
    
    for coluna in colunas_necessarias:
        if coluna not in planilha.columns:
            validacao[coluna] = "Não Localizada"
        else:
            validacao[coluna] = "Localizada"
    
    return validacao

# Função para fazer o download do arquivo XML
def download_arquivo(link, nome_arquivo, log):
    try:
        if os.path.exists(nome_arquivo):
            log.insert("end", f'O arquivo {nome_arquivo} já existe. Pulando download.\n')
            return
        
        response = requests.get(link, timeout=30)
        response.raise_for_status()
        
        with open(nome_arquivo, 'wb') as arquivo:
            arquivo.write(response.content)
        log.insert("end", f'Arquivo {nome_arquivo} baixado com sucesso.\n')
    except requests.exceptions.RequestException as e:
        log.insert("end", f'Falha ao baixar o arquivo {nome_arquivo}: {str(e)}\n')
    log.yview_moveto(1)  # Move a rolagem para baixo

# Função para processar a planilha e fazer os downloads
def processar_planilha(caminho_planilha, diretorio_destino, log):
    planilha = pd.read_excel(caminho_planilha)

    # Valida se a planilha tem as colunas corretas
    validacao = validar_planilha(planilha)
    for coluna, status in validacao.items():
        if status == "Localizada":
            status_color = "green"
        else:
            status_color = "red"
        label = Label(root, text=f"{coluna}: {status}", fg=status_color)
        label.pack()
    
    if len(validacao) < 4:
        messagebox.showerror("Erro", "Planilha inválida! Certifique-se de que ela tenha as colunas: Number, Series, XmlUrl e DateEmitted.")
        return

    num_threads = 10
    tarefas_download = []
    total_linhas = len(planilha)
    start_time = time.time()

    # Iterar sobre as linhas da planilha
    for indice, linha in planilha.iterrows():
        # Ignorar linhas sem URL
        if pd.isna(linha['XmlUrl']):
            log.insert("end", f"Linha {indice} ignorada por não conter URL.\n")
            continue

        numero_nota = linha['Number']
        serie = linha['Series']
        data_emissao = pd.to_datetime(linha['DateEmitted'])

        # Estrutura de pastas: ano/mês
        pasta_ano = os.path.join(diretorio_destino, str(data_emissao.year))
        pasta_mes = os.path.join(pasta_ano, str(data_emissao.month).zfill(2))  # Mês com dois dígitos
        os.makedirs(pasta_mes, exist_ok=True)

        # Nome do arquivo a ser salvo
        if serie == 1:
            nome_arquivo = os.path.join(pasta_mes, f"{numero_nota}.xml")
        else:
            nome_arquivo = os.path.join(pasta_mes, f"{serie}_{numero_nota}.xml")

        # Adiciona tarefa de download à lista
        tarefas_download.append((linha['XmlUrl'], nome_arquivo))

    def executar_downloads():
        with ThreadPoolExecutor(max_workers=num_threads) as executor:
            for tarefa in tarefas_download:
                executor.submit(download_arquivo, tarefa[0], tarefa[1], log)

        # Estimativa de tempo
        elapsed_time = time.time() - start_time
        estimated_time = elapsed_time * total_linhas / len(tarefas_download)
        log.insert("end", f"\nTempo estimado para conclusão: {estimated_time / 60:.2f} minutos\n")
        messagebox.showinfo("Concluído", "O download dos arquivos XML foi concluído.")

    # Executa o processamento em um thread separado para não travar a interface
    Thread(target=executar_downloads, daemon=True).start()

# Função para escolher a planilha
def escolher_planilha():
    global caminho_planilha
    caminho_planilha = filedialog.askopenfilename(title="Selecione a planilha", filetypes=[("Arquivos Excel", "*.xlsx")])
    if caminho_planilha:
        label_planilha.config(text=os.path.basename(caminho_planilha))

# Função para escolher a pasta de destino
def escolher_pasta_destino():
    global caminho_pasta_destino
    caminho_pasta_destino = askdirectory(title="Selecione a pasta de destino")
    if caminho_pasta_destino:
        label_pasta.config(text=os.path.basename(caminho_pasta_destino))

# Função que inicia o processamento
def iniciar_processo():
    if caminho_planilha and caminho_pasta_destino:
        processar_planilha(caminho_planilha, caminho_pasta_destino, log)
    else:
        messagebox.showerror("Erro", "Você deve selecionar uma planilha e uma pasta de destino.")

# Interface Gráfica
root = Tk()
root.title("Download de XML em Lote")

frame_top = Frame(root)
frame_top.pack(pady=10)

label_titulo = Label(frame_top, text="Selecione a planilha e a pasta de destino", font=("Arial", 12))
label_titulo.pack(pady=10)

# Botão para escolher a planilha
botao_escolher_planilha = Button(frame_top, text="Escolher Planilha", command=escolher_planilha)
botao_escolher_planilha.pack(pady=5)

label_planilha = Label(frame_top, text="Nenhuma planilha selecionada", fg="blue")
label_planilha.pack()

# Botão para escolher a pasta de destino
botao_escolher_pasta = Button(frame_top, text="Escolher Pasta de Destino", command=escolher_pasta_destino)
botao_escolher_pasta.pack(pady=5)

label_pasta = Label(frame_top, text="Nenhuma pasta selecionada", fg="blue")
label_pasta.pack()

# Área de log
frame_log = Frame(root)
frame_log.pack(pady=10)

log = Text(frame_log, height=15, width=80, wrap="word")
scrollbar = Scrollbar(frame_log, orient="vertical", command=log.yview)
log.config(yscrollcommand=scrollbar.set)
log.pack(side="left", fill="both", expand=True)
scrollbar.pack(side="right", fill="y")

# Botão para iniciar o processo
botao_iniciar = Button(root, text="Iniciar", command=iniciar_processo, bg="green", fg="white")
botao_iniciar.pack(pady=20)

root.mainloop()
