# Importando as bibliotecas TKINTER para criar a interface gráfica e PANDAS para ler/manipular os dados da planilha.
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd


df = None


# Função para importar a planilha do Excel escolhida pelo usuário.
def importar_planilha():
    global df

    # Abre a janela de diálogo para selecionar um arquivo (.xlsx; .xls; .csv).
    caminho = filedialog.askopenfilename(
        title="Selecione uma planilha",
        filetypes=[
            ("Arquivos Excel", "*.xlsx *.xls"),
            ("Arquivos CSV", "*.csv")
            ]
    )

    # Caso o usuário feche a janela sem escolher nada, simplesmente sai da função.
    if not caminho:
        return

    try:
        # Verifica se o arquivo selecionado termina com ".csv". Se sim, usa read_csv para carregar e ler o arquivo ".csv".
        if caminho.endswith(".csv"):
            df = pd.read_csv(caminho, sep=";", encoding="utf-8")

        # Caso contrário, usa read_excel para carregar e ler o arquivo ".xlsx ou .xls"
        else:
            df = pd.read_excel(caminho)

        # Remove "nan" (Not a Number). Espaços vazios. E substituio "nan" por "-".
        df = df.fillna("-")

        # Mostra uma caixa de mensagem de sucesso para usuário quando a planilha for carregada.
        messagebox.showinfo("Sucesso", "Planilha carregada com sucesso!")

        # Exibe os dados dentro da interface (Treeview).
        exibir_planilha(df)

        # Imprime uma mensagem no terminal indicando que a planilha foi carregada.
        print("\nPrévia da planilha carregada:")
        print(df.head())

    # Mostra uma mensagem de erro caso algo dê errado na leitura.
    except Exception as e:
        messagebox.showerror("Erro", f"Ocorreu um erro ao carregar a planilha:\n{e}")


# Função para exibir a planilha na janela.
def exibir_planilha(df):

    # Limpa qualquer tabela anterior que esteja dentro da janela.
    for widget in frame_tabela.winfo_children():
        widget.destroy()

    # Cria uma tabela dentro da janela.
    tabela = ttk.Treeview(frame_tabela)

    # Faz a tabela criada preencher o espaço disponível e permitir expansão.
    tabela.pack(fill="both", expand=True)

    # Cria uma scrollbar vertical.
    scrollbar_y = ttk.Scrollbar(frame_tabela, orient="vertical", command=tabela.yview)
    scrollbar_y.pack(side="right", fill="y")

    # Cria uma scrollbar horizontal.
    scrollbar_x = ttk.Scrollbar(frame_tabela, orient="horizontal", command=tabela.xview)
    scrollbar_x.pack(side="bottom", fill="x")

    # Associa as scrollbars a tabela.
    tabela.configure(yscrollcommand=scrollbar_y.set, xscrollcommand=scrollbar_x.set)

    # Define as colunas da tabela com base nas colunas da planilha.
    tabela["columns"] = list(df.columns)
    tabela["show"] = "headings"

    # Para cada coluna do DataFrame, configura cabeçalho e largura.
    for coluna in df.columns:

        # Define o texto do cabeçalho.
        tabela.heading(coluna, text=coluna)

        # Calcula a largura da coluna e o tamanho do cabeçalho convertendo.
        tamanhos = df[coluna].astype(str).map(len)
        max_len = tamanhos.max()

        # Se o resultado for "nan", ou seja, coluna vazia, define para 0.
        if pd.isna(max_len):
            max_len = 0

        # Garante no mínimo o tamanho do próprio nome da coluna.
        largura = max(int(max_len), len(coluna)) * 10

        # Define a largura da coluna e o alinhamento dos valores.
        tabela.column(coluna, width=largura, anchor="center")

    # Insere cada linha da planilha como uma linha na tabela.
    for index, row in df.iterrows():
        tabela.insert("", "end", values=list(row))


# Função para calcular o valor total de vendas da planilha.
def calcular_total_vendas():
    global df

    # Verifica se existe uma planilha carregada antes de continuar, se não, apresentará um erro.
    if df is None or df.empty:
        messagebox.showwarning("Atenção", "Você precisa importar uma planilha primeiro.")
        return

    try:
        # Converte os valores da coluna "Quantidade" para números.
        df["Quantidade"] = pd.to_numeric(df["Quantidade"], errors="coerce")

        # Limpar e converter a coluna Preço. Remove o cifrão, caso tenha. Remove espaços em branco, caso tenha. Troca vírgula por ponto (Pandas só consegue ler ponto).
        df["Preço"] = (
            df["Preço"]
            .astype(str)                            # Torna tudo em string.
            .str.replace("R$", "", regex=False)     # Remove "R$"
            .str.replace(" ", "", regex=False)      # Remove espaços
            .str.replace(",", ".", regex=False)     # Substitui vírgula por ponto
        )

        # Converte para valor numérico.
        df["Preço"] = pd.to_numeric(df["Preço"], errors="coerce")

        # Calcular o valor total para cada linha e depois armazena em total a multiplicação de Quantidade * Preço.
        df["Total"] = df["Quantidade"] * df["Preço"]

        #  Soma o valor total.
        valor_total = df["Total"].sum()

        # Apaga qualquer texto anterior e exibir na caixa de resultados.
        caixa_resultados.delete("1.0", tk.END)
        caixa_resultados.insert(tk.END, f"Valor total de vendas: R$ {valor_total:,.2f}")

    # Caso ocorra qualquer erro, uma caixa de mensagem vai aparecer e mostrar o erro.
    except Exception as e:
        messagebox.showerror("Erro", f"Ocorreu um erro ao calcular o total:\n{e}")


# Função para calcular as vendas de cada mês e exibir o que teve mais vendas.
def mes_com_mais_vendas():
    global df

    # Verifica se existe uma planilha carregada antes de continuar, se não, apresentará um erro.
    if df is None or df.empty:
        messagebox.showwarning("Atenção", "Você precisa importar uma planilha primeiro.")
        return

    try:
        # Converte os valores da coluna "Quantidade" de texto para números.
        df["Quantidade"] = pd.to_numeric(df["Quantidade"], errors="coerce")

        # Agrupar os dados por mês somando a quantidade total vendida em cada mês.
        vendas_por_mes = df.groupby("Mês")["Quantidade"].sum()

        # Identifica o mês com a maior soma.
        mes_top = vendas_por_mes.idxmax()

        # Obtém o valor máximo (a soma mais alta)
        valor_top = vendas_por_mes.max()

        # Identifica o mês com a menor soma.
        mes_fraco = vendas_por_mes.idxmin()

        # Obtém o valor mínimo.
        valor_fraco = vendas_por_mes.min()

        # Apaga qualquer texto anterior e exibir na caixa de resultados.
        caixa_resultados.delete("1.0", tk.END)
        caixa_resultados.insert(
            tk.END, 
            f"Mês com mais vendas:\n{mes_top}({valor_top} unidades)\n\n"
            f"Mês com menos vendas:\n{mes_fraco}({valor_fraco} unidades)"
                                )

    # Caso ocorra qualquer erro, uma caixa de mensagem vai aparecer e mostrar o erro.
    except Exception as e:
        messagebox.showerror("Erro", f"Erro ao calcular o mês com mais vendas:\n{e}")


# Função para calcular as vendas de cada vendedor e exibir o que teve mais vendas.
def melhor_vendedor():
    global df

    # Verifica se existe uma planilha carregada antes de continuar, se não, apresentará um erro.
    if df is None or df.empty:
        messagebox.showwarning("Atenção", "Você precisa importar uma planilha primeiro.")
        return
    
    # Converte os valores da coluna "Quantidade" de texto para números.
    df["Quantidade"] = pd.to_numeric(df["Quantidade"], errors="coerce").fillna(0)

    # Agrupar os dados de cada vendedor somando a quantidade total vendas.
    soma_por_vendedor = df.groupby("Vendedor")["Quantidade"].sum()

    # Ordenar do maior para menor em ordem decrescente.
    ranking = soma_por_vendedor.sort_values(ascending=False)

    # Pega os três melhores/top3.
    top3 = ranking.head(3)

    # Constroi texto para exibir.
    texto = "Top 3 vendedores:\n\n"

    pos = 1
    for vendedor, total in top3.items():
            texto += f"{pos}. {vendedor}: {total} unid\n"
            pos += 1

    # Obtem o vendedor com maior soma de vendas. (Não exibido na interface).
    vendedor_top = soma_por_vendedor.idxmax()
    total_vendido = soma_por_vendedor.max()

    # Exibe o resultado na caixa de texto.
    caixa_resultados.delete("1.0", tk.END)
    caixa_resultados.insert(tk.END, texto)


# Função para calcular os produtos mais vendidos e exibir quais foram os produtos.
def produto_mais_vendido():
    global df

    # Verifica se existe uma planilha carregada antes de continuar, se não, apresentará um erro.
    if df is None or df.empty:
        messagebox.showwarning("Atenção", "Você precisa importar uma planilha primeiro.")
        return

    try:
        # Converte os valores da coluna "Quantidade" de texto para números.
        df["Quantidade"] = pd.to_numeric(df["Quantidade"], errors="coerce").fillna(0)

        # Agrupa por produto e soma as quantidades.
        soma_por_produto = df.groupby("Produto")["Quantidade"].sum()

        # Ordena as vendas do maior para o menor em ordem decrescente.
        ranking = soma_por_produto.sort_values(ascending=False)

        # Pega os três melhores/top3.
        rank3 = ranking.head(3)

        # Construir texto a ser exibido.
        texto = "Top 3 produtos:\n\n"
        
        pos = 1
        for produto, total in rank3.items():
            texto += f"{pos}. {produto}: {total} unid\n"
            pos += 1

        # Obtem o produto mais vendido. (Não exibido na interface).
        produto_top = soma_por_produto.idxmax()
        total_vendido = soma_por_produto.max()

        # Exibe o resultado na caixa de texto.
        caixa_resultados.delete("1.0", tk.END)
        caixa_resultados.insert(tk.END, texto)

    # Caso ocorra qualquer erro, uma caixa de mensagem vai aparecer e mostrar o erro.
    except Exception as e:
        messagebox.showerror("Erro", f"Ocorreu um erro ao calcular o produto mais vendido:\n{e}")



# INTERFACE GRÁFICA DO APLICATIVO

# Criando a janela principal da aplicação.
janela = tk.Tk()
janela.title("PROJETO: ANÁLISE DE PLANILHAS")
janela.geometry("700x600")

# Define o texto central da janela (Label).
title = tk.Label(janela, text="PROJETO: ANÁLISE DE PLANILHAS 1.0", font=("Arial", 18, "bold"))
title.pack(pady=10)

# Frame superior: agrupa o botão de importar para manter alinhado no topo e centralizado.
frame_topo = tk.Frame(janela)
frame_topo.pack(pady=10)

# Criando o botão para importar a planilha e chamando a função que faz ele funcionar.
botao = tk.Button(frame_topo, text="Importar Planilha do Excel", command=importar_planilha)
botao.pack()

# Frame principal: divide a janela (esquerda: botões / direita: tabela).
frame_principal = tk.Frame(janela)
frame_principal.pack(fill="both", expand=True, padx=20, pady=10)

# Frame para os botões: fica à esquerda e alinhado ao topo.
frame_botoes = tk.Frame(frame_principal)
frame_botoes.pack(side="left", anchor="n", padx=20)

# Criando os botões de opções de insights e adicionando eles dentro do frame esquerdo.
botao_total = tk.Button(frame_botoes, text="Valor Total de Vendas", width=24, command=calcular_total_vendas)
botao_total.pack(pady=5)

botao_mes = tk.Button(frame_botoes, text="Mês com mais e menos vendas", width=24, command=mes_com_mais_vendas)
botao_mes.pack(pady=5)

botao_vendedor = tk.Button(frame_botoes, text="Melhores Vendedores", width=24, command=melhor_vendedor)
botao_vendedor.pack(pady=5)

botao_produto_mais_vendido = tk.Button(frame_botoes, text="Produtos Mais Vendidos", width=24, command=produto_mais_vendido)
botao_produto_mais_vendido.pack(pady=5)

# Título acima da caixa de resultados
label_resultados = tk.Label(frame_botoes, text="Resultado:", font=("Arial", 10, "bold"))
label_resultados.pack(pady=(10,2))

# Caixa de texto para exibir resultados
caixa_resultados = tk.Text(frame_botoes, height=6, width=23)
caixa_resultados.pack(pady=10)

# Frame que contém a tabela com os dados da planilha carregada, ocupando o espaço restante da janela ao lado dos botões.
frame_tabela = tk.Frame(frame_principal)
frame_tabela.pack(side="left", fill="both", expand=True)

janela.mainloop()
