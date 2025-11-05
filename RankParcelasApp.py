import pandas as pd
import re
import tkinter as tk
from tkinter import filedialog, messagebox


# ---------- Funções ----------

def padronizar_cpf_cnpj(valor):
    valor = str(valor)
    valor = re.sub(r'\D', '', valor)
    if len(valor) <= 11:
        return valor.zfill(11)
    else:
        return valor.zfill(14)


def gerar_top_n(n):
    arquivo = filedialog.askopenfilename(
        filetypes=[("Arquivos Excel", "*.xlsx")]
    )

    if not arquivo:
        return

    if not arquivo.lower().endswith('.xlsx'):
        messagebox.showerror("Erro", "Por favor, selecione um arquivo .xlsx")
        return

    try:
        df = pd.read_excel(arquivo, engine="openpyxl")

        colunas_esperadas = ['Nome', 'CPF/CNPJ', 'Valor da Parcela']
        for col in colunas_esperadas:
            if col not in df.columns:
                messagebox.showerror("Erro", f"Coluna '{col}' não encontrada. A planilha está fora do modelo.")
                return

        df['Valor da Parcela'] = pd.to_numeric(df['Valor da Parcela'], errors='coerce')
        df['CPF/CNPJ'] = df['CPF/CNPJ'].apply(padronizar_cpf_cnpj)
        df = df.dropna(subset=['Nome', 'CPF/CNPJ', 'Valor da Parcela'])
        df = df[df['CPF/CNPJ'].str.strip() != '']

        agrupado = (
            df.groupby('CPF/CNPJ', as_index=False)
            .agg(
                Nome=('Nome', 'first'),
                Valor_Total=('Valor da Parcela', 'sum'),
                Qtde_Parcelas=('Valor da Parcela', 'count')
            )
        )

        top_n = agrupado.sort_values('Valor_Total', ascending=False).head(n)
        nome_saida = f"Top{n}_Por_CPF_CNPJ.xlsx"
        top_n.to_excel(nome_saida, index=False, engine="openpyxl")
        messagebox.showinfo("Sucesso", f"Arquivo '{nome_saida}' gerado com sucesso!")

    except Exception as e:
        messagebox.showerror("Erro", f"Ocorreu um erro ao processar a planilha:\n{e}")


def criar_planilha_modelo():
    instrucoes = pd.DataFrame({
        'Nome': ['Exemplo Nome (Digite o nome do cliente)'],
        'CPF/CNPJ': ['000.000.000-00 ou 00.000.000/0001-00 (Digite o CPF ou CNPJ)'],
        'Valor da Parcela': [0.0]
    })
    instrucoes.to_excel("Planilha_Modelo.xlsx", index=False, engine="openpyxl")
    messagebox.showinfo("Sucesso",
                        "Planilha modelo 'Planilha_Modelo.xlsx' criada com instruções.\nAbra no Excel e preencha os dados corretamente.")


# ---------- Interface Gráfica ----------

root = tk.Tk()
root.title("Gerador de Rank de Parcelas")

# Janela maior
root.geometry("300x270")
root.resizable(False, False)  # tamanho fixo para não distorcer layout
root.configure(bg="#f0f0f0")  # fundo leve

# Fonte e cores para botões
btn_config = {
    "width": 20,
    "height": 2,
    "bg": "#4CAF50",  # verde suave
    "fg": "white",
    "font": ("Helvetica", 11, "bold"),
    "relief": "raised",
    "bd": 3
}

btn_top20 = tk.Button(root, text="Gerar Rank Top 20", command=lambda: gerar_top_n(20), **btn_config)
btn_top20.pack(pady=15)

btn_top10 = tk.Button(root, text="Gerar Rank Top 10", command=lambda: gerar_top_n(10), **btn_config)
btn_top10.pack(pady=15)

btn_modelo = tk.Button(root, text="Criar Planilha Modelo", command=criar_planilha_modelo, **btn_config)
btn_modelo.pack(pady=15)

root.mainloop()
