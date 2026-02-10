import tkinter as tk
from tkinter import filedialog, messagebox
import os
import threading  

COR_FUNDO = "#f0f0f0"
COR_TEXTO = "#000000"

def selecionar_gerencial():
    path = filedialog.askopenfilename(title="Selecionar Relatório Gerencial", filetypes=[("Excel files", "*.xlsx")])
    entry_gerencial.delete(0, tk.END)
    entry_gerencial.insert(0, path)

def selecionar_movimentacao():
    path = filedialog.askopenfilename(title="Selecionar Relatório de Movimentação", filetypes=[("Excel files", "*.xlsx")])
    entry_movimentacao.delete(0, tk.END)
    entry_movimentacao.insert(0, path)

def tarefa_processamento():
    path_g = entry_gerencial.get()
    path_m = entry_movimentacao.get()
    nome_empresa = entry_empresa.get().strip()

    if not path_g or not path_m or not nome_empresa:
        messagebox.showwarning("Atenção", "Por favor, preencha o nome da empresa e selecione os dois arquivos!")
        btn_processar.config(state=tk.NORMAL, text="GERAR RELATÓRIO FINAL")
        return

    try:
        import pandas as pd
        df_gerencial = pd.read_excel(path_g)
        df_movimentacao = pd.read_excel(path_m)

        df_movimentacao_limpo = df_movimentacao.copy()
        df_movimentacao_limpo['Código do Produto'] = df_movimentacao_limpo['Produto'].str.split(' - ').str[0].astype(str).str.strip()
        
        tabela_dinamica = df_movimentacao_limpo.pivot_table(
            index='Código do Produto', 
            columns='Movimento', 
            values='Quantidade', 
            aggfunc='sum'
        ).fillna(0).reset_index()

        df_comparacao = df_gerencial[['Código do Produto', 'Qtd. em Estoque']].copy()
        df_comparacao['Código do Produto'] = df_comparacao['Código do Produto'].astype(str).str.strip()
        df_comparacao = pd.merge(df_comparacao, tabela_dinamica, on='Código do Produto', how='left').fillna(0)

        for col in ['Entrada', 'Saída', 'Manual']:
            if col not in df_comparacao.columns:
                df_comparacao[col] = 0

        df_comparacao['Soma'] = df_comparacao['Entrada'] + df_comparacao['Saída'] + df_comparacao['Manual']
        df_comparacao['Diferença'] = df_comparacao['Qtd. em Estoque'] - df_comparacao['Soma']

        nome_arquivo = f"GerencialxMovimentações{nome_empresa}.xlsx"
        output_path = os.path.join(os.path.dirname(path_g), nome_arquivo)
        
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            df_gerencial.to_excel(writer, sheet_name='Gerencial', index=False)
            df_movimentacao.to_excel(writer, sheet_name='Movimentações', index=False)
            df_comparacao.to_excel(writer, sheet_name='GerencialxMovimentações', index=False)
        
        messagebox.showinfo("Sucesso", f"Análise concluída!\nArquivo gerado: {nome_arquivo}")

    except Exception as e:
        messagebox.showerror("Erro", f"Ocorreu um erro ao processar:\n{str(e)}")

    btn_processar.config(state=tk.NORMAL, text="GERAR RELATÓRIO FINAL")

def iniciar_processo():
    btn_processar.config(state=tk.DISABLED, text="PROCESSANDO")
    threading.Thread(target=tarefa_processamento, daemon=True).start()

root = tk.Tk()
root.title("Automação de Estoque")
root.geometry("550x350")
root.configure(bg=COR_FUNDO)

def criar_label(texto, negrito=False):
    fonte = ("Arial", 10, "bold") if negrito else ("Arial", 10)
    return tk.Label(root, text=texto, bg=COR_FUNDO, fg=COR_TEXTO, font=fonte)

criar_label("Nome da Empresa:", negrito=True).pack(pady=(20, 0))
entry_empresa = tk.Entry(root, width=40, relief="flat", highlightthickness=1)
entry_empresa.pack(pady=5)

criar_label("Relatório Gerencial:").pack(pady=(10, 0))
frame_g = tk.Frame(root, bg=COR_FUNDO)
frame_g.pack()
entry_gerencial = tk.Entry(frame_g, width=50, relief="flat", highlightthickness=1)
entry_gerencial.pack(side=tk.LEFT, padx=5)
tk.Button(frame_g, text="Procurar", command=selecionar_gerencial, relief="groove").pack(side=tk.LEFT)

criar_label("Relatório de Movimentação:").pack(pady=(10, 0))
frame_m = tk.Frame(root, bg=COR_FUNDO)
frame_m.pack()
entry_movimentacao = tk.Entry(frame_m, width=50, relief="flat", highlightthickness=1)
entry_movimentacao.pack(side=tk.LEFT, padx=5)
tk.Button(frame_m, text="Procurar", command=selecionar_movimentacao, relief="groove").pack(side=tk.LEFT)

btn_processar = tk.Button(
    root,
    text="GERAR RELATÓRIO FINAL",
    command=iniciar_processo,
    bg="#2284d4",
    fg="white",
    disabledforeground="white",
    font=("Arial", 11, "bold"),
    height=2,
    width=30,
    relief="flat"
)

btn_processar.pack(pady=30)

root.mainloop()
