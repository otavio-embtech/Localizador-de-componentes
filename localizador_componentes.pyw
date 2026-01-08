import os
import pandas as pd
import tkinter as tk
from tkinter import ttk, messagebox
import re
import json
import difflib

CAMINHO_RAIZ = "\\\\embserver02\\Engenharia\\Projetos\\"
ARQ_MEMORIA = "ultima_consulta.json"

def limpar_texto(texto):
    if not isinstance(texto, str):
        return ""
    texto = re.sub(r'[^A-Z0-9]', '', texto.upper())
    return texto

def similaridade(a, b):
    return difflib.SequenceMatcher(None, limpar_texto(a), limpar_texto(b)).ratio()

def localizar_componente(cliente, projeto, designator, raiz=CAMINHO_RAIZ):
    try:
        caminho_cliente = os.path.join(raiz, cliente.upper())
        if not os.path.exists(caminho_cliente):
            raise FileNotFoundError(f"Cliente '{cliente}' não encontrado em {raiz}")

        pasta_projeto = None
        for pasta in os.listdir(caminho_cliente):
            if projeto.upper() in pasta.upper():
                pasta_projeto = os.path.join(caminho_cliente, pasta)
                break
        if not pasta_projeto:
            raise FileNotFoundError(f"Projeto '{projeto}' não encontrado para o cliente {cliente}")

        pasta_hardware = os.path.join(pasta_projeto, "HARDWARE")
        if not os.path.exists(pasta_hardware):
            raise FileNotFoundError("Pasta HARDWARE não encontrada.")

        arquivo_apostila = next(
            (os.path.join(pasta_hardware, f) for f in os.listdir(pasta_hardware)
             if "APOSTILA" in f.upper() and f.endswith((".xlsx", ".xls"))),
            None
        )
        arquivo_composicao = next(
            (os.path.join(pasta_hardware, f) for f in os.listdir(pasta_hardware)
             if "COMPOSICAO" in f.upper() and f.endswith(".xlsx")),
            None
        )

        if not arquivo_apostila:
            raise FileNotFoundError("Arquivo APOSTILA não encontrado.")

        # --- Detecta cabeçalho ---
        linhas_iniciais = pd.read_excel(arquivo_apostila, header=None, nrows=15)
        linha_cabecalho = None
        for i, linha in linhas_iniciais.iterrows():
            if linha.astype(str).str.contains("DESIGNATOR", case=False, na=False).any():
                linha_cabecalho = i
                break
        if linha_cabecalho is None:
            raise ValueError("Não foi possível encontrar o cabeçalho ('Designator') na Apostila.")

        df_apostila = pd.read_excel(arquivo_apostila, header=linha_cabecalho)
        df_apostila.columns = [str(c).strip().upper() for c in df_apostila.columns]

        # --- Verifica se é projeto antigo ---
        col_designator = next((c for c in df_apostila.columns if "DESIGNATOR" in c), None)
        col_valor = next((c for c in df_apostila.columns if "VALOR" in c), None)
        col_desc = next((c for c in df_apostila.columns if "DESCRIPTION" in c), None)

        if not arquivo_composicao or col_desc is None:
            df_apostila[col_designator] = df_apostila[col_designator].astype(str)
            linha = df_apostila[df_apostila[col_designator].str.upper().str.contains(designator.upper(), na=False)]
            if linha.empty:
                raise ValueError(f"Designator '{designator}' não encontrado na Apostila.")
            valor = str(linha.iloc[0].get(col_valor, ""))
            return {
                "MODO": "LEGADO",
                "DESIGNATOR": designator.upper(),
                "PART_NUMBER": valor
            }

        df_apostila[col_designator] = df_apostila[col_designator].astype(str).apply(lambda x: re.sub(r'\s+', '', x).upper())
        designator_busca = re.sub(r'\s+', '', designator).upper()
        linha_comp = df_apostila[df_apostila[col_designator].str.contains(designator_busca, case=False, na=False)]

        if linha_comp.empty:
            raise ValueError(f"Designator '{designator}' não encontrado na Apostila.")

        descricao = str(linha_comp.iloc[0].get("DESCRIPTION", ""))
        valor = str(linha_comp.iloc[0].get("VALOR", ""))

        df_comp = pd.read_excel(arquivo_composicao)
        df_comp = df_comp.map(lambda x: str(x).strip() if isinstance(x, str) else x)

        melhor_match = None
        maior_sim = 0

        for _, linha in df_comp.iterrows():
            desc_comp = str(linha.iloc[5]) if len(linha) > 5 else ""
            sim = similaridade(descricao, desc_comp)
            if sim > maior_sim:
                melhor_match = linha
                maior_sim = sim
            if valor and valor in desc_comp:
                melhor_match = linha
                maior_sim = 1.0
                break

        if melhor_match is None:
            raise ValueError("Componente não encontrado na Composição.")

        return {
            "MODO": "NORMAL",
            "EMB_CODE": melhor_match.iloc[2],
            "FABRICANTE": melhor_match.iloc[3],
            "PART_NUMBER": melhor_match.iloc[4],
            "DESCRIÇÃO": melhor_match.iloc[5]
        }

    except Exception as e:
        raise RuntimeError(f"Erro: {e}")

# ================================
# Funções de memória
# ================================
def salvar_memoria(cliente, projeto, designator):
    try:
        with open(ARQ_MEMORIA, "w", encoding="utf-8") as f:
            json.dump({"cliente": cliente, "projeto": projeto, "designator": designator}, f)
    except Exception:
        pass

def carregar_memoria():
    if os.path.exists(ARQ_MEMORIA):
        try:
            with open(ARQ_MEMORIA, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}
    return {}

# ================================
# Placeholder Helper
# ================================
def add_placeholder(entry, placeholder_text):
    entry.insert(0, placeholder_text)
    entry.config(foreground="gray")

    def on_focus_in(event):
        if entry.get() == placeholder_text:
            entry.delete(0, "end")
            entry.config(foreground="black")

    def on_focus_out(event):
        if not entry.get():
            entry.insert(0, placeholder_text)
            entry.config(foreground="gray")

    entry.bind("<FocusIn>", on_focus_in)
    entry.bind("<FocusOut>", on_focus_out)

# ================================
# Interface Tkinter
# ================================
def executar_busca(event=None):
    cliente = entry_cliente.get().strip()
    projeto = entry_pr.get().strip()
    designator = entry_desg.get().strip()

    if cliente.startswith("Digite") or projeto.startswith("Digite") or designator.startswith("Digite"):
        messagebox.showwarning("Atenção", "Preencha todos os campos antes de buscar.")
        return

    try:
        resultado = localizar_componente(cliente, projeto, designator)
        salvar_memoria(cliente, projeto, designator)
        txt_resultado.delete("1.0", tk.END)

        if resultado["MODO"] == "LEGADO":
            txt_resultado.insert(tk.END, f"DESIGNATOR: {resultado['DESIGNATOR']}\n")
            txt_resultado.insert(tk.END, f"PART_NUMBER: {resultado['PART_NUMBER']}\n")
        else:
            for k, v in resultado.items():
                if k != "MODO":
                    txt_resultado.insert(tk.END, f"{k}: {v}\n")

    except Exception as e:
        messagebox.showerror("Erro na busca", str(e))

# ================================
# Janela principal
# ================================
janela = tk.Tk()
janela.title("Localizador de Componentes • (v4.6.3)")
janela.geometry("540x380")
janela.resizable(False, False)

style = ttk.Style()
style.configure("TLabel", font=("Segoe UI", 10))
style.configure("TButton", font=("Segoe UI", 10, "bold"))

frm_inputs = ttk.Frame(janela, padding=10)
frm_inputs.pack(fill="x")

ttk.Label(frm_inputs, text="Cliente:").grid(row=0, column=0, sticky="w", pady=5)
entry_cliente = ttk.Entry(frm_inputs, width=40)
entry_cliente.grid(row=0, column=1, sticky="w", pady=5)
add_placeholder(entry_cliente, "Ex: PRATICA")

ttk.Label(frm_inputs, text="PR (Projeto):").grid(row=1, column=0, sticky="w", pady=5)
entry_pr = ttk.Entry(frm_inputs, width=40)
entry_pr.grid(row=1, column=1, sticky="w", pady=5)
add_placeholder(entry_pr, "Ex: PR04237")

ttk.Label(frm_inputs, text="Designator:").grid(row=2, column=0, sticky="w", pady=5)
entry_desg = ttk.Entry(frm_inputs, width=40)
entry_desg.grid(row=2, column=1, sticky="w", pady=5)
add_placeholder(entry_desg, "Ex: U1")

btn_buscar = ttk.Button(frm_inputs, text="🔍 Buscar", command=executar_busca)
btn_buscar.grid(row=3, column=1, sticky="e", pady=10)

# ENTER executa busca
entry_cliente.bind("<Return>", executar_busca)
entry_pr.bind("<Return>", executar_busca)
entry_desg.bind("<Return>", executar_busca)

frm_resultado = ttk.Frame(janela, padding=10)
frm_resultado.pack(fill="both", expand=True)

txt_resultado = tk.Text(frm_resultado, wrap="word", font=("Consolas", 10), height=10)
txt_resultado.pack(fill="both", expand=True)

lbl_footer = ttk.Label(
    janela,
    text="Desenvolvido por Otavio Teixeira • EmbTech",
    anchor="center",
    font=("Segoe UI", 8, "italic")
)
lbl_footer.pack(side="bottom", fill="x", pady=5)

# Carrega última consulta e força texto preto
memoria = carregar_memoria()
if memoria:
    for entry, valor in [(entry_cliente, memoria.get("cliente", "")),
                         (entry_pr, memoria.get("projeto", "")),
                         (entry_desg, memoria.get("designator", ""))]:
        entry.delete(0, tk.END)
        entry.insert(0, valor)
        entry.config(foreground="black")  # 🔧 Força cor preta

janela.mainloop()
