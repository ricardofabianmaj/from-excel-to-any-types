import tkinter as tk
from tkinter import filedialog, messagebox
import os
import pandas as pd
import json
from openpyxl import load_workbook
from datetime import datetime, date
import math

# ==========================
# UTILIDADES
# ==========================

def converter_valores(obj):
    # Datas → string
    if isinstance(obj, (datetime, date)):
        return obj.strftime("%Y-%m-%d")

    # NaN → null
    if isinstance(obj, float) and math.isnan(obj):
        return None

    return obj


def limpar_dados(lista):
    nova_lista = []
    for item in lista:
        novo_item = {}
        for k, v in item.items():
            if pd.isna(v):
                novo_item[k] = None
            else:
                novo_item[k] = converter_valores(v)
        nova_lista.append(novo_item)
    return nova_lista


# ==========================
# IMAGENS
# ==========================

def extrair_imagens(ws, pasta_imagens, nome_aba):
    imagens_info = []

    if not hasattr(ws, "_images"):
        return imagens_info

    for idx, img in enumerate(ws._images):
        try:
            caminho_img = os.path.join(
                pasta_imagens, f"{nome_aba}_img_{idx+1}.png"
            )

            img_bytes = img._data()

            with open(caminho_img, "wb") as f:
                f.write(img_bytes)

            pos = img.anchor._from
            linha = pos.row

            imagens_info.append({
                "linha": linha,
                "arquivo": caminho_img
            })

        except Exception as e:
            print(f"Erro ao extrair imagem: {e}")

    return imagens_info


# ==========================
# TYPESCRIPT
# ==========================

def inferir_tipo(valor):
    if isinstance(valor, (int, float)):
        return "number"
    elif isinstance(valor, bool):
        return "boolean"
    elif isinstance(valor, list):
        return "any[]"
    elif valor is None:
        return "any"
    else:
        return "string"


def gerar_interface_ts(nome, dados):
    if not dados:
        return ""

    exemplo = dados[0]
    linhas = [f"export interface {nome} {{"]

    for chave, valor in exemplo.items():
        tipo = inferir_tipo(valor)
        linhas.append(f"  {chave}: {tipo};")

    linhas.append("}")
    return "\n".join(linhas)


# ==========================
# SALVAR ARQUIVOS
# ==========================

def salvar_formatos(dados, pasta_saida):
    json_path = os.path.join(pasta_saida, "dados.json")
    js_path = os.path.join(pasta_saida, "dados.js")
    ts_path = os.path.join(pasta_saida, "dados.ts")

    # JSON
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(dados, f, ensure_ascii=False, indent=4, default=converter_valores)

    # JS
    with open(js_path, "w", encoding="utf-8") as f:
        f.write("export const dados = ")
        json.dump(dados, f, ensure_ascii=False, indent=4, default=converter_valores)

    # TS
    primeira_aba = list(dados.values())[0] if dados else []
    interface_ts = gerar_interface_ts("Dados", primeira_aba)

    with open(ts_path, "w", encoding="utf-8") as f:
        f.write(interface_ts + "\n\n")
        f.write("export const dados: Dados[] = ")
        json.dump(primeira_aba, f, ensure_ascii=False, indent=4, default=converter_valores)


# ==========================
# CONVERSÃO PRINCIPAL
# ==========================

def excel_para_multiformato(arquivo_excel, pasta_saida, usar_imagens=True):
    os.makedirs(pasta_saida, exist_ok=True)

    pasta_imagens = os.path.join(pasta_saida, "imagens")

    if usar_imagens:
        os.makedirs(pasta_imagens, exist_ok=True)

    wb = load_workbook(arquivo_excel)
    resultado_final = {}

    for nome_aba in wb.sheetnames:
        ws = wb[nome_aba]

        df = pd.read_excel(arquivo_excel, sheet_name=nome_aba)
        dados = df.to_dict(orient="records")

        # LIMPA dados (datas + NaN)
        dados = limpar_dados(dados)

        if usar_imagens:
            imagens = extrair_imagens(ws, pasta_imagens, nome_aba)

            for img in imagens:
                linha = img["linha"]
                if linha < len(dados):
                    if "imagens" not in dados[linha]:
                        dados[linha]["imagens"] = []
                    dados[linha]["imagens"].append(img["arquivo"])

        resultado_final[nome_aba] = dados

    salvar_formatos(resultado_final, pasta_saida)


# ==========================
# INTERFACE
# ==========================

class App:
    def __init__(self, root):
        self.root = root
        self.root.title("Conversor Excel → JSON / JS / TS")
        self.root.geometry("520x320")

        self.arquivo = ""
        self.pasta = ""

        tk.Label(root, text="Arquivo Excel:").pack(pady=5)
        self.lbl_arquivo = tk.Label(root, text="Nenhum arquivo selecionado")
        self.lbl_arquivo.pack()

        tk.Button(root, text="Selecionar Excel", command=self.selecionar_arquivo).pack(pady=5)

        tk.Label(root, text="Pasta de saída:").pack(pady=5)
        self.lbl_pasta = tk.Label(root, text="Nenhuma pasta selecionada")
        self.lbl_pasta.pack()

        tk.Button(root, text="Selecionar Pasta", command=self.selecionar_pasta).pack(pady=5)

        self.usar_imagens = tk.BooleanVar(value=True)

        tk.Checkbutton(
            root,
            text="Extrair imagens",
            variable=self.usar_imagens
        ).pack(pady=10)

        tk.Button(
            root,
            text="Converter",
            bg="green",
            fg="white",
            command=self.converter,
            width=20,
            height=2
        ).pack(pady=20)

    def selecionar_arquivo(self):
        arquivo = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx")])
        if arquivo:
            self.arquivo = arquivo
            self.lbl_arquivo.config(text=os.path.basename(arquivo))

    def selecionar_pasta(self):
        pasta = filedialog.askdirectory()
        if pasta:
            self.pasta = pasta
            self.lbl_pasta.config(text=pasta)

    def converter(self):
        if not self.arquivo or not self.pasta:
            messagebox.showerror("Erro", "Selecione o arquivo e a pasta!")
            return

        try:
            excel_para_multiformato(
                self.arquivo,
                self.pasta,
                usar_imagens=self.usar_imagens.get()
            )
            messagebox.showinfo("Sucesso", "Conversão concluída!")
        except Exception as e:
            messagebox.showerror("Erro", str(e))


# ==========================
# EXECUÇÃO
# ==========================

if __name__ == "__main__":
    root = tk.Tk()
    app = App(root)
    root.mainloop()