import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, colorchooser, ttk
from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill
import os

class PlanilhaGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Sistema de Planilhas")
        self.root.geometry("800x500")

        self.dados_encontrados = {}

        # Botões principais
        botoes_frame = tk.Frame(root)
        botoes_frame.pack(pady=10)

        tk.Button(botoes_frame, text="Criar Nova Planilha", command=self.criar_planilha).grid(row=0, column=0, padx=5)
        tk.Button(botoes_frame, text="Abrir Planilha Existente", command=self.abrir_planilha).grid(row=0, column=1, padx=5)
        tk.Button(botoes_frame, text="Editar Dados", command=self.editar_dados).grid(row=0, column=2, padx=5)
        tk.Button(botoes_frame, text="Aplicar Cores", command=self.aplicar_cores).grid(row=0, column=3, padx=5)

        # Tabela para visualizar planilha
        self.tree = ttk.Treeview(root)
        self.tree.pack(fill=tk.BOTH, expand=True)

    def criar_planilha(self):
        nome = simpledialog.askstring("Novo Arquivo", "Nome do arquivo (sem .xlsx):")
        if nome:
            wb = Workbook()
            ws = wb.active
            ws.title = "Planilha1"
            ws.append(["Vendedor", "Comissão", ])

            caminho = f"{nome}.xlsx"
            wb.save(caminho)
            messagebox.showinfo("Criado", f"Planilha criada: {caminho}")

    def abrir_planilha(self):
        caminho = filedialog.askopenfilename(filetypes=[("Planilhas Excel", "*.xlsx")])
        if not caminho:
            return

        self.arquivo_aberto = caminho
        self.wb = load_workbook(caminho)
        self.ws = self.wb.active

        self.dados_encontrados = {}
        self.exibir_na_tabela()

        for linha in self.ws.iter_rows():
            for celula in linha:
                if celula.value:
                    valor = str(celula.value).lower()
                    if "vendedor" in valor:
                        self.dados_encontrados["vendedor"] = celula
                    elif "comissão" in valor or "comissao" in valor:
                        self.dados_encontrados["comissão"] = celula

        if self.dados_encontrados:
            messagebox.showinfo("Sucesso", "Dados identificados com sucesso.")
        else:
            messagebox.showwarning("Aviso", "Nenhum dado conhecido foi encontrado.")

    def exibir_na_tabela(self):
        self.tree.delete(*self.tree.get_children())
        self.tree["columns"] = []
        self.tree["show"] = "headings"

        linhas = list(self.ws.iter_rows(values_only=True))
        if not linhas:
            return

        self.tree["columns"] = [f"Col{i}" for i in range(len(linhas[0]))]
        for i, col in enumerate(self.tree["columns"]):
            self.tree.heading(col, text=linhas[0][i] if linhas[0][i] else f"Col{i}")
            self.tree.column(col, width=100)

        for linha in linhas[1:]:
            self.tree.insert("", "end", values=linha)

    def editar_dados(self):
        if not hasattr(self, "ws"):
            messagebox.showerror("Erro", "Abra uma planilha primeiro.")
            return

        for chave, celula in self.dados_encontrados.items():
            novo_valor = simpledialog.askstring("Editar", f"Novo valor para {chave.capitalize()}:")
            if novo_valor is not None:
                celula.offset(row=1).value = novo_valor

        self.salvar_planilha()
        self.exibir_na_tabela()

    def aplicar_cores(self):
        if not hasattr(self, "ws"):
            messagebox.showerror("Erro", "Abra uma planilha primeiro.")
            return

        cor = colorchooser.askcolor(title="Escolha uma cor para aplicar")[1]
        if cor:
            fill = PatternFill(start_color=cor[1:], end_color=cor[1:], fill_type="solid")
            for linha in self.ws.iter_rows():
                for celula in linha:
                    if celula.value:
                        celula.fill = fill
            self.salvar_planilha()
            messagebox.showinfo("Cores aplicadas", "A cor foi aplicada com sucesso.")
            self.exibir_na_tabela()

    def salvar_planilha(self):
        novo_nome = os.path.splitext(self.arquivo_aberto)[0] + "_editado.xlsx"
        self.wb.save(novo_nome)
        messagebox.showinfo("Salvo", f"Arquivo salvo como: {novo_nome}")

if __name__ == "__main__":
    root = tk.Tk()
    app = PlanilhaGUI(root)
    root.mainloop()
