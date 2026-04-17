import customtkinter as ctk
import requests
import pandas as pd
from tkinter import ttk, messagebox
import os
import ctypes
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, PatternFill

# Configuração para o ícone aparecer corretamente na barra de tarefas do Windows
try:
    myappid = 'farmacia.pharma_delivery.v1'
    ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(myappid)
except:
    pass

ctk.set_appearance_mode("light")
ctk.set_default_color_theme("blue")


class PharmaDeliveryDefinitivo:
    def __init__(self, root):
        self.root = root
        self.root.title("PharmaDelivery — Farmácias São Paulo")
        self.root.geometry("1300x750")
        self.root.configure(fg_color="#f0f2f5")

        # Tenta carregar o ícone customizado se o arquivo existir
        if os.path.exists("logo.ico"):
            self.root.iconbitmap("logo.ico")

        self.entregas_lista = []
        self.BAIRROS_7 = ["CENTRO", "AEROPORTO", "AMERICA", "SAO JOAO", "PARANAVAI"]
        self.ultima_taxa_base = 0.0

        self.root.grid_columnconfigure(0, weight=0)
        self.root.grid_columnconfigure(1, weight=1)
        self.root.rowconfigure(0, weight=1)

        self.setup_sidebar()
        self.setup_main_panel()

    def setup_sidebar(self):
        # Sidebar Branca com cabeçalho azul
        self.sidebar = ctk.CTkFrame(self.root, width=330, corner_radius=0, fg_color="#ffffff", border_width=1,
                                    border_color="#dcdcdc")
        self.sidebar.grid(row=0, column=0, sticky="nsew")
        self.sidebar.pack_propagate(False)

        self.header = ctk.CTkFrame(self.sidebar, corner_radius=0, fg_color="#1877F2", height=130)
        self.header.pack(fill="x")
        ctk.CTkLabel(self.header, text="💊 PharmaDelivery", font=("Arial", 28, "bold"), text_color="white").place(
            relx=0.5, rely=0.4, anchor="center")
        ctk.CTkLabel(self.header, text="FARMÁCIAS SÃO PAULO", font=("Arial", 10), text_color="#dcdcdc").place(relx=0.5,
                                                                                                              rely=0.7,
                                                                                                              anchor="center")

        self.form = ctk.CTkScrollableFrame(self.sidebar, fg_color="transparent")
        self.form.pack(fill="both", expand=True, padx=15, pady=10)

        # Campos de entrada
        row1 = ctk.CTkFrame(self.form, fg_color="transparent", height=60)
        row1.pack(fill="x", pady=5)
        self.ent_pedido = self.create_sub_field(row1, "Nº PEDIDO", 0.35, 0)
        self.ent_cliente = self.create_sub_field(row1, "CLIENTE", 0.60, 0.4)

        self.var_cep = ctk.StringVar()
        self.ent_cep = self.create_field("CEP", variable=self.var_cep)
        self.ent_cep.bind("<KeyRelease>", self.ao_digitar_cep)
        self.ent_rua = self.create_field("RUA")
        self.ent_rua.bind("<KeyRelease>", self.ao_digitar_rua)
        self.ent_bairro = self.create_field("BAIRRO")

        ctk.CTkButton(self.form, text="📍 Calcular Taxa", fg_color="#1877F2", font=("Arial", 13, "bold"), height=40,
                      command=self.calcular_taxa).pack(fill="x", pady=15)

        self.var_retorno = ctk.BooleanVar()
        self.check_retorno = ctk.CTkCheckBox(self.form, text="Adicionar Retorno (+R$ 5,00)", variable=self.var_retorno,
                                             font=("Arial", 11), command=self.calcular_taxa)
        self.check_retorno.pack(anchor="w", padx=5)

        ctk.CTkLabel(self.form, text="FORMA DE PAGAMENTO", font=("Arial", 10, "bold"), text_color="gray").pack(
            anchor="w", padx=5, pady=(15, 0))
        self.combo_pagto = ctk.CTkComboBox(self.form, values=["Dinheiro", "Cartão", "PIX", "Convênio"], height=35)
        self.combo_pagto.pack(fill="x", pady=5)

        row_val = ctk.CTkFrame(self.form, fg_color="transparent", height=80)
        row_val.pack(fill="x", pady=10)
        self.ent_entregador = self.create_sub_field(row_val, "ENTREGADOR", 0.5, 0)
        ctk.CTkLabel(row_val, text="VALOR", font=("Arial", 10, "bold"), text_color="gray").place(relx=0.6, rely=0)
        self.lbl_valor = ctk.CTkLabel(row_val, text="R$ 0,00", font=("Arial", 34, "bold"), text_color="#1a893e")
        self.lbl_valor.place(relx=0.6, rely=0.3)

        # Botão Salvar Principal
        self.btn_salvar = ctk.CTkButton(self.sidebar, text="💾 SALVAR ENTREGA (ENTER)", fg_color="#1a893e", height=50,
                                        font=("Arial", 14, "bold"), command=self.salvar_dados)
        self.btn_salvar.pack(fill="x", padx=20, pady=20)

    def setup_main_panel(self):
        # Painel Central
        self.main = ctk.CTkFrame(self.root, fg_color="#f0f2f5", corner_radius=0)
        self.main.grid(row=0, column=1, sticky="nsew", padx=30, pady=30)

        ctk.CTkLabel(self.main, text="Entregas da Sessão", font=("Arial", 26, "bold")).pack(anchor="w")

        # Botões de Planilha Excel
        self.btn_plan_ent = ctk.CTkButton(self.main, text="🛵 Planilha Entregadores", fg_color="#2b9348",
                                          hover_color="#1e6532", height=38, corner_radius=20,
                                          command=self.exportar_fechamento)
        self.btn_plan_ent.place(relx=0.98, rely=0, anchor="ne")

        self.btn_plan_vend = ctk.CTkButton(self.main, text="📊 Planilha de Vendas", fg_color="#2b9348",
                                           hover_color="#1e6532", height=38, corner_radius=20,
                                           command=self.exportar_vendas)
        self.btn_plan_vend.place(relx=0.76, rely=0, anchor="ne")

        # Tabela de Entregas
        self.table_frame = ctk.CTkFrame(self.main, fg_color="white", corner_radius=10, border_width=1,
                                        border_color="#dcdcdc")
        self.table_frame.pack(fill="both", expand=True, pady=(60, 10))

        self.tree = ttk.Treeview(self.table_frame, columns=("PEDIDO", "VALOR", "ENTREGADOR", "PAGAMENTO"),
                                 show="headings")
        for col in ("PEDIDO", "VALOR", "ENTREGADOR", "PAGAMENTO"):
            self.tree.heading(col, text=col)
            self.tree.column(col, anchor="center", width=150)

        self.tree.tag_configure('par', background='#ffffff')
        self.tree.tag_configure('impar', background='#f2f4f7')
        self.tree.pack(fill="both", expand=True, padx=10, pady=10)

        # === BOTÃO DESFAZER CENTRALIZADO NO PAINEL BRANCO ===
        # Estilo Turquesa com bordas arredondadas
        self.btn_voltar = ctk.CTkButton(self.main,
                                        text="↩ Desfazer Última Entrada",
                                        fg_color="#00ced1",
                                        hover_color="#00bfff",
                                        height=45,
                                        width=300,
                                        corner_radius=25,
                                        font=("Arial", 13, "bold"),
                                        command=self.remover_ultima_entrega)
        self.btn_voltar.pack(pady=20)

        self.lbl_total_sessao = ctk.CTkLabel(self.main, text="Total da Sessão: R$ 0,00", font=("Arial", 22, "bold"),
                                             text_color="#1877F2")
        self.lbl_total_sessao.pack(side="bottom", anchor="e")

    def create_field(self, label, variable=None):
        ctk.CTkLabel(self.form, text=label, font=("Arial", 10, "bold"), text_color="gray").pack(anchor="w", padx=5,
                                                                                                pady=(10, 0))
        e = ctk.CTkEntry(self.form, height=35, fg_color="#f0f2f5", textvariable=variable)
        e.pack(fill="x", padx=5, pady=2)
        return e

    def create_sub_field(self, master, label, relwidth, relx):
        ctk.CTkLabel(master, text=label, font=("Arial", 10, "bold"), text_color="gray").place(relx=relx, rely=0)
        e = ctk.CTkEntry(master, height=35, fg_color="#f0f2f5")
        e.place(relx=relx, rely=0.4, relwidth=relwidth)
        return e

    def ao_digitar_cep(self, event):
        cep = self.var_cep.get().replace("-", "").strip()
        if len(cep) == 8:
            try:
                r = requests.get(f"https://viacep.com.br/ws/{cep}/json/").json()
                if "erro" not in r:
                    self.ent_rua.delete(0, "end");
                    self.ent_rua.insert(0, r.get("logradouro", "").upper())
                    self.ent_bairro.delete(0, "end");
                    self.ent_bairro.insert(0, r.get("bairro", "").upper())
            except:
                pass

    def ao_digitar_rua(self, event):
        rua = self.ent_rua.get().strip()
        if len(rua) >= 4:
            try:
                r = requests.get(f"https://viacep.com.br/ws/PR/Paranavai/{rua}/json/").json()
                if r and isinstance(r, list):
                    end = r[0]
                    self.ent_bairro.delete(0, "end");
                    self.ent_bairro.insert(0, end.get("bairro", "").upper())
                    if not self.var_cep.get(): self.var_cep.set(end.get("cep", ""))
            except:
                pass

    def calcular_taxa(self):
        bairro = self.ent_bairro.get().upper()
        rua = self.ent_rua.get().upper()
        taxa = 9.00
        if "RURAL" in bairro or "RURAL" in rua:
            taxa = 15.00
        elif "RODOVIA" in bairro or "RODOVIA" in rua:
            taxa = 10.00
        elif any(b in bairro for b in self.BAIRROS_7):
            taxa = 7.00
        self.ultima_taxa_base = taxa
        if self.var_retorno.get(): taxa += 5.00
        self.lbl_valor.configure(text=f"R$ {taxa:.2f}")

    def atualizar_label_total(self):
        total = sum(e["VALOR"] for e in self.entregas_lista)
        self.lbl_total_sessao.configure(text=f"Total da Sessão: R$ {total:.2f}")

    def salvar_dados(self):
        ped, ent, val = self.ent_pedido.get(), self.ent_entregador.get().upper(), self.lbl_valor.cget("text")
        if not ped or not ent or val == "R$ 0,00":
            messagebox.showwarning("Aviso", "Preencha os dados e calcule a taxa!")
            return
        valor_f = float(val.replace("R$ ", ""))
        entrega = {"ENTREGADOR": ent, "PEDIDO": ped, "CLIENTE": self.ent_cliente.get().upper(),
                   "TAXA_BASE": self.ultima_taxa_base, "RETORNO": 5.0 if self.var_retorno.get() else 0.0,
                   "VALOR": valor_f, "PAGAMENTO": self.combo_pagto.get()}
        self.entregas_lista.append(entrega)
        tag = 'par' if len(self.tree.get_children()) % 2 == 0 else 'impar'
        self.tree.insert("", "end", values=(ped, val, ent, entrega["PAGAMENTO"]), tags=(tag,))
        self.atualizar_label_total()
        for e in [self.ent_pedido, self.ent_cliente, self.ent_rua, self.ent_bairro, self.ent_entregador]: e.delete(0,
                                                                                                                   "end")
        self.lbl_valor.configure(text="R$ 0,00");
        self.var_retorno.set(False);
        self.var_cep.set("")

    def remover_ultima_entrega(self):
        if not self.entregas_lista:
            messagebox.showinfo("Aviso", "Não há entregas para desfazer!")
            return
        if messagebox.askyesno("Desfazer", "Deseja remover a última entrega registrada da tabela?"):
            self.entregas_lista.pop()
            itens = self.tree.get_children()
            if itens:
                self.tree.delete(itens[-1])
            self.atualizar_label_total()

    def exportar_vendas(self):
        if not self.entregas_lista:
            messagebox.showwarning("Aviso", "Nenhuma entrega para exportar!")
            return
        arquivo = "Vendas_Pharma_Detalhado.xlsx"
        pd.DataFrame(self.entregas_lista).to_excel(arquivo, index=False, startrow=4)
        wb = load_workbook(arquivo);
        ws = wb.active
        azul_p, branco = "4F81BD", "FFFFFF"
        ws["A2"] = "Relatório Detalhado de Vendas e Entregas"
        ws["A2"].font = Font(size=16, bold=True)
        ws["A3"] = "Farmácias São Paulo - Unidade Paranavaí"
        for cell in ws[5]:
            cell.font = Font(bold=True, color=branco)
            cell.fill = PatternFill(start_color=azul_p, end_color=azul_p, fill_type="solid")
            cell.alignment = Alignment(horizontal="center")
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = 22
            for cell in col:
                if cell.row > 5: cell.alignment = Alignment(horizontal="center")
        wb.save(arquivo);
        os.startfile(arquivo)

    def exportar_fechamento(self):
        if not self.entregas_lista:
            messagebox.showwarning("Aviso", "Nenhuma entrega registrada!")
            return
        df_base = pd.DataFrame(self.entregas_lista)
        fechamento = []
        for ent in df_base["ENTREGADOR"].unique():
            sub = df_base[df_base["ENTREGADOR"] == ent]
            fechamento.append({
                "Entregador": ent,
                "R$ 7.00": len(sub[sub["TAXA_BASE"] == 7.0]),
                "R$ 9.00": len(sub[sub["TAXA_BASE"] == 9.0]),
                "R$ 10.00": len(sub[sub["TAXA_BASE"] == 10.0]),
                "R$ 12.00": len(sub[sub["TAXA_BASE"] == 12.0]),
                "R$ 15.00": len(sub[sub["TAXA_BASE"] == 15.0]),
                "Qtd. Retorno (R$ 5)": len(sub[sub["RETORNO"] > 0]),
                "Total a Receber": sub["VALOR"].sum()
            })
        df_final = pd.DataFrame(fechamento)
        arquivo = "Painel_Controle_Financeiro.xlsx"
        df_final.to_excel(arquivo, index=False, startrow=4)
        wb = load_workbook(arquivo);
        ws = wb.active
        azul_p, branco = "4F81BD", "FFFFFF"
        ws["A2"] = "Painel de Controle Financeiro - PharmaDelivery"
        ws["A2"].font = Font(size=18, bold=True)
        ws["G2"], ws["G3"] = "Total Geral a Pagar", df_final["Total a Receber"].sum()
        ws["G3"].number_format, ws["G3"].font = 'R$ #,##0.00', Font(size=14, bold=True)
        ws["I2"], ws["I3"] = "Total Geral de Retornos", f"{int(df_final['Qtd. Retorno (R$ 5)'].sum())} Retornos"
        ws["I3"].font = Font(size=14, bold=True)
        for cell in ws[5]:
            cell.font = Font(bold=True, color=branco)
            cell.fill = PatternFill(start_color=azul_p, end_color=azul_p, fill_type="solid")
            cell.alignment = Alignment(horizontal="center")
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = 20
        wb.save(arquivo);
        os.startfile(arquivo)


if __name__ == "__main__":
    root = ctk.CTk()
    app = PharmaDeliveryDefinitivo(root)
    root.mainloop()