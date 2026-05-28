import tkinter as tk
from tkinter import messagebox, filedialog
from openpyxl import Workbook
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import inch


class GeradorUsuarios:
    def __init__(self, dominio):
        self.dominio = dominio
        self.usuarios = []
        self.gestores = []
        self.kds = None

    def adicionar_gestor(self, email):
        self.gestores.append(email)

    def adicionar_kds(self, id_loja):
        email = f"{id_loja}@kds"
        senha = f"12kds{id_loja}"
        self.kds = f"Usuário KDS: {email} | Senha: {senha}"

    def criar_caixas(self, quantidade):
        for i in range(1, quantidade + 1):
            email = f"caixa{i}@{self.dominio}"
            senha = f"12caixa{i}"
            self.usuarios.append(f"Usuário Caixa {i}: {email} | Senha: {senha}")

    def criar_garcons(self, quantidade):
        for i in range(1, quantidade + 1):
            email = f"garcom{i}@{self.dominio}"
            senha = f"12garcom{i}"
            self.usuarios.append(f"Usuário Garçom {i}: {email} | Senha: {senha}")

    def gerar_lista_final(self):
        lista_final = []

        if self.kds:
            lista_final.append(self.kds)

        for gestor in self.gestores:
            lista_final.append(f"Usuário Gestor: {gestor} | Senha: 12gestor")

        lista_final.extend(self.usuarios)

        return lista_final


def adicionar_gestor():
    email = entry_gestor.get().strip()
    if not email:
        messagebox.showerror("Erro", "Digite o email do gestor.")
        return
    lista_gestores.insert(tk.END, email)
    entry_gestor.delete(0, tk.END)


def gerar():
    global lista_final

    dominio = entry_dominio.get().strip()
    id_kds = entry_kds.get().strip()

    if not dominio:
        messagebox.showerror("Erro", "Digite o domínio da loja.")
        return

    try:
        qtd_caixa = int(entry_caixa.get())
        qtd_garcom = int(entry_garcom.get() or 0)
    except:
        messagebox.showerror("Erro", "Digite apenas números válidos.")
        return

    gerador = GeradorUsuarios(dominio)

    # Adiciona KDS se informado
    if id_kds:
        gerador.adicionar_kds(id_kds)

    # Adiciona gestores
    for gestor in lista_gestores.get(0, tk.END):
        gerador.adicionar_gestor(gestor)

    gerador.criar_caixas(qtd_caixa)
    gerador.criar_garcons(qtd_garcom)

    lista_final = gerador.gerar_lista_final()

    texto.delete(1.0, tk.END)

    mensagem = (
        "Segue abaixo os logins de acesso ao sistema. Com eles, você já pode começar "
        "a usar a plataforma para abrir caixa, lançar vendas e realizar testes! 🚀\n\n"
        "Acesso ao sistema diretamente no link: conta.saipos.com\n\n"
    )

    texto.insert(tk.END, mensagem)

    for usuario in lista_final:
        texto.insert(tk.END, usuario + "\n\n")


def copiar_texto():
    conteudo = texto.get(1.0, tk.END)
    janela.clipboard_clear()
    janela.clipboard_append(conteudo)
    messagebox.showinfo("Copiado", "Texto copiado com sucesso!")


def exportar_excel():
    if not lista_final:
        messagebox.showwarning("Aviso", "Gere os usuários primeiro.")
        return

    wb = Workbook()
    ws = wb.active
    ws.append(["Descrição"])

    for item in lista_final:
        ws.append([item])

    arquivo = filedialog.asksaveasfilename(defaultextension=".xlsx")
    if arquivo:
        wb.save(arquivo)
        messagebox.showinfo("Sucesso", "Excel gerado com sucesso!")


def exportar_pdf():
    if not lista_final:
        messagebox.showwarning("Aviso", "Gere os usuários primeiro.")
        return

    arquivo = filedialog.asksaveasfilename(defaultextension=".pdf")
    if not arquivo:
        return

    doc = SimpleDocTemplate(arquivo, pagesize=A4)
    elementos = []
    estilo = ParagraphStyle(name='Normal')

    elementos.append(Paragraph("Logins de Acesso ao Sistema", estilo))
    elementos.append(Spacer(1, 0.3 * inch))

    for item in lista_final:
        elementos.append(Paragraph(item, estilo))
        elementos.append(Spacer(1, 0.2 * inch))

    doc.build(elementos)
    messagebox.showinfo("Sucesso", "PDF gerado com sucesso!")


def limpar():
    entry_dominio.delete(0, tk.END)
    entry_caixa.delete(0, tk.END)
    entry_garcom.delete(0, tk.END)
    entry_gestor.delete(0, tk.END)
    entry_kds.delete(0, tk.END)
    lista_gestores.delete(0, tk.END)
    texto.delete(1.0, tk.END)


# ---------------- INTERFACE ----------------

janela = tk.Tk()
janela.title("Ferramenta Interna - Gerador de Usuários")
janela.geometry("900x750")
janela.resizable(True, True)

lista_final = []

tk.Label(janela, text="Domínio da Loja:").pack(pady=5)
entry_dominio = tk.Entry(janela, width=40)
entry_dominio.pack()

tk.Label(janela, text="Usuário de KDS - ID Loja (opcional):").pack(pady=5)
entry_kds = tk.Entry(janela, width=40)
entry_kds.pack()

tk.Label(janela, text="Email do Gestor:").pack(pady=5)
entry_gestor = tk.Entry(janela, width=40)
entry_gestor.pack()

tk.Button(janela, text="Adicionar Gestor", command=adicionar_gestor).pack(pady=5)

lista_gestores = tk.Listbox(janela, height=4, width=50)
lista_gestores.pack(pady=5)

tk.Label(janela, text="Quantidade de Caixas:").pack(pady=5)
entry_caixa = tk.Entry(janela)
entry_caixa.pack()

tk.Label(janela, text="Quantidade de Garçons (opcional):").pack(pady=5)
entry_garcom = tk.Entry(janela)
entry_garcom.pack()

tk.Button(janela, text="Gerar Usuários", command=gerar, bg="green", fg="white").pack(pady=10)

frame_botoes = tk.Frame(janela)
frame_botoes.pack(pady=10)

tk.Button(frame_botoes, text="📋 Copiar Texto", command=copiar_texto, width=18).grid(row=0, column=0, padx=5)
tk.Button(frame_botoes, text="📊 Exportar Excel", command=exportar_excel, width=18).grid(row=0, column=1, padx=5)
tk.Button(frame_botoes, text="📄 Gerar PDF", command=exportar_pdf, width=18).grid(row=0, column=2, padx=5)

tk.Button(janela, text="Limpar", command=limpar).pack()

texto = tk.Text(janela)
texto.pack(fill="both", expand=True, padx=10, pady=10)

janela.mainloop()