import tkinter as tk
from tkinter import messagebox, filedialog
from openpyxl import Workbook
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import inch
import re
import unicodedata
import random
import string


# ================== FORMATAR DOMÍNIO ==================

def formatar_dominio(texto):
    texto = texto.strip()
    texto = texto.lower().replace(".com", "")

    texto = unicodedata.normalize('NFKD', texto)
    texto = texto.encode('ASCII', 'ignore').decode('ASCII')

    texto = re.sub(r'[^a-zA-Z0-9]', '', texto)
    texto = texto.lower()

    texto = texto + ".com"

    return texto


# ================== GERAR SENHA ALEATÓRIA ==================

def gerar_senha_aleatoria(tamanho=8):
    maiuscula = random.choice(string.ascii_uppercase)
    minuscula = random.choice(string.ascii_lowercase)
    numero = random.choice(string.digits)
    especial = random.choice("!@#$%&*?")

    restantes = tamanho - 4
    todos = string.ascii_letters + string.digits + "!@#$%&*?"
    senha_lista = [maiuscula, minuscula, numero, especial]

    for _ in range(restantes):
        senha_lista.append(random.choice(todos))

    random.shuffle(senha_lista)
    return "".join(senha_lista)


# ================== CLASSE ==================

class GeradorUsuarios:
    def __init__(self, dominio):
        self.dominio = dominio
        self.caixas = []
        self.garcons = []
        self.gestores = []
        self.kds = None

    def adicionar_gestor(self, email):
        senha = gerar_senha_aleatoria()
        self.gestores.append(f"Usuário Gestor: {email} | Senha: {senha}")

    def adicionar_kds(self, id_loja):
        email = f"{id_loja}@kds"
        senha = gerar_senha_aleatoria()
        self.kds = f"Usuário KDS: {email} | Senha: {senha}"

    def criar_caixas(self, quantidade):
        for i in range(1, quantidade + 1):
            email = f"caixa{i}@{self.dominio}"
            senha = gerar_senha_aleatoria()
            self.caixas.append(f"{email} | Senha: {senha}")

    def criar_garcons(self, quantidade):
        for i in range(1, quantidade + 1):
            email = f"garcom{i}@{self.dominio}"
            senha = gerar_senha_aleatoria()
            self.garcons.append(f"{email} | Senha: {senha}")

    def gerar_lista_final(self):
        lista = []

        for gestor in self.gestores:
            lista.append(gestor)

        lista.extend(self.caixas)
        lista.extend(self.garcons)

        if self.kds:
            lista.append(self.kds)

        return lista


# ================== FUNÇÕES ==================

def adicionar_gestor():
    email = entry_gestor.get().strip()
    if not email:
        messagebox.showerror("Erro", "Digite o email do gestor.")
        return

    lista_gestores.insert(tk.END, email)
    entry_gestor.delete(0, tk.END)


def gerar():
    global lista_final, historico_por_loja

    dominio_digitado = entry_dominio.get().strip()
    id_kds = entry_kds.get().strip()
    url_delivery = entry_delivery.get().strip()

    dominio = formatar_dominio(dominio_digitado) if dominio_digitado else ""

    if dominio:
        entry_dominio.delete(0, tk.END)
        entry_dominio.insert(0, dominio)

    try:
        qtd_caixa = int(entry_caixa.get().strip()) if entry_caixa.get().strip() else 0
        qtd_garcom = int(entry_garcom.get().strip()) if entry_garcom.get().strip() else 0
    except ValueError:
        messagebox.showerror("Erro", "Digite apenas números válidos.")
        return

    if not dominio and (qtd_caixa > 0 or qtd_garcom > 0):
        messagebox.showwarning(
            "Aviso",
            "Para gerar usuários de caixa ou garçom, informe o domínio da loja."
        )
        return

    gerador = GeradorUsuarios(dominio)

    if id_kds:
        gerador.adicionar_kds(id_kds)

    for gestor in lista_gestores.get(0, tk.END):
        gerador.adicionar_gestor(gestor)

    if dominio:
        gerador.criar_caixas(qtd_caixa)
        gerador.criar_garcons(qtd_garcom)

    lista_final = gerador.gerar_lista_final()

    # ================== SALVAR HISTÓRICO POR LOJA ==================
    chave_loja = dominio if dominio else "Sem domínio"

    if lista_final:
        if chave_loja not in historico_por_loja:
            historico_por_loja[chave_loja] = []

        historico_por_loja[chave_loja].insert(0, lista_final.copy())

        # mantém no máximo 10 gerações por loja
        historico_por_loja[chave_loja] = historico_por_loja[chave_loja][:10]

    if not resultado_frame.winfo_ismapped():
        resultado_frame.pack(fill="both", expand=True, padx=20, pady=10)

    texto.delete("1.0", tk.END)

    mensagem = (
        "O cadastro da sua loja foi finalizado 😁.\n\n"
        "Link para acesso ao sistema: https://conta.saipos.com/#/access/login\n"
        "Central de Ajuda: https://meajuda.saipos.com/hc/pt-br\n"
        "Treinamentos Saipos: https://lp.saipos.com/eventos-parcerias-playlist-de-treinamento/\n"
        "Links Saipos: https://lp.saipos.com/eventos-parcerias-cliente-saipos/\n\n"
        "Login do sistema:\n\n"
    )

    texto.insert(tk.END, mensagem)

    for usuario in lista_final:
        texto.insert(tk.END, usuario + "\n\n")

    if url_delivery:
        texto.insert(tk.END, "Link do seu site Delivery Saipos: ")
        texto.insert(tk.END, url_delivery + "\n\n")


def mostrar_historico():
    if not historico_por_loja:
        messagebox.showinfo("Histórico", "Ainda não há histórico de usuários gerados.")
        return

    janela_historico = tk.Toplevel(janela)
    janela_historico.title("Histórico de Usuários por Loja")
    janela_historico.geometry("800x500")
    janela_historico.configure(bg="#1e1e2f")

    frame_historico = tk.Frame(janela_historico, bg="#121212")
    frame_historico.pack(fill="both", expand=True, padx=15, pady=15)

    scroll_historico = tk.Scrollbar(frame_historico)
    scroll_historico.pack(side="right", fill="y")

    texto_historico = tk.Text(
        frame_historico,
        bg="#121212",
        fg="white",
        yscrollcommand=scroll_historico.set
    )
    texto_historico.pack(fill="both", expand=True)
    scroll_historico.config(command=texto_historico.yview)

    texto_historico.insert(tk.END, "Histórico por loja:\n\n")

    for loja, geracoes in historico_por_loja.items():
        texto_historico.insert(tk.END, f"================ LOJA: {loja} ================\n\n")

        for indice, geracao in enumerate(geracoes, start=1):
            texto_historico.insert(tk.END, f"Geração {indice}:\n")
            for usuario in geracao:
                texto_historico.insert(tk.END, f" - {usuario}\n")
            texto_historico.insert(tk.END, "\n")

    texto_historico.config(state="disabled")


def copiar_texto():
    conteudo = texto.get("1.0", tk.END)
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

    for item in lista_final:
        elementos.append(Paragraph(item, estilo))
        elementos.append(Spacer(1, 0.2 * inch))

    doc.build(elementos)
    messagebox.showinfo("Sucesso", "PDF gerado com sucesso!")


def limpar():
    global lista_final
    lista_final = []

    entry_dominio.delete(0, tk.END)
    entry_caixa.delete(0, tk.END)
    entry_garcom.delete(0, tk.END)
    entry_gestor.delete(0, tk.END)
    entry_kds.delete(0, tk.END)
    entry_delivery.delete(0, tk.END)
    lista_gestores.delete(0, tk.END)
    texto.delete("1.0", tk.END)
    resultado_frame.pack_forget()


# ================== INTERFACE ==================

janela = tk.Tk()
janela.title("Gerador Interno de Usuários")
janela.geometry("1000x800")
janela.configure(bg="#1e1e2f")

lista_final = []
historico_por_loja = {}

main_frame = tk.Frame(janela, bg="#1e1e2f")
main_frame.pack(fill="both", expand=True)

card = tk.Frame(main_frame, bg="#2c2c3e")
card.pack(pady=20)

inner = tk.Frame(card, bg="#2c2c3e")
inner.pack(padx=40, pady=30)

tk.Label(inner, text="Domínio da Loja:", bg="#2c2c3e", fg="white").grid(row=0, column=0, padx=20)
entry_dominio = tk.Entry(inner, width=30)
entry_dominio.grid(row=1, column=0, padx=20)

tk.Label(inner, text="ID Loja - KDS:", bg="#2c2c3e", fg="white").grid(row=0, column=1, padx=20)
entry_kds = tk.Entry(inner, width=30)
entry_kds.grid(row=1, column=1, padx=20)

tk.Label(inner, text="URL Site Delivery (opcional):", bg="#2c2c3e", fg="white").grid(row=2, column=0, columnspan=2, pady=10)
entry_delivery = tk.Entry(inner, width=60)
entry_delivery.grid(row=3, column=0, columnspan=2)

tk.Label(inner, text="Email do Gestor:", bg="#2c2c3e", fg="white").grid(row=4, column=0, columnspan=2, pady=15)
entry_gestor = tk.Entry(inner, width=50)
entry_gestor.grid(row=5, column=0, columnspan=2)

tk.Button(inner, text="Adicionar Gestor", command=adicionar_gestor,
          bg="#2196F3", fg="white").grid(row=6, column=0, columnspan=2, pady=10)

lista_gestores = tk.Listbox(inner, height=4, width=60)
lista_gestores.grid(row=7, column=0, columnspan=2, pady=10)

tk.Label(inner, text="Qtd Caixas:", bg="#2c2c3e", fg="white").grid(row=8, column=0)
entry_caixa = tk.Entry(inner, width=10)
entry_caixa.grid(row=9, column=0)

tk.Label(inner, text="Qtd Garçons:", bg="#2c2c3e", fg="white").grid(row=8, column=1)
entry_garcom = tk.Entry(inner, width=10)
entry_garcom.grid(row=9, column=1)

# BOTÃO GERAR
tk.Button(main_frame, text="GERAR USUÁRIOS", command=gerar,
          bg="#4CAF50", fg="white", width=25).pack(pady=10)

# BOTÕES SECUNDÁRIOS
botoes_frame = tk.Frame(main_frame, bg="#1e1e2f")
botoes_frame.pack(pady=5)

tk.Button(botoes_frame, text="📋 Copiar", command=copiar_texto,
          bg="#9C27B0", fg="white", width=15).grid(row=0, column=0, padx=8)

tk.Button(botoes_frame, text="📊 Excel", command=exportar_excel,
          bg="#FF9800", fg="white", width=15).grid(row=0, column=1, padx=8)

tk.Button(botoes_frame, text="📄 PDF", command=exportar_pdf,
          bg="#F44336", fg="white", width=15).grid(row=0, column=2, padx=8)

tk.Button(botoes_frame, text="🕘 Histórico", command=mostrar_historico,
          bg="#3F51B5", fg="white", width=15).grid(row=0, column=3, padx=8)

tk.Button(main_frame, text="Limpar Tudo", command=limpar,
          bg="#607D8B", fg="white", width=20).pack(pady=5)

# RESULTADO
resultado_frame = tk.Frame(main_frame, bg="#121212")

scroll = tk.Scrollbar(resultado_frame)
scroll.pack(side="right", fill="y")

texto = tk.Text(resultado_frame, bg="#121212", fg="white",
                yscrollcommand=scroll.set)

texto.pack(fill="both", expand=True)
scroll.config(command=texto.yview)

# RODAPÉ
rodape = tk.Label(
    janela,
    text="Desenvolvido por Lucas Tesser",
    bg="#1e1e2f",
    fg="#aaaaaa",
    font=("Arial", 9)
)
rodape.pack(side="bottom", pady=5)

janela.mainloop()