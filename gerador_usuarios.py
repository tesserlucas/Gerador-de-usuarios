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
import json
import os


# ================== CAMINHO DO HISTÓRICO ==================

pasta_appdata = os.path.join(os.environ["LOCALAPPDATA"], "GeradorUsuarios")
os.makedirs(pasta_appdata, exist_ok=True)

ARQUIVO_HISTORICO = os.path.join(pasta_appdata, "historico_usuarios.json")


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

def gerar_senha_aleatoria(tamanho=12):
    minusculas = "abcdefghjkmnpqrstuvwxyz"  # sem i e l
    numeros = "123456789"  # sem 0
    especiais = "!@#$%&*?"

    while True:
        senha_lista = []
        consecutivos_numericos = 0
        tem_numero = False

        while len(senha_lista) < tamanho - 1:
            if not tem_numero and (tamanho - 1 - len(senha_lista) == 1):
                char = random.choice(numeros)
            else:
                char = random.choice(minusculas + numeros)

            if char in numeros:
                consecutivos_numericos += 1
                tem_numero = True

                if consecutivos_numericos >= 3:
                    continue
            else:
                consecutivos_numericos = 0

            senha_lista.append(char)

        senha_lista.append(random.choice(especiais))

        senha = "".join(senha_lista)

        if re.search(r'\d', senha) and not re.search(r'\d{3}', senha):
            return senha


# ================== HISTÓRICO ==================

def carregar_historico():
    if os.path.exists(ARQUIVO_HISTORICO):
        try:
            with open(ARQUIVO_HISTORICO, "r", encoding="utf-8") as arquivo:
                dados = json.load(arquivo)
                if isinstance(dados, list):
                    return dados
        except Exception:
            pass
    return []


def salvar_historico():
    try:
        with open(ARQUIVO_HISTORICO, "w", encoding="utf-8") as arquivo:
            json.dump(historico_usuarios, arquivo, ensure_ascii=False, indent=4)
    except Exception as e:
        messagebox.showerror("Erro", f"Não foi possível salvar o histórico.\n\n{e}")


# ================== CLASSE ==================

class GeradorUsuarios:
    def __init__(self, dominio):
        self.dominio = dominio
        self.caixas = []
        self.garcons = []
        self.atendentes = []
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

    def criar_atendentes(self, quantidade):
        for i in range(1, quantidade + 1):
            email = f"atendente{i}@{self.dominio}"
            senha = gerar_senha_aleatoria()
            self.atendentes.append(f"Usuário para a smartpos {i}: {email} | Senha: {senha}")

    def gerar_lista_final(self):
        lista = []

        for gestor in self.gestores:
            lista.append(gestor)

        lista.extend(self.caixas)
        lista.extend(self.garcons)
        lista.extend(self.atendentes)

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


def remover_gestor():
    selecionado = lista_gestores.curselection()

    if not selecionado:
        messagebox.showwarning("Aviso", "Selecione um gestor para remover.")
        return

    lista_gestores.delete(selecionado[0])


def gerar():
    global lista_final, historico_usuarios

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
        qtd_atendente = int(entry_atendente.get().strip()) if entry_atendente.get().strip() else 0
    except ValueError:
        messagebox.showerror("Erro", "Digite apenas números válidos.")
        return

    if not dominio and (qtd_caixa > 0 or qtd_garcom > 0 or qtd_atendente > 0):
        messagebox.showwarning(
            "Aviso",
            "Para gerar usuários de caixa, garçom ou atendente, informe o domínio da loja."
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
        gerador.criar_atendentes(qtd_atendente)

    lista_final = gerador.gerar_lista_final()

    # ================== SALVAR SOMENTE OS 10 ÚLTIMOS USUÁRIOS ==================
    chave_loja = dominio if dominio else "Sem domínio"

    if lista_final:
        novos_registros = []
        for usuario in lista_final:
            novos_registros.append({
                "loja": chave_loja,
                "usuario": usuario
            })

        historico_usuarios = novos_registros + historico_usuarios
        historico_usuarios = historico_usuarios[:10]
        salvar_historico()

    mostrar_resultado()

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
    if not historico_usuarios:
        messagebox.showinfo("Histórico", "Ainda não há histórico de usuários gerados.")
        return

    janela_historico = tk.Toplevel(janela)
    janela_historico.title("Histórico de Usuários")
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

    texto_historico.insert(tk.END, "Últimos 10 usuários gerados:\n\n")

    lojas_agrupadas = {}
    for item in historico_usuarios:
        loja = item["loja"]
        usuario = item["usuario"]

        if loja not in lojas_agrupadas:
            lojas_agrupadas[loja] = []

        lojas_agrupadas[loja].append(usuario)

    for loja, usuarios in lojas_agrupadas.items():
        texto_historico.insert(tk.END, f"================ LOJA: {loja} ================\n\n")

        for indice, usuario in enumerate(usuarios, start=1):
            texto_historico.insert(tk.END, f"{indice}. {usuario}\n\n")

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
    entry_atendente.delete(0, tk.END)
    entry_gestor.delete(0, tk.END)
    entry_kds.delete(0, tk.END)
    entry_delivery.delete(0, tk.END)
    lista_gestores.delete(0, tk.END)
    texto.delete("1.0", tk.END)

    esconder_resultado()


# ================== INTERFACE ==================

janela = tk.Tk()
janela.title("Gerador Interno de Usuários")
janela.resizable(True, True)
janela.configure(bg="#1e1e2f")

largura_tela = janela.winfo_screenwidth()
altura_tela = janela.winfo_screenheight()
largura_inicial = min(1000, max(720, largura_tela - 80))
altura_inicial = min(800, max(560, altura_tela - 120))
posicao_x = max(0, (largura_tela - largura_inicial) // 2)
posicao_y = max(0, (altura_tela - altura_inicial) // 2)

janela.geometry(f"{largura_inicial}x{altura_inicial}+{posicao_x}+{posicao_y}")
janela.minsize(min(760, largura_inicial), min(560, altura_inicial))

janela.columnconfigure(0, weight=1)
janela.rowconfigure(0, weight=1)  # conteúdo principal
janela.rowconfigure(1, weight=0)  # rodapé

lista_final = []
historico_usuarios = carregar_historico()

painel_principal = tk.PanedWindow(
    janela,
    orient=tk.VERTICAL,
    bg="#1e1e2f",
    bd=0,
    sashwidth=8,
    sashrelief=tk.RAISED
)
painel_principal.grid(row=0, column=0, sticky="nsew")

painel_superior = tk.Frame(painel_principal, bg="#1e1e2f")
painel_superior.columnconfigure(0, weight=1)
painel_superior.rowconfigure(0, weight=0)  # formulário
painel_superior.rowconfigure(1, weight=0)  # botões
painel_principal.add(painel_superior, minsize=430)

main_frame = tk.Frame(painel_superior, bg="#1e1e2f")
main_frame.grid(row=0, column=0, sticky="ew", padx=10, pady=(6, 2))
main_frame.columnconfigure(0, weight=1)

card = tk.Frame(main_frame, bg="#2c2c3e")
card.grid(row=0, column=0, pady=(0, 4))

inner = tk.Frame(card, bg="#2c2c3e")
inner.pack(padx=40, pady=12)
inner.columnconfigure(0, weight=1)
inner.columnconfigure(1, weight=1)

tk.Label(inner, text="Domínio da Loja:", bg="#2c2c3e", fg="white").grid(row=0, column=0, padx=20)
entry_dominio = tk.Entry(inner, width=30)
entry_dominio.grid(row=1, column=0, padx=20, sticky="ew")

tk.Label(inner, text="ID Loja - KDS:", bg="#2c2c3e", fg="white").grid(row=0, column=1, padx=20)
entry_kds = tk.Entry(inner, width=30)
entry_kds.grid(row=1, column=1, padx=20, sticky="ew")

tk.Label(inner, text="URL Site Delivery (opcional):", bg="#2c2c3e", fg="white").grid(row=2, column=0, columnspan=2, pady=4)
entry_delivery = tk.Entry(inner, width=60)
entry_delivery.grid(row=3, column=0, columnspan=2, sticky="ew", padx=20)

tk.Label(inner, text="Email do Gestor:", bg="#2c2c3e", fg="white").grid(row=4, column=0, columnspan=2, pady=6)
entry_gestor = tk.Entry(inner, width=50)
entry_gestor.grid(row=5, column=0, columnspan=2, sticky="ew", padx=55)

tk.Button(inner, text="Adicionar Gestor", command=adicionar_gestor,
          bg="#2196F3", fg="white", width=18).grid(row=6, column=0, pady=4)

tk.Button(inner, text="Remover Gestor", command=remover_gestor,
          bg="#F44336", fg="white", width=18).grid(row=6, column=1, pady=4)

lista_gestores = tk.Listbox(inner, height=3, width=60)
lista_gestores.grid(row=7, column=0, columnspan=2, pady=4, sticky="ew", padx=20)

tk.Label(inner, text="Qtd Caixas:", bg="#2c2c3e", fg="white").grid(row=8, column=0)
entry_caixa = tk.Entry(inner, width=10)
entry_caixa.grid(row=9, column=0)

tk.Label(inner, text="Qtd Garçons:", bg="#2c2c3e", fg="white").grid(row=8, column=1)
entry_garcom = tk.Entry(inner, width=10)
entry_garcom.grid(row=9, column=1)

tk.Label(
    inner,
    text="Qtd Atendentes:\n(Para usuários de SmartPOS)",
    bg="#2c2c3e",
    fg="white",
    justify="center"
).grid(row=10, column=0, columnspan=2, pady=(6, 0))

entry_atendente = tk.Entry(inner, width=10)
entry_atendente.grid(row=11, column=0, columnspan=2)

# ÁREA FIXA DOS BOTÕES
# Esta parte fica fora da tela preta, então ela não é escondida quando o resultado aumenta.
area_botoes = tk.Frame(painel_superior, bg="#1e1e2f")
area_botoes.grid(row=1, column=0, sticky="ew", padx=10, pady=(2, 4))
area_botoes.columnconfigure(0, weight=1)

btn_gerar = tk.Button(
    area_botoes,
    text="GERAR USUÁRIOS",
    command=gerar,
    bg="#4CAF50",
    fg="white",
    width=25
)
btn_gerar.grid(row=0, column=0, pady=(0, 5))

botoes_frame = tk.Frame(area_botoes, bg="#1e1e2f")
botoes_frame.grid(row=1, column=0)

btn_copiar = tk.Button(botoes_frame, text="📋 Copiar", command=copiar_texto,
                       bg="#9C27B0", fg="white", width=15)

btn_excel = tk.Button(botoes_frame, text="📊 Excel", command=exportar_excel,
                     bg="#FF9800", fg="white", width=15)

btn_pdf = tk.Button(botoes_frame, text="📄 PDF", command=exportar_pdf,
                   bg="#F44336", fg="white", width=15)

btn_historico = tk.Button(botoes_frame, text="🕘 Histórico", command=mostrar_historico,
                          bg="#3F51B5", fg="white", width=15)

botoes_secundarios = [btn_copiar, btn_excel, btn_pdf, btn_historico]

btn_limpar = tk.Button(area_botoes, text="Limpar Tudo", command=limpar,
                       bg="#607D8B", fg="white", width=20)
btn_limpar.grid(row=2, column=0, pady=(5, 0))


for indice, botao in enumerate(botoes_secundarios):
    botao.grid(row=0, column=indice, padx=8, pady=0)


def atualizar_minimo_painel_superior():
    janela.update_idletasks()
    altura_minima = painel_superior.winfo_reqheight()
    painel_principal.paneconfigure(painel_superior, minsize=altura_minima)


janela.after(200, atualizar_minimo_painel_superior)

# RESULTADO
resultado_frame = tk.Frame(painel_principal, bg="#121212")
resultado_frame.columnconfigure(0, weight=1)
resultado_frame.rowconfigure(0, weight=1)

scroll = tk.Scrollbar(resultado_frame)
scroll.grid(row=0, column=1, sticky="ns")

texto = tk.Text(
    resultado_frame,
    bg="#121212",
    fg="white",
    wrap="word",
    yscrollcommand=scroll.set
)
texto.grid(row=0, column=0, sticky="nsew")
scroll.config(command=texto.yview)


def resultado_visivel():
    return str(resultado_frame) in painel_principal.panes()


def posicionar_resultado_inicial():
    if not resultado_visivel():
        return

    janela.update_idletasks()
    atualizar_minimo_painel_superior()

    altura_total = painel_principal.winfo_height()
    altura_minima_superior = painel_superior.winfo_reqheight()
    altura_resultado = min(420, max(280, int(altura_total * 0.42)))
    altura_superior = max(altura_minima_superior, altura_total - altura_resultado)

    painel_principal.sash_place(0, 0, altura_superior)


def mostrar_resultado():
    if not resultado_visivel():
        painel_principal.add(resultado_frame, minsize=100)
        janela.after_idle(posicionar_resultado_inicial)


def esconder_resultado():
    if resultado_visivel():
        painel_principal.forget(resultado_frame)

# RODAPÉ
rodape = tk.Label(
    janela,
    text="Desenvolvido por Lucas Tesser",
    bg="#1e1e2f",
    fg="#aaaaaa",
    font=("Arial", 9)
)
rodape.grid(row=1, column=0, sticky="ew", pady=(0, 5))


janela.mainloop()
