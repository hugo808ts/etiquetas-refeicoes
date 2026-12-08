import os
import re
import sys
import json
from datetime import date, datetime
import pdfplumber
import win32ui
import win32con
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
from openpyxl import load_workbook
from PIL import Image, ImageDraw, ImageFont, ImageWin, ImageTk

NOME_IMPRESSORA = "ELGIN L42PRO FULL"
FONTE = r"C:\Windows\Fonts\arialbd.ttf"
LARGURA, ALTURA = 460, 320

# Tamanho real da etiqueta e ajustes finos (em mm)
ETIQUETA_LARGURA_MM = 57.5
ETIQUETA_ALTURA_MM = 40.0
AJUSTE_X_MM = 0.0   # negativo = move para a esquerda
AJUSTE_Y_MM = 0.0   # negativo = move para cima
ESCALA = 1.0        # ex.: 0.95 deixa 5% menor

# Arquivo onde fica salva a ordem padrão de impressão
if getattr(sys, "frozen", False):
    PASTA_APP = os.path.dirname(sys.executable)
else:
    PASTA_APP = os.path.dirname(os.path.abspath(__file__))
ARQUIVO_ORDEM = os.path.join(PASTA_APP, "ordem_impressao.json")


def carregar_ordem():
    try:
        with open(ARQUIVO_ORDEM, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return []


def salvar_ordem(nomes):
    ordem = carregar_ordem()
    novos = [n for n in nomes]
    resto = [n for n in ordem if n not in novos]
    with open(ARQUIVO_ORDEM, "w", encoding="utf-8") as f:
        json.dump(novos + resto, f, ensure_ascii=False, indent=1)


def ordenar(itens):
    ordem = carregar_ordem()
    posicao = {nome: i for i, nome in enumerate(ordem)}
    return sorted(itens, key=lambda it: posicao.get(it[0], len(ordem)))


# Itens da planilha que não geram etiqueta
IGNORAR = ["BANDEIJÃO", "BANDEJÃO", "BANDEIJAO", "BANDEJAO"]
LOGO_HEX = "00000000F000000000000000000000000000FFC00001F800000000000000000000000000FFFE00038800000000000000000000000000FFFF80030000000000000000000000000000FFFFC0030000000000000000000020000000FFFFF00600000000000000000000E0000000FFFFF80200000000000000000003E0000000FFFFF808C0000000000000000007E0000000FFFFFC1FE000000000000000001FE0000000FFFFFC3FE000000000000000001FE0000000FF8FFE3FE000000000000000001FE0000000FF07FE7FC003F807FF007F8FE07FFC007F80FF03FE7F800FFC0FFFE07FBFF07FFC03FFE0FF03FE7F803FFC0FFFF07FFFF87FFC07FFF0FF03FE7F007FFC0FFFF87FFFF87FFC0FFFF8FF03FE7F00FFFC0FFFF87FFFFC7FFC1FFFFCFF83FE7F01FFFC0FFFF87FFFFC7FFC1FFFFEFF07FE7E01FFFC0007F87FFFFC7FFC3FE3FEFFFFFC7E03FFFC0003F87FFFFC3FFC3FC1FFFFFFFC7E03FF000003F87FE7FC1FE07F83FFFFFFFC3E03FE0003FFF87FC3FC1FE07F0FFEFFFFF83E07FC000FFFF87F83FC1FE07F1FF8FFFFF03F07FC001FFFF87F83FC1FE07F3FF0FFFFE03F07F8001FFFF87F83FC1FE07FFFC0FFFFC01F07FC003FFFF87F83FC1FE07FFF80FFFF801F07FC003FC7F87F83FC1FE07FFF00FFFE000F03FE007F83F87F83FC1FE07FFC0CFF80000F83FF007F83F87F83FC1FFC7FF81CFF00000783FFFC7F83F87F83FC1FFE7FF07CFF00000781FFFC7FC7F87F83FC1FFC3FFFFCFF000003C1FFFC3FFFF87F83FC1FFC3FFFFCFF000003C0FFFC3FFFF87F83FC1FFC1FFFFCFF000001C07FFC1FFFF87F83FC1FFC0FFFFCFF000000E03FFC1FFFF87F83FC0FFC0FFFFCFF000000601FFC0FFFF87F83FC0FFC03FFF8FF0000003007FC03FBF87F83FC03F800FFE0000000001000000000003000000000000000"


def carregar_logo():
    dados = bytes.fromhex(LOGO_HEX)
    logo = Image.frombytes("1", (144, 37), dados)
    return Image.eval(logo.convert("L"), lambda p: 255 - p)


# ---------- leitura do PDF (modelo UCCI) ----------

def limpar(texto):
    return " ".join(str(texto or "").split())


def ler_pedido(caminho_pdf):
    with pdfplumber.open(caminho_pdf) as pdf:
        linhas = pdf.pages[0].extract_tables()[0]

    unidade, data, refeicao = "", "", ""
    padroes, especificas = [], []
    envio = {}
    variados = []
    col_var_obs = col_var_qtd = None
    fim_refeicoes = False
    lendo_espec = False
    cabecalho = None

    def ler_especifica(celulas):
        nome, qtd = celulas[col_espec], celulas[col_qtd_espec]
        if nome and qtd.isdigit() and int(qtd) > 0:
            especificas.append((nome.upper(), int(qtd)))

    for linha in linhas:
        celulas = [limpar(c) for c in linha]

        if not unidade and len(celulas) > 4 and celulas[1] and "PLANILHA" in celulas[4]:
            unidade = celulas[1]

        if not data:
            for i, c in enumerate(celulas):
                if re.fullmatch(r"\d{2}/\d{2}/\d{4}", c):
                    data = c
                    refeicao = celulas[i + 1]
                    break

        if "PADRÃO" in celulas and "ESPECÍFICAS" in celulas:
            cabecalho = celulas
            col_padrao = cabecalho.index("PADRÃO")
            col_qtd_padrao = col_padrao + 1
            col_espec = cabecalho.index("ESPECÍFICAS")
            col_qtd_espec = cabecalho.index("QUANT.", col_espec)
            continue

        if fim_refeicoes:
            # específicas que passam da linha TOTAL: continua lendo até o quadro "ITENS PARA ENVIO"
            if lendo_espec and any("ITENS PARA ENVIO" in c.upper() for c in celulas):
                lendo_espec = False
            if lendo_espec:
                ler_especifica(celulas)
                continue
            # quadro "ITENS PARA ENVIO": nome e quantidade são as 2 primeiras células preenchidas
            preenchidas = [c for c in celulas if c]
            if len(preenchidas) >= 2 and preenchidas[0].upper() in ITENS_ENVIO and preenchidas[1].isdigit():
                envio[preenchidas[0].upper()] = int(preenchidas[1])
            # quadro "ITENS VARIADOS": só mingau, suco e misto viram etiqueta (nome + observação)
            primeira = celulas[1].upper() if len(celulas) > 1 else ""
            if primeira.startswith("PEDIDOS ITENS"):
                col_var_obs = celulas.index("OBSERVAÇÃO")
                col_var_qtd = celulas.index("QUANT.")
            elif primeira.startswith("PEDIDOS"):   # quadro seguinte (gêneros alimentícios): para de ler
                col_var_qtd = None
            elif col_var_qtd is not None and any(p in primeira for p in IMPRIMIR_VARIADOS):
                qtd = celulas[col_var_qtd]
                if qtd.isdigit() and int(qtd) > 0:
                    nome = f"{primeira} {celulas[col_var_obs]}".strip().upper()
                    variados.append((nome, int(qtd)))
            continue

        if cabecalho is None:
            continue
        if celulas[col_padrao] == "TOTAL":
            fim_refeicoes = True
            lendo_espec = True
            ler_especifica(celulas)   # a própria linha TOTAL pode ter uma específica ao lado
            continue

        nome, qtd = celulas[col_padrao], celulas[col_qtd_padrao]
        if nome and qtd.isdigit() and int(qtd) > 0:
            padroes.append((nome.upper(), int(qtd)))
        ler_especifica(celulas)

    # sobremesa pastosa: 1 etiqueta só, com a quantidade no nome
    if envio.get("SOBREMESA PASTOSA"):
        variados.append((f"SOBREMESA PASTOSA {envio['SOBREMESA PASTOSA']}", 1))
    return unidade.upper(), data, refeicao.upper(), padroes + especificas + variados, envio


IMPRIMIR_VARIADOS = ("MINGAU", "SUCO", "MISTO")


ITENS_ENVIO = {"KIT TALHER", "COLHER", "SALADA NORMAL", "SALADA BRANDA",
               "SOBREMESA PADRÃO", "SOBREMESA PASTOSA"}
CAMPOS_ENVIO = ["SALADA", "BRANDA", "FRUTA", "DOCE", "TALHER", "COLHER"]


def campos_envio(envio, data):
    """Converte o quadro do PDF nos campos da etiqueta de envio.
    Segunda, sábado e domingo a sobremesa padrão vai no DOCE; nos outros dias, na FRUTA."""
    if not envio:
        return {c: "" for c in CAMPOS_ENVIO}
    # sobremesa pastosa vai nas etiquetas comuns; sobremesa DM é ignorada
    sobremesa = str(envio.get("SOBREMESA PADRÃO", 0))
    try:
        dia_doce = datetime.strptime(data, "%d/%m/%Y").weekday() in (0, 5, 6)
    except ValueError:
        dia_doce = False
    return {
        "SALADA": str(envio.get("SALADA NORMAL", 0)),
        "BRANDA": str(envio.get("SALADA BRANDA", 0)),
        "FRUTA": "0" if dia_doce else sobremesa,
        "DOCE": sobremesa if dia_doce else "0",
        "TALHER": str(envio.get("KIT TALHER", 0)),
        "COLHER": str(envio.get("COLHER", 0)),
    }


# ---------- leitura do Excel (modelo requisição UAI) ----------

def texto(valor):
    return " ".join(str(valor or "").split())


def formatar_data(valor):
    if isinstance(valor, (datetime, date)):
        return valor.strftime("%d/%m/%Y")
    return texto(valor)


def blocos_da_aba(aba):
    """Acha os blocos ALMOÇO/JANTAR de uma aba e devolve {refeicao: dados}."""
    linhas = list(aba.iter_rows(values_only=True))
    inicios = []
    for i, linha in enumerate(linhas):
        for celula in linha:
            t = texto(celula).upper()
            if t in ("ALMOÇO", "ALMOCO", "JANTAR", "CEIA", "CAFÉ DA MANHÃ", "LANCHE"):
                inicios.append((i, t))
    blocos = {}
    data_anterior = ""
    for n, (inicio, refeicao) in enumerate(inicios):
        fim = inicios[n + 1][0] if n + 1 < len(inicios) else len(linhas)
        unidade, data, itens = "", "", []
        col_qtd = []
        lendo = False
        quadro = False
        for linha in linhas[inicio:fim]:
            celulas = list(linha)
            primeira = texto(celulas[0]).upper() if celulas else ""
            if primeira.startswith("DATA"):
                for c in celulas[1:5]:
                    if c not in (None, "") and not texto(c).endswith(":"):
                        data = formatar_data(c)
                        break
            if primeira.startswith("UNIDADE"):
                for c in celulas[1:5]:
                    if c not in (None, "") and not texto(c).endswith(":"):
                        unidade = texto(c)
                        break
            if primeira == "QTDE":
                col_qtd = [i for i, c in enumerate(celulas[:9]) if texto(c).upper() == "QTDE"]
                lendo = True
                continue
            if primeira.startswith("TOTAL"):
                lendo = False
                quadro = True
                continue
            if primeira.startswith("ASSINATURA"):
                quadro = False
            if quadro:
                # quadro de baixo: quantidade na coluna B, descrição na coluna E
                qtd = celulas[1] if len(celulas) > 1 else None
                nome = texto(celulas[4]) if len(celulas) > 4 else ""
                if isinstance(qtd, str) and qtd.strip().isdigit():
                    qtd = int(qtd)
                if nome and isinstance(qtd, (int, float)) and qtd > 0 and not any(p in nome.upper() for p in IGNORAR):
                    itens.append((nome.upper(), int(qtd)))
            if lendo:
                for i in col_qtd:
                    qtd = celulas[i] if i < len(celulas) else None
                    nome = texto(celulas[i + 1]) if i + 1 < len(celulas) else ""
                    if isinstance(qtd, str) and qtd.strip().isdigit():
                        qtd = int(qtd)
                    if any(p in nome.upper() for p in IGNORAR):
                        continue
                    if nome and isinstance(qtd, (int, float)) and qtd > 0:
                        itens.append((nome.upper(), int(qtd)))
        if not data:
            data = data_anterior
        data_anterior = data
        blocos[refeicao] = {"unidade": unidade.upper(), "data": data, "itens": itens}
    return blocos


def ler_excel(caminho):
    livro = load_workbook(caminho, data_only=True)
    return {aba.title.strip(): blocos_da_aba(aba) for aba in livro.worksheets}


# ---------- desenho e impressão ----------

def quebrar_linhas(desenho, texto, fonte, largura):
    linhas, atual = [], ""
    for palavra in texto.split():
        teste = (atual + " " + palavra).strip()
        if desenho.textlength(teste, font=fonte) <= largura:
            atual = teste
        else:
            if atual:
                linhas.append(atual)
            atual = palavra
    if atual:
        linhas.append(atual)
    return linhas


def escrever(desenho, texto, caixa, tamanho_max):
    x1, y1, x2, y2 = caixa
    largura, altura = x2 - x1, y2 - y1
    for tamanho in range(tamanho_max, 9, -1):
        fonte = ImageFont.truetype(FONTE, tamanho)
        linhas = quebrar_linhas(desenho, texto, fonte, largura)
        altura_linha = int(tamanho * 1.15)
        if len(linhas) * altura_linha <= altura and all(desenho.textlength(l, font=fonte) <= largura for l in linhas):
            break
    y = y1 + (altura - len(linhas) * altura_linha) // 2
    for linha in linhas:
        x = x1 + (largura - desenho.textlength(linha, font=fonte)) // 2
        desenho.text((x, y), linha, font=fonte, fill=0)
        y += altura_linha


def montar_etiqueta(logo, unidade, refeicao, item, data):
    img = Image.new("L", (LARGURA, ALTURA), 255)
    desenho = ImageDraw.Draw(img)
    img.paste(logo, (12, 14))
    escrever(desenho, f"UNIDADE: {unidade}", (165, 12, 450, 52), 28)
    escrever(desenho, f"REFEIÇÃO: {refeicao}", (10, 62, 450, 100), 32)
    escrever(desenho, item, (10, 105, 450, 215), 40)
    escrever(desenho, f"DATA DE PRODUÇÃO: {data}", (10, 222, 450, 256), 26)
    escrever(desenho, "RECOMENDAMOS CONSUMO IMEDIATO", (10, 264, 450, 300), 24)
    return img.convert("RGB")


def escrever_esquerda(desenho, texto, caixa, tamanho_max):
    x1, y1, x2, y2 = caixa
    for tamanho in range(tamanho_max, 9, -1):
        fonte = ImageFont.truetype(FONTE, tamanho)
        if desenho.textlength(texto, font=fonte) <= x2 - x1:
            break
    y = y1 + (y2 - y1 - int(tamanho * 1.15)) // 2
    desenho.text((x1, y), texto, font=fonte, fill=0)


def montar_etiqueta_envio(logo, unidade, campos):
    img = Image.new("L", (LARGURA, ALTURA), 255)
    desenho = ImageDraw.Draw(img)
    img.paste(logo, (12, 14))
    escrever(desenho, f"UNIDADE: {unidade}", (165, 12, 450, 52), 28)
    for i, rotulo in enumerate(CAMPOS_ENVIO):
        y = 60 + i * 42
        escrever_esquerda(desenho, f"{rotulo}: {campos.get(rotulo, '')}", (20, y, 450, y + 42), 32)
    return img.convert("RGB")


def imprimir(etiquetas, nome_trabalho):
    dc = win32ui.CreateDC()
    dc.CreatePrinterDC(NOME_IMPRESSORA)
    dpi_x = dc.GetDeviceCaps(win32con.LOGPIXELSX)
    dpi_y = dc.GetDeviceCaps(win32con.LOGPIXELSY)
    largura = round(ETIQUETA_LARGURA_MM / 25.4 * dpi_x * ESCALA)
    altura = round(ETIQUETA_ALTURA_MM / 25.4 * dpi_y * ESCALA)
    x = round(AJUSTE_X_MM / 25.4 * dpi_x)
    y = round(AJUSTE_Y_MM / 25.4 * dpi_y)
    dc.StartDoc(nome_trabalho)
    for img in etiquetas:
        dc.StartPage()
        ImageWin.Dib(img).draw(dc.GetHandleOutput(), (x, y, x + largura, y + altura))
        dc.EndPage()
    dc.EndDoc()
    dc.DeleteDC()


# ---------- janela ----------

# Paleta: cinza-inox de cozinha industrial + vermelho Picante só nas ações principais
COR_FUNDO = "#E9EDF1"
COR_SUPERFICIE = "#FFFFFF"
COR_TINTA = "#1D2430"
COR_APAGADO = "#5B6573"
COR_LINHA = "#D3D9E0"
COR_ZEBRA = "#F5F7F9"
COR_VERMELHO = "#C8102E"
COR_VERMELHO_ESCURO = "#9C0C23"
COR_SELECAO = "#FBE1E6"
FONTE_UI = "Segoe UI"
PREVIA = (276, 192)        # prévia da etiqueta comum na tela
PREVIA_ENVIO = (190, 132)  # prévia da etiqueta de envio (menor, dentro do quadro)


def logo_vermelho():
    logo = carregar_logo()
    branco = Image.new("RGB", logo.size, COR_SUPERFICIE)
    vermelho = Image.new("RGB", logo.size, COR_VERMELHO)
    return Image.composite(branco, vermelho, logo)


def configurar_estilo(janela):
    janela.configure(bg=COR_FUNDO)
    estilo = ttk.Style(janela)
    estilo.theme_use("clam")
    base = (FONTE_UI, 10)
    estilo.configure(".", background=COR_FUNDO, foreground=COR_TINTA, font=base,
                     bordercolor=COR_LINHA, lightcolor=COR_LINHA, darkcolor=COR_LINHA, focuscolor=COR_VERMELHO)
    estilo.configure("Superficie.TFrame", background=COR_SUPERFICIE)
    estilo.configure("Topo.TFrame", background=COR_SUPERFICIE)
    estilo.configure("Topo.TLabel", background=COR_SUPERFICIE, foreground=COR_TINTA, font=(FONTE_UI, 16, "bold"))
    estilo.configure("Resumo.TLabel", background=COR_SUPERFICIE, foreground=COR_APAGADO, font=(FONTE_UI, 10))
    estilo.configure("Secao.TLabel", foreground=COR_TINTA, font=(FONTE_UI, 11, "bold"))
    estilo.configure("Apagado.TLabel", foreground=COR_APAGADO)
    estilo.configure("Total.TLabel", foreground=COR_TINTA, font=(FONTE_UI, 11, "bold"))
    estilo.configure("Card.TLabelframe", background=COR_SUPERFICIE, bordercolor=COR_LINHA, relief="solid", borderwidth=1)
    estilo.configure("Card.TLabelframe.Label", background=COR_SUPERFICIE, foreground=COR_TINTA, font=(FONTE_UI, 11, "bold"))
    estilo.configure("Card.TLabel", background=COR_SUPERFICIE)
    estilo.configure("Card.TCheckbutton", background=COR_SUPERFICIE)

    estilo.configure("TButton", background=COR_SUPERFICIE, foreground=COR_TINTA, padding=(10, 6),
                     relief="flat", borderwidth=1)
    estilo.map("TButton", background=[("pressed", COR_LINHA), ("active", COR_ZEBRA)],
               bordercolor=[("focus", COR_VERMELHO)])
    estilo.configure("Ferramenta.TButton", padding=(8, 4), anchor="w")
    estilo.configure("Principal.TButton", background=COR_VERMELHO, foreground="white",
                     font=(FONTE_UI, 13, "bold"), padding=(16, 12), bordercolor=COR_VERMELHO)
    estilo.map("Principal.TButton",
               background=[("disabled", "#E3A9B3"), ("pressed", COR_VERMELHO_ESCURO), ("active", COR_VERMELHO_ESCURO)],
               foreground=[("disabled", "white")], bordercolor=[("focus", COR_TINTA)])
    estilo.configure("Secundario.TButton", foreground=COR_VERMELHO, font=(FONTE_UI, 12, "bold"),
                     padding=(16, 11), bordercolor=COR_VERMELHO, lightcolor=COR_VERMELHO, darkcolor=COR_VERMELHO)
    estilo.map("Secundario.TButton", background=[("pressed", COR_SELECAO), ("active", "#FDF1F3")],
               foreground=[("disabled", COR_LINHA)], bordercolor=[("disabled", COR_LINHA)])
    estilo.configure("Abrir.TButton", background=COR_FUNDO, bordercolor=COR_APAGADO,
                     lightcolor=COR_FUNDO, darkcolor=COR_FUNDO,
                     font=(FONTE_UI, 11, "bold"), padding=(14, 8))
    estilo.map("Abrir.TButton", background=[("pressed", COR_LINHA), ("active", COR_LINHA)])

    estilo.configure("TEntry", fieldbackground=COR_SUPERFICIE, padding=(6, 4))
    estilo.map("TEntry", bordercolor=[("focus", COR_VERMELHO)], lightcolor=[("focus", COR_VERMELHO)])
    estilo.configure("TSpinbox", fieldbackground=COR_SUPERFICIE, padding=(6, 4), arrowsize=12)
    estilo.configure("TCheckbutton", padding=(2, 4))

    estilo.configure("Treeview", background=COR_SUPERFICIE, fieldbackground=COR_SUPERFICIE,
                     foreground=COR_TINTA, rowheight=26, font=(FONTE_UI, 10), borderwidth=0)
    estilo.map("Treeview", background=[("selected", COR_SELECAO)], foreground=[("selected", COR_TINTA)])
    estilo.configure("Treeview.Heading", background=COR_FUNDO, foreground=COR_APAGADO,
                     font=(FONTE_UI, 9, "bold"), relief="flat", padding=(6, 5))
    estilo.map("Treeview.Heading", background=[("active", COR_FUNDO)])


class App:
    def __init__(self, janela):
        self.janela = janela
        self.pedidos = []   # cada pedido: nome, unidade, refeicao, data, itens, envio, qtd_envio
        self.atual = None
        self.itens = []
        self.logo = carregar_logo()
        janela.title("Etiquetas Picante")
        altura = min(960, janela.winfo_screenheight() - 80)   # usa a tela toda que der
        largura = min(1320, janela.winfo_screenwidth() - 40)
        janela.geometry(f"{largura}x{altura}+20+10")
        janela.minsize(980, 760)
        configurar_estilo(janela)

        # ----- topo: marca, resumo e abrir pedidos -----
        topo = ttk.Frame(janela, style="Topo.TFrame", padding=(18, 12))
        topo.pack(fill="x")
        tk.Frame(janela, bg=COR_VERMELHO, height=3).pack(fill="x")
        self._logo_topo = ImageTk.PhotoImage(logo_vermelho())
        tk.Label(topo, image=self._logo_topo, bg=COR_SUPERFICIE).pack(side="left")
        ttk.Label(topo, text="Etiquetas", style="Topo.TLabel").pack(side="left", padx=(12, 0))
        self.resumo_geral = ttk.Label(topo, text="Nenhum pedido aberto", style="Resumo.TLabel")
        self.resumo_geral.pack(side="left", padx=(16, 0), pady=(4, 0))
        ttk.Button(topo, text="Abrir pedidos (PDF ou Excel)", style="Abrir.TButton",
                   command=self.escolher_arquivo).pack(side="right")

        corpo = ttk.Frame(janela, padding=(18, 14, 18, 0))
        corpo.pack(fill="both", expand=True)

        # ----- pedidos carregados -----
        cab_pedidos = ttk.Frame(corpo)
        cab_pedidos.pack(fill="x")
        ttk.Label(cab_pedidos, text="Pedidos abertos", style="Secao.TLabel").pack(side="left")
        ttk.Button(cab_pedidos, text="Remover pedido", command=self.remover_pedido).pack(side="right")
        self.tabela_pedidos = self.criar_tabela(
            corpo, (("unidade", "Unidade", 260, "w"), ("refeicao", "Refeição", 160, "w"),
                    ("data", "Data", 120, "center"), ("etiq", "Etiquetas", 100, "e")), altura=3)
        self.tabela_pedidos.master.pack(fill="x", pady=(6, 12))
        self.tabela_pedidos.bind("<<TreeviewSelect>>", lambda e: self.selecionar_pedido())

        # ----- dados do pedido selecionado -----
        campos = ttk.Frame(corpo)
        campos.pack(fill="x", pady=(0, 10))
        self.unidade = tk.StringVar()
        self.refeicao = tk.StringVar()
        self.data = tk.StringVar()
        for rotulo, var, largura in (("Unidade", self.unidade, 22), ("Refeição", self.refeicao, 14), ("Data", self.data, 12)):
            ttk.Label(campos, text=rotulo, style="Apagado.TLabel").pack(side="left")
            ttk.Entry(campos, textvariable=var, width=largura, font=(FONTE_UI, 11)).pack(side="left", padx=(6, 18))

        # ----- meio: itens | ferramentas | prévia -----
        meio = ttk.Frame(corpo)
        meio.pack(fill="both", expand=True)

        coluna_itens = ttk.Frame(meio)
        coluna_itens.pack(side="left", fill="both", expand=True)
        cab_itens = ttk.Frame(coluna_itens)
        cab_itens.pack(fill="x")
        ttk.Label(cab_itens, text="Etiquetas do pedido", style="Secao.TLabel").pack(side="left")
        self.total = ttk.Label(cab_itens, text="", style="Total.TLabel")
        self.total.pack(side="right")
        self.lista = self.criar_tabela(coluna_itens, (("qtd", "Qtd", 60, "e"), ("item", "Item", 420, "w")), altura=6)
        self.lista.master.pack(fill="both", expand=True, pady=(6, 0))
        self.lista.bind("<<TreeviewSelect>>", lambda e: self.atualizar_previa())
        self.lista.bind("<Double-1>", lambda e: self.alterar_quantidade())
        self.lista.bind("<Delete>", lambda e: self.excluir_item())

        # barra de ferramentas da lista: ordem | edição | ordem padrão
        botoes = ttk.Frame(meio)
        botoes.pack(side="bottom", fill="x", pady=(8, 0), before=coluna_itens)
        grupos = ((("⏫ Topo", lambda: self.mover("topo")), ("▲ Subir", lambda: self.mover(-1)),
                   ("▼ Descer", lambda: self.mover(1)), ("⏬ Fim", lambda: self.mover("fim"))),
                  (("➕ Adicionar", self.adicionar_item), ("✏ Quantidade", self.alterar_quantidade),
                   ("✖ Excluir", self.excluir_item)),
                  (("Salvar ordem padrão", self.salvar_ordem_padrao),))
        for n, grupo in enumerate(grupos):
            if n:
                ttk.Separator(botoes, orient="vertical").pack(side="left", fill="y", padx=10, pady=4)
            for texto_botao, acao in grupo:
                ttk.Button(botoes, text=texto_botao, style="Ferramenta.TButton", width=-1,
                           command=acao).pack(side="left", padx=(0, 4))

        coluna_previa = ttk.Frame(meio, padding=(14, 0, 0, 0))
        coluna_previa.pack(side="left", fill="y")
        ttk.Label(coluna_previa, text="Prévia da etiqueta", style="Secao.TLabel").pack(anchor="w")
        self.previa_item = self.criar_previa(coluna_previa)

        # ----- etiqueta de envio: coluna compacta à direita, para a lista ganhar altura -----
        quadro_envio = ttk.LabelFrame(meio, text=" Etiqueta de envio ", style="Card.TLabelframe", padding=(8, 4))
        quadro_envio.pack(side="left", fill="y", padx=(14, 0))
        self.envio = {c: tk.StringVar() for c in CAMPOS_ENVIO}
        for i, rotulo in enumerate(CAMPOS_ENVIO):
            linha, coluna = divmod(i, 2)   # pares: salada/branda, fruta/doce, talher/colher
            ttk.Label(quadro_envio, text=rotulo.capitalize(), style="Card.TLabel").grid(
                row=linha, column=coluna * 2, sticky="e", padx=(4, 4), pady=2)
            ttk.Entry(quadro_envio, textvariable=self.envio[rotulo], width=6, font=(FONTE_UI, 10)).grid(
                row=linha, column=coluna * 2 + 1, sticky="w")
        ttk.Label(quadro_envio, text="Cópias", style="Card.TLabel").grid(
            row=3, column=0, sticky="e", padx=(4, 4), pady=2)
        self.qtd_envio = tk.StringVar(value="1")
        ttk.Spinbox(quadro_envio, from_=0, to=20, textvariable=self.qtd_envio, width=4,
                    font=(FONTE_UI, 10)).grid(row=3, column=1, sticky="w")
        self.previa_envio = self.criar_previa(quadro_envio, PREVIA_ENVIO)
        self.previa_envio.grid(row=4, column=0, columnspan=4, pady=(6, 2))

        # ----- rodapé: impressão -----
        rodape = ttk.Frame(janela, padding=(18, 12, 18, 16))
        rodape.pack(side="bottom", fill="x", before=corpo)
        self.teste = tk.BooleanVar(value=False)
        ttk.Checkbutton(rodape, text="Modo teste: imprimir só 1 de cada", variable=self.teste).pack(side="left")
        self.botao_todos = ttk.Button(rodape, text="Imprimir todos", style="Secundario.TButton",
                                      state="disabled", command=self.imprimir_todos)
        self.botao_todos.pack(side="right")
        self.botao_imprimir = ttk.Button(rodape, text="Imprimir este pedido", style="Principal.TButton",
                                         state="disabled", command=self.imprimir_atual)
        self.botao_imprimir.pack(side="right", padx=(0, 10))

        for var in (self.unidade, self.refeicao, self.data, *self.envio.values()):
            var.trace_add("write", lambda *_: self.atualizar_previa())

        for caminho in sys.argv[1:]:
            self.carregar(caminho)
        self.atualizar_pedidos(0)

    # ----- peças da tela -----

    def criar_tabela(self, pai, colunas, altura=None):
        moldura = tk.Frame(pai, bg=COR_LINHA, padx=1, pady=1)   # borda fina de 1px
        tabela = ttk.Treeview(moldura, columns=[c[0] for c in colunas], show="headings",
                              selectmode="browse", height=altura or 10)
        for chave, titulo, largura, alinhamento in colunas:
            tabela.heading(chave, text=titulo, anchor=alinhamento)
            tabela.column(chave, width=largura, anchor=alinhamento, stretch=(chave in ("unidade", "item")))
        tabela.tag_configure("zebra", background=COR_ZEBRA)
        tabela.tag_configure("vazio", foreground=COR_APAGADO)
        rolagem = ttk.Scrollbar(moldura, orient="vertical", command=tabela.yview)
        tabela.configure(yscrollcommand=rolagem.set)
        rolagem.pack(side="right", fill="y")
        tabela.pack(side="left", fill="both", expand=True)
        return tabela

    def criar_previa(self, pai, tamanho=PREVIA):
        rotulo = tk.Label(pai, bg=COR_SUPERFICIE, highlightthickness=1, highlightbackground=COR_LINHA, bd=0)
        rotulo.tamanho = tamanho
        if tamanho == PREVIA:
            rotulo.pack(pady=(6, 0))
        self.mostrar_imagem(rotulo, None)
        return rotulo

    def mostrar_imagem(self, rotulo, img):
        if img is None:
            img = Image.new("RGB", rotulo.tamanho, COR_SUPERFICIE)
        else:
            img = img.resize(rotulo.tamanho, Image.LANCZOS)
        rotulo.foto = ImageTk.PhotoImage(img)
        rotulo.config(image=rotulo.foto)

    def atualizar_previa(self):
        if not hasattr(self, "previa_envio"):
            return
        unidade = self.unidade.get().strip().upper()
        i = self.item_selecionado()
        nome = self.itens[i if i is not None else 0][0] if self.itens else ""
        etiqueta = None
        if self.atual and nome:
            etiqueta = montar_etiqueta(self.logo, unidade, self.refeicao.get().strip().upper(),
                                       nome, self.data.get().strip())
        self.mostrar_imagem(self.previa_item, etiqueta)
        envio = None
        if self.atual:
            campos = {c: self.envio[c].get().strip().upper() for c in CAMPOS_ENVIO}
            envio = montar_etiqueta_envio(self.logo, unidade, campos)
        self.mostrar_imagem(self.previa_envio, envio)

    # ----- pedidos -----

    def escolher_arquivo(self):
        caminhos = filedialog.askopenfilenames(title="Escolha os pedidos",
                                               filetypes=[("Pedidos", "*.pdf *.xlsx"), ("PDF", "*.pdf"), ("Excel", "*.xlsx")])
        if not caminhos:
            return
        primeiro_novo = len(self.pedidos)
        for caminho in caminhos:
            self.carregar(caminho)
        self.atualizar_pedidos(primeiro_novo)

    def novo_pedido(self, arquivo, unidade, refeicao, data, itens, envio=None):
        self.pedidos.append({
            "nome": f"{unidade or arquivo} | {refeicao} | {data}",
            "arquivo": arquivo,
            "unidade": unidade, "refeicao": refeicao, "data": data,
            "itens": ordenar(itens),
            "envio": campos_envio(envio or {}, data),
            "qtd_envio": "1" if envio else "0",
        })

    def carregar(self, caminho):
        arquivo = os.path.basename(caminho)
        try:
            if caminho.lower().endswith(".pdf"):
                unidade, data, refeicao, itens, envio = ler_pedido(caminho)
                self.novo_pedido(arquivo, unidade, refeicao, data, itens, envio)
            elif caminho.lower().endswith(".xlsx"):
                # cada aba/refeição escolhida vira um pedido separado
                blocos = [(aba, nome, b) for aba, bs in ler_excel(caminho).items() for nome, b in bs.items()]
                com_itens = [x for x in blocos if x[2]["itens"]] or blocos[:1]
                if len(com_itens) > 1:   # ex.: planilha com todos os dias do mês
                    com_itens = self.escolher_blocos(arquivo, com_itens)
                for aba, nome, b in com_itens:
                    self.novo_pedido(f"{arquivo} ({aba})", b["unidade"], nome, b["data"], b["itens"])
            else:
                messagebox.showwarning("Atenção", f"{arquivo}\nEscolha um arquivo PDF ou Excel (.xlsx).")
        except Exception as erro:
            messagebox.showerror("Erro", f"Não consegui ler o arquivo {arquivo}:\n{erro}")

    def escolher_blocos(self, arquivo, blocos):
        """Janela para marcar quais abas/refeições do Excel abrir. Já vem marcado o que é de hoje."""
        hoje = date.today().strftime("%d/%m/%Y")
        escolhidos = []
        dialogo = tk.Toplevel(self.janela)
        dialogo.title("Escolha as refeições")
        dialogo.configure(bg=COR_FUNDO)
        dialogo.transient(self.janela)
        dialogo.grab_set()
        quadro = ttk.Frame(dialogo, padding=16)
        quadro.pack(fill="both", expand=True)
        ttk.Label(quadro, text=arquivo, style="Secao.TLabel").pack(anchor="w")
        ttk.Label(quadro, text="Marque as refeições que quer abrir. Clique de novo para desmarcar.",
                  style="Apagado.TLabel").pack(anchor="w", pady=(2, 8))
        moldura = tk.Frame(quadro, bg=COR_LINHA, padx=1, pady=1)
        moldura.pack(fill="both", expand=True)
        lista = tk.Listbox(moldura, selectmode="multiple", height=min(16, len(blocos)), width=58,
                           font=(FONTE_UI, 11), activestyle="none", bd=0, highlightthickness=0,
                           selectbackground=COR_SELECAO, selectforeground=COR_TINTA, exportselection=False)
        rolagem = ttk.Scrollbar(moldura, orient="vertical", command=lista.yview)
        lista.configure(yscrollcommand=rolagem.set)
        rolagem.pack(side="right", fill="y")
        lista.pack(side="left", fill="both", expand=True)
        for i, (aba, nome, b) in enumerate(blocos):
            total = sum(q for _, q in b["itens"])
            data_bloco = b["data"] or "sem data"
            lista.insert("end", f"  Aba {aba}   |   {nome}   |   {data_bloco}   |   {total} etiquetas")
            if b["data"] == hoje:
                lista.selection_set(i)
        marcados = lista.curselection()
        if marcados:
            lista.see(marcados[0])

        def confirmar():
            escolhidos.extend(blocos[i] for i in lista.curselection())
            dialogo.destroy()

        botoes = ttk.Frame(quadro)
        botoes.pack(fill="x", pady=(12, 0))
        ttk.Button(botoes, text="Abrir marcadas", style="Principal.TButton", command=confirmar).pack(side="right")
        ttk.Button(botoes, text="Cancelar", command=dialogo.destroy).pack(side="right", padx=(0, 8))
        ttk.Button(botoes, text="Limpar", command=lambda: lista.selection_clear(0, "end")).pack(side="left")
        dialogo.bind("<Return>", lambda e: confirmar())
        dialogo.bind("<Escape>", lambda e: dialogo.destroy())
        self.janela.wait_window(dialogo)
        return escolhidos

    def atualizar_resumo(self):
        if not self.pedidos:
            self.resumo_geral.config(text="Nenhum pedido aberto")
            return
        total = sum(q for p in self.pedidos for _, q in p["itens"])
        n = len(self.pedidos)
        self.resumo_geral.config(text=f"{n} pedido{'s' if n > 1 else ''} aberto{'s' if n > 1 else ''}, {total} etiquetas")

    def atualizar_pedidos(self, selecionar=None):
        tabela = self.tabela_pedidos
        tabela.delete(*tabela.get_children())
        for i, p in enumerate(self.pedidos):
            tabela.insert("", "end", iid=str(i), tags=("zebra",) if i % 2 else (),
                          values=(p["unidade"] or p["arquivo"], p["refeicao"], p["data"],
                                  sum(q for _, q in p["itens"])))
        self.atualizar_resumo()
        self.botao_todos.config(state="normal" if self.pedidos else "disabled")
        if not self.pedidos:
            self.atual = None
            self.mostrar_pedido(None)
            return
        if selecionar is not None:
            selecionar = max(0, min(selecionar, len(self.pedidos) - 1))
            self.atual = None
            self.mostrar_pedido(self.pedidos[selecionar])
            tabela.selection_set(str(selecionar))
            tabela.see(str(selecionar))

    def guardar_atual(self):
        """Copia o que está nos campos da tela para o pedido selecionado."""
        p = self.atual
        if not p:
            return
        p["unidade"] = self.unidade.get().strip().upper()
        p["refeicao"] = self.refeicao.get().strip().upper()
        p["data"] = self.data.get().strip()
        p["envio"] = {c: self.envio[c].get().strip().upper() for c in CAMPOS_ENVIO}
        p["qtd_envio"] = self.qtd_envio.get().strip()

    def mostrar_pedido(self, p):
        self.atual = None   # evita que as prévias desenhem no meio da troca
        self.unidade.set(p["unidade"] if p else "")
        self.refeicao.set(p["refeicao"] if p else "")
        self.data.set(p["data"] if p else "")
        for c in CAMPOS_ENVIO:
            self.envio[c].set(p["envio"][c] if p else "")
        self.qtd_envio.set(p["qtd_envio"] if p else "1")
        self.atual = p
        self.itens = p["itens"] if p else []
        self.atualizar_lista()

    def pedido_selecionado(self):
        selecao = self.tabela_pedidos.selection()
        return int(selecao[0]) if selecao and self.pedidos else None

    def selecionar_pedido(self):
        i = self.pedido_selecionado()
        if i is None or self.pedidos[i] is self.atual:
            return
        self.guardar_atual()
        self.mostrar_pedido(self.pedidos[i])

    def remover_pedido(self):
        i = self.pedido_selecionado()
        if i is None:
            return
        if messagebox.askyesno("Remover", f"Tirar o pedido da lista?\n{self.pedidos[i]['nome']}"):
            self.pedidos.pop(i)
            self.atual = None
            self.atualizar_pedidos(i)

    # ----- itens do pedido selecionado -----

    def item_selecionado(self):
        selecao = self.lista.selection()
        return int(selecao[0]) if selecao and self.itens else None

    def atualizar_lista(self, selecionado=None):
        self.lista.delete(*self.lista.get_children())
        self.botao_imprimir.config(state="normal" if self.atual else "disabled")
        if self.atual:
            # mantém a contagem da tabela de pedidos em dia
            i = self.pedidos.index(self.atual)
            if self.tabela_pedidos.exists(str(i)):
                self.tabela_pedidos.set(str(i), "etiq", sum(q for _, q in self.itens))
            self.atualizar_resumo()
        if not self.itens:
            texto_vazio = "Nenhum item. Use Adicionar para incluir manualmente." if self.atual \
                else "Abra um ou mais pedidos para começar."
            self.lista.insert("", "end", iid="vazio", values=("", texto_vazio), tags=("vazio",))
            self.total.config(text="")
            self.atualizar_previa()
            return
        for i, (nome, qtd) in enumerate(self.itens):
            self.lista.insert("", "end", iid=str(i), values=(qtd, nome), tags=("zebra",) if i % 2 else ())
        self.total.config(text=f"{sum(q for _, q in self.itens)} etiquetas")
        if selecionado is not None:
            self.lista.selection_set(str(selecionado))
            self.lista.see(str(selecionado))
        self.atualizar_previa()

    def mover(self, passo):
        i = self.item_selecionado()
        if i is None:
            return
        item = self.itens.pop(i)
        if passo == "topo":
            novo = 0
        elif passo == "fim":
            novo = len(self.itens)
        else:
            novo = max(0, min(len(self.itens), i + passo))
        self.itens.insert(novo, item)
        self.atualizar_lista(novo)

    def adicionar_item(self):
        if not self.atual:
            messagebox.showinfo("Adicionar item", "Abra ou selecione um pedido primeiro.")
            return
        nome = simpledialog.askstring("Adicionar item", "Nome do item:", parent=self.janela)
        if not nome or not nome.strip():
            return
        qtd = simpledialog.askinteger("Adicionar item", f"Quantidade de {nome.strip().upper()}:",
                                      parent=self.janela, minvalue=1, initialvalue=1)
        if not qtd:
            return
        i = self.item_selecionado()
        posicao = i + 1 if i is not None else len(self.itens)
        self.itens.insert(posicao, (" ".join(nome.split()).upper(), qtd))
        self.atualizar_lista(posicao)

    def alterar_quantidade(self):
        i = self.item_selecionado()
        if i is None:
            messagebox.showinfo("Quantidade", "Clique primeiro no item que quer alterar.")
            return
        nome, qtd = self.itens[i]
        nova = simpledialog.askinteger("Alterar quantidade", f"Nova quantidade de {nome}:",
                                       parent=self.janela, minvalue=0, initialvalue=qtd)
        if nova is None:
            return
        if nova == 0:
            self.itens.pop(i)
            self.atualizar_lista()
        else:
            self.itens[i] = (nome, nova)
            self.atualizar_lista(i)

    def excluir_item(self):
        i = self.item_selecionado()
        if i is None:
            messagebox.showinfo("Excluir", "Clique primeiro no item que quer excluir.")
            return
        nome, qtd = self.itens[i]
        if messagebox.askyesno("Excluir", f"Tirar {qtd}x {nome} da impressão?"):
            self.itens.pop(i)
            self.atualizar_lista(min(i, len(self.itens) - 1) if self.itens else None)

    def salvar_ordem_padrao(self):
        if not self.itens:
            return
        salvar_ordem([nome for nome, _ in self.itens])
        messagebox.showinfo("Ordem salva", "Essa ordem será usada automaticamente nos próximos pedidos.")

    # ----- impressão -----

    def contar(self, p):
        """Devolve (itens, qtd_envio) já considerando o modo teste."""
        itens = p["itens"]
        qtd_envio = int(p["qtd_envio"]) if p["qtd_envio"].isdigit() else 0
        if self.teste.get():
            itens = [(nome, 1) for nome, _ in itens]
            qtd_envio = min(qtd_envio, 1)
        return itens, qtd_envio

    def resumo(self, p):
        itens, qtd_envio = self.contar(p)
        texto_resumo = f"{p['unidade']} | {p['refeicao']} | {p['data']}: {sum(q for _, q in itens)} etiquetas"
        if qtd_envio:
            texto_resumo += f" + {qtd_envio} de envio"
        return texto_resumo

    def imprimir_pedido(self, p, logo):
        itens, qtd_envio = self.contar(p)
        etiquetas = []
        for nome, qtd in itens:
            img = montar_etiqueta(logo, p["unidade"], p["refeicao"], nome, p["data"])
            etiquetas.extend([img] * qtd)
        if qtd_envio:
            etiquetas.extend([montar_etiqueta_envio(logo, p["unidade"], p["envio"])] * qtd_envio)
        if etiquetas:
            imprimir(etiquetas, f"Pedido {p['unidade']} {p['refeicao']} {p['data']}")

    def imprimir_lista(self, pedidos):
        self.guardar_atual()
        if not messagebox.askyesno("Confirmar", "Imprimir?\n\n" + "\n".join(self.resumo(p) for p in pedidos)):
            return
        for p in pedidos:
            try:
                self.imprimir_pedido(p, self.logo)
            except Exception as erro:
                messagebox.showerror("Erro", f"Falha ao imprimir {p['nome']}:\n{erro}")
                return
        messagebox.showinfo("Pronto", f"{len(pedidos)} pedido(s) enviado(s) para a impressora.")

    def imprimir_atual(self):
        if self.atual:
            self.imprimir_lista([self.atual])

    def imprimir_todos(self):
        if self.pedidos:
            self.imprimir_lista(self.pedidos)


janela = tk.Tk()
App(janela)
janela.mainloop()
