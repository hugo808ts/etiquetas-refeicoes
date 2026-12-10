import os
import re
import sys
import csv
import json
import shutil
import unicodedata
from collections import Counter
from datetime import date, datetime, timedelta
import pdfplumber
import win32ui
import win32con
import win32gui
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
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
    """Geral, dieta e copa, nessa ordem. Dentro de cada setor vale a ordem padrão salva;
    o que não está nela fica na ordem do pedido (padrão e depois específicas)."""
    ordem = carregar_ordem()
    posicao = {nome: i for i, nome in enumerate(ordem)}
    escolhas = ler_json(ARQUIVO_SETORES, {})
    return sorted(itens, key=lambda it: (SETORES.index(setor_do_item(it[0], escolhas)),
                                         posicao.get(it[0], len(ordem))))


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


# ---------- conferência: setores (geral, dieta, copa) e verificações ----------

SETORES = ["GERAL", "DIETA", "COPA"]
# a regra olha como o nome começa; o que não for geral nem copa é dieta ("nome difícil vai para dieta")
GERAL_INICIO = ("PLANTONISTA", "LIVRE", "ACOMPANHANTE")
GERAL_EXATOS = {"DM", "HIPERPROTEICA"}
COPA_INICIO = ("SUCO", "MISTO", "SOBREMESA PASTOSA")

ARQUIVO_SETORES = os.path.join(PASTA_APP, "setores.json")      # setor escolhido à mão para um item
ARQUIVO_VISTOS = os.path.join(PASTA_APP, "itens_vistos.json")  # itens já impressos alguma vez
ARQUIVO_CONFIG = os.path.join(PASTA_APP, "config.json")
PASTA_PADRAO = r"C:\Pedidos"
INTERVALO_PASTA_MS = 3000
TEMPORARIOS = (".crdownload", ".tmp", ".part", ".partial", ".download")
IGNORAR_NA_PASTA = {"desktop.ini", "thumbs.db", "registro.csv"}


def ler_json(caminho, padrao):
    try:
        with open(caminho, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return padrao


def gravar_json(caminho, dados):
    with open(caminho, "w", encoding="utf-8") as f:
        json.dump(dados, f, ensure_ascii=False, indent=1)


def sem_acento(t):
    return "".join(c for c in unicodedata.normalize("NFD", t) if unicodedata.category(c) != "Mn").upper()


def setor_do_item(nome, escolhas=None):
    if escolhas is None:
        escolhas = ler_json(ARQUIVO_SETORES, {})
    if escolhas.get(nome) in SETORES:
        return escolhas[nome]
    n = sem_acento(nome).strip()
    if n.startswith(COPA_INICIO):
        return "COPA"
    if n.startswith(GERAL_INICIO) or n in GERAL_EXATOS:
        return "GERAL"
    return "DIETA"


def ordenar_por_setor(itens):
    """Geral, dieta e copa, nessa ordem. Dentro de cada setor mantém a ordem do PDF (padrão e depois específicas)."""
    escolhas = ler_json(ARQUIVO_SETORES, {})
    return sorted(itens, key=lambda it: SETORES.index(setor_do_item(it[0], escolhas)))


def total_padrao_pdf(caminho_pdf):
    """Soma da coluna PADRÃO e o número da linha TOTAL do PDF (devem ser iguais)."""
    with pdfplumber.open(caminho_pdf) as pdf:
        linhas = pdf.pages[0].extract_tables()[0]
    col, soma = None, 0
    for linha in linhas:
        c = [limpar(x) for x in linha]
        if "PADRÃO" in c and "ESPECÍFICAS" in c:
            col = c.index("PADRÃO")
            continue
        if col is None or col + 1 >= len(c):
            continue
        if c[col] == "TOTAL":
            return soma, int(c[col + 1]) if c[col + 1].isdigit() else None
        if c[col] and c[col + 1].isdigit():
            soma += int(c[col + 1])
    return soma, None


def avisos_do_pedido(p, caminho_pdf):
    """Lista do que não está certo no pedido. Lista vazia = tudo conferido."""
    avisos = []
    if not p["unidade"]:
        avisos.append("sem unidade")
    if not p["itens"]:
        avisos.append("nenhum item lido")
    try:
        dia = datetime.strptime(p["data"], "%d/%m/%Y").date()
    except ValueError:
        avisos.append("sem data")
    else:
        if dia not in (date.today(), date.today() + timedelta(days=1)):
            avisos.append(f"data {p['data']} não é de hoje nem de amanhã")
    try:
        soma, total = total_padrao_pdf(caminho_pdf)
    except Exception:
        soma, total = None, None
    if total is None:
        avisos.append("não achei o TOTAL no PDF")
    elif soma != total:
        avisos.append(f"padrão somou {soma}, mas o PDF diz TOTAL {total}")
    return avisos


def chave_pedido(p):
    return (p["unidade"], p["refeicao"], p["data"])


def registrar(pasta, p, acao):
    """Anota no registro.csv da pasta o que aconteceu com cada pedido (abre no Excel)."""
    caminho = os.path.join(pasta, "registro.csv")
    novo = not os.path.exists(caminho)
    try:
        with open(caminho, "a", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f, delimiter=";")
            if novo:
                w.writerow(["quando", "acao", "arquivo", "unidade", "refeicao", "data", "etiquetas", "avisos"])
            w.writerow([datetime.now().strftime("%d/%m/%Y %H:%M:%S"), acao, p["arquivo"], p["unidade"],
                        p["refeicao"], p["data"], sum(q for _, q in p["itens"]), " | ".join(p.get("avisos", []))])
    except OSError:
        pass   # registro aberto no Excel: não trava o programa por isso


# ---------- histórico: tudo o que foi impresso, por mês (prova em caso de erro) ----------

PASTA_HISTORICO_PADRAO = r"C:\Pedidos\Histórico"
CONTAM_NO_TOTAL = ("normal", "correção")   # reimpressão é reposição: aparece, mas não soma


def pasta_historico():
    return ler_json(ARQUIVO_CONFIG, {}).get("pasta_historico") or PASTA_HISTORICO_PADRAO


def ler_historico(pasta, meses):
    """Registros dos meses pedidos ("AAAA-MM"), do mais antigo para o mais novo."""
    registros = []
    for mes in sorted(meses):
        try:
            with open(os.path.join(pasta, f"historico_{mes}.jsonl"), encoding="utf-8") as f:
                registros.extend(json.loads(linha) for linha in f if linha.strip())
        except (OSError, ValueError):
            pass
    return registros


def salvar_no_historico(p, itens_impressos, copias_envio, tipo, origem, erro=""):
    """Guarda o que saiu na impressora. Devolve uma mensagem se o Excel não pôde ser atualizado."""
    pasta = pasta_historico()
    os.makedirs(pasta, exist_ok=True)
    agora = datetime.now()
    previstos, impressos = Counter(), Counter()
    for nome, qtd in p.get("itens_previstos", []):
        previstos[nome] += qtd
    for nome, qtd in itens_impressos:
        impressos[nome] += qtd
    nomes = list(dict.fromkeys([n for n, _ in itens_impressos] + [n for n, _ in p.get("itens_previstos", [])]))
    escolhas = ler_json(ARQUIVO_SETORES, {})
    registro = {
        "quando": agora.isoformat(timespec="seconds"), "tipo": tipo, "origem": origem,
        "arquivo": p["arquivo"], "unidade": p["unidade"], "refeicao": p["refeicao"], "data": p["data"],
        "itens": [[n, setor_do_item(n, escolhas), previstos[n], impressos[n]] for n in nomes],
        "envio": dict(p["envio"]), "copias_envio": copias_envio,
        "usuario": os.environ.get("USERNAME", ""), "computador": os.environ.get("COMPUTERNAME", ""),
    }
    if erro:
        registro["erro"] = erro
    with open(os.path.join(pasta, f"historico_{agora:%Y-%m}.jsonl"), "a", encoding="utf-8") as f:
        f.write(json.dumps(registro, ensure_ascii=False) + "\n")
    return gerar_excel_mes(pasta, agora.strftime("%Y-%m"))


def impresso_antes(unidade, refeicao, data):
    """O que já foi impresso para esse pedido (deste mês e do anterior): (achou, itens, envio)."""
    hoje = date.today()
    meses = {hoje.strftime("%Y-%m"), (hoje.replace(day=1) - timedelta(days=1)).strftime("%Y-%m")}
    itens, envio, achou = Counter(), Counter(), False
    for r in ler_historico(pasta_historico(), meses):
        if (r["unidade"], r["refeicao"], r["data"]) != (unidade, refeicao, data) or r["tipo"] not in CONTAM_NO_TOTAL:
            continue
        achou = True
        for nome, _setor, _previsto, impresso in r["itens"]:
            itens[nome] += impresso
        if r["copias_envio"]:
            for campo, valor in r["envio"].items():
                envio[campo] += int(valor) if str(valor).isdigit() else 0
    return achou, itens, envio


def alteracoes_a_mao(registro):
    """Diferenças entre o que o programa leu e o que foi impresso, em texto curto."""
    partes = []
    for nome, _setor, previsto, impresso in registro["itens"]:
        if previsto == impresso:
            continue
        if not previsto:
            partes.append(f"+{nome} {impresso}")
        elif not impresso:
            partes.append(f"sem {nome} (pedido {previsto})")
        else:
            partes.append(f"{nome} {previsto}→{impresso}")
    return "; ".join(partes)


def observacao_registro(r):
    """Alterações à mão e, se a impressão falhou, o erro."""
    partes = [f"ERRO: {r['erro']}"] if r.get("erro") else []
    alteracoes = alteracoes_a_mao(r)
    if alteracoes:
        partes.append(alteracoes)
    return " | ".join(partes)


def meses_do_historico(pasta):
    """Meses ("AAAA-MM") que têm registro na pasta, do mais novo para o mais antigo."""
    try:
        nomes = os.listdir(pasta)
    except OSError:
        return []
    return sorted((n[len("historico_"):-len(".jsonl")] for n in nomes
                   if re.fullmatch(r"historico_\d{4}-\d{2}\.jsonl", n)), reverse=True)


def gerar_excel_mes(pasta, mes):
    """Refaz o 'Histórico AAAA-MM.xlsx' a partir do registro do mês. Devolve mensagem se não deu para salvar."""
    registros = [r for r in ler_historico(pasta, {mes}) if r["tipo"] != "teste"]
    livro = Workbook()
    negrito = Font(bold=True)
    fundo_cab = PatternFill("solid", fgColor="E9EDF1")
    fundo_total = PatternFill("solid", fgColor="FBE1E6")
    apagado = Font(italic=True, color="5B6573")

    def cabecalho(aba, colunas, larguras):
        aba.append(colunas)
        for celula in aba[1]:
            celula.font, celula.fill = negrito, fundo_cab
        for i, largura in enumerate(larguras, 1):
            aba.column_dimensions[get_column_letter(i)].width = largura
        aba.freeze_panes = "A2"

    def setores(r):
        conta = Counter()
        for _nome, setor, _prev, impresso in r["itens"]:
            conta[setor] += impresso
        return conta

    def envio(r, campo):
        valor = r["envio"].get(campo, "0")
        return int(valor) if r["copias_envio"] and str(valor).isdigit() else 0

    # --- resumo do dia: uma linha por impressão, total no fim de cada dia ---
    resumo = livro.active
    resumo.title = "Resumo do dia"
    cabecalho(resumo, ["Dia", "Hora", "Unidade", "Refeição", "Data do pedido", "Tipo", "Origem",
                       "Geral", "Dieta", "Copa", "Etiquetas", *[c.capitalize() for c in CAMPOS_ENVIO],
                       "Alterado à mão", "Arquivo", "Usuário", "Computador"],
              [11, 7, 24, 11, 13, 12, 12, 7, 7, 7, 10, 7, 7, 7, 7, 7, 7, 40, 50, 14, 16])
    numeros = list(range(8, 18))   # colunas Geral .. Colher
    dia_atual, soma_dia = None, [0] * len(numeros)

    def fechar_dia():
        if dia_atual is None:
            return
        resumo.append([dia_atual, "", "TOTAL DO DIA", "", "", "", "", *soma_dia])
        for celula in resumo[resumo.max_row]:
            celula.font, celula.fill = negrito, fundo_total
        resumo.append([])

    for r in registros:
        quando = datetime.fromisoformat(r["quando"])
        dia = quando.strftime("%d/%m/%Y")
        if dia != dia_atual:
            fechar_dia()
            dia_atual, soma_dia = dia, [0] * len(numeros)
        conta = setores(r)
        valores = [conta["GERAL"], conta["DIETA"], conta["COPA"], sum(conta.values()),
                   *[envio(r, c) for c in CAMPOS_ENVIO]]
        resumo.append([dia, quando.strftime("%H:%M"), r["unidade"], r["refeicao"], r["data"], r["tipo"], r["origem"],
                       *valores, observacao_registro(r), r["arquivo"],
                       r.get("usuario", ""), r.get("computador", "")])
        if r["tipo"] in CONTAM_NO_TOTAL:
            soma_dia = [a + b for a, b in zip(soma_dia, valores)]
        else:
            for celula in resumo[resumo.max_row]:
                celula.font = apagado
    fechar_dia()

    # --- detalhe: etiqueta por etiqueta ---
    detalhe = livro.create_sheet("Detalhe")
    cabecalho(detalhe, ["Dia", "Hora", "Unidade", "Refeição", "Data do pedido", "Tipo", "Setor", "Item",
                        "Pedido", "Impresso", "Observação"], [11, 7, 24, 11, 13, 12, 8, 60, 8, 9, 22])
    for r in registros:
        quando = datetime.fromisoformat(r["quando"])
        for nome, setor, previsto, impresso in r["itens"]:
            obs = "" if previsto == impresso else ("incluído à mão" if not previsto else
                                                   "retirado à mão" if not impresso else "alterado à mão")
            detalhe.append([quando.strftime("%d/%m/%Y"), quando.strftime("%H:%M"), r["unidade"], r["refeicao"],
                            r["data"], r["tipo"], setor.capitalize(), nome, previsto, impresso, obs])
        if r["copias_envio"]:
            campos = ", ".join(f"{c.capitalize()} {envio(r, c)}" for c in CAMPOS_ENVIO)
            detalhe.append([quando.strftime("%d/%m/%Y"), quando.strftime("%H:%M"), r["unidade"], r["refeicao"],
                            r["data"], r["tipo"], "Envio", f"ETIQUETA DE ENVIO: {campos}", "", r["copias_envio"], ""])

    # --- resumo do mês: total por unidade ---
    mes_aba = livro.create_sheet("Resumo do mês")
    cabecalho(mes_aba, ["Unidade", "Pedidos", "Correções", "Reimpressões", "Geral", "Dieta", "Copa", "Etiquetas",
                        *[c.capitalize() for c in CAMPOS_ENVIO]], [24, 9, 11, 13, 8, 8, 8, 10, 8, 8, 8, 8, 8, 8])
    por_unidade = {}
    for r in registros:
        linha = por_unidade.setdefault(r["unidade"], Counter())
        if r["tipo"] == "reimpressão":
            linha["reimpressões"] += 1
            continue
        if r["tipo"] not in CONTAM_NO_TOTAL:   # erro de impressão: aparece no dia, mas não soma
            continue
        linha["pedidos" if r["tipo"] == "normal" else "correções"] += 1
        conta = setores(r)
        for s in SETORES:
            linha[s] += conta[s]
        for c in CAMPOS_ENVIO:
            linha[c] += envio(r, c)
    total = Counter()
    for unidade in sorted(por_unidade):
        linha = por_unidade[unidade]
        total.update(linha)
        mes_aba.append([unidade, linha["pedidos"], linha["correções"], linha["reimpressões"],
                        linha["GERAL"], linha["DIETA"], linha["COPA"], sum(linha[s] for s in SETORES),
                        *[linha[c] for c in CAMPOS_ENVIO]])
    if por_unidade:
        mes_aba.append(["TOTAL DO MÊS", total["pedidos"], total["correções"], total["reimpressões"],
                        total["GERAL"], total["DIETA"], total["COPA"], sum(total[s] for s in SETORES),
                        *[total[c] for c in CAMPOS_ENVIO]])
        for celula in mes_aba[mes_aba.max_row]:
            celula.font, celula.fill = negrito, fundo_total

    try:
        livro.save(os.path.join(pasta, f"Histórico {mes}.xlsx"))
    except PermissionError:
        return (f"O Excel 'Histórico {mes}.xlsx' está aberto, então não deu para atualizar agora.\n"
                "A impressão ficou guardada e entra na planilha na próxima vez (feche o Excel).")
    return None


def mover_arquivo(caminho, pasta_destino):
    """Move sem sobrescrever (acrescenta (2), (3)... se já existir). Devolve o caminho novo ou None."""
    os.makedirs(pasta_destino, exist_ok=True)
    base, ext = os.path.splitext(os.path.basename(caminho))
    destino = os.path.join(pasta_destino, base + ext)
    n = 2
    while os.path.exists(destino):
        destino = os.path.join(pasta_destino, f"{base} ({n}){ext}")
        n += 1
    try:
        shutil.move(caminho, destino)
        return destino
    except OSError:
        return None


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
    simular = os.environ.get("ETIQUETAS_SIMULAR")   # testes sem impressora: salva as etiquetas como imagens
    if simular:
        pasta = os.path.join(simular, re.sub(r'[\\/:*?"<>|]', "-", nome_trabalho))
        os.makedirs(pasta, exist_ok=True)
        for n, img in enumerate(etiquetas, 1):
            img.save(os.path.join(pasta, f"{n:03}.png"))
        return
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

    estilo.configure("TNotebook", background=COR_FUNDO, borderwidth=0, tabmargins=(18, 8, 18, 0))
    estilo.configure("TNotebook.Tab", background=COR_LINHA, foreground=COR_APAGADO,
                     font=(FONTE_UI, 11, "bold"), padding=(18, 7), borderwidth=0)
    estilo.map("TNotebook.Tab", background=[("selected", COR_SUPERFICIE)],
               foreground=[("selected", COR_VERMELHO)], expand=[("selected", (0, 2, 0, 0))])
    estilo.configure("Aviso.TLabel", background=COR_SUPERFICIE, foreground=COR_TINTA,
                     font=(FONTE_UI, 10, "bold"), padding=(10, 6))


def configurar_janela(janela):
    janela.title("Etiquetas Picante")
    altura = min(960, janela.winfo_screenheight() - 80)   # usa a tela toda que der
    largura = min(1320, janela.winfo_screenwidth() - 40)
    janela.geometry(f"{largura}x{altura}+20+10")
    janela.minsize(980, 790)
    configurar_estilo(janela)


class App:
    """Aba Manual: abrir pedidos, conferir, ordenar e imprimir."""
    texto_todos = "Imprimir todos"
    mostrar_previa_item = True
    nome_aba = "Manual"

    def __init__(self, janela, pai):
        self.janela = janela
        self.pai = pai
        self.pedidos = []   # cada pedido: nome, unidade, refeicao, data, itens, envio, qtd_envio
        self.atual = None
        self.itens = []
        self.logo = carregar_logo()

        # ----- topo -----
        topo = ttk.Frame(pai, style="Topo.TFrame", padding=(18, 12))
        topo.pack(fill="x")
        tk.Frame(pai, bg=COR_VERMELHO, height=3).pack(fill="x")
        self._logo_topo = ImageTk.PhotoImage(logo_vermelho())
        tk.Label(topo, image=self._logo_topo, bg=COR_SUPERFICIE).pack(side="left")
        self.montar_topo(topo)

        corpo = ttk.Frame(pai, padding=(18, 14, 18, 0))
        corpo.pack(fill="both", expand=True)

        # ----- pedidos carregados -----
        self.montar_pedidos(corpo)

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
        self.lista = self.criar_tabela(coluna_itens, self.colunas_itens(), altura=6)
        self.lista.master.pack(fill="both", expand=True, pady=(6, 0))
        self.lista.bind("<<TreeviewSelect>>", lambda e: self.atualizar_previa())
        self.lista.bind("<Double-1>", lambda e: self.alterar_quantidade())
        self.lista.bind("<Delete>", lambda e: self.excluir_item())

        # barra de ferramentas da lista: ordem | edição | ordem padrão
        botoes = ttk.Frame(meio)
        botoes.pack(side="bottom", fill="x", pady=(8, 0), before=coluna_itens)
        for n, grupo in enumerate(self.grupos_ferramentas()):
            if n:
                ttk.Separator(botoes, orient="vertical").pack(side="left", fill="y", padx=10, pady=4)
            for texto_botao, acao in grupo:
                ttk.Button(botoes, text=texto_botao, style="Ferramenta.TButton", width=-1,
                           command=acao).pack(side="left", padx=(0, 4))

        if self.mostrar_previa_item:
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
        rodape = ttk.Frame(pai, padding=(18, 12, 18, 16))
        rodape.pack(side="bottom", fill="x", before=corpo)
        self.teste = tk.BooleanVar(value=False)
        ttk.Checkbutton(rodape, text="Modo teste: imprimir só 1 de cada", variable=self.teste).pack(side="left")
        self.botao_todos = ttk.Button(rodape, text=self.texto_todos, style="Secundario.TButton",
                                      state="disabled", command=self.imprimir_todos)
        self.botao_todos.pack(side="right")
        self.botao_imprimir = ttk.Button(rodape, text="Imprimir este pedido", style="Principal.TButton",
                                         state="disabled", command=self.imprimir_atual)
        self.botao_imprimir.pack(side="right", padx=(0, 10))

        for var in (self.unidade, self.refeicao, self.data, *self.envio.values()):
            var.trace_add("write", lambda *_: self.atualizar_previa())

        self.atualizar_pedidos(0)

    # ----- partes que a aba Conferência troca -----

    def montar_topo(self, topo):
        ttk.Label(topo, text="Etiquetas", style="Topo.TLabel").pack(side="left", padx=(12, 0))
        self.resumo_geral = ttk.Label(topo, text="Nenhum pedido aberto", style="Resumo.TLabel")
        self.resumo_geral.pack(side="left", padx=(16, 0), pady=(4, 0))
        ttk.Button(topo, text="Abrir pedidos (PDF ou Excel)", style="Abrir.TButton",
                   command=self.escolher_arquivo).pack(side="right")
        self.botao_historico(topo)

    def botao_historico(self, topo):
        botao = ttk.Menubutton(topo, text="Histórico ▾")
        menu = tk.Menu(botao, tearoff=False, font=(FONTE_UI, 10))
        menu.add_command(label="Ver histórico na tela", command=self.ver_historico)
        menu.add_command(label="Abrir Excel deste mês", command=self.abrir_excel_mes)
        menu.add_command(label="Abrir pasta do histórico", command=self.abrir_pasta_historico)
        menu.add_separator()
        menu.add_command(label="Trocar pasta do histórico…", command=self.trocar_pasta_historico)
        botao["menu"] = menu
        botao.pack(side="right", padx=(0, 8))

    def ver_historico(self):
        """Janela só de consulta: envios do mês, filtro por unidade e, ao clicar, os itens impressos."""
        pasta = pasta_historico()
        meses = meses_do_historico(pasta)
        mes_atual = date.today().strftime("%Y-%m")
        if mes_atual not in meses:
            meses.insert(0, mes_atual)
        janela = tk.Toplevel(self.janela)
        janela.title("Histórico de impressões")
        janela.configure(bg=COR_FUNDO)
        janela.geometry(f"{min(1200, self.janela.winfo_screenwidth() - 60)}x"
                        f"{min(820, self.janela.winfo_screenheight() - 80)}")
        janela.transient(self.janela)
        corpo = ttk.Frame(janela, padding=16)
        corpo.pack(fill="both", expand=True)

        filtros = ttk.Frame(corpo)
        filtros.pack(fill="x")
        ttk.Label(filtros, text="Mês", style="Apagado.TLabel").pack(side="left")
        escolha_mes = ttk.Combobox(filtros, state="readonly", width=10, values=meses)
        escolha_mes.set(mes_atual)
        escolha_mes.pack(side="left", padx=(6, 18))
        ttk.Label(filtros, text="Unidade", style="Apagado.TLabel").pack(side="left")
        escolha_unidade = ttk.Combobox(filtros, state="readonly", width=26)
        escolha_unidade.pack(side="left", padx=(6, 18))
        ttk.Button(filtros, text="Abrir no Excel",
                   command=lambda: self.abrir_excel_mes(escolha_mes.get())).pack(side="right")
        resumo = ttk.Label(corpo, text="", style="Total.TLabel")
        resumo.pack(anchor="w", pady=(12, 6))

        envios = self.criar_tabela(corpo, (
            ("dia", "Dia", 105, "center"), ("hora", "Hora", 70, "center"), ("unidade", "Unidade", 220, "w"),
            ("refeicao", "Refeição", 110, "w"), ("data", "Data do pedido", 125, "center"),
            ("tipo", "Tipo", 100, "w"), ("etiq", "Etiquetas", 80, "e"), ("envio", "Envio", 60, "e"),
            ("usuario", "Usuário", 120, "w")), altura=9)
        envios.master.pack(fill="both", expand=True)
        envios.tag_configure("fora", foreground=COR_APAGADO)

        ttk.Label(corpo, text="Itens deste envio", style="Secao.TLabel").pack(anchor="w", pady=(12, 0))
        info = ttk.Label(corpo, text="Clique num envio para ver as etiquetas que saíram.", style="Apagado.TLabel",
                         wraplength=min(1150, self.janela.winfo_screenwidth() - 120))
        info.pack(anchor="w", pady=(2, 6))
        itens = self.criar_tabela(corpo, (
            ("item", "Item", 520, "w"), ("setor", "Setor", 80, "w"), ("pedido", "Pedido", 70, "e"),
            ("impresso", "Impresso", 80, "e"), ("obs", "Observação", 160, "w")), altura=8)
        itens.master.pack(fill="both", expand=True)
        itens.tag_configure("alterado", foreground=COR_VERMELHO)
        registros = []

        def carregar_mes(*_):
            registros[:] = ler_historico(pasta, {escolha_mes.get()})
            unidades = sorted({r["unidade"] for r in registros})
            escolha_unidade["values"] = ["Todas"] + unidades
            if escolha_unidade.get() not in escolha_unidade["values"]:
                escolha_unidade.set("Todas")
            mostrar()

        def mostrar(*_):
            unidade = escolha_unidade.get()
            envios.delete(*envios.get_children())
            itens.delete(*itens.get_children())
            info.config(text="Clique num envio para ver as etiquetas que saíram.")
            n_envios, total = 0, 0
            # mais recente primeiro; o índice no iid aponta para o registro
            for i in range(len(registros) - 1, -1, -1):
                r = registros[i]
                if unidade not in ("Todas", r["unidade"]):
                    continue
                quando = datetime.fromisoformat(r["quando"])
                etiquetas = sum(impresso for _n, _s, _p, impresso in r["itens"])
                conta = r["tipo"] in CONTAM_NO_TOTAL
                if conta:
                    n_envios += 1
                    total += etiquetas
                envios.insert("", "end", iid=str(i), tags=() if conta else ("fora",), values=(
                    quando.strftime("%d/%m/%Y"), quando.strftime("%H:%M"), r["unidade"], r["refeicao"], r["data"],
                    r["tipo"], etiquetas, r["copias_envio"] or "", r.get("usuario", "")))
            quem = "Todas as unidades" if unidade == "Todas" else unidade
            resumo.config(text=f"{quem}: {n_envios} envio(s), {total} etiquetas no mês"
                               "   (reimpressão, teste e erro aparecem em cinza e não somam)")

        def detalhar(*_):
            selecao = envios.selection()
            if not selecao:
                return
            r = registros[int(selecao[0])]
            itens.delete(*itens.get_children())
            for n, (nome, setor, previsto, impresso) in enumerate(r["itens"]):
                obs = "" if previsto == impresso else ("incluído à mão" if not previsto else
                                                       "retirado à mão" if not impresso else "alterado à mão")
                tags = ("alterado",) if obs else (("zebra",) if n % 2 else ())
                itens.insert("", "end", values=(nome, setor.capitalize(), previsto, impresso, obs), tags=tags)
            partes = [f"{r['unidade']} | {r['refeicao']} | {r['data']}",
                      f"{sum(i[3] for i in r['itens'])} etiquetas"]
            if r["copias_envio"]:
                campos = ", ".join(f"{c.capitalize()} {r['envio'].get(c, '')}" for c in CAMPOS_ENVIO)
                partes.append(f"envio ({r['copias_envio']}x): {campos}")
            partes.append(f"impresso por {r.get('usuario') or '?'} em {r.get('computador') or '?'}")
            if r.get("erro"):
                partes.append(f"ERRO: {r['erro']}")
            info.config(text="   |   ".join(partes))

        escolha_mes.bind("<<ComboboxSelected>>", carregar_mes)
        escolha_unidade.bind("<<ComboboxSelected>>", mostrar)
        envios.bind("<<TreeviewSelect>>", detalhar)
        janela.bind("<Escape>", lambda e: janela.destroy())
        carregar_mes()

    def abrir_excel_mes(self, mes=None):
        pasta, mes = pasta_historico(), mes or date.today().strftime("%Y-%m")
        if not ler_historico(pasta, {mes}):
            messagebox.showinfo("Histórico", f"Nenhuma impressão guardada em {mes}.\nPasta: {pasta}")
            return
        aviso = gerar_excel_mes(pasta, mes)
        caminho = os.path.join(pasta, f"Histórico {mes}.xlsx")
        if aviso and not os.path.exists(caminho):
            messagebox.showwarning("Histórico", aviso)
            return
        os.startfile(caminho)

    def abrir_pasta_historico(self):
        pasta = pasta_historico()
        try:
            os.makedirs(pasta, exist_ok=True)
            os.startfile(pasta)
        except OSError as erro:
            messagebox.showerror("Histórico", f"Não consegui abrir {pasta}:\n{erro}")

    def trocar_pasta_historico(self):
        atual = pasta_historico()
        nova = filedialog.askdirectory(title="Pasta onde o histórico de impressões será guardado",
                                       initialdir=atual if os.path.isdir(atual) else None)
        if not nova:
            return
        config = ler_json(ARQUIVO_CONFIG, {})
        config["pasta_historico"] = os.path.normpath(nova)
        gravar_json(ARQUIVO_CONFIG, config)
        messagebox.showinfo("Histórico", f"O histórico agora fica em:\n{config['pasta_historico']}\n\n"
                                         "O que já estava na pasta antiga continua lá.")

    def montar_pedidos(self, corpo):
        cab_pedidos = ttk.Frame(corpo)
        cab_pedidos.pack(fill="x")
        ttk.Label(cab_pedidos, text="Pedidos abertos", style="Secao.TLabel").pack(side="left")
        ttk.Button(cab_pedidos, text="Remover pedido", command=self.remover_pedido).pack(side="right")
        self.tabela_pedidos = self.criar_tabela(
            corpo, (("unidade", "Unidade", 260, "w"), ("refeicao", "Refeição", 160, "w"),
                    ("data", "Data", 120, "center"), ("etiq", "Etiquetas", 100, "e")), altura=3)
        self.tabela_pedidos.master.pack(fill="x", pady=(6, 12))
        self.tabela_pedidos.bind("<<TreeviewSelect>>", lambda e: self.selecionar_pedido())

    def colunas_itens(self):
        return (("qtd", "Qtd", 60, "e"), ("item", "Item", 420, "w"))

    def grupos_ferramentas(self):
        return ((("⏫ Topo", lambda: self.mover("topo")), ("▲ Subir", lambda: self.mover(-1)),
                 ("▼ Descer", lambda: self.mover(1)), ("⏬ Fim", lambda: self.mover("fim"))),
                (("➕ Adicionar", self.adicionar_item), ("✏ Quantidade", self.alterar_quantidade),
                 ("✖ Excluir", self.excluir_item)),
                (("Salvar ordem padrão", self.salvar_ordem_padrao),))

    def ordenar_itens(self, itens):
        return ordenar(itens)

    def valores_pedido(self, p):
        return (p["unidade"] or p["arquivo"], p["refeicao"], p["data"], sum(q for _, q in p["itens"]))

    def tags_pedido(self, i, p):
        return ("zebra",) if i % 2 else ()

    def valores_item(self, nome, qtd):
        return (qtd, nome)

    def tags_item(self, i, nome):
        return ("zebra",) if i % 2 else ()

    def valores_vazio(self, texto_vazio):
        return ("", texto_vazio)

    def texto_total(self):
        return f"{sum(q for _, q in self.itens)} etiquetas"

    # ----- peças da tela -----

    def criar_tabela(self, pai, colunas, altura=None):
        moldura = tk.Frame(pai, bg=COR_LINHA, padx=1, pady=1)   # borda fina de 1px
        tabela = ttk.Treeview(moldura, columns=[c[0] for c in colunas], show="headings",
                              selectmode="browse", height=altura or 10)
        for chave, titulo, largura, alinhamento in colunas:
            tabela.heading(chave, text=titulo, anchor=alinhamento)
            tabela.column(chave, width=largura, anchor=alinhamento, stretch=(chave in ("unidade", "item", "aviso")))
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
        if hasattr(self, "previa_item"):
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
        p = {
            "nome": f"{unidade or arquivo} | {refeicao} | {data}",
            "arquivo": arquivo,
            "unidade": unidade, "refeicao": refeicao, "data": data,
            "itens": self.ordenar_itens(itens),
            "envio": campos_envio(envio or {}, data),
            "qtd_envio": "1" if envio else "0",
        }
        p["itens_previstos"] = list(p["itens"])   # o que o programa leu, para comparar com o que for impresso
        self.pedidos.append(p)
        return p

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
            tabela.insert("", "end", iid=str(i), tags=self.tags_pedido(i, p), values=self.valores_pedido(p))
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
            i = next(k for k, p in enumerate(self.pedidos) if p is self.atual)
            if self.tabela_pedidos.exists(str(i)):
                self.tabela_pedidos.set(str(i), "etiq", sum(q for _, q in self.itens))
            self.atualizar_resumo()
        if not self.itens:
            texto_vazio = "Nenhum item. Use Adicionar para incluir manualmente." if self.atual \
                else "Abra um ou mais pedidos para começar."
            self.lista.insert("", "end", iid="vazio", values=self.valores_vazio(texto_vazio), tags=("vazio",))
            self.total.config(text="")
            self.atualizar_previa()
            return
        for i, (nome, qtd) in enumerate(self.itens):
            self.lista.insert("", "end", iid=str(i), values=self.valores_item(nome, qtd), tags=self.tags_item(i, nome))
        self.total.config(text=self.texto_total())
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
            return []
        feitos, aviso_historico = [], None
        for p in pedidos:
            try:
                self.imprimir_pedido(p, self.logo)
            except Exception as erro:
                self.guardar_historico(p, erro=str(erro))
                messagebox.showerror("Erro", f"Falha ao imprimir {p['nome']}:\n{erro}")
                break
            feitos.append(p)
            aviso_historico = self.guardar_historico(p) or aviso_historico
        if aviso_historico:
            messagebox.showwarning("Histórico", aviso_historico)
        if len(feitos) == len(pedidos):
            messagebox.showinfo("Pronto", f"{len(pedidos)} pedido(s) enviado(s) para a impressora.")
        return feitos

    def guardar_historico(self, p, erro=""):
        """Anota no histórico o que foi para a impressora.
        Teste e erro ficam marcados: aparecem na tela, mas não somam nem entram no Excel do mês."""
        itens, qtd_envio = self.contar(p)
        if erro:
            tipo = "erro"
        elif self.teste.get():
            tipo = "teste"
        else:
            tipo = "reimpressão" if p.get("vezes") else p.get("tipo", "normal")
            p["vezes"] = p.get("vezes", 0) + 1
        try:
            return salvar_no_historico(p, itens, qtd_envio, tipo, self.nome_aba, erro)
        except Exception as erro:
            return f"A impressão saiu, mas não consegui guardar no histórico:\n{erro}"

    def imprimir_atual(self):
        if self.atual:
            self.imprimir_lista([self.atual])

    def imprimir_todos(self):
        if self.pedidos:
            self.imprimir_lista(self.pedidos)


COR_SETOR = {"GERAL": "#E7F0FB", "DIETA": "#FFF3DD", "COPA": "#E6F4E9"}
ICONE_STATUS = {"ok": "✅", "atencao": "⚠️", "erro": "❌", "impresso": "✔"}


class Conferencia(App):
    """Aba Conferência: os PDFs que caem na pasta entram sozinhos, já em geral/dieta/copa.
    Nada é impresso sem o clique de quem confere."""
    texto_todos = "Imprimir todos os ✅"
    mostrar_previa_item = False   # tela de bater o olho: lista grande, só a prévia da salada
    nome_aba = "Conferência"

    def __init__(self, janela, pai, abas):
        self.abas = abas
        self.pasta = ler_json(ARQUIVO_CONFIG, {}).get("pasta") or PASTA_PADRAO
        self.monitorando = False   # sempre começa desligado
        self._agendado = None
        self.tamanhos = {}         # tamanho visto na última olhada (espera o download terminar)
        self.escolhas = ler_json(ARQUIVO_SETORES, {})
        self.vistos = set(ler_json(ARQUIVO_VISTOS, []))
        super().__init__(janela, pai)
        estilo = ttk.Style(janela)
        estilo.configure("Conferencia.Treeview", rowheight=32, font=(FONTE_UI, 12))
        estilo.configure("Conferencia.Treeview.Heading", font=(FONTE_UI, 10, "bold"))
        self.lista.configure(style="Conferencia.Treeview")
        for setor, cor in COR_SETOR.items():
            self.lista.tag_configure(setor, background=cor)
        self.lista.tag_configure("novo", font=(FONTE_UI, 12, "bold"))
        self.tabela_pedidos.tag_configure("atencao", foreground="#9A5B00")
        self.tabela_pedidos.tag_configure("erro", foreground=COR_VERMELHO)
        self.tabela_pedidos.tag_configure("impresso", foreground=COR_APAGADO)

    # ----- tela -----

    def montar_topo(self, topo):
        ttk.Label(topo, text="Conferência", style="Topo.TLabel").pack(side="left", padx=(12, 0))
        self.resumo_geral = ttk.Label(topo, text="", style="Resumo.TLabel")
        self.resumo_geral.pack(side="left", padx=(16, 0), pady=(4, 0))
        self.botao_monitor = ttk.Button(topo, text="▶ Ligar monitoramento", style="Abrir.TButton",
                                        command=self.alternar_monitor)
        self.botao_monitor.pack(side="right")
        ttk.Button(topo, text="Trocar pasta", command=self.trocar_pasta).pack(side="right", padx=(0, 8))
        self.botao_historico(topo)
        self.rotulo_pasta = ttk.Label(topo, text="", style="Resumo.TLabel")
        self.rotulo_pasta.pack(side="right", padx=(0, 10))
        self.atualizar_rotulo_pasta()

    def montar_pedidos(self, corpo):
        cab = ttk.Frame(corpo)
        cab.pack(fill="x")
        ttk.Label(cab, text="Pedidos que chegaram na pasta", style="Secao.TLabel").pack(side="left")
        ttk.Button(cab, text="Remover da lista", command=self.remover_pedido).pack(side="right")
        ttk.Button(cab, text="Abrir PDF", command=self.abrir_pdf).pack(side="right", padx=(0, 6))
        self.tabela_pedidos = self.criar_tabela(
            corpo, (("st", "", 44, "center"), ("unidade", "Unidade", 220, "w"), ("refeicao", "Refeição", 110, "w"),
                    ("data", "Data", 100, "center"), ("etiq", "Etiquetas", 80, "e"),
                    ("aviso", "Conferência", 320, "w")), altura=4)
        self.tabela_pedidos.master.pack(fill="x", pady=(6, 8))
        self.tabela_pedidos.bind("<<TreeviewSelect>>", lambda e: self.selecionar_pedido())
        self.aviso = ttk.Label(corpo, text="", style="Aviso.TLabel", anchor="w")
        self.aviso.pack(fill="x", pady=(0, 10))

    def colunas_itens(self):
        return (("setor", "Setor", 80, "w"), ("qtd", "Qtd", 60, "e"), ("item", "Item", 700, "w"),
                ("novo", "Novo", 60, "center"))

    def valores_vazio(self, texto_vazio):
        return ("", "", texto_vazio, "")

    def texto_total(self):
        por_setor = {s: 0 for s in SETORES}
        for nome, qtd in self.itens:
            por_setor[setor_do_item(nome, self.escolhas)] += qtd
        partes = "   ·   ".join(f"{s.capitalize()} {n}" for s, n in por_setor.items())
        return f"{partes}   =   {sum(por_setor.values())} etiquetas"

    def grupos_ferramentas(self):
        grupos = super().grupos_ferramentas()
        return grupos[:2] + ((("⇄ Mudar setor", self.mudar_setor),),)

    def status(self, p):
        if p.get("impresso"):
            return "impresso"
        if p.get("erro"):
            return "erro"
        return "atencao" if p.get("avisos") else "ok"

    def valores_pedido(self, p):
        st = self.status(p)
        if st == "impresso":
            texto_aviso = f"impresso às {p['impresso']}"
        else:
            texto_aviso = "; ".join(p.get("avisos", [])) or "tudo certo"
        return (ICONE_STATUS[st], p["unidade"] or p["arquivo"], p["refeicao"], p["data"],
                sum(q for _, q in p["itens"]), texto_aviso)

    def tags_pedido(self, i, p):
        return (self.status(p),)

    def valores_item(self, nome, qtd):
        return (setor_do_item(nome, self.escolhas).capitalize(), qtd, nome, "🆕" if nome not in self.vistos else "")

    def tags_item(self, i, nome):
        tags = (setor_do_item(nome, self.escolhas),)
        return tags + ("novo",) if nome not in self.vistos else tags

    def mostrar_pedido(self, p):
        super().mostrar_pedido(p)
        if not p:
            texto_aviso, cor = "Ligue o monitoramento e coloque os PDFs na pasta. Eles aparecem aqui sozinhos.", COR_APAGADO
        elif p.get("impresso"):
            texto_aviso, cor = f"✔ Impresso às {p['impresso']}. Se precisar, dá para imprimir de novo.", COR_APAGADO
        elif p.get("erro"):
            texto_aviso, cor = "❌ " + "; ".join(p["avisos"]), COR_VERMELHO
        elif p.get("avisos"):
            texto_aviso, cor = "⚠️ Conferir: " + "; ".join(p["avisos"]), "#9A5B00"
        else:
            texto_aviso, cor = "✅ TOTAL confere e a data está certa. Confira a ordem e imprima.", "#1E7B34"
        self.aviso.config(text=texto_aviso, foreground=cor)

    def atualizar_resumo(self):
        contagem = {st: 0 for st in ICONE_STATUS}
        for p in self.pedidos:
            contagem[self.status(p)] += 1
        pendentes = len(self.pedidos) - contagem["impresso"]
        if not self.pedidos:
            self.resumo_geral.config(text="Nenhum pedido recebido")
        else:
            self.resumo_geral.config(text=f"{pendentes} para conferir  ·  ✅ {contagem['ok']}  ⚠️ {contagem['atencao']}"
                                          f"  ❌ {contagem['erro']}  ·  ✔ {contagem['impresso']} impresso(s)")
        self.abas.tab(self.pai, text=f"  Conferência ({pendentes})  " if pendentes else "  Conferência  ")

    def indice_atual(self):
        return next((i for i, p in enumerate(self.pedidos) if p is self.atual), None)

    # ----- pasta -----

    def atualizar_rotulo_pasta(self, erro=None):
        if erro:
            self.rotulo_pasta.config(text=f"Erro ao olhar a pasta: {erro}", foreground=COR_VERMELHO)
        elif self.monitorando:
            self.rotulo_pasta.config(text=f"● Olhando a pasta  {self.pasta}", foreground=COR_VERMELHO)
        else:
            self.rotulo_pasta.config(text=f"○ Desligado  {self.pasta}", foreground=COR_APAGADO)

    def alternar_monitor(self):
        if self.monitorando:
            self.monitorando = False
            if self._agendado:
                self.janela.after_cancel(self._agendado)
                self._agendado = None
            self.botao_monitor.config(text="▶ Ligar monitoramento")
        else:
            try:
                os.makedirs(self.pasta, exist_ok=True)
            except OSError as erro:
                messagebox.showerror("Pasta", f"Não consegui usar a pasta {self.pasta}:\n{erro}")
                return
            self.monitorando = True
            self.botao_monitor.config(text="■ Desligar monitoramento")
            self.verificar_pasta()
        self.atualizar_rotulo_pasta()

    def trocar_pasta(self):
        nova = filedialog.askdirectory(title="Pasta onde os pedidos serão colocados",
                                       initialdir=self.pasta if os.path.isdir(self.pasta) else None)
        if not nova:
            return
        self.pasta = os.path.normpath(nova)
        config = ler_json(ARQUIVO_CONFIG, {})
        config["pasta"] = self.pasta
        gravar_json(ARQUIVO_CONFIG, config)
        self.tamanhos.clear()
        self.atualizar_rotulo_pasta()

    def verificar_pasta(self):
        self._agendado = None
        if not self.monitorando:
            return
        try:
            self.ler_pasta()
            self.atualizar_rotulo_pasta()
        except Exception as erro:
            self.atualizar_rotulo_pasta(erro)
        self._agendado = self.janela.after(INTERVALO_PASTA_MS, self.verificar_pasta)

    def ler_pasta(self):
        na_lista = {os.path.normcase(p.get("caminho", "")) for p in self.pedidos}
        chegaram = []
        for nome in sorted(os.listdir(self.pasta)):
            caminho = os.path.join(self.pasta, nome)
            if (not os.path.isfile(caminho) or nome.lower() in IGNORAR_NA_PASTA or nome.startswith(("~$", "."))
                    or nome.lower().endswith(TEMPORARIOS) or os.path.normcase(caminho) in na_lista):
                continue
            try:
                tamanho = os.path.getsize(caminho)
            except OSError:
                continue
            if tamanho == 0 or self.tamanhos.get(caminho) != tamanho:
                self.tamanhos[caminho] = tamanho   # ainda pode estar copiando: olha de novo na próxima volta
                continue
            self.tamanhos.pop(caminho, None)
            chegaram.append(self.receber(caminho))
        if chegaram:
            self.avisar_chegada(chegaram)

    def receber(self, caminho):
        arquivo = os.path.basename(caminho)
        if not arquivo.lower().endswith(".pdf"):
            return self.recusar(caminho, "não é PDF (Excel e outros: use a aba Manual). Movido para Verificar")
        try:
            unidade, data, refeicao, itens, envio = ler_pedido(caminho)
        except Exception:
            return self.recusar(caminho, "não consegui ler: modelo de pedido desconhecido ou PDF com problema. "
                                         "Movido para Verificar")
        p = self.novo_pedido(arquivo, unidade, refeicao, data, itens, envio)
        p["caminho"] = caminho
        p["avisos"] = avisos_do_pedido(p, caminho)
        chave = chave_pedido(p)
        achou, antes, envio_antes = impresso_antes(*chave)
        if achou:
            self.so_a_diferenca(p, antes, envio_antes)
        elif any(chave_pedido(o) == chave for o in self.pedidos if o is not p and not o.get("erro")):
            p["avisos"].append("pedido repetido na lista")
        registrar(self.pasta, p, "recebido")
        return p

    def so_a_diferenca(self, p, antes, envio_antes):
        """Pedido que já foi impresso (corrigido pelo cliente): deixa só o que falta imprimir."""
        novo = Counter()
        for nome, qtd in p["itens"]:
            novo[nome] += qtd
        mais = [(n, novo[n] - antes[n]) for n in dict.fromkeys(n for n, _ in p["itens"]) if novo[n] > antes[n]]
        menos = [(n, antes[n] - novo[n]) for n in antes if antes[n] > novo[n]]
        diff_envio = {}
        for campo in CAMPOS_ENVIO:
            valor = p["envio"].get(campo, "0")
            diff_envio[campo] = (int(valor) if str(valor).isdigit() else 0) - envio_antes[campo]
        p["itens_pdf"] = p["itens"]
        p["itens"] = mais
        p["itens_previstos"] = list(mais)
        p["envio"] = {c: str(max(d, 0)) for c, d in diff_envio.items()}
        p["qtd_envio"] = "1" if any(d > 0 for d in diff_envio.values()) else "0"
        p["tipo"] = "correção"
        a_mais = [f"+{q} {n}" for n, q in mais] + [f"+{d} {c}" for c, d in diff_envio.items() if d > 0]
        a_menos = [f"−{q} {n}" for n, q in menos] + [f"−{-d} {c}" for c, d in diff_envio.items() if d < 0]
        if a_mais:
            p["avisos"].append("pedido corrigido, imprime só a diferença: " + ", ".join(a_mais))
        if a_menos:
            p["avisos"].append("diminuiu (separar do que já foi): " + ", ".join(a_menos))
        if not a_mais and not a_menos:
            p["avisos"].append("igual ao que já foi impresso: nada novo para imprimir")

    def recusar(self, caminho, motivo):
        p = self.novo_pedido(os.path.basename(caminho), "", "", "", [])
        p["erro"] = True
        p["avisos"] = [motivo]
        p["caminho"] = mover_arquivo(caminho, os.path.join(self.pasta, "Verificar")) or caminho
        registrar(self.pasta, p, "erro")
        return p

    def avisar_chegada(self, chegaram):
        self.guardar_atual()
        selecionar = self.indice_atual()
        if selecionar is None:   # não estava conferindo nada: já abre o primeiro que chegou
            selecionar = next(i for i, p in enumerate(self.pedidos) if p is chegaram[0])
        self.atualizar_pedidos(selecionar)
        self.abas.select(self.pai)
        self.janela.bell()
        try:   # pisca o programa na barra de tarefas até alguém olhar
            hwnd = int(self.janela.wm_frame(), 16)
            win32gui.FlashWindowEx(hwnd, win32con.FLASHW_ALL | win32con.FLASHW_TIMERNOFG, 0, 0)
        except Exception:
            pass

    # ----- ações -----

    def mudar_setor(self):
        i = self.item_selecionado()
        if i is None:
            messagebox.showinfo("Mudar setor", "Clique primeiro no item que quer mudar de setor.")
            return
        nome = self.itens[i][0]
        atual = setor_do_item(nome, self.escolhas)
        novo = SETORES[(SETORES.index(atual) + 1) % len(SETORES)]
        self.escolhas[nome] = novo
        gravar_json(ARQUIVO_SETORES, self.escolhas)   # da próxima vez esse item já cai no setor escolhido
        self.itens[:] = ordenar_por_setor(self.itens)
        self.atualizar_lista(next(k for k, (n, _) in enumerate(self.itens) if n == nome))

    def abrir_pdf(self):
        p = self.atual
        if not p or not p.get("caminho"):
            return
        if not os.path.exists(p["caminho"]):
            messagebox.showwarning("Abrir PDF", f"Não achei o arquivo:\n{p['caminho']}")
            return
        os.startfile(p["caminho"])

    def remover_pedido(self):
        i = self.pedido_selecionado()
        if i is None:
            return
        p = self.pedidos[i]
        vai_mover = not p.get("impresso") and not p.get("erro")
        pergunta = f"Tirar o pedido da lista?\n{p['nome']}"
        if vai_mover:
            pergunta += "\n\nO PDF vai para a pasta Verificar."
        if not messagebox.askyesno("Remover", pergunta):
            return
        if vai_mover:
            novo = mover_arquivo(p["caminho"], os.path.join(self.pasta, "Verificar"))
            if not novo:
                messagebox.showwarning("Remover", "Não consegui mover o PDF (está aberto em outro programa?).")
                return
            p["caminho"] = novo
            registrar(self.pasta, p, "removido")
        self.pedidos.pop(i)
        self.atual = None
        self.atualizar_pedidos(i)

    def imprimir_atual(self):
        p = self.atual
        if not p:
            return
        if p.get("erro"):
            messagebox.showinfo("Imprimir", "Este arquivo não foi lido. Abra o PDF e faça pela aba Manual.")
            return
        if not p["itens"] and not (p["qtd_envio"].isdigit() and int(p["qtd_envio"])):
            messagebox.showinfo("Imprimir", "Não há etiquetas para imprimir neste pedido.")
            return
        if p.get("impresso") and not messagebox.askyesno(
                "Reimprimir", f"Este pedido já foi impresso às {p['impresso']}. Imprimir de novo?"):
            return
        self.imprimir_lista([p])

    def imprimir_todos(self):
        prontos = [p for p in self.pedidos if self.status(p) == "ok"]
        if not prontos:
            messagebox.showinfo("Imprimir", "Nenhum pedido ✅ esperando impressão.\n"
                                            "Os ⚠️ você imprime um de cada vez, depois de conferir.")
            return
        self.imprimir_lista(prontos)

    def imprimir_lista(self, pedidos):
        teste = self.teste.get()
        feitos = super().imprimir_lista(pedidos)
        if not feitos:
            return feitos
        hora = datetime.now().strftime("%H:%M") + (" (teste)" if teste else "")
        destino = os.path.join(self.pasta, "Impressos", date.today().strftime("%Y-%m-%d"))
        for p in feitos:
            reimpressao = bool(p.get("impresso"))
            p["impresso"] = hora
            if not reimpressao:
                p["caminho"] = mover_arquivo(p["caminho"], destino) or p["caminho"]
            if teste:
                registrar(self.pasta, p, "teste")   # teste não conta como impresso de verdade
            else:
                registrar(self.pasta, p, "impresso de novo" if reimpressao else "impresso")
                self.vistos.update(nome for nome, _ in p["itens"])
        gravar_json(ARQUIVO_VISTOS, sorted(self.vistos))
        self.atualizar_pedidos(self.indice_atual())
        return feitos


janela = tk.Tk()
configurar_janela(janela)
abas = ttk.Notebook(janela)
abas.pack(fill="both", expand=True)
aba_manual = ttk.Frame(abas)
aba_conferencia = ttk.Frame(abas)
abas.add(aba_manual, text="  Manual  ")
abas.add(aba_conferencia, text="  Conferência  ")
manual = App(janela, aba_manual)
for caminho_inicial in sys.argv[1:]:
    manual.carregar(caminho_inicial)
manual.atualizar_pedidos(0)
Conferencia(janela, aba_conferencia, abas)
janela.mainloop()
