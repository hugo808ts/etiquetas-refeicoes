"""Teste SÓ DE LEITURA da caixa do Yahoo.

Conecta, lista os e-mails dos últimos dias com anexo, baixa os PDFs para uma
pasta temporária e roda a leitura do programa em cada um.
Não marca como lido, não move e não apaga nada. Não imprime.

Uso:  python teste_email.py
Pede o e-mail e a senha de app na hora (a senha não aparece nem fica salva).
"""
import os
import sys
import imaplib
import email
import tempfile
from email import policy
from email.header import decode_header, make_header
from datetime import date, timedelta
from getpass import getpass

sys.stdout.reconfigure(encoding="utf-8")

SERVIDOR = "imap.mail.yahoo.com"
DIAS = 2   # quantos dias para trás olhar


def carregar_leitura():
    """Carrega as funções de leitura do etiquetas_app.py sem abrir a janela."""
    pasta = os.path.dirname(os.path.abspath(__file__))
    caminho = os.path.join(pasta, "etiquetas_app.py")
    codigo = open(caminho, encoding="utf-8").read().split("\njanela = tk.Tk()")[0]
    ns = {"__file__": caminho, "__name__": "leitura"}
    exec(compile(codigo, caminho, "exec"), ns)
    return ns


def texto(valor):
    return str(make_header(decode_header(valor or "")))


def conferir_total(caminho, ns):
    """Soma da coluna PADRÃO deve bater com a linha TOTAL do PDF."""
    import pdfplumber
    with pdfplumber.open(caminho) as pdf:
        linhas = pdf.pages[0].extract_tables()[0]
    col, soma, total = None, 0, None
    for linha in linhas:
        c = [ns["limpar"](x) for x in linha]
        if "PADRÃO" in c and "ESPECÍFICAS" in c:
            col = c.index("PADRÃO")
            continue
        if col is None:
            continue
        if c[col] == "TOTAL":
            total = int(c[col + 1]) if c[col + 1].isdigit() else None
            break
        if c[col] and c[col + 1].isdigit():
            soma += int(c[col + 1])
    return soma, total


def main():
    usuario = input("E-mail do Yahoo: ").strip()
    senha = getpass("Senha de app (não aparece ao digitar): ").strip()

    print(f"\nConectando em {SERVIDOR}...")
    imap = imaplib.IMAP4_SSL(SERVIDOR, 993)
    try:
        imap.login(usuario, senha)
    except imaplib.IMAP4.error as erro:
        print(f"❌ Não consegui entrar: {erro}")
        print("   Confira o e-mail completo e se a senha é a SENHA DE APP (não a senha normal).")
        return
    print("✅ Login OK\n")

    _, pastas = imap.list()
    print("Pastas da conta:")
    for p in pastas:
        print("  ", p.decode(errors="replace"))

    imap.select("INBOX", readonly=True)   # readonly: nada muda na caixa
    desde = (date.today() - timedelta(days=DIAS)).strftime("%d-%b-%Y")
    _, ids = imap.search(None, "SINCE", desde)
    ids = ids[0].split()
    print(f"\n{len(ids)} e-mail(s) na caixa de entrada desde {desde}\n")

    ns = carregar_leitura()
    pasta_tmp = tempfile.mkdtemp(prefix="teste_email_")

    for num in ids:
        _, dados = imap.fetch(num, "(BODY.PEEK[])")
        msg = email.message_from_bytes(dados[0][1], policy=policy.default)
        print("=" * 70)
        print(f"De:      {texto(msg['From'])}")
        print(f"Assunto: {texto(msg['Subject'])}")
        print(f"Data:    {msg['Date']}")

        anexos = [p for p in msg.iter_attachments() if p.get_filename()]
        pdfs = [p for p in anexos if p.get_filename().lower().endswith(".pdf")]
        outros = [p.get_filename() for p in anexos if p not in pdfs]
        if outros:
            print(f"   outros anexos: {outros}")
        if not pdfs:
            print("   ⚠️ sem PDF")
            continue
        if len(pdfs) > 1:
            print(f"   ⚠️ {len(pdfs)} PDFs no mesmo e-mail")

        for parte in pdfs:
            nome = parte.get_filename()
            caminho = os.path.join(pasta_tmp, f"{num.decode()}_{os.path.basename(nome)}")
            with open(caminho, "wb") as f:
                f.write(parte.get_payload(decode=True))
            print(f"   PDF: {nome}")
            try:
                unidade, data_ped, refeicao, itens, envio = ns["ler_pedido"](caminho)
                soma, total = conferir_total(caminho, ns)
            except Exception as erro:
                print(f"   ❌ não consegui ler: {type(erro).__name__}: {erro}")
                continue
            etiquetas = sum(q for _, q in itens)
            ok_total = "✅" if total is not None and soma == total else "⚠️"
            print(f"   {unidade} | {data_ped} | {refeicao} | {etiquetas} etiquetas | "
                  f"padrão {soma} x TOTAL {total} {ok_total}")

    imap.logout()
    print(f"\nPDFs baixados (só para conferência) em: {pasta_tmp}")
    print("Nada foi alterado na caixa de e-mail.")


if __name__ == "__main__":
    main()
