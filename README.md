# Etiquetas de Refeições

App desktop que lê os pedidos de refeição das unidades hospitalares (PDF ou Excel) e imprime todas as etiquetas na impressora térmica, na ordem de montagem. Feito para a cozinha da **Picante**, onde substituiu o preenchimento de etiquetas à mão.

![Janela do app](docs/janela.png)

## O problema

Todo dia chegam pedidos de várias unidades, cada um com dezenas de marmitas (padrão e específicas), mingaus, sucos, sobremesas, saladas e talheres. Antes, as etiquetas eram digitadas uma a uma ou escritas à mão. Isso era lento e abria espaço pra erro na hora de separar qual marmita vai pra qual paciente.

## O que o app faz

- **Lê o pedido sozinho.** Abre o PDF da planilha de solicitação (ou o Excel de requisição) e extrai unidade, data, refeição e cada item com a quantidade.
- **Vários pedidos de uma vez.** Dá pra abrir vários arquivos juntos. Cada pedido fica separado, sem somar itens de unidades diferentes.
- **Planilha do mês inteiro.** Quando o Excel tem várias abas (uma por dia), o app pergunta quais refeições abrir e já deixa marcadas as de hoje.
- **Etiqueta de envio.** Lê o quadro "Itens para envio" e monta uma etiqueta-resumo com salada, branda, fruta, doce, talher e colher.
- **Prévia ao vivo.** Mostra a etiqueta exatamente como vai sair, e ela se atualiza enquanto você edita.
- **Ordem de impressão.** Dá pra reordenar, adicionar, excluir ou mudar a quantidade dos itens, e salvar a ordem como padrão para os próximos pedidos.
- **Histórico de impressões.** Cada envio para a impressora fica guardado: quando, quem, qual computador, o que o pedido pedia e o que foi impresso de fato. Dá pra consultar na tela ou abrir no Excel.
- **Impressão direta.** Manda para a impressora térmica (Elgin L42 Pro, etiqueta 57,5 × 40 mm), com um trabalho de impressão por pedido e um modo teste que imprime 1 de cada.

| Etiqueta de refeição | Etiqueta de envio |
|---|---|
| ![Etiqueta de refeição](docs/etiqueta_refeicao.png) | ![Etiqueta de envio](docs/etiqueta_envio.png) |

## Histórico

Serve de prova quando alguém pergunta "o que saiu na etiqueta?". A cada impressão o app grava um registro em `C:\Pedidos\Histórico` (a pasta pode ser trocada no menu Histórico):

- um arquivo por mês (`historico_AAAA-MM.jsonl`); os meses anteriores ficam guardados;
- data e hora, usuário do Windows, computador, arquivo de origem, unidade, refeição e data do pedido;
- cada item com a quantidade **pedida** e a **impressa**, marcando o que foi alterado, incluído ou retirado à mão;
- etiqueta de envio e cópias;
- tipo do envio: normal, correção, reimpressão, teste ou erro (com a mensagem). Só normal e correção somam nos totais.

No menu **Histórico ▾ → Ver histórico na tela** dá pra escolher o mês e a unidade, ver o total de etiquetas e clicar num envio para ver os itens impressos. O mesmo conteúdo sai num `Histórico AAAA-MM.xlsx` com Resumo do dia, Detalhe e Resumo do mês.

![Histórico na tela](docs/historico.png)

O registro mostra o que foi **enviado** para a impressora. Se a etiqueta enroscar na impressora, isso não aparece.

## Regras de negócio

- **Sobremesa padrão:** às segundas, sábados e domingos entra como *doce*. Nos outros dias, como *fruta*.
- **Sobremesa pastosa:** sai 1 etiqueta por pedido, com o total no nome (ex.: `SOBREMESA PASTOSA 7`).
- **Sobremesa DM:** é ignorada.
- **Itens variados:** só mingau, suco e misto viram etiqueta, junto com a observação do pedido (ex.: `MINGAU DE MAISENA SEM AÇÚCAR`).
- **Bandejão:** os itens da planilha Excel com esse nome não geram etiqueta.

## Como funciona

```mermaid
flowchart LR
    A[PDF / Excel do pedido] --> B[Leitura das tabelas<br/>pdfplumber / openpyxl]
    B --> C[Itens + quadro de envio<br/>+ itens variados]
    C --> D[Conferência na tela<br/>ordem, quantidades, prévia]
    D --> E[Imagem da etiqueta<br/>Pillow]
    E --> F[Impressora térmica<br/>pywin32 / GDI]
```

## Tecnologias

- **Python 3** com **Tkinter/ttk** para a interface
- **pdfplumber** para ler as tabelas dos PDFs
- **openpyxl** para ler as planilhas Excel
- **Pillow** para desenhar a etiqueta (logo, texto que se ajusta ao espaço)
- **pywin32** para imprimir direto na impressora do Windows
- **PyInstaller** para gerar um `.exe` único, sem precisar instalar o Python

## Como rodar

Requer Windows (a impressão usa a API do Windows).

```powershell
pip install -r requirements.txt
python etiquetas_app.py
```

Também dá pra arrastar um ou mais pedidos em cima do programa, ou passar os arquivos na linha de comando:

```powershell
python etiquetas_app.py pedido1.pdf pedido2.pdf
```

### Gerar o executável

```powershell
pip install pyinstaller
python -m PyInstaller --noconfirm Etiquetas.spec
```

O programa fica na pasta `dist/Etiquetas/`. Para levar para outro computador, copie a pasta inteira (o `Etiquetas.exe` precisa da pasta `_internal` ao lado).

### Configuração

No topo do `etiquetas_app.py`:

| Constante | Para que serve |
|---|---|
| `NOME_IMPRESSORA` | nome da impressora no Windows |
| `ETIQUETA_LARGURA_MM`, `ETIQUETA_ALTURA_MM` | tamanho da etiqueta |
| `AJUSTE_X_MM`, `AJUSTE_Y_MM`, `ESCALA` | ajuste fino da posição na etiqueta |

A ordem padrão de impressão fica salva em `ordem_impressao.json`, ao lado do programa.

## Estrutura

```
etiquetas_app.py        app completo: leitura, desenho, impressão e janela
Etiquetas.spec          configuração do PyInstaller
ordem_impressao.json    ordem padrão dos itens
docs/                   imagens do README
```

## Autor

**Hugo Vieira**. [GitHub](https://github.com/hugo808ts)

Licença [MIT](LICENSE).
