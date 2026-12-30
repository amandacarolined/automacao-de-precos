"""Lê uma planilha de produtos, aplica descontos e gera um relatório.

Uso: python ajustar_precos.py
"""

from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

PASTA = Path(__file__).parent
ENTRADA = PASTA / "produtos.xlsx"
SAIDA = PASTA / "relatorio.xlsx"

# Regras: (mínimo de dias sem venda, desconto em %). Da maior para a menor.
REGRAS = [(90, 20), (60, 10), (30, 5)]

# O preço novo nunca fica abaixo do custo + esta margem (em %).
MARGEM_MINIMA = 10

COLUNAS = ["Produto", "Custo", "Preço", "Dias sem venda"]


def arredondar(valor):
    """Arredonda para 2 casas decimais, como em dinheiro."""
    return valor.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def escolher_desconto(dias):
    """Devolve o desconto (%) de acordo com os dias sem venda."""
    for minimo, desconto in REGRAS:
        if dias >= minimo:
            return desconto
    return 0


def calcular_preco(custo, preco, dias):
    """Devolve o preço novo e o motivo."""
    desconto = escolher_desconto(dias)
    if desconto == 0:
        return preco, "Sem desconto"

    preco_novo = arredondar(preco * (100 - desconto) / 100)
    preco_minimo = arredondar(custo * (100 + MARGEM_MINIMA) / 100)

    if preco <= preco_minimo:
        return preco, "Mantido: já está no preço mínimo"
    if preco_novo < preco_minimo:
        return preco_minimo, "Desconto limitado pela margem mínima"
    return preco_novo, f"{desconto}% de desconto"


def encontrar_erro(produto, custo, preco, dias):
    """Devolve o problema da linha, ou None se estiver tudo certo."""
    if not produto:
        return "Produto sem nome"
    for nome, valor in [("Custo", custo), ("Preço", preco), ("Dias sem venda", dias)]:
        if isinstance(valor, bool) or not isinstance(valor, (int, float)):
            return f"{nome} vazio ou não é número"
        if valor < 0 or (valor == 0 and nome != "Dias sem venda"):
            return f"{nome} inválido"
    return None


def ler_produtos(caminho):
    """Separa as linhas válidas das que precisam de revisão."""
    aba = load_workbook(caminho, data_only=True).active
    linhas = aba.iter_rows(values_only=True)
    cabecalho = list(next(linhas))

    faltando = [coluna for coluna in COLUNAS if coluna not in cabecalho]
    if faltando:
        raise SystemExit(f"Faltam colunas na planilha: {', '.join(faltando)}")
    posicoes = [cabecalho.index(coluna) for coluna in COLUNAS]

    validos, revisar = [], []
    for numero, linha in enumerate(linhas, start=2):
        if all(celula is None for celula in linha):
            continue
        produto, custo, preco, dias = [linha[p] for p in posicoes]
        erro = encontrar_erro(produto, custo, preco, dias)
        if erro:
            revisar.append([numero, produto, erro])
        else:
            validos.append([produto, Decimal(str(custo)), Decimal(str(preco)), dias])
    return validos, revisar


def escrever_aba(aba, cabecalho, linhas, colunas_dinheiro=()):
    """Escreve uma tabela na aba, já formatada."""
    aba.append(cabecalho)
    for linha in linhas:
        aba.append(linha)
    for linha in aba.iter_rows():
        for celula in linha:
            celula.font = Font(name="Arial", size=11)
    for celula in aba[1]:
        celula.font = Font(name="Arial", size=11, bold=True, color="FFFFFF")
        celula.fill = PatternFill("solid", fgColor="5B4B8A")
    for coluna in aba.columns:
        letra = coluna[0].column_letter
        aba.column_dimensions[letra].width = max(len(str(c.value or "")) for c in coluna) + 4
        if coluna[0].value in colunas_dinheiro:
            for celula in coluna[1:]:
                celula.number_format = '"R$" #,##0.00'
    aba.freeze_panes = "A2"


def main():
    if not ENTRADA.exists():
        raise SystemExit(f"Não encontrei o arquivo {ENTRADA.name}")

    validos, revisar = ler_produtos(ENTRADA)

    resultado = []
    for produto, custo, preco, dias in validos:
        novo, motivo = calcular_preco(custo, preco, dias)
        resultado.append([produto, dias, preco, novo, preco - novo, motivo])

    livro = Workbook()
    aba = livro.active
    aba.title = "Preços"
    dinheiro = ("Preço atual", "Preço novo", "Diferença")
    cabecalho = ["Produto", "Dias sem venda", *dinheiro, "Motivo"]
    escrever_aba(aba, cabecalho, resultado, dinheiro)
    escrever_aba(livro.create_sheet("Revisar"), ["Linha", "Produto", "Problema"], revisar)
    livro.save(SAIDA)

    alterados = sum(1 for linha in resultado if linha[4] > 0)
    print(f"Produtos analisados: {len(resultado)}")
    print(f"Preços alterados: {alterados}")
    print(f"Linhas para revisar: {len(revisar)}")
    print(f"Relatório salvo em: {SAIDA.name}")


if __name__ == "__main__":
    main()
