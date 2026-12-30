# Automação de ajuste de preços

Programa em Python que lê uma planilha de produtos, aplica descontos conforme o tempo sem venda e gera um relatório pronto em Excel.

![Tabela com preços antes e depois da automação](resultado.png)

> A loja, os produtos e os preços são fictícios.

## Problema

Ajustar preços à mão exige abrir a planilha, conferir há quanto tempo cada produto está parado, calcular o desconto e anotar o que mudou. É repetitivo e fácil de errar.

## Solução

O programa faz isso de uma vez, seguindo estas regras:

| Dias sem venda | Desconto |
|---|---|
| Menos de 30 | Sem desconto |
| 30 a 59 | 5% |
| 60 a 89 | 10% |
| 90 ou mais | 20% |

- **Margem protegida:** o desconto nunca deixa o preço abaixo do custo + 10%.
- **Dados com problema:** linhas com preço vazio ou inválido vão para a aba "Revisar", em vez de travar o programa.
- **Original preservado:** a planilha de entrada não é alterada.

## Resultado com a planilha de exemplo

- 13 produtos analisados
- 8 preços alterados
- 2 linhas separadas para revisão

## Como executar

É preciso ter o Python 3 instalado.

```bash
pip install -r requirements.txt
python ajustar_precos.py
```

O programa lê `produtos.xlsx` e cria `relatorio.xlsx`. Para mudar os descontos, edite `REGRAS` no começo de `ajustar_precos.py`.

## Tecnologias

Python e openpyxl (biblioteca que lê e cria planilhas do Excel).

---

Projeto de estudo feito por **Amanda**, com apoio de IA (Claude).
