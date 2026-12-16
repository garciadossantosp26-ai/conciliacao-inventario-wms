# Conciliação de Inventário WMS

Script em Python e Pandas que cruza as divergências de um inventário e **sugere automaticamente para qual endereço cada palete "perdido" deve voltar**.

## O problema

Depois de um inventário (ou de uma mudança de galpão), aparecem dois tipos de divergência:

- **Paletes em quarentena:** existem fisicamente, mas o sistema não sabe onde estão.
- **Posições "sistema sim / físico não":** o WMS diz que há estoque no endereço, mas ele está vazio na conferência.

Fazer esse cruzamento à mão, palete por palete, em centenas de linhas de Excel é lento e cheio de erro.

## A solução

O script lê as duas listas e faz a alocação em duas etapas, da mais confiável para a menos confiável:

| Etapa | Regra | Por quê |
|---|---|---|
| Premissa 1 | Mesmo **SKU + lote + quantidade** | Praticamente certeza de que é o palete daquele endereço |
| Premissa 2 | Mesmo **SKU** | Para o que sobrou: o produto bate, o lote ou a quantidade precisam de conferência |

Cada endereço recebe no máximo um palete. O que não encontra posição fica marcado para análise manual.

```
 Paletes em quarentena ─┐
                        ├─> Premissa 1 (SKU+Lote+Qtd) ─> Premissa 2 (SKU) ─> Excel com endereço sugerido + resumo
 Posições divergentes ──┘
```

## Exemplo de resultado

Com os dados fictícios da pasta `exemplo/`:

```
  Paletes analisados: 60
  Resolvidos pela premissa 1 (SKU + Lote + Qtd): 33
  Resolvidos pela premissa 2 (SKU): 17
  Sem posição livre (análise manual): 10
```

A planilha gerada tem duas abas:

- **Resultado_Alocacao:** cada palete com o endereço sugerido e a premissa que resolveu.
- **Resumo:** os indicadores acima, prontos para reportar.

## Tecnologias

- Python 3.10+
- Pandas
- openpyxl (leitura e escrita de Excel)

## Como usar

```bash
pip install -r requirements.txt

# (opcional) gera de novo os dados de exemplo
python exemplo/gerar_dados_exemplo.py

# roda a conciliação
python conciliacao_inventario.py exemplo/dados_exemplo.xlsx
```

O resultado é salvo como `exemplo/dados_exemplo_conciliado.xlsx`.

### Usando com a sua planilha

A planilha precisa de duas abas, com as colunas nesta ordem (A a D). Os nomes das colunas podem ser diferentes; o que importa é a ordem.

| Aba | A | B | C | D |
|---|---|---|---|---|
| `Quarentena` | Etiqueta | SKU | Lote | Quantidade |
| `Sistema_sim_Fisico_nao` | Endereço | SKU | Lote | Quantidade |

Se as abas tiverem outros nomes:

```bash
python conciliacao_inventario.py inventario.xlsx --aba-paletes "Paletes" --aba-posicoes "Posicoes" -o resultado.xlsx
```

## Contexto

Desenvolvi a primeira versão deste script para tratar as inconsistências de estoque após a mudança de galpão de um operador logístico, como apoio à equipe de inventário. Esta versão foi reescrita de forma genérica e usa apenas dados fictícios.

## Autor

**Paulo Antonio Garcia dos Santos**
Automação de processos com Python | Análise de Dados | Logística

- [Portfólio](https://garciadossantosp26-ai.github.io/paulo-antonio.github.io/)
- [LinkedIn](https://www.linkedin.com/in/paulo-antonio-garcia-dos-santos-504220277/)
