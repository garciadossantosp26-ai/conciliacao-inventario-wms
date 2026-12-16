"""
Gera exemplo/dados_exemplo.xlsx com dados 100% fictícios para testar a conciliação.

O cenário tem casos dos três tipos:
  * paletes que batem SKU + lote + quantidade (premissa 1);
  * paletes que só batem o SKU (lote ou quantidade diferente: premissa 2);
  * paletes sem nenhuma posição livre do mesmo SKU.

Uso:
    python exemplo/gerar_dados_exemplo.py
"""

import random
from pathlib import Path

import pandas as pd

random.seed(42)
PASTA = Path(__file__).resolve().parent

skus = [f"SKU-{n:04d}" for n in range(1, 31)]
ruas = ["A", "B", "C", "D"]


def endereco(i: int) -> str:
    return f"{ruas[i % len(ruas)]}{(i // 4) % 20 + 1:02d}-{i % 5 + 1:02d}-{i % 3 + 1}"


paletes, posicoes = [], []
for i in range(60):
    sku = random.choice(skus)
    lote = f"L{random.randint(2400, 2499)}"
    qtd = random.choice([12, 24, 36, 48, 60, 120])
    paletes.append({"Etiqueta": f"PAL{100000 + i}", "SKU": sku, "Lote": lote, "Quantidade": qtd})

    caso = random.random()
    if caso < 0.55:                                   # premissa 1: tudo igual
        posicoes.append({"Endereço": endereco(i), "SKU": sku, "Lote": lote, "Quantidade": qtd})
    elif caso < 0.85:                                 # premissa 2: só o SKU bate
        outro_lote = f"L{random.randint(2400, 2499)}"
        posicoes.append({"Endereço": endereco(i), "SKU": sku, "Lote": outro_lote,
                         "Quantidade": random.choice([12, 24, 36])})
    # o restante fica sem posição

for j in range(60, 70):                               # posições de SKUs sem palete correspondente
    posicoes.append({"Endereço": endereco(j), "SKU": f"SKU-{random.randint(900, 999)}",
                     "Lote": f"L{random.randint(2400, 2499)}", "Quantidade": 24})

random.shuffle(posicoes)

arquivo = PASTA / "dados_exemplo.xlsx"
with pd.ExcelWriter(arquivo, engine="openpyxl") as writer:
    pd.DataFrame(paletes).to_excel(writer, sheet_name="Quarentena", index=False)
    pd.DataFrame(posicoes).to_excel(writer, sheet_name="Sistema_sim_Fisico_nao", index=False)

print(f"Gerado: {arquivo} ({len(paletes)} paletes, {len(posicoes)} posições)")
