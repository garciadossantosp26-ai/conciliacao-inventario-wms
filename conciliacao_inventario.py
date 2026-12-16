"""
Conciliação de Inventário WMS
=============================

Após um inventário, dois tipos de divergência costumam aparecer:

  * paletes "em quarentena": existem fisicamente, mas o sistema não sabe onde estão;
  * posições "sistema sim / físico não": o sistema diz que há estoque no endereço,
    mas ele está vazio na conferência física.

Este script cruza as duas listas e sugere para qual endereço cada palete deve voltar,
usando duas premissas em ordem de prioridade:

  Premissa 1 (match exato): mesmo SKU + mesmo lote + mesma quantidade.
  Premissa 2 (match por SKU): mesmo SKU, para os paletes que sobraram da premissa 1.

Cada endereço só pode receber um palete. O resultado sai em Excel, com uma aba de
alocação e uma aba de resumo.

Uso:
    python conciliacao_inventario.py exemplo/dados_exemplo.xlsx
    python conciliacao_inventario.py entrada.xlsx -o resultado.xlsx
    python conciliacao_inventario.py entrada.xlsx --aba-paletes Quarentena --aba-posicoes Posicoes

A planilha de entrada precisa de duas abas, com as colunas nesta ordem (A a D):
    aba de paletes:  Etiqueta | SKU | Lote | Quantidade
    aba de posições: Endereço | SKU | Lote | Quantidade

Autor: Paulo Antonio Garcia dos Santos
"""

import argparse
import sys
from pathlib import Path

import pandas as pd

ABA_PALETES = "Quarentena"
ABA_POSICOES = "Sistema_sim_Fisico_nao"

RESOLVIDO_P1 = "RESOLVIDO P1"
RESOLVIDO_P2 = "RESOLVIDO P2"
SEM_POSICAO = "SEM POSIÇÃO LIVRE"


# ---------------------------------------------------------------- leitura e limpeza
def texto(valor) -> str:
    """Converte a célula em texto limpo ('' para vazio). 1001.0 vira '1001'."""
    if pd.isna(valor):
        return ""
    s = str(valor).strip()
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    return "" if s.lower() == "nan" else s


def numero(valor) -> float | None:
    try:
        return None if pd.isna(valor) else float(valor)
    except (TypeError, ValueError):
        return None


def ler_aba(arquivo: Path, aba: str, nome_id: str) -> pd.DataFrame:
    """Lê a aba e padroniza as 4 primeiras colunas como id, sku, lote e qtd."""
    df = pd.read_excel(arquivo, sheet_name=aba)
    if df.shape[1] < 4:
        sys.exit(f"A aba '{aba}' precisa de 4 colunas ({nome_id}, SKU, Lote, Quantidade).")
    df = df.iloc[:, :4].copy()
    df.columns = ["id", "sku", "lote", "qtd"]
    df["id"] = df["id"].map(texto)
    df["sku"] = df["sku"].map(texto)
    df["lote"] = df["lote"].map(texto)
    df["qtd"] = df["qtd"].map(numero)
    return df[df["sku"] != ""].reset_index(drop=True)   # ignora linhas sem SKU


# ---------------------------------------------------------------- conciliação
def conciliar(paletes: pd.DataFrame, posicoes: pd.DataFrame) -> pd.DataFrame:
    livres = posicoes.to_dict(orient="records")
    for pos in livres:
        pos["ocupado"] = False

    resultados = []

    # Premissa 1: SKU + lote + quantidade
    for pal in paletes.to_dict(orient="records"):
        destino = next(
            (p for p in livres
             if not p["ocupado"]
             and p["sku"] == pal["sku"]
             and p["lote"] == pal["lote"]
             and p["qtd"] == pal["qtd"]),
            None,
        )
        if destino:
            destino["ocupado"] = True
        resultados.append({
            "Etiqueta": pal["id"],
            "SKU": pal["sku"],
            "Lote": pal["lote"],
            "Quantidade": pal["qtd"],
            "Premissa 1 (SKU + Lote + Qtd)": destino["id"] if destino else "SEM MATCH",
            "Premissa 2 (SKU)": "Resolvido na P1" if destino else None,
            "Endereço Sugerido": destino["id"] if destino else None,
            "Status": RESOLVIDO_P1 if destino else None,
        })

    # Premissa 2: só SKU, para quem sobrou
    for res in resultados:
        if res["Status"]:
            continue
        destino = next((p for p in livres if not p["ocupado"] and p["sku"] == res["SKU"]), None)
        if destino:
            destino["ocupado"] = True
            res["Premissa 2 (SKU)"] = destino["id"]
            res["Endereço Sugerido"] = destino["id"]
            res["Status"] = RESOLVIDO_P2
        else:
            res["Premissa 2 (SKU)"] = "SEM MATCH"
            res["Endereço Sugerido"] = "SEM ENDEREÇO DISPONÍVEL"
            res["Status"] = SEM_POSICAO

    return pd.DataFrame(resultados)


def resumo(resultado: pd.DataFrame, total_posicoes: int) -> pd.DataFrame:
    contagem = resultado["Status"].value_counts()
    usados = int(contagem.get(RESOLVIDO_P1, 0) + contagem.get(RESOLVIDO_P2, 0))
    linhas = [
        ("Paletes analisados", len(resultado)),
        ("Resolvidos pela premissa 1 (SKU + Lote + Qtd)", int(contagem.get(RESOLVIDO_P1, 0))),
        ("Resolvidos pela premissa 2 (SKU)", int(contagem.get(RESOLVIDO_P2, 0))),
        ("Sem posição livre (análise manual)", int(contagem.get(SEM_POSICAO, 0))),
        ("Posições divergentes", total_posicoes),
        ("Posições que continuam sem palete", total_posicoes - usados),
    ]
    return pd.DataFrame(linhas, columns=["Indicador", "Valor"])


# ---------------------------------------------------------------- principal
def main() -> None:
    parser = argparse.ArgumentParser(description="Sugere endereços para paletes em quarentena após inventário.")
    parser.add_argument("entrada", help="planilha .xlsx com as abas de paletes e posições")
    parser.add_argument("-o", "--saida", help="planilha de saída (padrão: <entrada>_conciliado.xlsx)")
    parser.add_argument("--aba-paletes", default=ABA_PALETES)
    parser.add_argument("--aba-posicoes", default=ABA_POSICOES)
    args = parser.parse_args()

    entrada = Path(args.entrada)
    if not entrada.exists():
        sys.exit(f"Arquivo não encontrado: {entrada}")
    saida = Path(args.saida) if args.saida else entrada.with_name(f"{entrada.stem}_conciliado.xlsx")

    print(f"Lendo {entrada.name}...")
    paletes = ler_aba(entrada, args.aba_paletes, "Etiqueta")
    posicoes = ler_aba(entrada, args.aba_posicoes, "Endereço")
    print(f"  {len(paletes)} paletes em quarentena | {len(posicoes)} posições divergentes")

    resultado = conciliar(paletes, posicoes)
    tabela_resumo = resumo(resultado, len(posicoes))

    with pd.ExcelWriter(saida, engine="openpyxl") as writer:
        resultado.to_excel(writer, sheet_name="Resultado_Alocacao", index=False)
        tabela_resumo.to_excel(writer, sheet_name="Resumo", index=False)

    print()
    for indicador, valor in tabela_resumo.itertuples(index=False):
        print(f"  {indicador}: {valor}")
    print(f"\nArquivo gerado: {saida}")


if __name__ == "__main__":
    main()
