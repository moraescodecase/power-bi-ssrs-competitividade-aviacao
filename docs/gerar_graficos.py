"""Gráficos do README, calculados dos microdados da ANAC que estão em dados/.

pip install -r docs/requirements.txt
python docs/gerar_graficos.py
"""

from pathlib import Path

import matplotlib.pyplot as plt
import pandas as pd

RAIZ = Path(__file__).resolve().parent.parent
SAIDA = RAIZ / "docs"
AZUL, CINZA, TINTA, TINTA_SUAVE = "#2a78d6", "#b9b8b2", "#0b0b0b", "#52514e"
plt.rcParams["text.parse_math"] = False  # "$" é cifrão, não fórmula


def br(valor: float, casas: int = 1) -> str:
    return f"{valor:,.{casas}f}".replace(",", "_").replace(".", ",").replace("_", ".")


def salvar(fig, nome: str, titulo: str, subtitulo: str, nota: str) -> None:
    """Aplica título, subtítulo e fonte no mesmo lugar em todos os gráficos e salva o PNG."""
    altura = fig.get_figheight()
    fig.get_layout_engine().set(rect=(0, 0.42 / altura, 1, 1 - 1.3 / altura))
    fig.text(0.015, 1 - 0.14 / altura, titulo, va="top", fontsize=14, fontweight="bold", color=TINTA)
    fig.text(0.015, 1 - 0.48 / altura, subtitulo, va="top", fontsize=10.5, color=TINTA_SUAVE)
    fig.text(0.015, 0.12 / altura, nota, fontsize=8.5, color=TINTA_SUAVE)
    fig.savefig(SAIDA / f"{nome}.png", dpi=150, facecolor="white")
    plt.close(fig)


def limpar(ax, eixo_valor: str) -> None:
    """Remove o eixo de valores (os números já estão nas marcas) e as bordas."""
    getattr(ax, f"{eixo_valor}axis").set_visible(False)
    ax.spines[["top", "right", "left", "bottom"]].set_visible(False)
    ax.tick_params(length=0, labelsize=10)


def barras_h(ax, nomes, valores, rotulos, cores, folga: float = 1.3) -> None:
    marcas = ax.barh(list(nomes), list(valores), color=cores, height=0.66)
    ax.bar_label(marcas, rotulos, padding=5, fontsize=10, color=TINTA)
    ax.invert_yaxis()
    ax.set_xlim(0, max(valores) * folga)
    limpar(ax, "x")


def barras_v(ax, nomes, valores, rotulos, cores, folga: float = 1.18) -> None:
    marcas = ax.bar(list(nomes), list(valores), color=cores, width=0.68)
    ax.bar_label(marcas, rotulos, padding=3, fontsize=9.5, color=TINTA)
    ax.set_ylim(0, max(valores) * folga)
    limpar(ax, "y")

MESES = ["Jan", "Fev", "Mar", "Abr", "Mai"]
NOMES = {"TAM": "LATAM", "AZU": "Azul", "GLO": "GOL"}
FONTE = "Fonte: microdados de tarifas da ANAC, jan–mai/2024. Receita estimada = tarifa × assentos comercializados."
PAR = ["ORIGEM", "DESTINO"]


def carregar() -> pd.DataFrame:
    arquivos = sorted((RAIZ / "dados").glob("2024*.CSV"))
    df = pd.concat(pd.read_csv(a, sep=";", encoding="latin-1", decimal=",") for a in arquivos)
    df["RECEITA"] = df["TARIFA"] * df["ASSENTOS"]
    return df


def mercado_mensal(df: pd.DataFrame) -> None:
    mes = df.groupby("MES")[["RECEITA", "ASSENTOS"]].sum()
    paineis = [("Assentos (milhões)", mes["ASSENTOS"] / 1e6, 2),
               ("Receita estimada (R$ bilhões)", mes["RECEITA"] / 1e9, 2),
               ("Tarifa média (R$)", mes["RECEITA"] / mes["ASSENTOS"], 0)]
    fig, eixos = plt.subplots(1, 3, figsize=(11, 4.2), layout="constrained")
    for ax, (nome, serie, casas) in zip(eixos, paineis):
        barras_v(ax, MESES, serie, [br(v, casas) for v in serie], [CINZA] * 4 + [AZUL])
        ax.set_title(nome, loc="left", fontsize=10.5, color=TINTA)
    salvar(fig, "mercado_mensal", "Em maio, mais assentos vendidos e menos receita",
           "O volume foi o maior do período, mas a tarifa média foi a menor", FONTE)


def participacao(df: pd.DataFrame) -> None:
    total = df.groupby("EMPRESA")[["RECEITA", "ASSENTOS"]].sum()
    parte = (total / total.sum() * 100).loc[list(NOMES)]
    fig, ax = plt.subplots(figsize=(9, 4.2), layout="constrained")
    for i, (coluna, cor, nome) in enumerate([("RECEITA", AZUL, "Receita"), ("ASSENTOS", CINZA, "Assentos")]):
        posicoes = [j + (i - 0.5) * 0.36 for j in range(len(parte))]
        marcas = ax.barh(posicoes, parte[coluna], height=0.34, color=cor, label=nome)
        ax.bar_label(marcas, [f"{br(v)}%" for v in parte[coluna]], padding=5, fontsize=10, color=TINTA)
    ax.set_yticks(range(len(parte)), [NOMES[e] for e in parte.index])
    ax.invert_yaxis()
    ax.set_xlim(0, parte.max().max() * 1.2)
    limpar(ax, "x")
    ax.legend(frameon=False, fontsize=10, loc="lower right")
    salvar(fig, "participacao_empresas", "A Azul fatura acima do seu volume; a GOL, abaixo",
           "Participação das três maiores empresas na receita e nos assentos", FONTE)


def empresas_por_par(df: pd.DataFrame) -> pd.DataFrame:
    vendas = df[df["ASSENTOS"] > 0]
    return vendas.groupby(PAR).agg(empresas=("EMPRESA", "nunique"), assentos=("ASSENTOS", "sum"),
                                   receita=("RECEITA", "sum"))


def concorrencia(df: pd.DataFrame) -> None:
    pares = empresas_por_par(df)
    grupo = pares["empresas"].clip(upper=3).map({1: "1 empresa", 2: "2 empresas", 3: "3 ou mais"})
    tabela = pares.groupby(grupo).agg(pares=("assentos", "size"), assentos=("assentos", "sum"))
    fig, eixos = plt.subplots(1, 2, figsize=(10, 3.6), layout="constrained")
    for ax, coluna, nome in [(eixos[0], "pares", "Pares de origem e destino"),
                             (eixos[1], "assentos", "Assentos vendidos")]:
        parte = tabela[coluna] / tabela[coluna].sum() * 100
        barras_h(ax, parte.index, parte, [f"{br(v)}%" for v in parte], [AZUL, CINZA, CINZA])
        ax.set_title(nome, loc="left", fontsize=10.5, color=TINTA)
    um = tabela.loc["1 empresa"]
    salvar(fig, "concorrencia_rotas", "Há muitas rotas sem concorrência, mas com pouco volume",
           f"{br(um['pares'], 0)} de {br(len(pares), 0)} pares são vendidos por uma só empresa e somam "
           f"{br(um['assentos'] / pares['assentos'].sum() * 100)}% dos assentos", FONTE)


def vantagem_azul(pares: pd.DataFrame, rival: str) -> tuple[float, float, int]:
    """Quanto a tarifa média da Azul supera a da rival: no geral e nas rotas em comum.

    Nas rotas em comum, as duas empresas usam o mesmo peso (soma dos assentos de ambas).
    Assim, a diferença mede preço, e não a escolha de rotas mais caras.
    """
    azul, outra = (pares[pares["EMPRESA"] == e].set_index(PAR) for e in ("AZU", rival))
    geral = (azul["RECEITA"].sum() / azul["ASSENTOS"].sum()) / (outra["RECEITA"].sum() / outra["ASSENTOS"].sum()) - 1
    comum = azul.join(outra, how="inner", lsuffix="_azul", rsuffix="_rival")
    peso = comum["ASSENTOS_azul"] + comum["ASSENTOS_rival"]
    preco = {e: (comum[f"RECEITA_{e}"] / comum[f"ASSENTOS_{e}"] * peso).sum() for e in ("azul", "rival")}
    return geral, preco["azul"] / preco["rival"] - 1, len(comum)


def azul_mesmas_rotas(df: pd.DataFrame) -> None:
    pares = df.groupby([*PAR, "EMPRESA"])[["RECEITA", "ASSENTOS"]].sum().reset_index()
    pares = pares[pares["ASSENTOS"] > 0]
    fig, eixos = plt.subplots(1, 2, figsize=(10, 3.9), layout="constrained")
    for ax, rival in zip(eixos, ["TAM", "GLO"]):
        *valores, comuns = vantagem_azul(pares, rival)
        barras_v(ax, ["Média geral", "Nas mesmas rotas"], [v * 100 for v in valores],
                 [f"+{br(v * 100)}%" for v in valores], [CINZA, AZUL], 1.25)
        ax.set_title(f"Azul × {NOMES[rival]} ({br(comuns, 0)} rotas em comum)", loc="left",
                     fontsize=10.5, color=TINTA)
    salvar(fig, "azul_mesmas_rotas", "Nas mesmas rotas, a Azul cobra quase o mesmo que as rivais",
           "Quanto a tarifa média da Azul supera a da rival. A diferença geral vem mais das rotas que ela atende", FONTE)


def main() -> None:
    plt.switch_backend("Agg")
    df = carregar()
    for grafico in (mercado_mensal, participacao, concorrencia, azul_mesmas_rotas):
        grafico(df)


if __name__ == "__main__":
    main()
