"""
Agenda Inteligente do Bloco Cirurgico - Entrega Parcial 1
Algoritmo guloso (Greedy) para o problema de mochila multipla.

Le a fila de cirurgias e o calendario das salas, aplica a heuristica gulosa
(SPT - Shortest Processing Time - para ordem de insercao, Best Fit para
escolha da sala/dia) e calcula os entregaveis pedidos:

    1. Quantas cirurgias couberam
    2. Quantas ficaram na fila
    3. Horas de sala ocupadas e horas vazias
    4. Mapa visual de um dia (salas x horarios)
    5. Este proprio codigo, comentado e rodando

Uso:
    python fase1_greedy.py caminho/para/Base_1_etapa.xlsx
"""

import sys
from datetime import datetime, timedelta

import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches


# ---------------------------------------------------------------------------
# 1. Leitura dos dados
# ---------------------------------------------------------------------------

def carregar_cirurgias(caminho_arquivo):
    """
    Le a aba '02_fila_cirurgias' e devolve apenas as colunas necessarias
    nesta fase: id, duracao prevista e tempo de setup (ambos em minutos).

    O tempo de setup e lido por cirurgia (coluna 'tempo_setup_min') em vez
    de tratado como uma constante fixa, para o codigo continuar correto
    mesmo se uma revisao futura da base variar o setup por procedimento.
    """
    df = pd.read_excel(caminho_arquivo, sheet_name="02_fila_cirurgias")

    cirurgias = df[["id_cirurgia", "duracao_prevista_min", "tempo_setup_min",
                     "data_solicitacao"]].copy()
    cirurgias.columns = ["id", "duracao", "setup", "data_solicitacao"]

    # tipos numericos, por seguranca
    cirurgias["duracao"] = cirurgias["duracao"].astype(int)
    cirurgias["setup"] = cirurgias["setup"].astype(int)

    return cirurgias


def carregar_calendario(caminho_arquivo):
    """
    Le a aba '06_sala_calendario', descarta os dias em que a sala nao abre
    (disponivel == 0, feriados) e calcula a capacidade de cada combinacao
    sala/dia em minutos, a partir de hora_abertura e hora_fechamento.
    """
    df = pd.read_excel(caminho_arquivo, sheet_name="06_sala_calendario")
    df = df[df["disponivel"] == 1].copy()

    def minutos_desde_meia_noite(hora_texto):
        h, m = str(hora_texto).split(":")
        return int(h) * 60 + int(m)

    df["abertura_min"] = df["hora_abertura"].apply(minutos_desde_meia_noite)
    df["fechamento_min"] = df["hora_fechamento"].apply(minutos_desde_meia_noite)
    df["capacidade_min"] = df["fechamento_min"] - df["abertura_min"]

    calendario = df[["data", "id_sala", "abertura_min", "fechamento_min",
                      "capacidade_min"]].copy()
    calendario["data"] = pd.to_datetime(calendario["data"])

    return calendario


# ---------------------------------------------------------------------------
# 2. Algoritmo guloso
# ---------------------------------------------------------------------------

def alocar_greedy(cirurgias, calendario):
    """
    Heuristica gulosa para o problema de mochila multipla.

    Ordem de insercao (prioridade de quem entra primeiro): SPT, ou seja,
    cirurgias mais curtas primeiro. Isso tende a maximizar o NUMERO de
    cirurgias encaixadas, que e o objetivo desta fase (empate resolvido
    pela data do pedido, para dar preferencia a quem espera ha mais tempo).

    Escolha da sala/dia (bin) para cada cirurgia: Best Fit, ou seja, dentre
    todas as combinacoes sala/dia com espaco suficiente, escolhe-se a que
    sobra menos espaco depois de encaixar a cirurgia. Isso preserva janelas
    de tempo maiores em outras salas/dias para as cirurgias seguintes.

    Regra de capacidade (igual a formulacao do modelo):
        - Primeira cirurgia do dia: custo marginal = duracao (sem setup).
        - Demais cirurgias do dia: custo marginal = duracao + setup.

    Devolve:
        bins: dicionario {(sala, data): {"capacidade", "usado", "cirurgias": [...] } }
        fila_restante: lista de ids de cirurgias que nao couberam em lugar nenhum
    """
    # Ordena a fila por SPT (duracao crescente), com desempate por data do pedido
    fila_ordenada = cirurgias.sort_values(
        by=["duracao", "data_solicitacao", "id"]
    ).reset_index(drop=True)

    # Inicializa uma "mochila" para cada combinacao sala/dia
    bins = {}
    for _, linha in calendario.iterrows():
        chave = (linha["id_sala"], linha["data"])
        bins[chave] = {
            "capacidade": linha["capacidade_min"],
            "abertura_min": linha["abertura_min"],
            "usado": 0,
            "cirurgias": [],  # lista de (id_cirurgia, duracao, setup_aplicado)
        }

    fila_restante = []

    for _, cirurgia in fila_ordenada.iterrows():
        melhor_bin = None
        menor_sobra = None

        for chave, bin_info in bins.items():
            primeira_do_dia = len(bin_info["cirurgias"]) == 0
            setup_aplicado = 0 if primeira_do_dia else cirurgia["setup"]
            custo_marginal = cirurgia["duracao"] + setup_aplicado

            sobra_depois = bin_info["capacidade"] - bin_info["usado"] - custo_marginal
            if sobra_depois >= 0:
                # Best Fit: guarda a sala/dia que deixaria a menor sobra
                if menor_sobra is None or sobra_depois < menor_sobra:
                    menor_sobra = sobra_depois
                    melhor_bin = (chave, setup_aplicado, custo_marginal)

        if melhor_bin is None:
            # Nao coube em nenhuma sala/dia: permanece na fila
            fila_restante.append(cirurgia["id"])
        else:
            chave, setup_aplicado, custo_marginal = melhor_bin
            bins[chave]["usado"] += custo_marginal
            bins[chave]["cirurgias"].append(
                (cirurgia["id"], int(cirurgia["duracao"]), setup_aplicado)
            )

    return bins, fila_restante


# ---------------------------------------------------------------------------
# 3. Entregaveis 1, 2 e 3: contagens e horas
# ---------------------------------------------------------------------------

def calcular_metricas(bins, fila_restante, total_cirurgias):
    """
    Calcula os entregaveis de contagem e tempo pedidos pelo professor:
    quantas cirurgias couberam, quantas ficaram na fila, e quantas horas
    de sala foram ocupadas versus quantas sobraram vazias.
    """
    alocadas = sum(len(b["cirurgias"]) for b in bins.values())
    minutos_ocupados = sum(b["usado"] for b in bins.values())
    minutos_totais = sum(b["capacidade"] for b in bins.values())
    minutos_vazios = minutos_totais - minutos_ocupados

    return {
        "cirurgias_alocadas": alocadas,
        "cirurgias_na_fila": len(fila_restante),
        "total_cirurgias": total_cirurgias,
        "horas_ocupadas": round(minutos_ocupados / 60, 1),
        "horas_vazias": round(minutos_vazios / 60, 1),
        "horas_totais_disponiveis": round(minutos_totais / 60, 1),
    }


# ---------------------------------------------------------------------------
# 4. Entregavel 4: mapa visual de um dia
# ---------------------------------------------------------------------------

def montar_horarios_do_dia(bins, dia):
    """
    Para um dia especifico, reconstroi o horario de inicio/fim de cada
    cirurgia em cada sala, na ordem em que foram inseridas pelo algoritmo
    guloso (que ja segue SPT). A primeira cirurgia comeca na abertura da
    sala; cada cirurgia seguinte comeca logo apos a anterior + seu setup.
    """
    salas_do_dia = {}
    for (sala, data), bin_info in bins.items():
        if data != dia or not bin_info["cirurgias"]:
            continue

        horario_atual = bin_info["abertura_min"]
        blocos = []
        for i, (id_cirurgia, duracao, setup_aplicado) in enumerate(bin_info["cirurgias"]):
            inicio = horario_atual + setup_aplicado
            fim = inicio + duracao
            blocos.append({
                "id": id_cirurgia,
                "inicio_min": inicio,
                "fim_min": fim,
                "duracao": duracao,
                "setup_aplicado": setup_aplicado,
            })
            horario_atual = fim

        salas_do_dia[sala] = blocos

    return salas_do_dia


def plotar_mapa_do_dia(salas_do_dia, dia, caminho_saida):
    """
    Gera o mapa visual (grafico de Gantt) das salas e horarios para um
    unico dia, como pedido no entregavel 4.
    """
    salas_ordenadas = sorted(salas_do_dia.keys())
    fig, ax = plt.subplots(figsize=(12, 0.8 * len(salas_ordenadas) + 2))

    cor_cirurgia = "#2F6E4F"
    cor_setup = "#C9A227"

    for i, sala in enumerate(salas_ordenadas):
        for bloco in salas_do_dia[sala]:
            # bloco de setup (se houve)
            if bloco["setup_aplicado"] > 0:
                inicio_setup = bloco["inicio_min"] - bloco["setup_aplicado"]
                ax.barh(i, bloco["setup_aplicado"], left=inicio_setup,
                        color=cor_setup, edgecolor="white", height=0.6)

            # bloco da cirurgia
            ax.barh(i, bloco["duracao"], left=bloco["inicio_min"],
                    color=cor_cirurgia, edgecolor="white", height=0.6)
            ax.text(bloco["inicio_min"] + bloco["duracao"] / 2, i,
                    bloco["id"], ha="center", va="center",
                    color="white", fontsize=7)

    ax.set_yticks(range(len(salas_ordenadas)))
    ax.set_yticklabels(salas_ordenadas)
    ax.set_xlabel("Horario (minutos desde 00:00)")
    ax.set_title(f"Mapa de alocacao - {dia.strftime('%d/%m/%Y')}")

    # eixo x com horas legiveis (07:00, 08:00, ...)
    inicio_eixo = 7 * 60
    fim_eixo = 19 * 60
    ax.set_xlim(inicio_eixo, fim_eixo)
    ticks = list(range(inicio_eixo, fim_eixo + 1, 60))
    ax.set_xticks(ticks)
    ax.set_xticklabels([f"{t // 60:02d}:00" for t in ticks])

    legenda = [
        mpatches.Patch(color=cor_cirurgia, label="Cirurgia"),
        mpatches.Patch(color=cor_setup, label="Setup (limpeza/preparo)"),
    ]
    ax.legend(handles=legenda, loc="upper right")

    plt.tight_layout()
    plt.savefig(caminho_saida, dpi=150)
    plt.close(fig)


# ---------------------------------------------------------------------------
# 5. Execucao principal
# ---------------------------------------------------------------------------

def main(caminho_arquivo, dia_desejado=None):
    """
    dia_desejado: string no formato "DD/MM/AAAA" ou "AAAA-MM-DD" indicando
    qual dia deve aparecer no mapa visual (entregavel 4). Se None, usa o
    primeiro dia do horizonte que teve pelo menos uma cirurgia alocada.
    """
    cirurgias = carregar_cirurgias(caminho_arquivo)
    calendario = carregar_calendario(caminho_arquivo)

    bins, fila_restante = alocar_greedy(cirurgias, calendario)
    metricas = calcular_metricas(bins, fila_restante, total_cirurgias=len(cirurgias))

    print("=== Resultado da Entrega Parcial 1 ===")
    print(f"Cirurgias alocadas: {metricas['cirurgias_alocadas']} de {metricas['total_cirurgias']}")
    print(f"Cirurgias na fila:  {metricas['cirurgias_na_fila']}")
    print(f"Horas de sala ocupadas: {metricas['horas_ocupadas']} h")
    print(f"Horas de sala vazias:   {metricas['horas_vazias']} h")
    print(f"Horas de sala disponiveis (total): {metricas['horas_totais_disponiveis']} h")

    # Entregavel 4: mapa visual do dia escolhido
    dias_com_cirurgias = sorted({
        data for (_, data), b in bins.items() if b["cirurgias"]
    })

    if dia_desejado is not None:
        # aceita tanto "DD/MM/AAAA" quanto "AAAA-MM-DD"
        try:
            dia_escolhido = pd.to_datetime(dia_desejado, dayfirst=True)
        except ValueError:
            dia_escolhido = pd.to_datetime(dia_desejado)

        if dia_escolhido not in dias_com_cirurgias:
            print(f"\nAviso: o dia {dia_escolhido.strftime('%d/%m/%Y')} nao tem "
                  f"cirurgias alocadas (ou nao existe no horizonte). "
                  f"Usando o primeiro dia disponivel no lugar.")
            dia_escolhido = dias_com_cirurgias[0] if dias_com_cirurgias else None
    else:
        dia_escolhido = dias_com_cirurgias[0] if dias_com_cirurgias else None

    if dia_escolhido is not None:
        salas_do_dia = montar_horarios_do_dia(bins, dia_escolhido)
        plotar_mapa_do_dia(salas_do_dia, dia_escolhido, "mapa_dia.png")
        print(f"\nMapa visual salvo em mapa_dia.png (dia {dia_escolhido.strftime('%d/%m/%Y')})")

    # Exporta a alocacao completa em CSV, uma linha por cirurgia alocada
    linhas = []
    for (sala, data), b in bins.items():
        for (id_cirurgia, duracao, setup_aplicado) in b["cirurgias"]:
            linhas.append({
                "id_cirurgia": id_cirurgia,
                "sala": sala,
                "data": data.strftime("%Y-%m-%d"),
                "duracao_min": duracao,
                "setup_aplicado_min": setup_aplicado,
            })
    alocacao_df = pd.DataFrame(linhas)
    alocacao_df.to_csv("alocacao_resultado.csv", index=False)
    print("Alocacao completa exportada para alocacao_resultado.csv")

    return metricas, bins, fila_restante


if __name__ == "__main__":
    # Uso: python fase1_greedy.py caminho/para/base.xlsx [DD/MM/AAAA]
    caminho = sys.argv[1] if len(sys.argv) > 1 else "Base_1_etapa_13_09_2026_Rev_01.xlsx"
    dia = sys.argv[2] if len(sys.argv) > 2 else None
    main(caminho, dia_desejado=dia)