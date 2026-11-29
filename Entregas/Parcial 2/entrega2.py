
"""
Agenda Inteligente do Bloco Cirurgico - Etapa 2
Construtivo Integrado (list scheduling com 5 regras) + Verificador independente.

Uso:
    DATA_DIR=dados python agenda_etapa2.py [--dia 2026-09-21]

Estrutura (separacao pedida no enunciado):
    1) CARGA DE DADOS            -> carregar()
    2) REGRAS FISICAS            -> pode_alocar_*  (o que e permitido)
    3) POLITICA DE PRIORIDADE    -> ORDENS         (em que ordem a fila e despachada)
    4) MOTOR CONSTRUTIVO         -> agendar()
    5) VERIFICADOR INDEPENDENTE  -> verificar()    (nao usa nada do motor)
    6) ENTREGAS                  -> metricas, mapa, relatorio de urgencia
"""
import os, sys, glob, json, math, argparse
from collections import defaultdict
from datetime import timedelta
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

# ----------------------------------------------------------------------------
# PARAMETROS DO EXERCICIO (ajuste aqui)
# ----------------------------------------------------------------------------
BASE = os.path.dirname(os.path.abspath(__file__))

DATA_DIR = r"C:/Unifesp/2026.2/RVPMM II/RPVMM-Pesquisa-Operacional-Hospital/Dados"
OUT_DIR = os.path.join(BASE, "saida")
RESERVA = 0.15            # fracao do tempo de cada sala/dia reservada p/ urgencia
SETUP_MIN = 30            # d: setup entre cirurgias. USE O MESMO VALOR DA ETAPA 1!
GAP_MEDICO = 0            # minutos minimos entre duas cirurgias do mesmo medico
ABERTURA_PADRAO = 7 * 60  # 07:00, usado se o calendario so trouxer minutos
POLITICA_FIM_BASE = "truncar"   # "truncar" ou "proibir" (leitos alem da base de leitos)
ARQ_AGENDA_ETAPA1 = os.path.join(DATA_DIR, "agenda_etapa1.csv")
# colunas esperadas da agenda da Etapa 1: id, sala, data, inicio, fim
# (inicio/fim em minutos desde 00:00 ou "HH:MM")

# Trechos do NOME DE ARQUIVO de cada tabela (o arquivo pode ter qualquer prefixo,
# ex.: "Base_1 - 06_sala_calendario.csv" ou "08_medico_disponibilidade.xlsx - ...csv").
ARQ = {
    "fila":      "fila_cirurgias",
    "calendario": "sala_calendario",
    "medicos":   "medico_disponibilidade",
    "caixas":    "caixas_cme",
    "proc_cx":   "proc_caixa",
    "leitos":    "leitos_capacidade",
    "urgencias": "urgencias_historico",
}

# Nomes das colunas nas suas tabelas (primeiro tenta igual, depois "contem").
CAND = {
    # Base_1 - _fila_cirurgias
    "f_id": ["id_cirurgia"],
    "f_med": ["id_medico"],
    "f_proc": ["cod_procedimento"],
    "f_dur": ["duracao_prevista_min"],
    "f_uti": ["usa_uti"],
    "f_los_uti": ["los_uti_dias"],
    "f_los_enf": ["los_enfermaria_dias"],
    "f_pedido": ["data_solicitacao"],
    # Base_1 - 06_sala_calendario
    "c_sala": ["id_sala"],
    "c_data": ["data"],
    "c_disp": ["disponivel"],
    "c_ab": ["hora_abertura"],
    "c_fe": ["hora_fechamento"],
    "c_min": ["minutos_disponiveis"],          # so usado se nao houver abertura/fechamento
    # 08_medico_disponibilidade
    "m_med": ["id_medico"],
    "m_dia": ["dia_semana"],
    # 11_caixas_cme
    "k_cx": ["id_caixa"],
    "k_est": ["quantidade_estoque"],
    # 12_proc_caixa  (cod_procedimento, id_caixa, quantidade)
    "p_qtd": ["quantidade"],
    # 13_leitos_capacidade (usa os leitos DISPONIVEIS PARA CIRURGIA, nao o total)
    "l_data": ["data"],
    "l_enf": ["leitos_enfermaria_disponiveis_cirurgia"],
    "l_uti": ["leitos_uti_disponiveis_cirurgia"],
    # 15_urgencias_historico
    "u_data": ["data_hora_chegada"],
    "u_dur": ["duracao_min"],
}


# ----------------------------------------------------------------------------
# 1) CARGA DE DADOS
# ----------------------------------------------------------------------------
def ler(chave):
    trecho = ARQ[chave]
    for p in sorted(glob.glob(os.path.join(DATA_DIR, f"*{trecho}*"))):
        if p.lower().endswith(".csv"):
            df = pd.read_csv(p, sep=None, engine="python")
        elif p.lower().endswith((".xlsx", ".xls")):
            df = pd.read_excel(p)
        else:
            continue
        df.columns = [str(c).strip().lower() for c in df.columns]
        return df
    raise FileNotFoundError(f"Nao achei arquivo contendo '{trecho}' em {DATA_DIR}/")


def col(df, chave, obrig=True):
    cands = CAND[chave]
    for c in cands:
        if c in df.columns:
            return c
    for c in cands:
        for dc in df.columns:
            if c in dc:
                return dc
    if obrig:
        raise KeyError(f"Coluna '{chave}' nao encontrada. Candidatas={cands}. "
                       f"Colunas da base={list(df.columns)}. Ajuste CAND no topo.")
    return None


def para_min(x):
    """'07:00' -> 420 ; 420 -> 420."""
    if isinstance(x, str) and ":" in x:
        h, m = x.strip().split(":")[:2]
        return int(h) * 60 + int(m)
    return float(x)


def para_data(s):
    s = pd.Series(s)
    dayfirst = s.astype(str).str.contains("/").any()
    return pd.to_datetime(s, dayfirst=dayfirst).dt.date


class Instancia:
    pass


def carregar():
    I = Instancia()
    fila, cal = ler("fila"), ler("calendario")
    med, cx, pc = ler("medicos"), ler("caixas"), ler("proc_cx")
    lei, urg = ler("leitos"), ler("urgencias")

    ped = col(fila, "f_pedido", obrig=False)
    f = pd.DataFrame({
        "id": fila[col(fila, "f_id")].astype(str),
        "medico": fila[col(fila, "f_med")].astype(str),
        "proc": fila[col(fila, "f_proc")].astype(str),
        "dur": np.ceil(pd.to_numeric(fila[col(fila, "f_dur")])).astype(int),
        "uti": pd.to_numeric(fila[col(fila, "f_uti")]).fillna(0).astype(int),
        "los_enf": pd.to_numeric(fila[col(fila, "f_los_enf")]).fillna(0).astype(int),
        "los_uti": pd.to_numeric(fila[col(fila, "f_los_uti")]).fillna(0).astype(int),
        "pedido": pd.to_datetime(fila[ped]) if ped else pd.to_datetime("2000-01-01") + pd.to_timedelta(range(len(fila)), "D"),
    })
    I.fila = f

    # salas x dias:  (sala, data) -> (abertura, fechamento) em minutos
    cs, cd = col(cal, "c_sala"), col(cal, "c_data")
    cdp = col(cal, "c_disp", False)
    ca, cf, cm = col(cal, "c_ab", False), col(cal, "c_fe", False), col(cal, "c_min", False)
    datas = para_data(cal[cd])
    I.salas = {}
    for i in range(len(cal)):
        # sala indisponivel no dia (disponivel == 0) nao entra no calendario
        if cdp and int(pd.to_numeric(cal[cdp].iloc[i], errors="coerce") or 0) == 0:
            continue
        if ca and cf:
            if pd.isna(cal[ca].iloc[i]) or pd.isna(cal[cf].iloc[i]):
                continue
            ab, fe = para_min(cal[ca].iloc[i]), para_min(cal[cf].iloc[i])
        else:
            h = float(cal[cm].iloc[i])
            if cal[cm].max() <= 24:      # veio em horas
                h *= 60
            ab, fe = ABERTURA_PADRAO, ABERTURA_PADRAO + h
        if fe - ab > 0:
            I.salas[(str(cal[cs].iloc[i]), datas.iloc[i])] = (int(ab), int(fe))
    I.salas_ids = sorted({s for s, _ in I.salas})
    I.dias = sorted({d for _, d in I.salas})

    # medicos (so dia da semana; hora_inicio/hora_fim da tabela NAO sao usadas ainda)
    I.disp = {(str(m), int(d)) for m, d in zip(med[col(med, "m_med")], med[col(med, "m_dia")])}

    # caixas
    I.estoque = {str(k): int(q) for k, q in zip(cx[col(cx, "k_cx")], cx[col(cx, "k_est")])}
    # procedimento -> {caixa: quantidade usada por cirurgia}
    I.proc_cx = defaultdict(dict)
    cq = col(pc, "p_qtd", False)
    qtds = pd.to_numeric(pc[cq]).fillna(1).astype(int) if cq else [1] * len(pc)
    for p, k, q in zip(pc[col(pc, "f_proc")], pc[col(pc, "k_cx")], qtds):
        p, k = str(p), str(k)
        I.proc_cx[p][k] = I.proc_cx[p].get(k, 0) + int(q)

    # leitos disponiveis para cirurgia (calendario corrido)
    dl = para_data(lei[col(lei, "l_data")])
    I.cap_enf = dict(zip(dl, pd.to_numeric(lei[col(lei, "l_enf")]).fillna(0).astype(int)))
    I.cap_uti = dict(zip(dl, pd.to_numeric(lei[col(lei, "l_uti")]).fillna(0).astype(int)))

    # urgencias (data_hora_chegada -> so a data)
    cu_d, cu_m = col(urg, "u_data"), col(urg, "u_dur", False)
    I.urg = pd.DataFrame({"data": pd.to_datetime(para_data(urg[cu_d])),
                          "min": pd.to_numeric(urg[cu_m]) if cu_m else np.nan})
    return I


# ----------------------------------------------------------------------------
# 2) REGRAS FISICAS (o que pode) - usadas pelo motor
# ----------------------------------------------------------------------------
def leito_ok(occ, cap, dia0, los, politica):
    """Cabe +1 paciente em todos os dias corridos [dia0, dia0+los-1]?"""
    for i in range(los):
        d = dia0 + timedelta(days=i)
        if d not in cap:
            if politica == "proibir":
                return False
            continue                      # "truncar": alem da base, assume livre
        if occ.get(d, 0) + 1 > cap[d]:
            return False
    return True


def primeiro_encaixe_medico(intervalos, ini, dur, gap):
    """Menor inicio >= ini em que [ini, ini+dur) nao colide com o medico."""
    mudou = True
    while mudou:
        mudou = False
        for a, b in intervalos:
            if ini < b + gap and ini + dur > a - gap:
                ini = b + gap
                mudou = True
    return ini


# ----------------------------------------------------------------------------
# 3) POLITICA DE PRIORIDADE (a parte que vai mudar nas proximas etapas)
# ----------------------------------------------------------------------------
ORDENS = {
    "FIFO": lambda f: f.sort_values(["pedido", "id"]),
    "SPT":  lambda f: f.sort_values(["dur", "pedido", "id"]),
}


# ----------------------------------------------------------------------------
# 4) MOTOR CONSTRUTIVO INTEGRADO
# ----------------------------------------------------------------------------
def agendar(I, ordem, ativos, reserva, politica=POLITICA_FIM_BASE):
    """
    ativos: subconjunto de {"medico","cme","leitos"} (regras operacionais ligadas).
    Retorna DataFrame da agenda (id, sala, data, inicio, fim, ...).
    """
    fim_sala = {}                       # (sala,dia) -> fim da ultima cirurgia
    ocup_med = defaultdict(list)        # (medico,dia) -> [(ini,fim)]
    sala_do_med = defaultdict(set)      # (medico,dia) -> {salas usadas}
    uso_cx = defaultdict(int)           # (dia,caixa) -> n
    occ_enf, occ_uti = defaultdict(int), defaultdict(int)
    out = []

    for c in ordem.to_dict("records"):
        caixas = I.proc_cx.get(c["proc"], {})             # {caixa: quantidade}
        colocada = False
        for d in I.dias:                                  # do dia mais cedo ao mais tarde
            # --- regra 1: disponibilidade do medico no dia
            if "medico" in ativos and (c["medico"], d.isoweekday()) not in I.disp:
                continue
            # --- regra 4: caixa CME (quantidade_estoque por dia)
            if "cme" in ativos and any(uso_cx[(d, k)] + q > I.estoque.get(k, 0) for k, q in caixas.items()):
                continue
            # --- regra 5: leito de enfermaria e UTI (dia corrido)
            if "leitos" in ativos:
                if not leito_ok(occ_enf, I.cap_enf, d, c["los_enf"], politica):
                    continue
                if c["uti"] == 1 and not leito_ok(occ_uti, I.cap_uti, d, c["los_uti"], politica):
                    continue
            # --- regras 2 e 3: sala + horario real (sincronizacao medico x sala)
            melhor = None
            for s in I.salas_ids:
                if (s, d) not in I.salas:
                    continue
                ab, fe = I.salas[(s, d)]
                limite = ab + math.floor((1 - reserva) * (fe - ab))
                pronto = ab if (s, d) not in fim_sala else fim_sala[(s, d)] + SETUP_MIN
                ini = pronto
                if "medico" in ativos:
                    ini = primeiro_encaixe_medico(ocup_med[(c["medico"], d)], ini, c["dur"], GAP_MEDICO)
                if ini + c["dur"] <= limite:
                    chave = (ini, 0 if s in sala_do_med[(c["medico"], d)] else 1, s)
                    if melhor is None or chave < melhor[0]:
                        melhor = (chave, s, ini)
            if melhor is None:
                continue
            _, s, ini = melhor
            fim = ini + c["dur"]
            # --- confirma e atualiza os "relogios"
            fim_sala[(s, d)] = fim
            ocup_med[(c["medico"], d)].append((ini, fim))
            ocup_med[(c["medico"], d)].sort()
            sala_do_med[(c["medico"], d)].add(s)
            for k, q in caixas.items():
                uso_cx[(d, k)] += q
            for i in range(c["los_enf"]):
                occ_enf[d + timedelta(days=i)] += 1
            if c["uti"] == 1:
                for i in range(c["los_uti"]):
                    occ_uti[d + timedelta(days=i)] += 1
            out.append({"id": c["id"], "sala": s, "data": d, "inicio": ini, "fim": fim,
                        "medico": c["medico"], "proc": c["proc"], "dur": c["dur"]})
            colocada = True
            break
        # se nao colocou: permanece na fila
    return pd.DataFrame(out, columns=["id", "sala", "data", "inicio", "fim", "medico", "proc", "dur"])


# ----------------------------------------------------------------------------
# 5) VERIFICADOR INDEPENDENTE (nao reutiliza estado do motor)
# ----------------------------------------------------------------------------
def _norm_agenda(ag):
    ag = ag.copy()
    ag["id"] = ag["id"].astype(str)
    ag["sala"] = ag["sala"].astype(str)
    ag["data"] = pd.to_datetime(ag["data"]).dt.date
    for c in ("inicio", "fim"):
        ag[c] = ag[c].map(para_min).astype(float)
    return ag


def verificar(I, ag, reserva, ativos=("medico", "cme", "leitos"), politica=POLITICA_FIM_BASE):
    """Conta violacoes por tipo. Tudo zero == agenda valida."""
    v = defaultdict(int)
    if len(ag) == 0:
        return dict(v)
    ag = _norm_agenda(ag)
    F = I.fila.set_index("id")
    v["cirurgia_repetida"] = int(ag["id"].duplicated().sum())
    v["cirurgia_fora_da_fila"] = int((~ag["id"].isin(F.index)).sum())
    ag = ag[ag["id"].isin(F.index)].copy()
    ag["medico"] = ag["id"].map(F["medico"])
    ag["proc"] = ag["id"].map(F["proc"])

    # medico: dia indisponivel e sobreposicao
    if "medico" in ativos:
        v["medico_dia_indisponivel"] = int(sum((m, d.isoweekday()) not in I.disp
                                               for m, d in zip(ag["medico"], ag["data"])))
        for (m, d), g in ag.groupby(["medico", "data"]):
            g = g.sort_values("inicio")
            fim_max = -1
            for ini, fim in zip(g["inicio"], g["fim"]):
                if ini < fim_max + GAP_MEDICO:
                    v["medico_sobreposto"] += 1
                fim_max = max(fim_max, fim)

    # sala: expediente, reserva, sobreposicao e setup
    for (s, d), g in ag.groupby(["sala", "data"]):
        if (s, d) not in I.salas:
            v["sala_dia_inexistente"] += len(g)
            continue
        ab, fe = I.salas[(s, d)]
        lim = ab + math.floor((1 - reserva) * (fe - ab))
        v["fora_do_expediente"] += int(((g["inicio"] < ab) | (g["fim"] > fe)).sum())
        v["invade_reserva_urgencia"] += int((g["fim"] > lim).sum())
        g = g.sort_values("inicio")
        ini, fim = g["inicio"].values, g["fim"].values
        for i in range(1, len(g)):
            if ini[i] < fim[i - 1]:
                v["sala_sobreposta"] += 1
            elif ini[i] < fim[i - 1] + SETUP_MIN:
                v["setup_violado"] += 1

    # CME
    if "cme" in ativos:
        uso = defaultdict(int)
        for p, d in zip(ag["proc"], ag["data"]):
            for k, q in I.proc_cx.get(p, {}).items():
                uso[(d, k)] += q
        for (d, k), n in uso.items():
            ex = n - I.estoque.get(k, 0)
            if ex > 0:
                v["caixa_dia_acima_estoque"] += 1
                v["caixa_cirurgias_em_excesso"] += ex

    # leitos
    if "leitos" in ativos:
        oe, ou = defaultdict(int), defaultdict(int)
        for i_, d in zip(ag["id"], ag["data"]):
            r = F.loc[i_]
            for i in range(int(r["los_enf"])):
                oe[d + timedelta(days=i)] += 1
            if r["uti"] == 1:
                for i in range(int(r["los_uti"])):
                    ou[d + timedelta(days=i)] += 1
            if politica == "proibir" and (d + timedelta(days=max(int(r["los_enf"]), 1) - 1)) not in I.cap_enf:
                v["internacao_alem_da_base"] += 1
        for occ, cap, nome in ((oe, I.cap_enf, "enfermaria"), (ou, I.cap_uti, "uti")):
            for dia, n in occ.items():
                if dia in cap and n > cap[dia]:
                    v[f"{nome}_dias_acima_capacidade"] += 1
                    v[f"{nome}_leitos_excedentes"] += n - cap[dia]
    return dict(v)


def total_violacoes(v):
    return sum(x for k, x in v.items() if not k.endswith(("_excesso", "_excedentes")))


# ----------------------------------------------------------------------------
# 6) ENTREGAS
# ----------------------------------------------------------------------------
def cota_superior(I, reserva):
    """Limite superior de cirurgias olhando so tempo de sala (pega as mais curtas)."""
    cap = sum(math.floor((1 - reserva) * (fe - ab)) + SETUP_MIN for ab, fe in I.salas.values())
    custo = np.sort((I.fila["dur"] + SETUP_MIN).values)
    return int((np.cumsum(custo) <= cap).sum())


def metricas(I, ag, reserva):
    cap_total = sum(fe - ab for ab, fe in I.salas.values())
    m = dict(cirurgias=len(ag), fila=len(I.fila) - len(ag), cap_total_h=cap_total / 60)
    cir = setup = espera = vazio_util = 0
    grupos = {k: g for k, g in _norm_agenda(ag).groupby(["sala", "data"])} if len(ag) else {}
    for (s, d), (ab, fe) in I.salas.items():
        lim = ab + math.floor((1 - reserva) * (fe - ab))
        g = grupos.get((s, d))
        if g is None:
            vazio_util += lim - ab
            continue
        n, dur = len(g), (g["fim"] - g["inicio"]).sum()
        span = g["fim"].max() - ab
        cir += dur
        setup += (n - 1) * SETUP_MIN
        espera += span - dur - (n - 1) * SETUP_MIN
        vazio_util += lim - g["fim"].max()
    reservado = cap_total - sum(math.floor((1 - reserva) * (fe - ab)) for ab, fe in I.salas.values())
    m.update(horas_cirurgia=cir / 60, horas_setup=setup / 60, horas_espera_medico=espera / 60,
             horas_vazias_uteis=vazio_util / 60, horas_reservadas_urgencia=reservado / 60,
             ocupacao_sobre_capacidade_total=(cir + setup + espera) / cap_total,
             ocupacao_sobre_capacidade_util=(cir + setup + espera) / (cap_total - reservado) if cap_total > reservado else float("nan"))
    return {k: (round(v, 3) if isinstance(v, float) else v) for k, v in m.items()}


def analise_urgencia(I):
    u = I.urg.copy()
    d0, d1 = u["data"].min(), u["data"].max()
    uteis = pd.bdate_range(d0, d1)
    cont = u.groupby("data").size().reindex(uteis, fill_value=0)
    mins = u.groupby("data")["min"].sum().reindex(uteis, fill_value=0)
    n_dias = len(I.dias)
    cap_dia = sum(fe - ab for ab, fe in I.salas.values()) / n_dias
    res = {"dias_uteis_historico": len(uteis),
           "urgencias_por_dia_media": round(cont.mean(), 2), "urgencias_por_dia_p90": float(cont.quantile(.9)),
           "capacidade_media_bloco_min_dia": round(cap_dia, 1),
           "reserva_adotada_min_dia": round(RESERVA * cap_dia, 1)}
    if mins.sum() > 0:
        res.update(minutos_urgencia_media=round(mins.mean(), 1), minutos_urgencia_p90=round(mins.quantile(.9), 1),
                   minutos_urgencia_max=round(mins.max(), 1),
                   pct_dias_em_que_reserva_basta=round(float((mins <= RESERVA * cap_dia).mean()) * 100, 1),
                   reserva_necessaria_media_pct=round(mins.mean() / cap_dia * 100, 2),
                   reserva_necessaria_p90_pct=round(mins.quantile(.9) / cap_dia * 100, 2))
    return res


def hhmm(m):
    return f"{int(m // 60):02d}:{int(m % 60):02d}"


def mapa_dia(I, ag, dia, arq, reserva):
    ag = _norm_agenda(ag)
    g = ag[ag["data"] == dia]
    medicos = sorted(g["medico"].unique()) if "medico" in g else []
    cmap = plt.get_cmap("tab20")
    cor = {m: cmap(i % 20) for i, m in enumerate(medicos)}
    fig, ax = plt.subplots(figsize=(15, 1.1 * len(I.salas_ids) + 1.5))
    for y, s in enumerate(I.salas_ids):
        if (s, dia) not in I.salas:
            continue
        ab, fe = I.salas[(s, dia)]
        lim = ab + math.floor((1 - reserva) * (fe - ab))
        ax.broken_barh([(ab / 60, (fe - ab) / 60)], (y - .42, .84), facecolor="#f4f4f4", edgecolor="#bbb")
        ax.broken_barh([(lim / 60, (fe - lim) / 60)], (y - .42, .84), facecolor="#ffd9d9",
                       edgecolor="#d66", hatch="//", label="Reserva urgencia" if y == 0 else None)
        for _, r in g[g["sala"] == s].iterrows():
            ax.broken_barh([(r["inicio"] / 60, (r["fim"] - r["inicio"]) / 60)], (y - .35, .7),
                           facecolor=cor.get(r["medico"], "C0"), edgecolor="k")
            ax.text((r["inicio"] + r["fim"]) / 120, y, f"#{r['id']}\nMed {r['medico']}\n{hhmm(r['inicio'])}-{hhmm(r['fim'])}",
                    ha="center", va="center", fontsize=6)
    ax.set_yticks(range(len(I.salas_ids)))
    ax.set_yticklabels([f"Sala {s}" for s in I.salas_ids])
    ax.invert_yaxis()
    ax.set_xlabel("Hora do dia")
    ax.set_xticks(range(6, 21))
    ax.grid(axis="x", alpha=.3)
    ax.set_title(f"Mapa do dia {dia:%d/%m/%Y} - {len(g)} cirurgias (cores = medico; hachurado = reserva de urgencia)")
    plt.tight_layout()
    fig.savefig(arq, dpi=150)
    plt.close(fig)


def carregar_agenda_etapa1():
    if os.path.exists(ARQ_AGENDA_ETAPA1):
        return pd.read_csv(ARQ_AGENDA_ETAPA1)
    return None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dia", default=None, help="data do mapa (AAAA-MM-DD); padrao = dia mais cheio")
    args = ap.parse_args()
    os.makedirs(OUT_DIR, exist_ok=True)
    I = carregar()
    TODAS = {"medico", "cme", "leitos"}
    print(f"Fila={len(I.fila)} | salas={len(I.salas_ids)} | dias uteis={len(I.dias)} | "
          f"politica fim da base={POLITICA_FIM_BASE} | setup={SETUP_MIN} min")

    # ---------- 0) diagnostico da agenda da Etapa 1 contra as regras novas
    ag1_ext = carregar_agenda_etapa1()
    if ag1_ext is not None:
        diag = verificar(I, ag1_ext, RESERVA)
        fonte = ARQ_AGENDA_ETAPA1
    else:
        ag1_ext = agendar(I, ORDENS["FIFO"](I.fila), set(), 0.0)
        diag = verificar(I, ag1_ext, RESERVA)
        fonte = "REGERADA (so sala, FIFO) - para usar a oficial, salve agenda_etapa1.csv"
    print("\n=== DIAGNOSTICO: agenda da Etapa 1 contra as regras novas ===")
    print("Fonte:", fonte, "| cirurgias:", len(ag1_ext))
    for k, x in sorted(diag.items()):
        print(f"  {k:36s} {x}")
    print("  TOTAL de violacoes:", total_violacoes(diag))

    # ---------- 1) tres cenarios x duas ordens
    res = {}
    for nome, ordf in ORDENS.items():
        ordem = ordf(I.fila)
        res[nome] = {
            "S1_so_sala": agendar(I, ordem, set(), 0.0),
            "S2_operacional": agendar(I, ordem, TODAS, 0.0),
            "S3_completo": agendar(I, ordem, TODAS, RESERVA),
        }
    print("\n=== COMPARACAO DE ORDENS (cirurgias alocadas) ===")
    print(f"{'ordem':6s} {'S1 so sala':>11s} {'S2 operac.':>11s} {'S3 completo':>12s}")
    for nome, r in res.items():
        print(f"{nome:6s} {len(r['S1_so_sala']):11d} {len(r['S2_operacional']):11d} {len(r['S3_completo']):12d}")
    print("Cota superior (so tempo de sala): S2 =", cota_superior(I, 0.0), "| S3 =", cota_superior(I, RESERVA))

    oficial = max(res, key=lambda n: (len(res[n]["S3_completo"]), n == "FIFO"))
    S1, S2, S3 = (res[oficial][k] for k in ("S1_so_sala", "S2_operacional", "S3_completo"))
    if ag1_ext is not None and os.path.exists(ARQ_AGENDA_ETAPA1):
        S1 = _norm_agenda(ag1_ext)
    print(f"\nOrdem oficial (maior total no cenario completo): {oficial}")

    # ---------- 2) prova: verificador sobre cada agenda gerada
    print("\n=== PROVA: verificador independente ===")
    v2 = verificar(I, S2, 0.0)
    v3 = verificar(I, S3, RESERVA)
    print("S2 (operacional, sem reserva):", total_violacoes(v2), "violacoes", v2 or "")
    print("S3 (completo, reserva 15%)   :", total_violacoes(v3), "violacoes", v3 or "")
    assert total_violacoes(v3) == 0 and total_violacoes(v2) == 0, "AGENDA INVALIDA - ha bug"

    # ---------- 3) entregas
    ids1, ids2, ids3 = set(S1["id"].astype(str)), set(S2["id"]), set(S3["id"])
    sep = {"S1_cirurgias": len(ids1), "S2_cirurgias": len(ids2), "S3_cirurgias": len(ids3),
           "mudaram_de_lugar_saiu_da_agenda": len(ids1 - ids2),
           "mudaram_de_lugar_entrou_da_fila": len(ids2 - ids1),
           "variacao_liquida_restricoes_operacionais": len(ids2) - len(ids1),
           "deixaram_de_ser_feitas_por_causa_da_reserva": len(ids2) - len(ids3)}
    m3 = metricas(I, S3, RESERVA)
    urg = analise_urgencia(I)
    dia = pd.to_datetime(args.dia).date() if args.dia else S3.groupby("data").size().idxmax()
    mapa_dia(I, S3, dia, os.path.join(OUT_DIR, "mapa_dia.png"), RESERVA)

    S3o = S3.copy()
    S3o["inicio_hhmm"], S3o["fim_hhmm"] = S3o["inicio"].map(hhmm), S3o["fim"].map(hhmm)
    S3o.to_csv(os.path.join(OUT_DIR, "agenda_etapa2.csv"), index=False)
    I.fila[~I.fila["id"].isin(ids3)].to_csv(os.path.join(OUT_DIR, "fila_restante.csv"), index=False)
    json.dump({"diagnostico_etapa1": diag, "separacao_efeitos": sep, "metricas_cenario_completo": m3,
               "analise_urgencia": urg, "ordem_oficial": oficial,
               "comparacao_ordens": {n: {k: len(a) for k, a in r.items()} for n, r in res.items()}},
              open(os.path.join(OUT_DIR, "resumo.json"), "w"), indent=2, ensure_ascii=False, default=str)

    print("\n=== ENTREGAS (cenario completo, reserva 15%) ===")
    print(f"Cirurgias que couberam : {m3['cirurgias']}")
    print(f"Cirurgias na fila      : {m3['fila']}")
    print(f"Horas de sala: capacidade {m3['cap_total_h']:.1f}h | cirurgia {m3['horas_cirurgia']:.1f}h | "
          f"setup {m3['horas_setup']:.1f}h | espera por medico {m3['horas_espera_medico']:.1f}h | "
          f"vazias (uteis) {m3['horas_vazias_uteis']:.1f}h | reservadas {m3['horas_reservadas_urgencia']:.1f}h")
    print(f"Ocupacao: {m3['ocupacao_sobre_capacidade_total']:.1%} da capacidade total | "
          f"{m3['ocupacao_sobre_capacidade_util']:.1%} da capacidade util (85%)")
    print("\n=== SEPARACAO DOS EFEITOS ===")
    for k, x in sep.items():
        print(f"  {k:46s} {x}")
    print("\n=== RESERVA DE URGENCIA (base 15) ===")
    for k, x in urg.items():
        print(f"  {k:36s} {x}")
    print(f"\nMapa do dia {dia:%d/%m/%Y} salvo em {OUT_DIR}/mapa_dia.png | demais arquivos em {OUT_DIR}/")


if __name__ == "__main__":
    main()