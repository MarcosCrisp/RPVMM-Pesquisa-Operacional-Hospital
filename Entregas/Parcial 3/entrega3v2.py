"""
Agenda Inteligente do Bloco Cirurgico - Etapa 2 (v4.2 - Escada Continua desde 07:00)
Construtivo Integrado + Verificador independente
com RESERVA DE URGENCIA DISTRIBUIDA em escada (1 sala 100% dedicada = 600 min/dia).

Uso:
    python entrega3v2.py [--dia 2026-09-15] [--rho 0.85]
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
# PARAMETROS E VARIAVEIS DE CAPACIDADE
# ----------------------------------------------------------------------------
BASE = os.path.dirname(os.path.abspath(__file__))

DATA_DIR = os.environ.get("DATA_DIR", r"Dados")
OUT_DIR = os.path.join(BASE, "saida")

TOTAL_SALAS = None        # Variavel S (None = usa planilhas)
TOTAL_LEITOS_ENF = None   # Variavel L_enf
TOTAL_LEITOS_UTI = None   # Variavel L_uti

RHO_MAX = 0.85            # fator de utilizacao maximo (salas e leitos)
RESERVA = 1 - RHO_MAX
RHO_INCLUI_SETUP = True   # True: carga da sala = dur + setup; False: so a duracao
SETUP_MIN = 30            # d: setup entre cirurgias
GAP_MEDICO = 0            # minutos minimos entre duas cirurgias do mesmo medico
ABERTURA_PADRAO = 7 * 60  # 07:00
FECHAMENTO_PADRAO = 17 * 60
POLITICA_FIM_BASE = "truncar"
ARQ_AGENDA_ETAPA1 = os.path.join(DATA_DIR, "agenda_etapa1.csv")

# --- janelas de urgencia
URG_PERCENTIL_ESPERA = 90
URG_ESPERA_MAX_MIN = None   # None -> espera maxima = L (zero buracos entre blocos da escada)
URG_SLOT_MIN = None         # None -> 1 sala completa dividida igualmente entre as N salas
COB_PASSO_MIN = 5

ARQ = {
    "fila":       "fila_cirurgias",
    "salas":      "05_salas",
    "calendario": "sala_calendario",
    "medicos":    "medico_disponibilidade",
    "caixas":     "caixas_cme",
    "proc_cx":    "proc_caixa",
    "leitos":     "leitos_capacidade",
    "urgencias":  "urgencias_historico",
}

CAND = {
    "f_id": ["id_cirurgia"], "f_med": ["id_medico"], "f_proc": ["cod_procedimento"],
    "f_dur": ["duracao_prevista_min"], "f_uti": ["usa_uti"], "f_los_uti": ["los_uti_dias"],
    "f_los_enf": ["los_enfermaria_dias"], "f_pedido": ["data_solicitacao"],
    "f_porte": ["porte"], "f_esp": ["especialidade"], "f_red": ["instancia_reduzida"],
    "s_sala": ["id_sala"], "s_portes": ["portes_suportados"], "s_esp": ["especialidades_permitidas"],
    "c_sala": ["id_sala"], "c_data": ["data"], "c_disp": ["disponivel"],
    "c_ab": ["hora_abertura"], "c_fe": ["hora_fechamento"], "c_min": ["minutos_disponiveis"],
    "m_med": ["id_medico"], "m_dia": ["dia_semana"], "m_ini": ["hora_inicio"], "m_fim": ["hora_fim"],
    "k_cx": ["id_caixa"], "k_est": ["quantidade_estoque"],
    "k_ciclo": ["ciclo_reprocessamento_horas"], "k_auto": ["capacidade_autoclave_ciclos_dia"],
    "p_qtd": ["quantidade"],
    "l_data": ["data"],
    "l_enf": ["leitos_enfermaria_disponiveis_cirurgia"],
    "l_uti": ["leitos_uti_disponiveis_cirurgia"],
    "u_data": ["data_hora_chegada"], "u_dur": ["duracao_min"],
    "u_proc": ["cod_procedimento"], "u_uti": ["usa_uti"], "u_esp": ["tempo_ate_incisao_min"],
}


# ----------------------------------------------------------------------------
# 1) CARGA DE DADOS
# ----------------------------------------------------------------------------
def _limpa(df):
    df.columns = [str(c).strip().lower() for c in df.columns]
    return df


def ler(chave, obrig=True):
    trecho = ARQ[chave]
    for p in sorted(glob.glob(os.path.join(DATA_DIR, f"*{trecho}*"))):
        if os.path.basename(p).startswith("~$"):
            continue
        if p.lower().endswith(".csv"):
            return _limpa(pd.read_csv(p, sep=None, engine="python"))
        if p.lower().endswith((".xlsx", ".xls")):
            return _limpa(pd.read_excel(p))
    for p in sorted(glob.glob(os.path.join(DATA_DIR, "*.xls*"))):
        if os.path.basename(p).startswith("~$"):
            continue
        try:
            xl = pd.ExcelFile(p)
        except Exception:
            continue
        for aba in xl.sheet_names:
            if trecho in str(aba).lower():
                return _limpa(xl.parse(aba))
    if not obrig:
        return None
    raise FileNotFoundError(f"Nao achei arquivo nem aba contendo '{trecho}' em {DATA_DIR}/")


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
                       f"Colunas da base={list(df.columns)}.")
    return None


def para_min(x):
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


def carregar(total_salas=TOTAL_SALAS, total_leitos_enf=TOTAL_LEITOS_ENF,
             total_leitos_uti=TOTAL_LEITOS_UTI, apenas_reduzida=False):
    I = Instancia()
    fila = ler("fila")
    salas_cfg = ler("salas", obrig=False)
    cal = ler("calendario")
    med, cx, pc = ler("medicos"), ler("caixas"), ler("proc_cx")
    lei, urg = ler("leitos"), ler("urgencias")

    ped = col(fila, "f_pedido", obrig=False)
    c_porte = col(fila, "f_porte", obrig=False)
    c_esp = col(fila, "f_esp", obrig=False)
    c_red = col(fila, "f_red", obrig=False)

    f = pd.DataFrame({
        "id": fila[col(fila, "f_id")].astype(str),
        "medico": fila[col(fila, "f_med")].astype(str),
        "proc": fila[col(fila, "f_proc")].astype(str),
        "dur": np.ceil(pd.to_numeric(fila[col(fila, "f_dur")])).astype(int),
        "uti": pd.to_numeric(fila[col(fila, "f_uti")]).fillna(0).astype(int),
        "los_enf": pd.to_numeric(fila[col(fila, "f_los_enf")]).fillna(0).astype(int),
        "los_uti": pd.to_numeric(fila[col(fila, "f_los_uti")]).fillna(0).astype(int),
        "porte": fila[c_porte].astype(str).str.strip() if c_porte else "",
        "especialidade": fila[c_esp].astype(str).str.strip() if c_esp else "",
        "reduzida": pd.to_numeric(fila[c_red]).fillna(0).astype(int) if c_red else 0,
        "pedido": pd.to_datetime(fila[ped]) if ped else pd.to_datetime("2000-01-01") + pd.to_timedelta(range(len(fila)), "D"),
    })
    if apenas_reduzida and (f["reduzida"] == 1).any():
        f = f[f["reduzida"] == 1].reset_index(drop=True)
    I.fila = f

    I.sala_portes = {}
    I.sala_espec = {}
    if salas_cfg is not None:
        cs_cfg = col(salas_cfg, "s_sala")
        cp_cfg = col(salas_cfg, "s_portes", False)
        ce_cfg = col(salas_cfg, "s_esp", False)
        for _, r in salas_cfg.iterrows():
            sid = str(r[cs_cfg]).strip()
            if cp_cfg and pd.notna(r[cp_cfg]):
                I.sala_portes[sid] = {x.strip() for x in str(r[cp_cfg]).split(";") if x.strip()}
            if ce_cfg and pd.notna(r[ce_cfg]):
                val = str(r[ce_cfg]).strip()
                I.sala_espec[sid] = None if val.upper() == "TODAS" else {x.strip() for x in val.split(";") if x.strip()}

    cs, cd = col(cal, "c_sala"), col(cal, "c_data")
    cdp = col(cal, "c_disp", False)
    ca, cf, cm = col(cal, "c_ab", False), col(cal, "c_fe", False), col(cal, "c_min", False)
    datas = para_data(cal[cd])
    salas_base = {}
    for i in range(len(cal)):
        if cdp and int(pd.to_numeric(cal[cdp].iloc[i], errors="coerce") or 0) == 0:
            continue
        if ca and cf:
            if pd.isna(cal[ca].iloc[i]) or pd.isna(cal[cf].iloc[i]):
                continue
            ab, fe = para_min(cal[ca].iloc[i]), para_min(cal[cf].iloc[i])
        else:
            h = float(cal[cm].iloc[i])
            if cal[cm].max() <= 24:
                h *= 60
            ab, fe = ABERTURA_PADRAO, ABERTURA_PADRAO + h
        if fe - ab > 0:
            salas_base[(str(cal[cs].iloc[i]).strip(), datas.iloc[i])] = (int(ab), int(fe))

    ids_base = sorted({s for s, _ in salas_base})
    dias_base = sorted({d for _, d in salas_base})
    if total_salas is None:
        I.salas = salas_base
    else:
        I.salas = {}
        for d in dias_base:
            do_dia = [(s, salas_base[(s, d)]) for s in ids_base if (s, d) in salas_base]
            if not do_dia:
                continue
            for idx in range(int(total_salas)):
                if idx < len(do_dia):
                    s_nome, jan = do_dia[idx]
                else:
                    s_nome = f"SALA{idx + 1:02d}"
                    jan = (ABERTURA_PADRAO, FECHAMENTO_PADRAO)
                    I.sala_portes.setdefault(s_nome, {"I", "II", "III", "IV"})
                    I.sala_espec.setdefault(s_nome, None)
                I.salas[(s_nome, d)] = jan

    I.salas_ids = sorted({s for s, _ in I.salas})
    I.dias = sorted({d for _, d in I.salas})

    cm_med, cm_dia = col(med, "m_med"), col(med, "m_dia")
    cm_ini, cm_fim = col(med, "m_ini", False), col(med, "m_fim", False)
    I.disp = set()
    I.disp_janela = {}
    for i in range(len(med)):
        m_id = str(med[cm_med].iloc[i]).strip()
        d_sem = int(med[cm_dia].iloc[i])
        I.disp.add((m_id, d_sem))
        if cm_ini and cm_fim and pd.notna(med[cm_ini].iloc[i]) and pd.notna(med[cm_fim].iloc[i]):
            I.disp_janela[(m_id, d_sem)] = (int(para_min(med[cm_ini].iloc[i])), int(para_min(med[cm_fim].iloc[i])))
        else:
            I.disp_janela[(m_id, d_sem)] = (0, 24 * 60)

    ck_id, ck_est = col(cx, "k_cx"), col(cx, "k_est")
    ck_ciclo = col(cx, "k_ciclo", False)
    ck_auto = col(cx, "k_auto", False)
    I.estoque = {str(k).strip(): int(q) for k, q in zip(cx[ck_id], cx[ck_est])}
    I.ciclo_cx = {str(k).strip(): float(h) for k, h in zip(cx[ck_id], cx[ck_ciclo])} if ck_ciclo else {}
    I.autoclave_cx = {str(k).strip(): int(a) for k, a in zip(cx[ck_id], cx[ck_auto])} if ck_auto else {}
    I.cap_cx_dia = {}
    for k, est in I.estoque.items():
        auto = I.autoclave_cx.get(k)
        I.cap_cx_dia[k] = min(est, est * auto) if auto is not None else est

    I.proc_cx = defaultdict(dict)
    cq = col(pc, "p_qtd", False)
    qtds = pd.to_numeric(pc[cq]).fillna(1).astype(int) if cq else [1] * len(pc)
    for p, k, q in zip(pc[col(pc, "f_proc")], pc[col(pc, "k_cx")], qtds):
        p, k = str(p).strip(), str(k).strip()
        I.proc_cx[p][k] = I.proc_cx[p].get(k, 0) + int(q)

    dl = para_data(lei[col(lei, "l_data")])
    enf_raw = pd.to_numeric(lei[col(lei, "l_enf")]).fillna(0).astype(int)
    uti_raw = pd.to_numeric(lei[col(lei, "l_uti")]).fillna(0).astype(int)
    I.cap_enf = {d: (int(total_leitos_enf) if total_leitos_enf is not None else int(v)) for d, v in zip(dl, enf_raw)}
    I.cap_uti = {d: (int(total_leitos_uti) if total_leitos_uti is not None else int(v)) for d, v in zip(dl, uti_raw)}

    cu_d, cu_m = col(urg, "u_data"), col(urg, "u_dur", False)
    cu_p, cu_u, cu_e = col(urg, "u_proc", False), col(urg, "u_uti", False), col(urg, "u_esp", False)
    I.urg = pd.DataFrame({
        "data": pd.to_datetime(para_data(urg[cu_d])),
        "min": pd.to_numeric(urg[cu_m]) if cu_m else np.nan,
        "proc": urg[cu_p].astype(str) if cu_p else "",
        "uti": pd.to_numeric(urg[cu_u]).fillna(0).astype(int) if cu_u else 0,
        "espera": pd.to_numeric(urg[cu_e]) if cu_e else np.nan,
    })
    I.u = parametros_urgencia(I)
    return I


def sala_compativel(I, c_row, s):
    portes_ok = I.sala_portes.get(s)
    if portes_ok and c_row.get("porte") and c_row["porte"] not in portes_ok:
        return False
    espec_ok = I.sala_espec.get(s)
    if espec_ok is not None and c_row.get("especialidade") and c_row["especialidade"] not in espec_ok:
        return False
    return True


def janela_efetiva_sala_medico(I, c_row, s, d, ativos):
    ab, fe = I.salas[(s, d)]
    if "medico" in ativos:
        m_ab, m_fe = I.disp_janela.get((c_row["medico"], d.isoweekday()), (0, 24 * 60))
        ab = max(ab, m_ab)
        fe = min(fe, m_fe)
    return ab, fe


def parametros_urgencia(I):
    u = I.urg
    uteis = pd.bdate_range(u["data"].min(), u["data"].max())
    cont = u.groupby("data").size().reindex(uteis, fill_value=0)
    uw = u[u["data"].dt.dayofweek < 5]
    F = I.fila
    los_enf_proc = F.groupby("proc")["los_enf"].mean()
    los_uti_proc = F[F["uti"] == 1].groupby("proc")["los_uti"].mean()
    enf = uw["proc"].map(los_enf_proc).fillna(F["los_enf"].mean())
    uti_los = uw["proc"].map(los_uti_proc).fillna(F.loc[F["uti"] == 1, "los_uti"].mean())
    uti_dias = np.where(uw["uti"] == 1, uti_los, 0.0)
    r = {"lam": float(cont.mean()), "tmc_min": float(uw["min"].mean()),
         "tmp_enf": float(enf.mean()), "tmp_uti": float(np.mean(uti_dias)),
         "p_uti": float((uw["uti"] == 1).mean()),
         "dias_uteis_hist": int(len(uteis))}
    esp = uw["espera"].dropna()
    r["espera_pct"] = int(math.ceil(np.percentile(esp, URG_PERCENTIL_ESPERA))) if len(esp) else 180
    r["espera_p50"] = float(esp.median()) if len(esp) else float("nan")
    r["espera_p75"] = float(np.percentile(esp, 75)) if len(esp) else float("nan")
    return r


# ----------------------------------------------------------------------------
# 2) REGRAS FISICAS E RESERVA EM ESCADA CONTINUA DESDE 07:00
# ----------------------------------------------------------------------------
def lim_rho(rho, cap):
    return int(math.floor(rho * cap + 1e-9))


def caps_leitos(I, rho):
    if rho is None:
        return I.cap_enf, I.cap_uti
    return ({d: lim_rho(rho, c) for d, c in I.cap_enf.items()},
            {d: lim_rho(rho, c) for d, c in I.cap_uti.items()})


def carga_sala(dur):
    return int(dur) + (SETUP_MIN if RHO_INCLUI_SETUP else 0)


def plano_urgencia(I, rho=RHO_MAX):
    """
    Reserva o equivalente a 1 sala inteira (100% de 1 sala = C / N_salas),
    fatiada em K = N_salas blocos continuos em escada desde a abertura (07:00),
    garantindo disponibilidade imediata entre 07:00 e 10:00 e durante todo o dia.
    """
    chave = (round(rho, 6), URG_ESPERA_MAX_MIN, URG_SLOT_MIN, "escada_continua_07h")
    cache = I.__dict__.setdefault("_planos", {})
    if chave in cache:
        return cache[chave]

    P = {}
    for d in I.dias:
        salas = {s: v for (s, dd), v in I.salas.items() if dd == d}
        n_salas = len(salas)
        C = sum(fe - ab for ab, fe in salas.values())
        if n_salas == 0:
            P[d] = dict(C=0, cap_el=0, K=0, L=0, T0=0, Tcov=0, W=0, Wmin=0, modelo=[], n_salas=0)
            continue

        reserva_1_sala = int(round(C / n_salas))
        cap_el = min(lim_rho(rho, C), C - reserva_1_sala)

        T0 = min(ab for ab, _ in salas.values())
        K = n_salas
        L_ideal = int(URG_SLOT_MIN) if URG_SLOT_MIN else int(round(reserva_1_sala / K))
        L = min(L_ideal, min(fe - ab for ab, fe in salas.values()))

        # Escada continua sem buracos: bloco k ocupa [T0 + k*L, T0 + (k+1)*L]
        # Assim sempre existe uma sala 100% reservada a partir de 07:00 (inclusive 07:00-10:00)
        Tcov = T0 + (K - 1) * L
        Wmin = L
        W = int(URG_ESPERA_MAX_MIN) if URG_ESPERA_MAX_MIN is not None else Wmin

        # Ordena salas pelo horario de fechamento (salas que fecham cedo ficam nos degraus da manha)
        salas_ord = sorted(salas.keys(), key=lambda s: (salas[s][1], salas[s][0], s))
        modelo = []
        for k, s in enumerate(salas_ord):
            ab, fe = salas[s]
            s0 = max(ab, min(T0 + k * L, fe - L))
            modelo.append((s, int(s0), int(s0 + L)))

        P[d] = dict(C=C, cap_el=cap_el, K=K, L=L, T0=T0, Tcov=Tcov, W=W, Wmin=Wmin,
                    modelo=modelo, n_salas=n_salas)
    cache[chave] = P
    return P


def leito_ok(occ, cap, dia0, los, politica):
    for i in range(los):
        d = dia0 + timedelta(days=i)
        if d not in cap:
            if politica == "proibir":
                return False
            continue
        if occ.get(d, 0) + 1 > cap[d]:
            return False
    return True


def primeiro_encaixe_medico(intervalos, ini, dur, gap):
    mudou = True
    while mudou:
        mudou = False
        for a, b in intervalos:
            if ini < b + gap and ini + dur > a - gap:
                ini = b + gap
                mudou = True
    return ini


def _prox_inicio(ini, dur, med_ints, blocos):
    while True:
        novo = primeiro_encaixe_medico(med_ints, ini, dur, GAP_MEDICO) if med_ints else ini
        for a, b in blocos:
            if novo < b and novo + dur + SETUP_MIN > a:
                novo = b
        if novo == ini:
            return ini
        ini = novo


# ----------------------------------------------------------------------------
# 3) POLITICA DE PRIORIDADE
# ----------------------------------------------------------------------------
ORDENS = {
    "FIFO": lambda f: f.sort_values(["pedido", "id"]),
    "SPT":  lambda f: f.sort_values(["dur", "pedido", "id"]),
}


# ----------------------------------------------------------------------------
# 4) MOTOR CONSTRUTIVO INTEGRADO
# ----------------------------------------------------------------------------
COLS_AG = ["id", "sala", "data", "inicio", "fim", "medico", "proc", "dur"]


def agendar(I, ordem, ativos, rho, politica=POLITICA_FIM_BASE):
    fim_sala = {}
    ocup_med = defaultdict(list)
    sala_do_med = defaultdict(set)
    uso_cx = defaultdict(int)
    occ_enf, occ_uti = defaultdict(int), defaultdict(int)
    cap_e, cap_u = caps_leitos(I, rho)
    carga = defaultdict(int)
    blocos = defaultdict(list)
    P = plano_urgencia(I, rho) if rho is not None else None
    if P:
        for d, p in P.items():
            for s, a, b in p["modelo"]:
                blocos[(s, d)].append((a, b))
    out = []

    for c in ordem.to_dict("records"):
        caixas = I.proc_cx.get(c["proc"], {})
        add = carga_sala(c["dur"])
        for d in I.dias:
            if "medico" in ativos and (c["medico"], d.isoweekday()) not in I.disp:
                continue
            if "cme" in ativos and any(uso_cx[(d, k)] + q > I.cap_cx_dia.get(k, 0) for k, q in caixas.items()):
                continue
            if "leitos" in ativos:
                if not leito_ok(occ_enf, cap_e, d, c["los_enf"], politica):
                    continue
                if c["uti"] == 1 and not leito_ok(occ_uti, cap_u, d, c["los_uti"], politica):
                    continue
            if P is not None and carga[d] + add > P[d]["cap_el"]:
                continue
            melhor = None
            for s in I.salas_ids:
                if (s, d) not in I.salas:
                    continue
                if not sala_compativel(I, c, s):
                    continue
                ab, fe = janela_efetiva_sala_medico(I, c, s, d, ativos)
                if fe - ab < c["dur"]:
                    continue
                pronto = ab if (s, d) not in fim_sala else max(ab, fim_sala[(s, d)] + SETUP_MIN)
                ini = _prox_inicio(pronto, c["dur"], ocup_med[(c["medico"], d)] if "medico" in ativos else [],
                                   blocos.get((s, d), []))
                if ini + c["dur"] <= fe:
                    chave = (ini, 0 if s in sala_do_med[(c["medico"], d)] else 1, s)
                    if melhor is None or chave < melhor[0]:
                        melhor = (chave, s, ini)
            if melhor is None:
                continue
            _, s, ini = melhor
            fim = ini + c["dur"]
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
            carga[d] += add
            out.append({"id": c["id"], "sala": s, "data": d, "inicio": ini, "fim": fim,
                        "medico": c["medico"], "proc": c["proc"], "dur": c["dur"]})
            break
    return pd.DataFrame(out, columns=COLS_AG)


# ----------------------------------------------------------------------------
# 5) VERIFICADOR INDEPENDENTE
# ----------------------------------------------------------------------------
def _norm_agenda(ag):
    ag = ag.copy()
    ag["id"] = ag["id"].astype(str)
    ag["sala"] = ag["sala"].astype(str)
    ag["data"] = pd.to_datetime(ag["data"]).dt.date
    for c in ("inicio", "fim"):
        ag[c] = ag[c].map(para_min).astype(float)
    return ag


def janelas_livres(I, ag_norm, d, minimo=0):
    por_sala = defaultdict(list)
    if ag_norm is not None and len(ag_norm):
        g = ag_norm[ag_norm["data"] == d]
        for r in g.itertuples():
            por_sala[r.sala].append((r.inicio, r.fim + SETUP_MIN))
    out = []
    for s in I.salas_ids:
        if (s, d) not in I.salas:
            continue
        ab, fe = I.salas[(s, d)]
        t = ab
        for a, b in sorted(por_sala.get(s, [])):
            if a - t >= minimo and a > t:
                out.append((s, t, a))
            t = max(t, b)
        if fe - t >= minimo and fe > t:
            out.append((s, t, fe))
    return out


def cobertura_urgencia(I, ag, rho=RHO_MAX):
    P = plano_urgencia(I, rho if rho is not None else RHO_MAX)
    agn = _norm_agenda(ag) if len(ag) else None
    por_dia, todas = {}, []
    for d in I.dias:
        p = P[d]
        if p["K"] == 0:
            continue
        jan = janelas_livres(I, agn, d, minimo=p["L"])
        taus = list(range(p["T0"], p["Tcov"], COB_PASSO_MIN)) + [p["Tcov"]]
        esperas = []
        for tau in taus:
            w = [max(tau, g0) - tau for _, g0, g1 in jan if max(tau, g0) + p["L"] <= g1]
            esperas.append(min(w) if w else math.inf)
        ok = [e <= p["W"] for e in esperas]
        fin = [e for e in esperas if e != math.inf]
        por_dia[d] = {"espera_max": max(esperas), "espera_media": float(np.mean(fin)) if fin else math.inf,
                      "pct_cobertos": 100 * float(np.mean(ok)), "W": p["W"], "K": p["K"],
                      "n_janelas": len(jan), "cobre": all(ok)}
        todas += esperas
    if not por_dia:
        return {"por_dia": {}, "resumo": {}}
    fin = [e for e in todas if e != math.inf]
    res = {"dias_cobertos": sum(v["cobre"] for v in por_dia.values()), "dias": len(por_dia),
           "espera_max_horizonte_min": (max(todas) if max(todas) != math.inf else None),
           "espera_media_min": round(float(np.mean(fin)), 1) if fin else None}
    tot = cob = 0
    for d, v in por_dia.items():
        n = len(range(P[d]["T0"], P[d]["Tcov"], COB_PASSO_MIN)) + 1
        tot += n
        cob += n * v["pct_cobertos"] / 100
    res["pct_instantes_cobertos"] = round(100 * cob / tot, 1)
    res["W_garantido_min"] = max(v["W"] for v in por_dia.values())
    return {"por_dia": por_dia, "resumo": res}


def verificar(I, ag, rho, ativos=("medico", "cme", "leitos"), politica=POLITICA_FIM_BASE):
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
    ag["porte"] = ag["id"].map(F["porte"])
    ag["especialidade"] = ag["id"].map(F["especialidade"])

    for r in ag.itertuples():
        if not sala_compativel(I, {"porte": r.porte, "especialidade": r.especialidade}, r.sala):
            v["sala_incompativel_porte_ou_especialidade"] += 1

    if "medico" in ativos:
        for r in ag.itertuples():
            key = (r.medico, r.data.isoweekday())
            if key not in I.disp:
                v["medico_dia_indisponivel"] += 1
            else:
                m_ab, m_fe = I.disp_janela.get(key, (0, 24 * 60))
                if r.inicio < m_ab or r.fim > m_fe:
                    v["medico_fora_do_turno"] += 1
        for (m, d), g in ag.groupby(["medico", "data"]):
            g = g.sort_values("inicio")
            fim_max = -1
            for ini, fim in zip(g["inicio"], g["fim"]):
                if ini < fim_max + GAP_MEDICO:
                    v["medico_sobreposto"] += 1
                fim_max = max(fim_max, fim)

    for (s, d), g in ag.groupby(["sala", "data"]):
        if (s, d) not in I.salas:
            v["sala_dia_inexistente"] += len(g)
            continue
        ab, fe = I.salas[(s, d)]
        v["fora_do_expediente"] += int(((g["inicio"] < ab) | (g["fim"] > fe)).sum())
        g = g.sort_values("inicio")
        ini, fim = g["inicio"].values, g["fim"].values
        for i in range(1, len(g)):
            if ini[i] < fim[i - 1]:
                v["sala_sobreposta"] += 1
            elif ini[i] < fim[i - 1] + SETUP_MIN:
                v["setup_violado"] += 1

    if rho is not None:
        ag["carga"] = ag["id"].map(F["dur"]).map(carga_sala)
        for d, g in ag.groupby("data"):
            C = sum(fe - ab for (s, dd), (ab, fe) in I.salas.items() if dd == d)
            if g["carga"].sum() > lim_rho(rho, C):
                v["sala_dias_acima_rho"] += 1
                v["sala_minutos_excedentes"] += int(g["carga"].sum() - lim_rho(rho, C))

    if "cme" in ativos:
        uso = defaultdict(int)
        for p, d in zip(ag["proc"], ag["data"]):
            for k, q in I.proc_cx.get(p, {}).items():
                uso[(d, k)] += q
        for (d, k), n in uso.items():
            ex = n - I.cap_cx_dia.get(k, 0)
            if ex > 0:
                v["caixa_dia_acima_estoque"] += 1
                v["caixa_cirurgias_em_excesso"] += ex

    if "leitos" in ativos:
        cap_e, cap_u = caps_leitos(I, rho)
        sufixo = "rho" if rho is not None else "capacidade"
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
        for occ, cap, nome in ((oe, cap_e, "enfermaria"), (ou, cap_u, "uti")):
            for dia, n in occ.items():
                if dia in cap and n > cap[dia]:
                    v[f"{nome}_dias_acima_{sufixo}"] += 1
                    v[f"{nome}_leitos_excedentes"] += n - cap[dia]

    if rho is not None:
        cob = cobertura_urgencia(I, ag, rho)
        v["urgencia_dias_sem_cobertura"] = sum(1 for x in cob["por_dia"].values() if not x["cobre"])
    return {k: x for k, x in v.items() if x}


def total_violacoes(v):
    return sum(x for k, x in v.items() if not k.endswith(("_excesso", "_excedentes")))


# ----------------------------------------------------------------------------
# 6) ENTREGAS E GRAFICO PROFISSIONAL
# ----------------------------------------------------------------------------
def cota_superior(I, rho):
    if rho is None:
        cap = sum(fe - ab + SETUP_MIN for ab, fe in I.salas.values())
        custo = np.sort((I.fila["dur"] + SETUP_MIN).values)
    else:
        P = plano_urgencia(I, rho)
        cap = sum(p["cap_el"] for p in P.values())
        custo = np.sort(I.fila["dur"].map(carga_sala).values)
    return int((np.cumsum(custo) <= cap).sum())


def _occ_leitos(I, ag):
    F = I.fila.set_index("id")
    oe, ou = defaultdict(int), defaultdict(int)
    for i_, d in zip(ag["id"], ag["data"]):
        r = F.loc[i_]
        for i in range(int(r["los_enf"])):
            oe[d + timedelta(days=i)] += 1
        if r["uti"] == 1:
            for i in range(int(r["los_uti"])):
                ou[d + timedelta(days=i)] += 1
    return oe, ou


def metricas(I, ag, rho):
    cap_total = sum(fe - ab for ab, fe in I.salas.values())
    m = dict(cirurgias=len(ag), fila=len(I.fila) - len(ag), cap_total_h=cap_total / 60)
    agn = _norm_agenda(ag) if len(ag) else None
    cir = float((agn["fim"] - agn["inicio"]).sum()) if agn is not None else 0.0
    setup_entre = sum(max(len(g) - 1, 0) for _, g in agn.groupby(["sala", "data"])) * SETUP_MIN if agn is not None else 0
    carga_tot = sum(carga_sala(x) for x in (agn["dur"] if agn is not None else []))
    m.update(horas_cirurgia=cir / 60, horas_setup=setup_entre / 60,
             horas_livres=(cap_total - cir - setup_entre) / 60,
             horas_reservadas_urgencia=(cap_total - sum(p["cap_el"] for p in plano_urgencia(I, rho).values())) / 60
             if rho is not None else 0.0,
             ocupacao_sobre_capacidade_total=(cir + setup_entre) / cap_total)
    if agn is not None and len(agn):
        por_dia = agn.assign(c=agn["dur"].map(carga_sala)).groupby("data")["c"].sum()
        C_d = {d: sum(fe - ab for (s, dd), (ab, fe) in I.salas.items() if dd == d) for d in I.dias}
        m["rho_salas_medio"] = carga_tot / cap_total
        m["rho_salas_max_dia"] = max(por_dia[d] / C_d[d] for d in por_dia.index)
        oe, ou = _occ_leitos(I, agn)
        for nome, occ, cap in (("enf", oe, I.cap_enf), ("uti", ou, I.cap_uti)):
            dias = [d for d in cap if cap[d] > 0]
            m[f"rho_{nome}_medio"] = sum(occ.get(d, 0) for d in dias) / sum(cap[d] for d in dias)
            m[f"rho_{nome}_max_dia"] = max(occ.get(d, 0) / cap[d] for d in dias)
    if rho is not None:
        m["cobertura_urgencia"] = cobertura_urgencia(I, ag, rho)["resumo"]
    return {k: (round(x, 3) if isinstance(x, float) else x) for k, x in m.items()}


def fatores_utilizacao(I, ag, rho):
    u = I.u
    n_dias = len(I.dias)
    agn = _norm_agenda(ag) if len(ag) else None
    F = I.fila.set_index("id")
    n = len(agn) if agn is not None else 0
    out = {}
    N_med = np.mean([sum(1 for (s, dd) in I.salas if dd == d) for d in I.dias])
    C_tot = sum(fe - ab for ab, fe in I.salas.values())
    H_med = C_tot / n_dias / N_med / 60
    tmc_e = (agn["dur"].mean() if n else 0) / 60
    lam_e = n / n_dias
    tmc_u = u["tmc_min"] / 60
    set_h = SETUP_MIN / 60 if RHO_INCLUI_SETUP else 0
    out["salas"] = {
        "N_salas_medio": round(N_med, 2), "H_medio_h": round(H_med, 2),
        "eletivas_lambda_cir_dia": round(lam_e, 2), "eletivas_TMC_h": round(tmc_e, 2),
        "rho_eletivas": round(lam_e * (tmc_e + set_h) / (N_med * H_med), 4),
        "urgencia_lambda_cir_dia": round(u["lam"], 2), "urgencia_TMC_h": round(tmc_u, 2),
        "rho_urgencia_esperada": round(u["lam"] * (tmc_u + set_h) / (N_med * H_med), 4),
    }
    out["salas"]["rho_total_esperado"] = round(out["salas"]["rho_eletivas"] + out["salas"]["rho_urgencia_esperada"], 4)
    out["salas"]["limite_rho_eletivas"] = rho
    dias_base = [d for d in I.cap_enf]
    oe, ou = _occ_leitos(I, agn) if n else ({}, {})
    for nome, cap, occ, tmp_u in (("enfermaria", I.cap_enf, oe, u["tmp_enf"]),
                                  ("uti", I.cap_uti, ou, u["tmp_uti"])):
        N = np.mean([cap[d] for d in dias_base])
        col_los = "los_enf" if nome == "enfermaria" else "los_uti"
        tmp = float(agn["id"].map(F[col_los]).mean()) if n else 0.0
        if nome == "uti" and n:
            tmp = float(agn["id"].map(F[col_los]).sum() / n)
        lam = n / len(dias_base)
        out[nome] = {
            "N_leitos_medio": round(float(N), 2),
            "eletivas_lambda_cir_dia": round(lam, 3), "eletivas_TMP_dias": round(tmp, 2),
            "rho_eletivas": round(lam * tmp / N, 4),
            "urgencia_lambda_cir_dia": round(u["lam"] * 5 / 7, 3),
            "urgencia_TMP_dias": round(tmp_u, 2),
            "rho_urgencia_esperada": round(u["lam"] * 5 / 7 * tmp_u / N, 4),
            "limite_rho_eletivas": rho,
        }
        out[nome]["rho_total_esperado"] = round(out[nome]["rho_eletivas"] + out[nome]["rho_urgencia_esperada"], 4)
    return out


def dimensionamento(I, rho=RHO_MAX):
    u = I.u
    P = plano_urgencia(I, rho)
    reserva_min_dia = np.mean([p["C"] - p["cap_el"] for p in P.values()])
    carga_urg_min = u["lam"] * (u["tmc_min"] + SETUP_MIN)
    cap_e, cap_u = caps_leitos(I, rho)
    res_enf = np.mean([I.cap_enf[d] - cap_e[d] for d in I.cap_enf])
    res_uti = np.mean([I.cap_uti[d] - cap_u[d] for d in I.cap_uti])
    lam_cal = u["lam"] * 5 / 7
    return {
        "salas": {"reserva_min_dia": round(reserva_min_dia, 1), "demanda_urgencia_min_dia": round(carga_urg_min, 1),
                  "uso_da_reserva_pct": round(100 * carga_urg_min / max(reserva_min_dia, 1e-9), 1)},
        "enfermaria": {"leitos_reservados_medio": round(res_enf, 2),
                       "demanda_urgencia_leitos": round(lam_cal * u["tmp_enf"], 2),
                       "uso_da_reserva_pct": round(100 * lam_cal * u["tmp_enf"] / max(res_enf, 1e-9), 1)},
        "uti": {"leitos_reservados_medio": round(res_uti, 2),
                "demanda_urgencia_leitos": round(lam_cal * u["tmp_uti"], 2),
                "uso_da_reserva_pct": round(100 * lam_cal * u["tmp_uti"] / max(res_uti, 1e-9), 1)},
    }


def compromisso_reserva(I, valores=(0.90, 0.85, 0.80, 0.75, 0.70)):
    out = []
    for r in valores:
        P = plano_urgencia(I, r)
        p = P[I.dias[0]]
        out.append({"rho": r, "reserva_pct": round(100 * (1 - r)), "janelas_por_dia": p["K"],
                    "tamanho_janela_min": p["L"], "espera_max_garantida_min": p["W"],
                    "espera_minima_viavel_min": p["Wmin"]})
    return out


def analise_urgencia(I, rho=RHO_MAX):
    reserva_adotada = 1.0 - (rho if rho is not None else RHO_MAX)
    u = I.urg.copy()
    d0, d1 = u["data"].min(), u["data"].max()
    uteis = pd.bdate_range(d0, d1)
    cont = u.groupby("data").size().reindex(uteis, fill_value=0)
    mins = u.groupby("data")["min"].sum().reindex(uteis, fill_value=0)
    n_dias = len(I.dias)
    cap_dia = sum(fe - ab for ab, fe in I.salas.values()) / n_dias
    res = {"dias_uteis_historico": len(uteis),
           "urgencias_por_dia_media": round(float(cont.mean()), 2), "urgencias_por_dia_p90": float(cont.quantile(.9)),
           "capacidade_media_bloco_min_dia": round(cap_dia, 1),
           "reserva_adotada_pct": round(reserva_adotada * 100, 1),
           "reserva_adotada_min_dia": round(reserva_adotada * cap_dia, 1)}
    if mins.sum() > 0:
        res.update(minutos_urgencia_media=round(float(mins.mean()), 1), minutos_urgencia_p90=round(float(mins.quantile(.9)), 1),
                   minutos_urgencia_max=round(float(mins.max()), 1),
                   pct_dias_em_que_reserva_basta=round(float((mins <= reserva_adotada * cap_dia).mean()) * 100, 1),
                   reserva_necessaria_media_pct=round(float(mins.mean() / cap_dia * 100), 2),
                   reserva_necessaria_p90_pct=round(float(mins.quantile(.9) / cap_dia * 100), 2))
    return res


def hhmm(m):
    return f"{int(m // 60):02d}:{int(m % 60):02d}"


def mapa_dia(I, ag, dia, arq, rho, blocos_urg=None):
    ag = _norm_agenda(ag)
    g = ag[ag["data"] == dia].copy()
    F_idx = I.fila.set_index("id")
    if len(g):
        g["espec"] = g["id"].map(F_idx["especialidade"]).fillna("Geral")

    grupo_col = "espec" if ("espec" in g and g["espec"].nunique() > 1) else "medico"
    grupos = sorted(g[grupo_col].unique()) if len(g) else []
    paleta = ["#59A14F", "#F28E2B", "#E15759", "#76B7B2", "#EDC948",
              "#B07AA1", "#FF9DA7", "#9C755F", "#86BCB6", "#8CD17D"]
    cor = {k: paleta[i % len(paleta)] for i, k in enumerate(grupos)}

    p = plano_urgencia(I, rho if rho is not None else RHO_MAX)[dia]
    urg_dia = blocos_urg if blocos_urg is not None else p["modelo"]

    fig, ax = plt.subplots(figsize=(16, 1.15 * len(I.salas_ids) + 2.0), dpi=150)
    fig.patch.set_facecolor("white")
    ax.set_facecolor("#FAFAFA")
    yidx = {s: y for y, s in enumerate(I.salas_ids)}

    # 1. Expediente disponivel da sala
    for s in I.salas_ids:
        if (s, dia) not in I.salas:
            continue
        ab, fe = I.salas[(s, dia)]
        ax.broken_barh([(ab / 60, (fe - ab) / 60)], (yidx[s] - 0.38, 0.76),
                       facecolor="#EFEFEF", edgecolor="#CCCCCC", linewidth=0.8, zorder=1)

    # 2. Blocos de Reserva de Urgencia (em azul, distribuidos em escada desde 07:00)
    rot_urg = True
    total_urg_min = 0
    for s, a, b in urg_dia:
        if s not in yidx:
            continue
        total_urg_min += (b - a)
        ax.broken_barh([(a / 60, (b - a) / 60)], (yidx[s] - 0.34, 0.68),
                       facecolor="#2B7BBA", edgecolor="#1B4F72", linewidth=1.1, alpha=0.88,
                       label="Reserva de Urgência (distribuída)" if rot_urg else None, zorder=2)
        ax.text((a + b) / 120, yidx[s], f"URGÊNCIA\n{hhmm(a)}–{hhmm(b)}",
                ha="center", va="center", fontsize=6.8, fontweight="bold", color="white", zorder=4)
        rot_urg = False

    # 3. Cirurgias Eletivas + Setup (30 min)
    rot_setup = True
    for _, r in g.iterrows():
        y = yidx[r["sala"]]
        ini_h = r["inicio"] / 60
        dur_h = (r["fim"] - r["inicio"]) / 60
        ab, fe = I.salas[(r["sala"], dia)]

        ax.broken_barh([(ini_h, dur_h)], (y - 0.32, 0.64),
                       facecolor=cor.get(r[grupo_col], "#59A14F"),
                       edgecolor="#2C3E50", linewidth=0.9, alpha=0.92, zorder=3)

        fim_setup = min(r["fim"] + SETUP_MIN, fe)
        if fim_setup > r["fim"]:
            ax.broken_barh([(r["fim"] / 60, (fim_setup - r["fim"]) / 60)], (y - 0.32, 0.64),
                           facecolor="#D5D8DC", edgecolor="#AEB6BF", hatch="///", linewidth=0.5,
                           label=f"Setup ({SETUP_MIN} min)" if rot_setup else None, zorder=3)
            rot_setup = False

        dur_min = r["fim"] - r["inicio"]
        if dur_min >= 75:
            txt = f"{r['id']}\n{r['medico']} • {hhmm(r['inicio'])}–{hhmm(r['fim'])}"
            fs = 7.0
        elif dur_min >= 45:
            txt = f"{r['id']}\n{hhmm(r['inicio'])}–{hhmm(r['fim'])}"
            fs = 6.2
        else:
            txt = f"{r['id']}"
            fs = 5.8
        ax.text(ini_h + dur_h / 2, y, txt, ha="center", va="center",
                fontsize=fs, fontweight="bold", color="#1A1A1A", zorder=4)

    for k in grupos[:8]:
        ax.bar(0, 0, color=cor[k], edgecolor="#2C3E50", label=str(k))

    ax.set_yticks(range(len(I.salas_ids)))
    ax.set_yticklabels([s.replace("SALA", "Sala ") for s in I.salas_ids], fontsize=10, fontweight="bold", color="#333")
    ax.invert_yaxis()
    horas = range(6, 21)
    ax.set_xticks(horas)
    ax.set_xticklabels([f"{h:02d}:00" for h in horas], fontsize=9, color="#333")
    ax.set_xlim(6.5, 19.5)
    ax.set_xlabel("Horário do dia", fontsize=10, fontweight="bold", labelpad=8, color="#333")
    ax.grid(axis="x", linestyle=":", alpha=0.5, color="#999", zorder=0)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#BBB")
    ax.spines["bottom"].set_color("#BBB")

    sub = (f"Reserva total de urgência: {total_urg_min} min ({total_urg_min / 60:.1f}h = 1 sala completa) "
           f"distribuída em {len(urg_dia)} blocos desde {hhmm(p['T0'])}")
    fig.suptitle(f"Agenda do Bloco Cirúrgico — {dia:%d/%m/%Y} ({len(g)} cirurgias eletivas)",
                 fontsize=13, fontweight="bold", y=0.97, color="#1A1A1A")
    ax.set_title(sub, fontsize=9.5, color="#555", pad=28)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.09), ncol=6,
              frameon=True, facecolor="white", edgecolor="#DDD", fontsize=8)

    plt.tight_layout(rect=[0, 0, 1, 0.94])
    fig.savefig(arq, dpi=180)
    plt.close(fig)


def exportar_janelas(I, ag, arq, rho=RHO_MAX):
    agn = _norm_agenda(ag) if len(ag) else None
    P = plano_urgencia(I, rho if rho is not None else RHO_MAX)
    rows = []
    for d in I.dias:
        for s, a, b in janelas_livres(I, agn, d, minimo=P[d]["L"]):
            rows.append({"data": d, "sala": s, "inicio": hhmm(a), "fim": hhmm(b), "duracao_min": int(b - a)})
    pd.DataFrame(rows).to_csv(arq, index=False)


def carregar_agenda_etapa1(I=None):
    if os.path.exists(ARQ_AGENDA_ETAPA1):
        df = pd.read_csv(ARQ_AGENDA_ETAPA1)
        if I is not None and "id" in df.columns:
            ids_validos = set(I.fila["id"].astype(str))
            df = df[df["id"].astype(str).isin(ids_validos)].copy()
        return df
    return None


def imprimir_fatores(F, D, comp, cob):
    print("\n=== FATOR DE UTILIZACAO  (demanda media diaria x TMC|TMP / total de salas|leitos) ===")
    s = F["salas"]
    print(f"Salas   : N={s['N_salas_medio']} salas x H={s['H_medio_h']} h | eletivas {s['eletivas_lambda_cir_dia']} cir/dia x "
          f"TMC {s['eletivas_TMC_h']} h -> rho = {s['rho_eletivas']:.1%} (limite {s['limite_rho_eletivas']:.0%})")
    print(f"          urgencia esperada {s['urgencia_lambda_cir_dia']} cir/dia x TMC {s['urgencia_TMC_h']} h -> "
          f"{s['rho_urgencia_esperada']:.1%} | total esperado {s['rho_total_esperado']:.1%}")
    for nome in ("enfermaria", "uti"):
        f_ = F[nome]
        print(f"Leitos {nome:10s}: N={f_['N_leitos_medio']} | eletivas {f_['eletivas_lambda_cir_dia']} cir/dia x TMP "
              f"{f_['eletivas_TMP_dias']} d{'/cir' if nome == 'uti' else ''} -> rho = {f_['rho_eletivas']:.1%} (limite {f_['limite_rho_eletivas']:.0%}) | "
              f"urgencia esperada {f_['rho_urgencia_esperada']:.1%} | total {f_['rho_total_esperado']:.1%}")
    print("\n=== A RESERVA DA CONTA DA URGENCIA ESPERADA? ===")
    for k, x in D.items():
        extra = ({"reserva": x.get("reserva_min_dia"), "demanda": x.get("demanda_urgencia_min_dia")} if k == "salas"
                 else {"reserva": x.get("leitos_reservados_medio"), "demanda": x.get("demanda_urgencia_leitos")})
        print(f"  {k:10s} reserva {extra['reserva']} x demanda esperada {extra['demanda']} -> {x['uso_da_reserva_pct']}% da reserva")
    print("\n=== COMPROMISSO RESERVA x COBERTURA ===")
    print(f"{'rho':>5s} {'reserva':>8s} {'janelas/dia':>12s} {'tam.janela':>11s} {'melhor espera possivel':>23s} {'espera adotada':>15s}")
    for r in comp:
        print(f"{r['rho']:5.2f} {r['reserva_pct']:7d}% {r['janelas_por_dia']:12d} {r['tamanho_janela_min']:9d}min "
              f"{r['espera_minima_viavel_min']:20d}min {r['espera_max_garantida_min']:12d}min")
    if cob:
        print(f"\nCobertura da agenda: {cob['dias_cobertos']}/{cob['dias']} dias com janela a <= W de qualquer chegada | "
              f"espera maxima {cob['espera_max_horizonte_min']} min (garantida <= {cob['W_garantido_min']}) | "
              f"espera media {cob['espera_media_min']} min | instantes cobertos {cob['pct_instantes_cobertos']}%")


def main():
    global URG_ESPERA_MAX_MIN
    ap = argparse.ArgumentParser()
    ap.add_argument("--dia", default=None, help="data do mapa (AAAA-MM-DD); padrao = dia mais cheio")
    ap.add_argument("--rho", type=float, default=RHO_MAX, help="fator de utilizacao maximo (padrao 0.85)")
    ap.add_argument("--espera-max", type=int, default=None, help="espera maxima (min) ate o inicio da urgencia")
    ap.add_argument("--salas", type=int, default=TOTAL_SALAS, help="total de salas (variavel S)")
    ap.add_argument("--leitos-enf", type=int, default=TOTAL_LEITOS_ENF, help="total de leitos enfermaria (variavel L_enf)")
    ap.add_argument("--leitos-uti", type=int, default=TOTAL_LEITOS_UTI, help="total de leitos UTI (variavel L_uti)")
    ap.add_argument("--reduzida", action="store_true", help="usa subconjunto instancia_reduzida == 1")
    args = ap.parse_args()
    rho = args.rho
    if args.espera_max:
        URG_ESPERA_MAX_MIN = args.espera_max
    os.makedirs(OUT_DIR, exist_ok=True)
    I = carregar(total_salas=args.salas, total_leitos_enf=args.leitos_enf,
                 total_leitos_uti=args.leitos_uti, apenas_reduzida=args.reduzida)
    TODAS = {"medico", "cme", "leitos"}

    ag1_ext = carregar_agenda_etapa1(I)
    if ag1_ext is not None and len(ag1_ext):
        fonte = ARQ_AGENDA_ETAPA1
    else:
        ag1_ext = agendar(I, ORDENS["FIFO"](I.fila), set(), None)
        fonte = "REGERADA (so sala, FIFO)"
    diag = verificar(I, ag1_ext, rho)
    print("\n=== DIAGNOSTICO: agenda da Etapa 1 contra as regras novas ===")
    print("Fonte:", fonte, "| cirurgias:", len(ag1_ext), "| violacoes:", total_violacoes(diag))

    res = {}
    for nome, ordf in ORDENS.items():
        ordem = ordf(I.fila)
        res[nome] = {"S1_so_sala": agendar(I, ordem, set(), None),
                     "S2_operacional": agendar(I, ordem, TODAS, None),
                     "S3_completo": agendar(I, ordem, TODAS, rho)}
    print("\n=== COMPARACAO DE ORDENS (cirurgias alocadas) ===")
    print(f"{'ordem':6s} {'S1 so sala':>11s} {'S2 operac.':>11s} {'S3 completo':>12s}")
    for nome, r in res.items():
        print(f"{nome:6s} {len(r['S1_so_sala']):11d} {len(r['S2_operacional']):11d} {len(r['S3_completo']):12d}")

    oficial = max(res, key=lambda n: (len(res[n]["S3_completo"]), n == "FIFO"))
    S1, S2, S3 = (res[oficial][k] for k in ("S1_so_sala", "S2_operacional", "S3_completo"))
    if os.path.exists(ARQ_AGENDA_ETAPA1) and len(ag1_ext):
        S1 = _norm_agenda(ag1_ext)

    v2 = verificar(I, S2, None)
    v3 = verificar(I, S3, rho)
    assert total_violacoes(v3) == 0 and total_violacoes(v2) == 0, f"AGENDA INVALIDA: v2={v2}, v3={v3}"
    cob2 = cobertura_urgencia(I, S2, rho)["resumo"]

    ids1, ids2, ids3 = set(S1["id"].astype(str)), set(S2["id"]), set(S3["id"])
    sep = {"S1_cirurgias": len(ids1), "S2_cirurgias": len(ids2), "S3_cirurgias": len(ids3),
           "mudaram_de_lugar_saiu_da_agenda": len(ids1 - ids2),
           "mudaram_de_lugar_entrou_da_fila": len(ids2 - ids1),
           "variacao_liquida_restricoes_operacionais": len(ids2) - len(ids1),
           "deixaram_de_ser_feitas_por_causa_da_reserva": len(ids2) - len(ids3)}
    m3 = metricas(I, S3, rho)
    urg = analise_urgencia(I, rho)
    fat = fatores_utilizacao(I, S3, rho)
    dim = dimensionamento(I, rho)
    comp = compromisso_reserva(I)
    dia = pd.to_datetime(args.dia).date() if args.dia else S3.groupby("data").size().idxmax()
    mapa_dia(I, S3, dia, os.path.join(OUT_DIR, "mapa_dia.png"), rho)

    S3o = S3.copy()
    S3o["inicio_hhmm"], S3o["fim_hhmm"] = S3o["inicio"].map(hhmm), S3o["fim"].map(hhmm)
    S3o.to_csv(os.path.join(OUT_DIR, "agenda_etapa2.csv"), index=False)
    exportar_janelas(I, S3, os.path.join(OUT_DIR, "janelas_urgencia.csv"), rho)
    I.fila[~I.fila["id"].isin(ids3)].to_csv(os.path.join(OUT_DIR, "fila_restante.csv"), index=False)
    json.dump({"diagnostico_etapa1": diag, "separacao_efeitos": sep, "metricas_cenario_completo": m3,
               "fatores_utilizacao": fat, "reserva_vs_demanda_urgencia": dim, "compromisso_reserva": comp,
               "cobertura_S2_sem_janelas": cob2, "analise_urgencia": urg, "ordem_oficial": oficial,
               "comparacao_ordens": {n: {k: len(a) for k, a in r.items()} for n, r in res.items()}},
              open(os.path.join(OUT_DIR, "resumo.json"), "w"), indent=2, ensure_ascii=False, default=str)

    imprimir_fatores(fat, dim, comp, m3.get("cobertura_urgencia"))
    print(f"\nMapa do dia {dia:%d/%m/%Y} salvo em {OUT_DIR}/mapa_dia.png | demais arquivos em {OUT_DIR}/")


if __name__ == "__main__":
    main()