"""
Agenda Inteligente do Bloco Cirurgico - Etapa 3 (versao final)
==============================================================
Metodo de agendamento: construtivo multi-start + Simulated Annealing
  1) monta agendas iniciais com FIFO, SPT e 20 construcoes GRASP e fica com a melhor
  2) melhora essa agenda com Simulated Annealing sobre vizinhanca ruin & recreate (60 s)
  3) confere a agenda final com um verificador independente

Fator de utilizacao (entrega(DANIEL).py):
    rho = demanda media diaria x TMC (h) ou TMP (dias) / total de salas (h) ou de leitos   < 85%

Reserva de urgencia (cenario S3, --reserva):
  "sala" (PRINCIPAL, padrao): a formula com o total de salas como variavel diz quantas
      salas de urgencia sao precisas: o menor numero k de salas (as de expediente mais
      longo) em que demanda x (TMC + setup) / horas das k salas < 85%. Essas salas ficam o
      dia todo so para urgencia; as eletivas usam no maximo 85% das outras salas.
      Leitos: leitos de urgencia = menor numero B com demanda x TMP / B < 85%; as eletivas
      usam no maximo 85% dos leitos que sobram.
  "janelas" (secundaria, DANIEL): eletivas <= 85% de todas as salas; os 15% restantes viram
      janelas de TMC + setup (161 min) espalhadas para a espera ficar <= P90 historico.
  "escada" (ESCADA): 1 sala inteira dividida em blocos de 100 min, um por sala, desde as 07h.
  "fim" (Etapa 2): cada sala so recebe eletivas nos primeiros 85% do expediente.

Regras:
- sala: porte/especialidade compativeis, setup FIXO de SETUP_MIN entre
    cirurgias consecutivas, sem sobreposicao, sem invadir a reserva de urgencia
- medico: dia da semana disponivel, dentro do turno, sem sobreposicao
- CME: soma das caixas por (dia, caixa) <= estoque
- leitos: enfermaria/UTI ocupadas por LOS em dias corridos <= limite das eletivas
    (dias alem da base de leitos sao considerados livres, como no entrega2)

Uso (rodar a partir desta pasta):
    python entrega3._vFINAL.py                       # S3, sala de urgencia dedicada, rho 85%, 60 s
    python entrega3._vFINAL.py --salas-urgencia 2    # forca 2 salas de urgencia
    python entrega3._vFINAL.py --reserva janelas     # janelas de urgencia (secundaria)
    python entrega3._vFINAL.py --reserva escada      # escada, para comparar
    python entrega3._vFINAL.py --reserva fim         # reserva no fim do expediente (Etapa 2)
    python entrega3._vFINAL.py --salas 7 --leitos-enf 50 --leitos-uti 9   # capacidades como variaveis
    python entrega3._vFINAL.py --rho 0.80 --tempo 300 --seed 7 --dia 2026-09-21

Requisitos: pandas, numpy, matplotlib, openpyxl.
"""
import os
import glob
import json
import math
import time
import random
import bisect
import argparse
from collections import defaultdict

import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

# ----------------------------------------------------------------------------
# PARAMETROS
# ----------------------------------------------------------------------------
BASE = os.path.dirname(os.path.abspath(__file__))
DATA_DIR_PADRAO = os.path.normpath(os.path.join(BASE, "..", "..", "Dados"))
OUT_DIR_PADRAO = os.path.join(BASE, "saida", "etapa3")

SETUP_MIN = 30    # setup fixo entre cirurgias consecutivas na mesma sala

# --- fator de utilizacao (do entrega(DANIEL).py)
#   rho = demanda media diaria x TMC (h) | TMP (dias) / total de salas (h) | leitos  -> deve ficar < 85%
RHO_MAX = 0.85            # rho maximo em salas e leitos (--rho): eletivas e, no modo sala, a urgencia
LIMITE_FATOR = 0.85       # limite do fator de utilizacao TOTAL (eletivas + urgencia esperada)
RESERVA = 1 - RHO_MAX     # o que sobra (15%) fica para a urgencia
RHO_INCLUI_SETUP = True   # carga da sala = duracao + setup (False: so a duracao, TMC puro)

# --- variaveis de capacidade (None = usa as planilhas; inteiro = fixa o total)
TOTAL_SALAS = None        # S      (--salas)
TOTAL_LEITOS_ENF = None   # L_enf  (--leitos-enf)
TOTAL_LEITOS_UTI = None   # L_uti  (--leitos-uti)
ABERTURA_EXTRA = 7 * 60   # expediente das salas extras criadas por --salas
FECHAMENTO_EXTRA = 17 * 60

# --- reserva de urgencia
URG_SALAS_FIXAS = None     # sala: None -> numero de salas de urgencia pela formula; inteiro -> forca (--salas-urgencia)
URG_SLOT_MIN = None        # janelas: None -> L = ceil(TMC da urgencia) + SETUP_MIN
                           # escada:  None -> L = (1 sala do dia) / (numero de salas do dia)
URG_ESPERA_MAX_MIN = None  # janelas: None -> P90 do tempo_ate_incisao historico; escada: None -> L
URG_PERCENTIL_ESPERA = 90
COB_PASSO_MIN = 5          # passo (min) usado para medir a cobertura de urgencia

# Trecho do nome de cada tabela: procura primeiro uma ABA de planilha .xlsx com
# esse nome; se nao achar, um ARQUIVO (.xlsx ou .csv) com esse trecho no nome.
TABELAS = {
    "fila": "fila_cirurgias",
    "salas": "05_salas",
    "calendario": "sala_calendario",
    "medicos": "medico_disponibilidade",
    "caixas": "caixas_cme",
    "proc_caixa": "proc_caixa",
    "leitos": "leitos_capacidade",
    "urgencias": "urgencias_historico",
}

# Nome das colunas (primeiro igual, depois "contem").
COLUNAS = {
    "f_id": ["id_cirurgia"], "f_med": ["id_medico"], "f_proc": ["cod_procedimento"],
    "f_dur": ["duracao_prevista_min"], "f_uti": ["usa_uti"],
    "f_los_enf": ["los_enfermaria_dias"], "f_los_uti": ["los_uti_dias"],
    "f_prio": ["prioridade_clinica"], "f_pedido": ["data_solicitacao"],
    "f_porte": ["porte"], "f_esp": ["especialidade"],
    "s_sala": ["id_sala"], "s_portes": ["portes_suportados"], "s_esp": ["especialidades_permitidas"],
    "c_sala": ["id_sala"], "c_data": ["data"], "c_disp": ["disponivel"],
    "c_ab": ["hora_abertura"], "c_fe": ["hora_fechamento"],
    "m_med": ["id_medico"], "m_dia": ["dia_semana"], "m_ini": ["hora_inicio"], "m_fim": ["hora_fim"],
    "k_cx": ["id_caixa"], "k_est": ["quantidade_estoque"],
    "p_proc": ["cod_procedimento"], "p_cx": ["id_caixa"], "p_qtd": ["quantidade"],
    "l_data": ["data"], "l_enf": ["leitos_enfermaria_disponiveis_cirurgia"],
    "l_uti": ["leitos_uti_disponiveis_cirurgia"],
    "u_data": ["data_hora_chegada"], "u_dur": ["duracao_min"],
    "u_proc": ["cod_procedimento"], "u_uti": ["usa_uti"], "u_esp": ["tempo_ate_incisao_min"],
}

CENARIOS = {   # (regras operacionais, tem reserva de urgencia?)
    "S1": (frozenset(), False),                                # so sala
    "S2": (frozenset({"medico", "cme", "leitos"}), False),     # operacional
    "S3": (frozenset({"medico", "cme", "leitos"}), True),      # completo
}
MODELOS_RESERVA = ("sala", "janelas", "escada", "fim")

# ============================================================================
# 1) CARGA DE DADOS
# ============================================================================
class Leitor:
    def __init__(self, data_dir):
        self.data_dir = data_dir
        self._abas = []   # (arquivo, aba)
        for p in sorted(glob.glob(os.path.join(data_dir, "*.xlsx"))):
            try:
                with pd.ExcelFile(p) as xf:
                    for aba in xf.sheet_names:
                        self._abas.append((p, aba))
            except Exception:
                pass

    def ler(self, chave, obrig=True):
        trecho = TABELAS[chave]
        df = None
        for p, aba in self._abas:
            if trecho in aba.lower():
                df = pd.read_excel(p, sheet_name=aba)
                break
        if df is None:
            for p in sorted(glob.glob(os.path.join(self.data_dir, f"*{trecho}*"))):
                if p.lower().endswith(".csv"):
                    df = pd.read_csv(p, sep=None, engine="python")
                elif p.lower().endswith((".xlsx", ".xls")):
                    df = pd.read_excel(p)
                else:
                    continue
                break
        if df is None:
            if not obrig:
                return None
            raise FileNotFoundError(f"Nao achei aba/arquivo com '{trecho}' em {self.data_dir}")
        df.columns = [str(c).strip().lower() for c in df.columns]
        return df


def col(df, chave, obrig=True):
    for c in COLUNAS[chave]:
        if c in df.columns:
            return c
    for c in COLUNAS[chave]:
        for dc in df.columns:
            if c in dc:
                return dc
    if obrig:
        raise KeyError(
            f"Coluna '{chave}' nao encontrada (candidatas {COLUNAS[chave]}); "
            f"colunas da tabela: {list(df.columns)}"
        )
    return None


def parse_bool(val, default=False):
    if pd.isna(val):
        return default
    if isinstance(val, (bool, np.bool_)):
        return bool(val)
    if isinstance(val, (int, float, np.integer, np.floating)):
        return val != 0
    s = str(val).strip().lower()
    if s in {"1", "true", "sim", "s", "yes", "y", "verdadeiro"}:
        return True
    if s in {"0", "false", "nao", "não", "n", "no", "falso", ""}:
        return False
    return default


def minutos(x):
    """'07:00' / time(7,0) / timedelta / fracao Excel / 420 -> 420."""
    if hasattr(x, "total_seconds"):
        return int(round(x.total_seconds() / 60))
    if hasattr(x, "hour"):
        return x.hour * 60 + x.minute
    s = str(x).strip()
    if ":" in s:
        h, m = s.split()[-1].split(":")[:2]
        return int(h) * 60 + int(float(m))
    val = float(s)
    if 0 < val < 1:
        return int(round(val * 24 * 60))
    return int(round(val))


def parse_datetime(serie):
    s = pd.Series(serie)
    dayfirst = s.astype(str).str.contains("/").any()
    try:
        return pd.to_datetime(s, dayfirst=dayfirst, format="mixed", errors="coerce")
    except TypeError:
        return pd.to_datetime(s, dayfirst=dayfirst, errors="coerce")


def datas(serie):
    return parse_datetime(serie).dt.date


def hhmm(m):
    return f"{int(m) // 60:02d}:{int(m) % 60:02d}"


def lim_rho(rho, cap):
    """Maior uso eletivo permitido com fator de utilizacao <= rho (cap = minutos ou leitos)."""
    return int(math.floor(rho * cap + 1e-9))


def plano_janelas(sal, rho, L, W_alvo):
    """Janelas de urgencia de UM dia (modelo do entrega(DANIEL).py).

    sal: {sala: (abertura, fechamento)}. C = soma dos expedientes.
    - eletivas usam no maximo rho*C minutos (o resto, (1-rho)*C, e da urgencia)
    - essa reserva vira K = (C - rho*C) // L janelas de L minutos (L = TMC da urgencia + setup)
    - as K janelas sao espalhadas de modo que uma urgencia que chegue entre a
      abertura (T0) e Tcov (ultimo inicio possivel de uma janela) espere no maximo
      Wmin = (Tcov - T0) / K minutos; W = max(meta de espera, Wmin)
    - cada janela vai para a sala aberta que fecha mais cedo (as salas longas
      ficam livres para as eletivas), sem repetir sala quando possivel
    """
    C = sum(fe - ab for ab, fe in sal.values())
    cap_el = lim_rho(rho, C)
    p = {"C": C, "n_salas": len(sal), "cap_el": cap_el, "reserva_min": C - cap_el,
         "K": 0, "L": L, "T0": 0, "Tcov": 0, "W": W_alvo, "Wmin": 0, "modelo": []}
    elig = {s: v for s, v in sal.items() if v[1] - v[0] >= L}
    if not elig:
        return p
    K = max(1, (C - cap_el) // L)
    T0 = min(ab for ab, _ in sal.values())
    Tcov = max(fe for _, fe in elig.values()) - L
    Wmin = int(math.ceil(max(Tcov - T0, 0) / K))
    inicios = [max(T0, Tcov - (K - 1 - k) * Wmin) for k in range(K)]
    modelo, usadas = [], set()
    for a in inicios:
        cand = [(fe, s) for s, (ab, fe) in sal.items() if ab <= a and a + L <= fe]
        if not cand:
            s_ = max(sal, key=lambda x: sal[x][1])
            a = max(sal[s_][0], min(a, sal[s_][1] - L))
            cand = [(sal[s_][1], s_)]
        pref = [x for x in cand if x[1] not in usadas] or cand
        _, s_ = min(pref)
        usadas.add(s_)
        modelo.append((s_, int(a), int(a + L)))
    p.update(K=K, T0=T0, Tcov=Tcov, Wmin=Wmin, W=max(W_alvo, Wmin), modelo=modelo)
    return p


def plano_escada(sal, rho, L_fixo=None, W_fixo=None):
    """Reserva em escada de UM dia (modelo do entrega(ESCADA).py): o equivalente a 1 sala
    inteira, em um bloco de L minutos por sala, um depois do outro desde a abertura."""
    n_s = len(sal)
    C = sum(fe - ab for ab, fe in sal.values())
    res_1_sala = int(round(C / n_s))
    L = int(L_fixo) if L_fixo else int(round(res_1_sala / n_s))
    L = max(1, min(L, min(fe - ab for ab, fe in sal.values())))
    T0 = min(ab for ab, _ in sal.values())
    ordem = sorted(sal, key=lambda s: (sal[s][1], sal[s][0], s))   # fecha cedo -> degraus da manha
    modelo = []
    for k, s in enumerate(ordem):
        ab, fe = sal[s]
        a = max(ab, min(T0 + k * L, fe - L))
        modelo.append((s, int(a), int(a + L)))
    cap_el = min(lim_rho(rho, C), C - res_1_sala)
    return {"C": C, "n_salas": n_s, "cap_el": cap_el, "reserva_min": C - cap_el, "K": n_s, "L": L,
            "T0": T0, "Tcov": T0 + (n_s - 1) * L, "W": int(W_fixo) if W_fixo else L, "Wmin": L,
            "modelo": modelo}


def salas_necessarias(carga_min, capacidades, rho):
    """Formula do fator de utilizacao com o TOTAL DE SALAS como variavel:
    testa 1, 2, 3... salas (na ordem dada) ate demanda x TMC / capacidade < rho.
    Devolve (k, fator com k salas). Se nem todas bastam, devolve todas."""
    cap = 0
    for k, c in enumerate(capacidades, start=1):
        cap += c
        if carga_min / cap < rho:
            return k, carga_min / cap
    return len(capacidades), (carga_min / cap if cap else None)


def leitos_necessarios(ocupacao, rho):
    """Mesma formula para leitos: menor numero B de leitos com ocupacao media / B < rho,
    em que ocupacao media = demanda por dia corrido x TMP (lei de Little)."""
    if ocupacao <= 0:
        return 0
    return int(math.floor(ocupacao / rho)) + 1


def plano_sala(sal, rho, carga_urg, L, W_alvo, aceita_tudo, k_fixo=None):
    """Sala(s) dedicada(s) a urgencia em UM dia (modo "sala", o principal).

    sal: {sala: (abertura, fechamento)}; carga_urg = demanda de urgencia x (TMC + setup), min/dia.
    - candidatas: primeiro as salas que aceitam todo porte e especialidade, depois as de
      expediente mais longo
    - numero de salas de urgencia: o menor k com carga_urg / (minutos das k salas) < rho
      (salas_necessarias); k_fixo forca o numero (--salas-urgencia)
    - as k salas ficam o dia inteiro so para urgencia; as eletivas usam no maximo
      rho x (capacidade das outras salas)
    """
    ordem = sorted(sal, key=lambda s: (s in aceita_tudo, sal[s][1] - sal[s][0], s), reverse=True)
    C = sum(fe - ab for ab, fe in sal.values())
    if k_fixo is not None:
        k = max(0, min(int(k_fixo), len(sal)))
    else:
        k, _ = salas_necessarias(carga_urg, [sal[s][1] - sal[s][0] for s in ordem], rho)
    urg = ordem[:k]
    cap_urg = sum(sal[s][1] - sal[s][0] for s in urg)
    cap_el = lim_rho(rho, C - cap_urg)
    T0 = min((sal[s][0] for s in urg), default=0)
    Tcov = max(T0, max((sal[s][1] for s in urg), default=0) - L)
    return {"C": C, "n_salas": len(sal), "cap_el": cap_el, "reserva_min": cap_urg,
            "K": k if cap_urg >= L else 0, "L": L, "T0": T0, "Tcov": Tcov, "W": W_alvo, "Wmin": 0,
            "modelo": [(s, sal[s][0], sal[s][1]) for s in urg], "salas_urgencia": urg,
            "rho_urgencia": carga_urg / cap_urg if cap_urg else None,
            "cap_salas_eletivas": C - cap_urg}


class Instancia:
    """Dados ja convertidos para inteiros/listas (rapido para a busca)."""

    def __init__(self, data_dir, ativos, reserva, usar_turno=True, modelo_reserva="sala",
                 total_salas=TOTAL_SALAS, total_leitos_enf=TOTAL_LEITOS_ENF,
                 total_leitos_uti=TOTAL_LEITOS_UTI, salas_urgencia=URG_SALAS_FIXAS):
        """reserva = 1 - rho (0 = sem reserva de urgencia, cenarios S1/S2).
        modelo_reserva: "sala" (principal), "janelas" (DANIEL), "escada" (ESCADA) ou "fim" (Etapa 2).
        salas_urgencia: so no modo sala; None = pela formula, inteiro = forca o numero."""
        if modelo_reserva not in MODELOS_RESERVA:
            raise ValueError(f"modelo_reserva deve ser um de {MODELOS_RESERVA}")
        L = Leitor(data_dir)
        self.ativos, self.reserva, self.usar_turno = ativos, reserva, usar_turno
        self.rho = 1.0 - reserva
        self.total_salas, self.total_leitos_enf, self.total_leitos_uti = total_salas, total_leitos_enf, total_leitos_uti
        self.salas_urgencia_fixas = salas_urgencia
        # sala/janelas/escada: a reserva bloqueia horarios ou salas inteiras e limita a carga
        # eletiva do dia (so existe quando ha reserva); "fim" so encurta o expediente
        self.reserva_bloqueada = modelo_reserva in ("sala", "janelas", "escada") and reserva > 0
        self.modelo_reserva = modelo_reserva if reserva > 0 else "nenhuma"
        fila, cal = L.ler("fila"), L.ler("calendario")
        med, cx, pc = L.ler("medicos"), L.ler("caixas"), L.ler("proc_caixa")
        lei, urg = L.ler("leitos"), L.ler("urgencias")
        salas_cfg = L.ler("salas", obrig=False)

        # ---- fila
        cf_id = col(fila, "f_id")
        fila = fila.dropna(subset=[cf_id]).reset_index(drop=True)
        cp = col(fila, "f_prio", False)
        cped = col(fila, "f_pedido", False)
        self.ids = fila[cf_id].astype(str).str.strip().tolist()
        if len(set(self.ids)) != len(self.ids):
            raise ValueError("Existem IDs duplicados em fila_cirurgias.")
        self.med = fila[col(fila, "f_med")].astype(str).str.strip().tolist()
        self.proc = fila[col(fila, "f_proc")].astype(str).str.strip().tolist()

        dur_num = pd.to_numeric(fila[col(fila, "f_dur")], errors="coerce")
        if dur_num.isna().any() or (dur_num <= 0).any():
            raise ValueError("Existem cirurgias com duracao invalida (NaN ou <= 0) na fila.")
        self.dur = np.ceil(dur_num).astype(int).tolist()

        self.uti = [1 if parse_bool(v, False) else 0 for v in fila[col(fila, "f_uti")]]
        self.los_enf = pd.to_numeric(fila[col(fila, "f_los_enf")], errors="coerce").fillna(0).astype(int).tolist()
        self.los_uti = pd.to_numeric(fila[col(fila, "f_los_uti")], errors="coerce").fillna(0).astype(int).tolist()
        self.prio = (
            pd.to_numeric(fila[cp], errors="coerce").fillna(0).astype(int).tolist()
            if cp else [0] * len(self.ids)
        )
        if cped:
            dt_ped = parse_datetime(fila[cped])
            self.pedido = dt_ped.fillna(pd.Timestamp.max).tolist()
        else:
            self.pedido = list(range(len(self.ids)))
        c_porte, c_esp = col(fila, "f_porte", False), col(fila, "f_esp", False)
        self.porte = (
            fila[c_porte].fillna("").astype(str).str.strip().tolist()
            if c_porte else [""] * len(self.ids)
        )
        self.esp = (
            fila[c_esp].fillna("").astype(str).str.strip().tolist()
            if c_esp else [""] * len(self.ids)
        )
        self.n = len(self.ids)

        # ---- salas (05_salas): portes e especialidades aceitos por sala
        self.sala_portes, self.sala_esp = {}, {}
        if salas_cfg is not None:
            cs_cfg = col(salas_cfg, "s_sala")
            cp_cfg, ce_cfg = col(salas_cfg, "s_portes", False), col(salas_cfg, "s_esp", False)
            for _, r in salas_cfg.iterrows():
                if pd.isna(r[cs_cfg]):
                    continue
                sid = str(r[cs_cfg]).strip()
                if cp_cfg and pd.notna(r[cp_cfg]):
                    self.sala_portes[sid] = {x.strip() for x in str(r[cp_cfg]).split(";") if x.strip()}
                if ce_cfg and pd.notna(r[ce_cfg]) and str(r[ce_cfg]).strip().upper() != "TODAS":
                    self.sala_esp[sid] = {x.strip() for x in str(r[ce_cfg]).split(";") if x.strip()}

        # ---- salas x dias: (sala, di) -> (abertura, limite_util, fechamento)
        cs, cd = col(cal, "c_sala"), col(cal, "c_data")
        cdisp, ca, cf = col(cal, "c_disp", False), col(cal, "c_ab"), col(cal, "c_fe")
        dts = datas(cal[cd])
        janelas = {}
        for i in range(len(cal)):
            if pd.isna(cal[cs].iloc[i]) or pd.isna(dts.iloc[i]):
                continue
            if cdisp is not None and not parse_bool(cal[cdisp].iloc[i], default=False):
                continue
            if pd.isna(cal[ca].iloc[i]) or pd.isna(cal[cf].iloc[i]):
                continue
            ab, fe = minutos(cal[ca].iloc[i]), minutos(cal[cf].iloc[i])
            if fe > ab:
                janelas[(str(cal[cs].iloc[i]).strip(), dts.iloc[i])] = (ab, fe)

        # ---- total de salas como variavel (--salas). Menos salas: ficam as de menor
        # numero. Mais salas: salas extras (todo porte/especialidade) abertas todo dia
        # util do calendario, das ABERTURA_EXTRA as FECHAMENTO_EXTRA.
        if total_salas is not None:
            ids = sorted({s for s, _ in janelas})
            dias_cal = sorted({d for _, d in janelas})
            if int(total_salas) <= len(ids):
                manter = set(ids[:int(total_salas)])
                janelas = {k: v for k, v in janelas.items() if k[0] in manter}
            else:
                extras, n = [], 0
                while len(extras) < int(total_salas) - len(ids):
                    n += 1
                    nome = f"SALA{len(ids) + n:02d}"
                    if nome not in ids:
                        extras.append(nome)
                for nome in extras:
                    for d in dias_cal:
                        janelas[(nome, d)] = (ABERTURA_EXTRA, FECHAMENTO_EXTRA)

        self.dias = sorted({d for _, d in janelas})
        self.salas = sorted({s for s, _ in janelas})
        idx = {d: k for k, d in enumerate(self.dias)}
        self.ord_dia = [d.toordinal() for d in self.dias]
        self.semana = [d.isoweekday() for d in self.dias]
        self.janela = {}
        for (s, d), (ab, fe) in janelas.items():
            # "fim": corta o fim do expediente; "janelas"/"escada": a sala toda e
            # utilizavel, a reserva vem das janelas e do limite de carga diaria
            lim = fe if (self.reserva_bloqueada or reserva <= 0) else ab + math.floor((1 - reserva) * (fe - ab))
            self.janela[(s, idx[d])] = (ab, lim, fe)
        self.salas_do_dia = [
            [s for s in self.salas if (s, di) in self.janela]
            for di in range(len(self.dias))
        ]

        # ---- medicos: (medico, dia_semana) -> [(inicio, fim), ...] ordenados/mesclados
        cmed, cdia = col(med, "m_med"), col(med, "m_dia")
        cmi, cmf = col(med, "m_ini", False), col(med, "m_fim", False)
        turnos_brutos = defaultdict(list)
        for _, r in med.iterrows():
            if pd.isna(r[cmed]) or pd.isna(r[cdia]):
                continue
            m_id = str(r[cmed]).strip()
            d_sem = int(float(r[cdia]))
            if cmi and cmf and usar_turno and not pd.isna(r[cmi]) and not pd.isna(r[cmf]):
                ini, fim = minutos(r[cmi]), minutos(r[cmf])
            else:
                ini, fim = 0, 24 * 60
            if fim > ini:
                turnos_brutos[(m_id, d_sem)].append((ini, fim))
        self.turnos = {}
        for k, lista in turnos_brutos.items():
            lista.sort()
            merged = [lista[0]]
            for a, b in lista[1:]:
                if a <= merged[-1][1]:
                    merged[-1] = (merged[-1][0], max(merged[-1][1], b))
                else:
                    merged.append((a, b))
            self.turnos[k] = merged

        # ---- CME
        ck_cx, ck_est = col(cx, "k_cx"), col(cx, "k_est")
        cx = cx.dropna(subset=[ck_cx])
        est_vals = pd.to_numeric(cx[ck_est], errors="coerce").fillna(0).astype(int)
        self.estoque = {str(k).strip(): int(q) for k, q in zip(cx[ck_cx], est_vals)}

        cp_proc, cp_cx = col(pc, "p_proc"), col(pc, "p_cx")
        pc = pc.dropna(subset=[cp_proc, cp_cx])
        cq = col(pc, "p_qtd", False)
        qts = (
            pd.to_numeric(pc[cq], errors="coerce").fillna(1).astype(int).tolist()
            if cq else [1] * len(pc)
        )
        por_proc = defaultdict(dict)
        for p, k, q in zip(pc[cp_proc].astype(str).str.strip(), pc[cp_cx].astype(str).str.strip(), qts):
            por_proc[p][k] = por_proc[p].get(k, 0) + q
        self.caixas = [list(por_proc.get(p, {}).items()) for p in self.proc]

        # ---- leitos por dia corrido (ordinal)
        dl = datas(lei[col(lei, "l_data")])
        enf_vals = pd.to_numeric(lei[col(lei, "l_enf")], errors="coerce").fillna(0).astype(int)
        uti_vals = pd.to_numeric(lei[col(lei, "l_uti")], errors="coerce").fillna(0).astype(int)
        # cap_*_total = leitos disponiveis para cirurgia (planilha, ou o total fixado em
        # --leitos-enf/--leitos-uti); cap_* = limite das eletivas (reserva distribuida: rho * total)
        self.cap_enf_total = {d.toordinal(): int(total_leitos_enf if total_leitos_enf is not None else v)
                              for d, v in zip(dl, enf_vals) if not pd.isna(d)}
        self.cap_uti_total = {d.toordinal(): int(total_leitos_uti if total_leitos_uti is not None else v)
                              for d, v in zip(dl, uti_vals) if not pd.isna(d)}

        # ---- urgencias (historico)
        cu, cm = col(urg, "u_data"), col(urg, "u_dur", False)
        cu_p, cu_u, cu_e = col(urg, "u_proc", False), col(urg, "u_uti", False), col(urg, "u_esp", False)
        self.urg = pd.DataFrame({
            "data": pd.to_datetime(datas(urg[cu]), errors="coerce"),
            "min": pd.to_numeric(urg[cm], errors="coerce") if cm else np.nan,
            "proc": urg[cu_p].fillna("").astype(str).str.strip() if cu_p else "",
            "uti": [1 if parse_bool(v, False) else 0 for v in urg[cu_u]] if cu_u else 0,
            "espera": pd.to_numeric(urg[cu_e], errors="coerce") if cu_e else np.nan,
        })
        self.u = parametros_urgencia(self)   # lambda, TMC, TMP, espera historica

        # ---- leitos para eletivas (depende da demanda de urgencia no modo sala)
        #   sala:           leitos de urgencia B pela formula; eletivas <= rho x (total - B)
        #   janelas/escada: eletivas <= rho x total
        #   fim / sem reserva: eletivas <= total
        self.leitos_urgencia = {"enfermaria": 0, "uti": 0}
        if self.reserva_bloqueada and self.modelo_reserva == "sala":
            self.leitos_urgencia = {
                "enfermaria": leitos_necessarios(self.u["lam_cal"] * self.u["tmp_enf_cal"], self.rho),
                "uti": leitos_necessarios(self.u["lam_cal"] * self.u["tmp_uti_cal"], self.rho)}
            b_e, b_u = self.leitos_urgencia["enfermaria"], self.leitos_urgencia["uti"]
            self.cap_enf = {o: lim_rho(self.rho, max(v - b_e, 0)) for o, v in self.cap_enf_total.items()}
            self.cap_uti = {o: lim_rho(self.rho, max(v - b_u, 0)) for o, v in self.cap_uti_total.items()}
        elif self.reserva_bloqueada:
            self.cap_enf = {o: lim_rho(self.rho, v) for o, v in self.cap_enf_total.items()}
            self.cap_uti = {o: lim_rho(self.rho, v) for o, v in self.cap_uti_total.items()}
        else:
            self.cap_enf, self.cap_uti = dict(self.cap_enf_total), dict(self.cap_uti_total)
        # leitos que ficam fora do alcance das eletivas (media por dia)
        self.leitos_reservados = {
            nome: float(np.mean([tot[o] - cap[o] for o in tot])) if tot else 0.0
            for nome, tot, cap in (("enfermaria", self.cap_enf_total, self.cap_enf),
                                   ("uti", self.cap_uti_total, self.cap_uti))}

        # salas que aceitam qualquer porte e especialidade (candidatas a sala de urgencia)
        portes_fila = {x for x in self.porte if x}
        self.salas_aceitam_tudo = {s for s in self.salas
                                   if (s not in self.sala_portes or portes_fila <= self.sala_portes[s])
                                   and s not in self.sala_esp}

        # ---- plano de urgencia por dia (calculado sempre; aplicado so com reserva distribuida)
        # sem reserva (S1/S2) o plano so serve para MEDIR a cobertura, com o rho padrao
        rho_plano = self.rho if reserva > 0 else RHO_MAX
        self.plano = {di: self.plano_dia(di, rho_plano) for di in range(len(self.dias)) if self.salas_do_dia[di]}
        self.cap_el = {}                    # di -> limite de carga eletiva (min)
        self.bloqueios = defaultdict(list)  # (sala, di) -> [(ini, fim)] reservados para urgencia
        if self.reserva_bloqueada:
            for di, p in self.plano.items():
                self.cap_el[di] = p["cap_el"]
                for s, a, b in p["modelo"]:
                    self.bloqueios[(s, di)].append((a, b))
        # janela "estendida": a eletiva anterior precisa terminar SETUP_MIN antes dela
        self.bloqueios_ext = {k: [(a - SETUP_MIN, b) for a, b in v] for k, v in self.bloqueios.items()}
        if self.reserva_bloqueada:
            self.reservado_min = sum(p["reserva_min"] for p in self.plano.values())
        else:
            self.reservado_min = sum(fe - lim for ab, lim, fe in self.janela.values())

        # ---- dias candidatos de cada cirurgia (filtro que nao muda durante a busca)
        self.dias_cand = []
        for c in range(self.n):
            ds = []
            dur_c = self.dur[c]
            for di in range(len(self.dias)):
                if "medico" in ativos:
                    ts = self.turnos.get((self.med[c], self.semana[di]))
                    if not ts:
                        continue
                    cabe = any(
                        min(lim, t1) - max(ab, t0) >= dur_c
                        for s in self.salas_do_dia[di] if self.sala_ok(c, s)
                        for ab, lim, _ in [self.janela[(s, di)]]
                        for t0, t1 in ts
                    )
                else:
                    cabe = any(
                        lim - ab >= dur_c
                        for s in self.salas_do_dia[di] if self.sala_ok(c, s)
                        for ab, lim, _ in [self.janela[(s, di)]]
                    )
                if cabe:
                    ds.append(di)
            self.dias_cand.append(ds)

    def sala_ok(self, c, s):
        """A sala s aceita o porte e a especialidade da cirurgia c? (aba 05_salas)"""
        portes = self.sala_portes.get(s)
        if portes and self.porte[c] and self.porte[c] not in portes:
            return False
        esps = self.sala_esp.get(s)
        if esps is not None and self.esp[c] and self.esp[c] not in esps:
            return False
        return True

    def plano_dia(self, di, rho):
        """Plano de urgencia do dia di com fator de utilizacao rho (usado tambem para
        comparar varios rho em compromisso_reserva)."""
        sal = {s: (self.janela[(s, di)][0], self.janela[(s, di)][2]) for s in self.salas_do_dia[di]}
        if self.modelo_reserva == "escada":
            return plano_escada(sal, rho, URG_SLOT_MIN, URG_ESPERA_MAX_MIN)
        L = int(URG_SLOT_MIN or (math.ceil(self.u["tmc_min"]) + SETUP_MIN))
        W_alvo = int(URG_ESPERA_MAX_MIN or self.u["espera_pct"])
        if self.modelo_reserva == "sala":
            return plano_sala(sal, rho, self.u["carga_sala_min"], L, W_alvo,
                              self.salas_aceitam_tudo, self.salas_urgencia_fixas)
        return plano_janelas(sal, rho, L, W_alvo)


def carga_sala(dur):
    """Carga de uma cirurgia no limite diario de sala (rho)."""
    return int(dur) + (SETUP_MIN if RHO_INCLUI_SETUP else 0)


# ============================================================================
# 2) ESTADO DA AGENDA (com insercao/remocao incrementais)
# ============================================================================
class Agenda:
    def __init__(self, I):
        self.I = I
        self.sala = defaultdict(list)     # (sala, di) -> [(ini, fim, c)] ordenado
        self.medico = defaultdict(list)   # (medico, di) -> [(ini, fim)] ordenado
        self.uso_cx = defaultdict(int)    # (di, caixa) -> qtd
        self.occ_enf = defaultdict(int)   # ordinal -> leitos ocupados
        self.occ_uti = defaultdict(int)
        self.carga = defaultdict(int)     # di -> carga eletiva (duracao + setup)
        self.onde = {}                    # c -> (sala, di, ini)

    # ---------------- verificacoes de dia (carga rho, CME e leitos)
    def _dia_ok(self, c, di):
        I = self.I
        lim_carga = I.cap_el.get(di)
        if lim_carga is not None and self.carga[di] + carga_sala(I.dur[c]) > lim_carga:
            return False
        if "cme" in I.ativos:
            for k, q in I.caixas[c]:
                if self.uso_cx[(di, k)] + q > I.estoque.get(k, 0):
                    return False
        if "leitos" in I.ativos:
            o = I.ord_dia[di]
            for t in range(I.los_enf[c]):
                cap = I.cap_enf.get(o + t)
                if cap is not None and self.occ_enf[o + t] + 1 > cap:
                    return False
            if I.uti[c] == 1:
                for t in range(I.los_uti[c]):
                    cap = I.cap_uti.get(o + t)
                    if cap is not None and self.occ_uti[o + t] + 1 > cap:
                        return False
        return True

    # ---------------- menor inicio viavel na sala s do dia di (com buracos)
    def _encaixe(self, c, s, di):
        I = self.I
        ab, lim, _ = I.janela[(s, di)]
        dur = I.dur[c]
        usa_med = "medico" in I.ativos
        if usa_med:
            ts = I.turnos.get((I.med[c], I.semana[di]))
            if not ts:
                return None
            janelas_med = [
                (max(ab, t0), min(lim, t1))
                for t0, t1 in ts
                if min(lim, t1) - max(ab, t0) >= dur
            ]
            if not janelas_med:
                return None
        else:
            if lim - ab < dur:
                return None
            janelas_med = [(ab, lim)]

        ocup = self.sala[(s, di)]
        # intervalos proibidos: outras cirurgias do medico + blocos de urgencia
        # (a eletiva precisa terminar SETUP_MIN antes do bloco; pode comecar no fim dele)
        proib = list(self.medico[(I.med[c], di)]) if usa_med else []
        proib += I.bloqueios_ext.get((s, di), [])
        n = len(ocup)
        for lo, hi in janelas_med:
            for j in range(n + 1):
                gs = ab if j == 0 else ocup[j - 1][1] + SETUP_MIN
                ge = lim if j == n else ocup[j][0] - SETUP_MIN
                ini, fim_gap = max(gs, lo), min(ge, hi)
                while ini + dur <= fim_gap:
                    for a, b in proib:
                        if ini < b and ini + dur > a:
                            ini = b
                            break
                    else:
                        return ini
        return None

    # ---------------- tenta inserir c; devolve True se conseguiu
    def inserir(self, c, ordem_dias=None):
        I = self.I
        for di in (ordem_dias if ordem_dias is not None else I.dias_cand[c]):
            if not self._dia_ok(c, di):
                continue
            melhor = None
            for s in I.salas_do_dia[di]:
                if not I.sala_ok(c, s):
                    continue
                ini = self._encaixe(c, s, di)
                if ini is not None and (melhor is None or ini < melhor[0]):
                    melhor = (ini, s)
            if melhor is not None:
                self.colocar(c, melhor[1], di, melhor[0])
                return True
        return False

    def colocar(self, c, s, di, ini):
        I = self.I
        fim = ini + I.dur[c]
        bisect.insort(self.sala[(s, di)], (ini, fim, c))
        bisect.insort(self.medico[(I.med[c], di)], (ini, fim))
        for k, q in I.caixas[c]:
            self.uso_cx[(di, k)] += q
        self.carga[di] += carga_sala(I.dur[c])
        o = I.ord_dia[di]
        for t in range(I.los_enf[c]):
            self.occ_enf[o + t] += 1
        if I.uti[c] == 1:
            for t in range(I.los_uti[c]):
                self.occ_uti[o + t] += 1
        self.onde[c] = (s, di, ini)

    def retirar(self, c):
        I = self.I
        s, di, ini = self.onde.pop(c)
        fim = ini + I.dur[c]
        self.sala[(s, di)].remove((ini, fim, c))
        self.medico[(I.med[c], di)].remove((ini, fim))
        for k, q in I.caixas[c]:
            self.uso_cx[(di, k)] -= q
        self.carga[di] -= carga_sala(I.dur[c])
        o = I.ord_dia[di]
        for t in range(I.los_enf[c]):
            self.occ_enf[o + t] -= 1
        if I.uti[c] == 1:
            for t in range(I.los_uti[c]):
                self.occ_uti[o + t] -= 1
        return s, di, ini

    def copia_posicoes(self):
        return dict(self.onde)

    @classmethod
    def de_posicoes(cls, I, pos):
        a = cls(I)
        for c, (s, di, ini) in pos.items():
            a.colocar(c, s, di, ini)
        return a

    def custo_espera(self):
        """Desempate: soma dos indices de dia (menor = pacientes operados antes)."""
        return sum(di for _, di, _ in self.onde.values())

    def para_df(self):
        I = self.I
        linhas = []
        for c, (s, di, ini) in self.onde.items():
            linhas.append({
                "id": I.ids[c], "sala": s, "data": I.dias[di], "inicio": ini,
                "fim": ini + I.dur[c], "medico": I.med[c], "proc": I.proc[c],
                "dur": I.dur[c], "prioridade": I.prio[c],
            })
        cols = ["id", "sala", "data", "inicio", "fim", "medico", "proc", "dur", "prioridade"]
        df = pd.DataFrame(linhas, columns=cols)
        return df.sort_values(["data", "sala", "inicio"]).reset_index(drop=True)


# ============================================================================
# 3) CONSTRUTIVOS (baselines) E GRASP
# ============================================================================
def construtivo(I, ordem):
    """List scheduling: despacha a fila na ordem dada, cada cirurgia no dia mais
    cedo e no menor horario viavel (com insercao em buracos)."""
    A = Agenda(I)
    for c in ordem:
        A.inserir(c)
    return A


def ordem_fifo(I):
    return sorted(range(I.n), key=lambda c: (I.pedido[c], I.ids[c]))


def ordem_spt(I):
    return sorted(range(I.n), key=lambda c: (I.dur[c], I.pedido[c], I.ids[c]))


def grasp(I, rng, alpha=0.3):
    """Construcao semi-gulosa (ideia do notebook): candidatos ordenados por
    duracao; a cada passo sorteia um dos alpha*N primeiros (RCL)."""
    cand = ordem_spt(I)
    ordem = []
    while cand:
        k = rng.randrange(max(1, int(len(cand) * alpha)))
        ordem.append(cand.pop(k))
    return construtivo(I, ordem)


# ============================================================================
# 4) RUIN & RECREATE + SIMULATED ANNEALING
# ============================================================================
def _destruir(A, rng):
    """Escolhe um operador de destruicao e devolve as cirurgias removidas
    junto com a posicao antiga (para poder desfazer)."""
    I = A.I
    agendadas = list(A.onde)
    if not agendadas:
        return []
    op = rng.random()
    if op < 0.35:                                   # k cirurgias aleatorias
        alvo = rng.sample(agendadas, min(len(agendadas), rng.randint(3, 15)))
    elif op < 0.65:                                 # uma sala inteira num dia
        s, di, _ = A.onde[rng.choice(agendadas)]
        alvo = [c for _, _, c in A.sala[(s, di)]]
    elif op < 0.85:                                 # um medico num dia (todas as salas)
        c0 = rng.choice(agendadas)
        di = A.onde[c0][1]
        alvo = [c for c in agendadas if I.med[c] == I.med[c0] and A.onde[c][1] == di]
    else:                                           # um dia inteiro (todas as salas)
        di = A.onde[rng.choice(agendadas)][1]
        alvo = [c for c in agendadas if A.onde[c][1] == di]
    return [(c, A.retirar(c)) for c in alvo]


def _reconstruir(A, fora, removidas, rng, amostra=120):
    """Reinsere as removidas + uma amostra da fila, priorizando as curtas com
    ruido (sorteio no estilo RCL). Devolve a lista das que entraram."""
    I = A.I
    pool = [c for c, _ in removidas]
    ja = set(pool)
    resto = sorted(fora - ja)   # ordem deterministica para reprodutibilidade com --seed
    if len(resto) > amostra:
        resto = rng.sample(resto, amostra)
    pool += resto
    pool.sort(key=lambda c: I.dur[c] * rng.uniform(0.7, 1.3))
    entraram = []
    for c in pool:
        if A.inserir(c):
            entraram.append(c)
    return entraram


def busca(I, A_inicial, tempo, rng, t0=1.0, tf=0.05, log_cada=10.0):
    """LNS com aceitacao de Simulated Annealing sobre o numero de cirurgias.
    A temperatura cai geometricamente com o tempo: T = t0*(tf/t0)^(t/tempo)."""
    A = Agenda.de_posicoes(I, A_inicial.onde)  # evita mutar A_inicial
    fora = set(range(I.n)) - set(A.onde)
    atual = len(A.onde)
    melhor = (atual, -A.custo_espera())
    melhor_pos = A.copia_posicoes()
    ini_t = time.perf_counter()
    prox_log, it, aceitas = log_cada, 0, 0
    while True:
        dt = time.perf_counter() - ini_t
        if dt >= tempo:
            break
        T = t0 * (tf / t0) ** (dt / tempo)
        it += 1
        removidas = _destruir(A, rng)
        for c, _ in removidas:
            fora.add(c)
        entraram = _reconstruir(A, fora, removidas, rng)
        for c in entraram:
            fora.discard(c)
        novo = len(A.onde)
        delta = novo - atual
        if delta >= 0 or rng.random() < math.exp(delta / T):
            atual = novo
            aceitas += 1
            chave = (novo, -A.custo_espera())
            if chave > melhor:
                melhor, melhor_pos = chave, A.copia_posicoes()
        else:                                     # desfaz o movimento
            for c in entraram:
                A.retirar(c)
                fora.add(c)
            for c, (s, di, ini) in removidas:
                A.colocar(c, s, di, ini)
                fora.discard(c)
        if dt >= prox_log:
            print(f"   t={dt:5.0f}s  iter={it:6d}  T={T:.3f}  atual={atual}  melhor={melhor[0]}")
            prox_log += log_cada
    info = {"iteracoes": it, "aceitas": aceitas}
    return Agenda.de_posicoes(I, melhor_pos), info


# ============================================================================
# 5) VERIFICADOR INDEPENDENTE (usa so a agenda em DataFrame + dados)
# ============================================================================
def verificar(I, ag):
    v = defaultdict(int)
    if len(ag) == 0:
        return {}
    pos = {cid: c for c, cid in enumerate(I.ids)}
    idx_dia = {d: k for k, d in enumerate(I.dias)}
    v["cirurgia_repetida"] = int(ag["id"].duplicated().sum())
    v["cirurgia_fora_da_fila"] = int((~ag["id"].isin(pos)).sum())
    ag = ag[ag["id"].isin(pos)]

    for cid, m_ag, s_ag, ini_c, fim_c in zip(ag["id"], ag["medico"], ag["sala"], ag["inicio"], ag["fim"]):
        c = pos[cid]
        if fim_c - ini_c != I.dur[c]:
            v["duracao_divergente"] += 1
        if m_ag != I.med[c]:
            v["medico_divergente"] += 1
        if not I.sala_ok(c, s_ag):
            v["sala_incompativel_porte_ou_especialidade"] += 1

    if I.reserva_bloqueada:
        for d, g in ag.groupby("data"):
            di = idx_dia.get(d)
            carga = sum(carga_sala(I.dur[pos[cid]]) for cid in g["id"])
            if di is not None and di in I.cap_el and carga > I.cap_el[di]:
                v["carga_dia_acima_rho"] += 1

    for (s, d), g in ag.groupby(["sala", "data"]):
        di = idx_dia.get(d)
        if di is None or (s, di) not in I.janela:
            v["sala_dia_inexistente"] += len(g)
            continue
        ab, lim, _ = I.janela[(s, di)]
        v["fora_da_janela_util"] += int(((g["inicio"] < ab) | (g["fim"] > lim)).sum())
        for a, b in I.bloqueios.get((s, di), []):
            # bloco de urgencia: nenhuma eletiva dentro, nem no setup antes dele
            v["invade_reserva_urgencia"] += int(((g["inicio"] < b) & (g["fim"] + SETUP_MIN > a)).sum())
        g = g.sort_values("inicio")
        ini, fim = g["inicio"].values, g["fim"].values
        max_fim = fim[0]
        for k in range(1, len(g)):
            if ini[k] < max_fim:
                v["sala_sobreposta"] += 1
            elif ini[k] < max_fim + SETUP_MIN:
                v["setup_violado"] += 1
            if fim[k] > max_fim:
                max_fim = fim[k]

    if "medico" in I.ativos:
        for (m, d), g in ag.groupby(["medico", "data"]):
            ts = I.turnos.get((m, d.isoweekday()))
            if not ts:
                v["medico_dia_indisponivel"] += len(g)
                continue
            for ini_c, fim_c in zip(g["inicio"], g["fim"]):
                if not any(t0 <= ini_c and fim_c <= t1 for t0, t1 in ts):
                    v["medico_fora_do_turno"] += 1
            g = g.sort_values("inicio")
            ini, fim = g["inicio"].values, g["fim"].values
            max_fim = fim[0]
            for k in range(1, len(g)):
                if ini[k] < max_fim:
                    v["medico_sobreposto"] += 1
                if fim[k] > max_fim:
                    max_fim = fim[k]

    if "cme" in I.ativos:
        uso = defaultdict(int)
        for cid, d in zip(ag["id"], ag["data"]):
            for k, q in I.caixas[pos[cid]]:
                uso[(d, k)] += q
        for (d, k), n in uso.items():
            if n > I.estoque.get(k, 0):
                v["caixa_cme_acima_estoque"] += 1

    if "leitos" in I.ativos:
        oe, ou = defaultdict(int), defaultdict(int)
        for cid, d in zip(ag["id"], ag["data"]):
            c, o = pos[cid], d.toordinal()
            for t in range(I.los_enf[c]):
                oe[o + t] += 1
            if I.uti[c] == 1:
                for t in range(I.los_uti[c]):
                    ou[o + t] += 1
        sufixo = "acima_rho" if I.reserva_bloqueada else "acima_capacidade"
        for occ, cap, nome in ((oe, I.cap_enf, "enfermaria"), (ou, I.cap_uti, "uti")):
            for o, n in occ.items():
                if o in cap and n > cap[o]:
                    v[f"{nome}_{sufixo}"] += 1

    if I.reserva_bloqueada:
        cob = cobertura_urgencia(I, ag)
        v["urgencia_dias_sem_cobertura"] = sum(1 for x in cob["por_dia"].values() if not x["cobre"])
    return {k: x for k, x in v.items() if x}


# ============================================================================
# 5b) URGENCIA: cobertura, janelas livres e reserva x demanda (do entrega3v2)
# ============================================================================
def janelas_livres(I, ag, di, minimo=0):
    """Intervalos livres (sem eletiva nem setup) com pelo menos `minimo` minutos.
    Os blocos de urgencia contam como livres: e para isso que eles existem."""
    dia = I.dias[di]
    por_sala = defaultdict(list)
    if ag is not None and len(ag):
        for s, ini, fim in ag.loc[ag["data"] == dia, ["sala", "inicio", "fim"]].itertuples(index=False):
            por_sala[s].append((ini, fim + SETUP_MIN))
    out = []
    for s in I.salas_do_dia[di]:
        ab, _, fe = I.janela[(s, di)]
        t = ab
        for a, b in sorted(por_sala.get(s, [])):
            if a - t >= minimo and a > t:
                out.append((s, t, a))
            t = max(t, b)
        if fe - t >= minimo and fe > t:
            out.append((s, t, fe))
    return out


def cobertura_urgencia(I, ag):
    """Para cada instante tau entre a abertura (T0) e o ultimo inicio possivel de uma
    janela (Tcov), a cada COB_PASSO_MIN minutos, mede quanto uma urgencia que chegasse
    em tau esperaria ate existir um intervalo livre de L minutos (TMC + setup) em
    alguma sala. O dia 'cobre' se a espera fica <= W em todos os instantes."""
    por_dia, todas = {}, []
    for di, p in I.plano.items():
        if p["K"] == 0:
            continue
        jan = janelas_livres(I, ag, di, minimo=p["L"])
        taus = list(range(p["T0"], p["Tcov"], COB_PASSO_MIN)) + [p["Tcov"]]
        esperas = []
        for tau in taus:
            w = [max(tau, g0) - tau for _, g0, g1 in jan if max(tau, g0) + p["L"] <= g1]
            esperas.append(min(w) if w else math.inf)
        ok = [e <= p["W"] for e in esperas]
        finitas = [e for e in esperas if e != math.inf]
        por_dia[I.dias[di]] = {
            "espera_max": max(esperas), "pct_cobertos": 100 * float(np.mean(ok)),
            "espera_media": float(np.mean(finitas)) if finitas else math.inf,
            "W": p["W"], "cobre": all(ok), "n": len(taus),
        }
        todas += esperas
    if not por_dia:
        return {"por_dia": {}, "resumo": {}}
    finitas = [e for e in todas if e != math.inf]
    tot = sum(x["n"] for x in por_dia.values())
    cob = sum(x["n"] * x["pct_cobertos"] / 100 for x in por_dia.values())
    resumo = {
        "dias_cobertos": sum(x["cobre"] for x in por_dia.values()), "dias": len(por_dia),
        "espera_max_min": (max(todas) if max(todas) != math.inf else None),
        "espera_media_min": round(float(np.mean(finitas)), 1) if finitas else None,
        "pct_instantes_cobertos": round(100 * cob / tot, 1),
        "W_garantido_min": max(x["W"] for x in por_dia.values()),
    }
    return {"por_dia": por_dia, "resumo": resumo}


def parametros_urgencia(I):
    """Demanda de urgencia a partir do historico.

    Salas (o bloco so funciona em dia util):
      lam = urgencias por dia util, tmc_min = duracao media (TMC) das urgencias de dia util,
      carga_sala_min = lam x (TMC + setup) = minutos de sala por dia.
    Leitos (ocupados todos os dias, inclusive no fim de semana):
      lam_cal = todas as urgencias / dias corridos do historico,
      tmp_enf_cal / tmp_uti_cal = permanencia media (TMP) de todas as urgencias, estimada pelo
      LOS medio do mesmo procedimento na fila (0 dia de UTI para quem nao usa UTI).
    espera_pct = percentil URG_PERCENTIL_ESPERA do tempo_ate_incisao (meta de espera W).
    Sem historico, usa valores padrao (TMC 120 min, espera 180 min)."""
    padrao = {"lam": 0.0, "tmc_min": 120.0, "carga_sala_min": 0.0, "lam_cal": 0.0,
              "tmp_enf_cal": 0.0, "tmp_uti_cal": 0.0, "p_uti": 0.0, "dias_uteis_hist": 0,
              "dias_corridos_hist": 0, "espera_p50_min": None,
              f"espera_p{URG_PERCENTIL_ESPERA}_min": None, "espera_pct": 180}
    u = I.urg.dropna(subset=["data"])
    if u.empty:
        return padrao
    uteis = pd.bdate_range(u["data"].min(), u["data"].max())
    uw = u[u["data"].dt.day_of_week < 5]
    if len(uteis) == 0 or uw.empty:
        return padrao
    cont = u.groupby("data").size().reindex(uteis, fill_value=0)
    dias_corridos = (u["data"].max() - u["data"].min()).days + 1
    F = pd.DataFrame({"proc": I.proc, "los_enf": I.los_enf, "los_uti": I.los_uti, "uti": I.uti})
    enf_proc = F.groupby("proc")["los_enf"].mean()
    uti_proc = F[F["uti"] == 1].groupby("proc")["los_uti"].mean()
    media_enf = float(F["los_enf"].mean()) if len(F) else 0.0
    media_uti = float(F.loc[F["uti"] == 1, "los_uti"].mean()) if (F["uti"] == 1).any() else 0.0
    enf = u["proc"].map(enf_proc).fillna(media_enf)
    uti_dias = np.where(u["uti"] == 1, u["proc"].map(uti_proc).fillna(media_uti), 0.0)
    tmc = float(uw["min"].mean()) if uw["min"].notna().any() else padrao["tmc_min"]
    lam = float(cont.mean())
    r = {
        "lam": lam,
        "tmc_min": tmc,
        "carga_sala_min": lam * (tmc + (SETUP_MIN if RHO_INCLUI_SETUP else 0)),
        "lam_cal": len(u) / dias_corridos,
        "tmp_enf_cal": float(enf.mean()),
        "tmp_uti_cal": float(np.mean(uti_dias)),
        "p_uti": float((u["uti"] == 1).mean()),
        "dias_uteis_hist": int(len(uteis)),
        "dias_corridos_hist": int(dias_corridos),
    }
    esp = uw["espera"].dropna()
    r["espera_p50_min"] = float(esp.median()) if len(esp) else None
    r[f"espera_p{URG_PERCENTIL_ESPERA}_min"] = (
        float(np.percentile(esp, URG_PERCENTIL_ESPERA)) if len(esp) else None
    )
    r["espera_pct"] = (int(math.ceil(np.percentile(esp, URG_PERCENTIL_ESPERA)))
                       if len(esp) else padrao["espera_pct"])
    return r


def _dims_salas_urgencia(I, rho):
    """Formula com o total de salas como variavel, dia a dia: quantas salas de urgencia
    (as mais longas, aceitando tudo) sao precisas para a urgencia ficar abaixo de rho."""
    dims = []
    for di in range(len(I.dias)):
        if not I.salas_do_dia[di]:
            continue
        sal = {s: (I.janela[(s, di)][0], I.janela[(s, di)][2]) for s in I.salas_do_dia[di]}
        p = plano_sala(sal, rho, I.u["carga_sala_min"], 1, 0, I.salas_aceitam_tudo)
        dims.append((len(p["salas_urgencia"]), p["rho_urgencia"], p["reserva_min"]))
    return dims


def fatores_utilizacao(I, ag):
    """Fator de utilizacao (entrega(DANIEL).py):

        rho = demanda media diaria x TMC (h) | TMP (dias) / total de salas (h) | total de leitos

    - salas: demanda em cirurgias por dia util; TMC + setup em horas; capacidade = salas x horas
    - leitos: demanda em cirurgias por dia corrido; TMP em dias (lei de Little: ocupacao media =
      chegadas por dia x dias de permanencia); capacidade = leitos disponiveis para cirurgia
    Calcula:
    - sobre o total do hospital: rho das ELETIVAS da agenda, da URGENCIA esperada e o TOTAL,
      comparado com LIMITE_FATOR (85%), e o minimo de salas/leitos para o total ficar abaixo
    - a formula com o total como VARIAVEL, so para a urgencia: quantas salas e leitos de
      urgencia sao precisos para o fator ficar abaixo de rho (85%), arredondando para cima
    - no modo sala: o fator das eletivas nas salas e leitos que sobram para elas"""
    u = I.u
    limite = LIMITE_FATOR
    rho_lim = I.rho if I.reserva > 0 else RHO_MAX
    modo_sala = I.reserva_bloqueada and I.modelo_reserva == "sala"
    n_dias = max(len(I.dias), 1)
    n = len(ag)
    set_h = SETUP_MIN / 60 if RHO_INCLUI_SETUP else 0.0
    out = {"limite": limite, "rho": rho_lim, "modelo_reserva": I.modelo_reserva}

    # ---- salas
    N = float(np.mean([len(x) for x in I.salas_do_dia])) if I.salas_do_dia else 0.0
    C_tot = sum(fe - ab for ab, _, fe in I.janela.values())
    H = C_tot / n_dias / N / 60 if N else 0.0
    lam_e, tmc_e = n / n_dias, (float(ag["dur"].mean()) / 60 if n else 0.0)
    lam_u, tmc_u = u["lam"], u["tmc_min"] / 60
    cap_h = N * H
    carga_e, carga_u = lam_e * (tmc_e + set_h), lam_u * (tmc_u + set_h)
    dims = _dims_salas_urgencia(I, rho_lim)
    ks = [d[0] for d in dims]
    k_tip = max(set(ks), key=ks.count) if ks else 0
    rho_k = [d[1] for d in dims if d[0] == k_tip and d[1] is not None]
    out["salas"] = {
        "total_salas_medio": round(N, 2), "horas_por_sala_dia": round(H, 2),
        "eletivas_cir_dia": round(lam_e, 2), "eletivas_TMC_h": round(tmc_e, 2),
        "rho_eletivas": round(carga_e / cap_h, 4) if cap_h else None,
        "urgencia_cir_dia": round(lam_u, 2), "urgencia_TMC_h": round(tmc_u, 2),
        "urgencia_carga_h_dia": round(carga_u, 2),
        "rho_urgencia": round(carga_u / cap_h, 4) if cap_h else None,
        "rho_total": round((carga_e + carga_u) / cap_h, 4) if cap_h else None,
        "salas_minimas_para_limite": int(math.floor((carga_e + carga_u) / (limite * H)) + 1) if H else None,
        "urgencia_salas_necessarias": k_tip,
        "urgencia_salas_necessarias_min_max": [min(ks), max(ks)] if ks else None,
        "rho_urgencia_nas_salas_de_urgencia": round(float(np.mean(rho_k)), 4) if rho_k else None,
    }
    if modo_sala and I.plano:
        usadas = [len(p["salas_urgencia"]) for p in I.plano.values()]
        cap_el_h = float(np.mean([p["cap_salas_eletivas"] for p in I.plano.values()])) / 60
        out["salas"].update({
            "salas_urgencia_usadas": max(set(usadas), key=usadas.count),
            "horas_salas_eletivas_dia": round(cap_el_h, 2),
            "rho_eletivas_nas_salas_eletivas": round(carga_e / cap_el_h, 4) if cap_el_h else None,
        })

    # ---- leitos (por dia corrido da tabela de leitos)
    dias_leito = max(len(I.cap_enf_total), 1)
    lam_e_cal = n / dias_leito
    lam_u_cal = u["lam_cal"]                    # todas as urgencias / dias corridos
    pos = {cid: c for c, cid in enumerate(I.ids)}
    idx = [pos[cid] for cid in ag["id"]] if n else []
    for nome, tot, los, tmp_u in (("enfermaria", I.cap_enf_total, I.los_enf, u["tmp_enf_cal"]),
                                  ("uti", I.cap_uti_total, I.los_uti, u["tmp_uti_cal"])):
        L_tot = float(np.mean(list(tot.values()))) if tot else 0.0
        tmp_e = float(np.mean([los[c] for c in idx])) if idx else 0.0   # UTI: inclui quem nao vai (0 dia)
        occ_e, occ_u = lam_e_cal * tmp_e, lam_u_cal * tmp_u
        B = leitos_necessarios(occ_u, rho_lim)
        d = {
            "total_leitos_medio": round(L_tot, 2),
            "eletivas_cir_dia": round(lam_e_cal, 3), "eletivas_TMP_dias": round(tmp_e, 3),
            "eletivas_leitos_ocupados": round(occ_e, 2),
            "rho_eletivas": round(occ_e / L_tot, 4) if L_tot else None,
            "urgencia_cir_dia": round(lam_u_cal, 3), "urgencia_TMP_dias": round(tmp_u, 3),
            "urgencia_leitos_ocupados": round(occ_u, 2),
            "rho_urgencia": round(occ_u / L_tot, 4) if L_tot else None,
            "rho_total": round((occ_e + occ_u) / L_tot, 4) if L_tot else None,
            "leitos_minimos_para_limite": int(math.floor((occ_e + occ_u) / limite) + 1),
            "urgencia_leitos_necessarios": B,
            "rho_urgencia_nos_leitos_de_urgencia": round(occ_u / B, 4) if B else None,
        }
        if modo_sala:
            Bu = I.leitos_urgencia[nome]
            d["leitos_urgencia_usados"] = Bu
            d["rho_eletivas_nos_leitos_eletivos"] = round(occ_e / (L_tot - Bu), 4) if L_tot > Bu else None
        out[nome] = d
    return out


def compromisso_reserva(I, valores=(0.90, 0.85, 0.80, 0.75, 0.70, 0.60, 0.50)):
    """Quanto cada rho compra de reserva num dia tipico (o primeiro dia do calendario):
    janelas: numero de janelas, tamanho e espera maxima garantida;
    sala: numero de salas de urgencia, fator da urgencia nelas e carga eletiva maxima."""
    if not I.plano:
        return []
    di = next(iter(I.plano))
    out = []
    for r in valores:
        p = I.plano_dia(di, r)
        out.append({"rho": r, "reserva_pct": round(100 * p["reserva_min"] / p["C"], 1) if p["C"] else None,
                    "reserva_min_dia": p["reserva_min"], "carga_eletiva_max_min": p["cap_el"],
                    "janelas_por_dia": p["K"], "tamanho_janela_min": p["L"],
                    "espera_minima_viavel_min": p["Wmin"], "espera_max_garantida_min": p["W"],
                    "salas_urgencia": p.get("salas_urgencia"),
                    "rho_urgencia": round(p["rho_urgencia"], 4) if p.get("rho_urgencia") else None})
    return out


def dimensionamento(I):
    """A reserva da conta da urgencia esperada? Fator de utilizacao da urgencia sobre o que foi
    reservado para ela (salas em min/dia; leitos por Little: chegadas x permanencia)."""
    u = I.u
    if not u["lam"] or not I.plano:
        return {}
    res_sala = I.reservado_min / max(len(I.dias), 1)
    dem_sala = u["carga_sala_min"]
    out = {
        "parametros_urgencia": {
            k: (round(x, 3) if isinstance(x, float) else x) for k, x in u.items()
        },
        "salas": {
            "reserva_min_dia": round(res_sala, 1),
            "demanda_urgencia_min_dia": round(dem_sala, 1),
            "uso_da_reserva_pct": round(100 * dem_sala / res_sala, 1) if res_sala > 0 else None,
        },
    }
    modo_sala = I.reserva_bloqueada and I.modelo_reserva == "sala"
    for nome, tmp in (("enfermaria", u["tmp_enf_cal"]), ("uti", u["tmp_uti_cal"])):
        reservados = float(I.leitos_urgencia[nome]) if modo_sala else I.leitos_reservados[nome]
        demanda = u["lam_cal"] * tmp
        out[nome] = {
            "leitos_reservados_medio": round(reservados, 2),
            "demanda_urgencia_leitos": round(demanda, 2),
            "uso_da_reserva_pct": round(100 * demanda / reservados, 1) if reservados > 0 else None,
        }
    return out


def exportar_janelas(I, ag, arq):
    """Janelas livres (>= L) de cada dia: onde uma urgencia pode entrar."""
    linhas = []
    for di, p in I.plano.items():
        for s, a, b in janelas_livres(I, ag, di, minimo=p["L"]):
            linhas.append({
                "data": I.dias[di], "sala": s, "inicio": hhmm(a), "fim": hhmm(b),
                "duracao_min": int(b - a),
            })
    pd.DataFrame(linhas, columns=["data", "sala", "inicio", "fim", "duracao_min"]).to_csv(arq, index=False)


# ============================================================================
# 6) ENTREGAS: metricas, urgencia, mapa
# ============================================================================
def metricas(I, ag):
    cap = sum(fe - ab for ab, lim, fe in I.janela.values())
    util = cap - I.reservado_min
    cir = int(ag["dur"].sum()) if len(ag) else 0
    setup = int(sum(max(len(g) - 1, 0) for _, g in ag.groupby(["sala", "data"]))) * SETUP_MIN if len(ag) else 0
    return {
        "cirurgias": len(ag),
        "fila_restante": I.n - len(ag),
        "modelo_reserva": I.modelo_reserva,
        "horas_capacidade_total": round(cap / 60, 1),
        "horas_reservadas_urgencia": round(I.reservado_min / 60, 1),
        "horas_capacidade_util": round(util / 60, 1),
        "horas_cirurgia": round(cir / 60, 1),
        "horas_setup": round(setup / 60, 1),
        "ocupacao_capacidade_util": round((cir + setup) / util, 3) if util else None,
        "cobertura_urgencia": cobertura_urgencia(I, ag)["resumo"],
        "cirurgias_por_prioridade": {
            int(k): int(x)
            for k, x in ag["prioridade"].value_counts().sort_index().items()
        },
    }


def analise_urgencia(I):
    u = I.urg.dropna(subset=["data"])
    if u.empty:
        return {}
    uteis = pd.bdate_range(u["data"].min(), u["data"].max())
    if len(uteis) == 0:
        return {}
    cont = u.groupby("data").size().reindex(uteis, fill_value=0)
    reservado_dia = I.reservado_min / max(len(I.dias), 1)
    cap_dia = sum(fe - ab for ab, lim, fe in I.janela.values()) / max(len(I.dias), 1)
    res = {
        "dias_uteis_historico": len(uteis),
        "urgencias_por_dia_media": round(float(cont.mean()), 2),
        "minutos_reservados_dia": round(reservado_dia, 1),
    }
    if u["min"].notna().any():
        mins = u.groupby("data")["min"].sum().reindex(uteis, fill_value=0)
        res.update({
            "minutos_urgencia_dia_media": round(float(mins.mean()), 1),
            "minutos_urgencia_dia_p90": round(float(mins.quantile(0.9)), 1),
            "pct_dias_em_que_a_reserva_basta": round(float((mins <= reservado_dia).mean()) * 100, 1),
            "reserva_necessaria_p90_pct": round(float(mins.quantile(0.9)) / cap_dia * 100, 2) if cap_dia else None,
        })
    return res


def mapa_dia(I, ag, dia, arq):
    if dia not in I.dias:
        raise ValueError(
            f"Dia {dia} nao existe no calendario "
            f"(disponiveis: {I.dias[0]} a {I.dias[-1]})."
        )
    g = ag[ag["data"] == dia]
    di = I.dias.index(dia)
    medicos = sorted(g["medico"].unique())
    cmap = plt.get_cmap("tab20")
    cor = {m: cmap(k % 20) for k, m in enumerate(medicos)}
    fig, ax = plt.subplots(figsize=(15, max(3.0, 1.1 * len(I.salas) + 1.5)))

    min_h, max_h = 6, 20
    legenda_reserva = False
    for y, s in enumerate(I.salas):
        if (s, di) not in I.janela:
            continue
        ab, lim, fe = I.janela[(s, di)]
        min_h = min(min_h, ab // 60)
        max_h = max(max_h, math.ceil(fe / 60))
        ax.broken_barh([(ab / 60, (fe - ab) / 60)], (y - 0.42, 0.84), facecolor="#f4f4f4", edgecolor="#bbb")
        if fe > lim:
            ax.broken_barh(
                [(lim / 60, (fe - lim) / 60)], (y - 0.42, 0.84),
                facecolor="#ffd9d9", edgecolor="#d66", hatch="//",
                label="Reserva urgencia" if not legenda_reserva else None,
            )
            legenda_reserva = True
        for a, b in I.bloqueios.get((s, di), []):
            ax.broken_barh(
                [(a / 60, (b - a) / 60)], (y - 0.35, 0.7),
                facecolor="#2B7BBA", edgecolor="#1B4F72", alpha=0.9,
                label=("Sala de urgencia" if I.modelo_reserva == "sala" else "Janela de urgencia") if not legenda_reserva else None,
            )
            ax.text(
                (a + b) / 120, y,
                f"URGENCIA\n{hhmm(a)}-{hhmm(b)}",
                ha="center", va="center", fontsize=6, color="white", fontweight="bold",
            )
            legenda_reserva = True
        for _, r in g[g["sala"] == s].iterrows():
            ax.broken_barh(
                [(r["inicio"] / 60, r["dur"] / 60)], (y - 0.35, 0.7),
                facecolor=cor[r["medico"]], edgecolor="k",
            )
            ax.text(
                (r["inicio"] + r["fim"]) / 120, y,
                f"{r['id']}\n{r['medico']}\n{hhmm(r['inicio'])}-{hhmm(r['fim'])}",
                ha="center", va="center", fontsize=6,
            )
    ax.set_yticks(range(len(I.salas)))
    ax.set_yticklabels(I.salas)
    ax.invert_yaxis()
    ax.set_xticks(range(min_h, max_h + 1))
    ax.set_xlabel("Hora do dia")
    ax.grid(axis="x", alpha=0.3)
    if legenda_reserva:
        ax.legend(loc="upper right")
    ax.set_title(
        f"Mapa do dia {dia:%d/%m/%Y} - {len(g)} cirurgias "
        f"(cores = medico; {'azul' if I.reserva_bloqueada else 'hachurado'} = reserva de urgencia)"
    )
    plt.tight_layout()
    fig.savefig(arq, dpi=150)
    plt.close(fig)


def imprimir_fatores(fat, comp):
    lim, rho = fat["limite"], fat["rho"]
    ok = lambda x: "OK" if x is not None and x < lim else "ACIMA"
    pc = lambda x: f"{x:.1%}" if x is not None else "N/A"
    modo_sala = fat["modelo_reserva"] == "sala"
    print(f"=== FATOR DE UTILIZACAO = demanda media diaria x TMC|TMP / total de salas|leitos "
          f"(limite {lim:.0%}) ===")
    s = fat["salas"]
    print(f"Salas      : {s['total_salas_medio']} salas x {s['horas_por_sala_dia']} h | eletivas "
          f"{s['eletivas_cir_dia']} cir/dia x {s['eletivas_TMC_h']} h -> {pc(s['rho_eletivas'])} | urgencia "
          f"{s['urgencia_cir_dia']} cir/dia x {s['urgencia_TMC_h']} h -> {pc(s['rho_urgencia'])} | total "
          f"{pc(s['rho_total'])} {ok(s['rho_total'])} | minimo p/ limite: {s['salas_minimas_para_limite']} salas")
    for nome in ("enfermaria", "uti"):
        x = fat[nome]
        print(f"{nome.capitalize():11s}: {x['total_leitos_medio']} leitos | eletivas {x['eletivas_cir_dia']} cir/dia x "
              f"{x['eletivas_TMP_dias']} d -> {pc(x['rho_eletivas'])} | urgencia {x['urgencia_cir_dia']} cir/dia x "
              f"{x['urgencia_TMP_dias']} d -> {pc(x['rho_urgencia'])} | total {pc(x['rho_total'])} "
              f"{ok(x['rho_total'])} | minimo p/ limite: {x['leitos_minimos_para_limite']} leitos")
    print(f"=== FORMULA COM O TOTAL COMO VARIAVEL: quanto a URGENCIA precisa para ficar < {rho:.0%} ===")
    mm = s["urgencia_salas_necessarias_min_max"]
    print(f"Salas      : {s['urgencia_carga_h_dia']} h/dia de urgencia -> {s['urgencia_salas_necessarias']} sala(s) "
          f"de urgencia (fator {pc(s['rho_urgencia_nas_salas_de_urgencia'])}; de {mm[0]} a {mm[1]} conforme o dia)"
          + (f" | usadas: {s['salas_urgencia_usadas']} | eletivas nas outras salas ({s['horas_salas_eletivas_dia']} h): "
             f"{pc(s['rho_eletivas_nas_salas_eletivas'])}" if modo_sala else ""))
    for nome in ("enfermaria", "uti"):
        x = fat[nome]
        print(f"{nome.capitalize():11s}: {x['urgencia_leitos_ocupados']} leitos ocupados por urgencia -> "
              f"{x['urgencia_leitos_necessarios']} leitos de urgencia (fator {pc(x['rho_urgencia_nos_leitos_de_urgencia'])})"
              + (f" | usados: {x['leitos_urgencia_usados']} | eletivas nos outros leitos: "
                 f"{pc(x['rho_eletivas_nos_leitos_eletivos'])}" if modo_sala else ""))
    if comp:
        print("=== COMPROMISSO RHO x RESERVA (dia tipico) ===")
        if modo_sala:
            print(f"{'rho':>5s} {'salas urg.':>11s} {'fator urg.':>11s} {'reserva':>14s} {'carga eletiva max':>18s}")
            for r in comp:
                print(f"{r['rho']:5.2f} {len(r['salas_urgencia'] or []):11d} {pc(r['rho_urgencia']):>11s} "
                      f"{r['reserva_min_dia']:7d} min ({r['reserva_pct']:.0f}%) {r['carga_eletiva_max_min']:13d} min")
        else:
            print(f"{'rho':>5s} {'reserva':>8s} {'janelas':>8s} {'tamanho':>8s} {'espera minima':>14s} {'espera garantida':>17s}")
            for r in comp:
                print(f"{r['rho']:5.2f} {r['reserva_pct']:7.1f}% {r['janelas_por_dia']:8d} {r['tamanho_janela_min']:6d}min "
                      f"{r['espera_minima_viavel_min']:11d}min {r['espera_max_garantida_min']:14d}min")


# ============================================================================
# 7) MAIN
# ============================================================================
def main():
    ap = argparse.ArgumentParser(description="Agenda do bloco cirurgico - Etapa 3")
    ap.add_argument("--cenario", choices=list(CENARIOS), default="S3")
    ap.add_argument("--tempo", type=float, default=60, help="segundos de busca (ruin & recreate + SA)")
    ap.add_argument("--grasp", type=int, default=20, help="numero de construcoes GRASP (multi-start)")
    ap.add_argument("--seed", type=int, default=42)
    ap.add_argument(
        "--sem-turno", action="store_true",
        help="ignora hora_inicio/hora_fim do medico (so o dia da semana, como no entrega2)",
    )
    ap.add_argument(
        "--reserva", choices=list(MODELOS_RESERVA), default="sala",
        help="modelo da reserva de urgencia no S3: sala (sala dedicada pela formula, padrao), "
             "janelas (entrega(DANIEL)), escada (entrega(ESCADA)) ou fim (15%% no fim do expediente)",
    )
    ap.add_argument("--salas-urgencia", type=int, default=URG_SALAS_FIXAS,
                    help="so com --reserva sala: forca o numero de salas de urgencia (padrao: pela formula)")
    ap.add_argument("--rho", type=float, default=RHO_MAX,
                    help="fator de utilizacao maximo (padrao 0.85): limite das eletivas e, no modo sala, "
                         "da urgencia nas salas e leitos reservados")
    ap.add_argument(
        "--espera-max", type=int, default=None,
        help="meta de espera (min) da urgencia; padrao: P90 do historico (janelas) ou L (escada)",
    )
    ap.add_argument("--salas", type=int, default=TOTAL_SALAS, help="total de salas S (padrao: planilha)")
    ap.add_argument("--leitos-enf", type=int, default=TOTAL_LEITOS_ENF,
                    help="total de leitos de enfermaria para cirurgia (padrao: planilha, por dia)")
    ap.add_argument("--leitos-uti", type=int, default=TOTAL_LEITOS_UTI,
                    help="total de leitos de UTI para cirurgia (padrao: planilha, por dia)")
    ap.add_argument("--data-dir", default=DATA_DIR_PADRAO)
    ap.add_argument("--out", default=OUT_DIR_PADRAO)
    ap.add_argument("--dia", default=None, help="dia do mapa (AAAA-MM-DD); padrao = dia mais cheio")
    args = ap.parse_args()
    if not 0 < args.rho <= 1:
        ap.error("--rho deve estar entre 0 e 1")

    global URG_ESPERA_MAX_MIN
    if args.espera_max is not None:
        URG_ESPERA_MAX_MIN = args.espera_max

    rng = random.Random(args.seed)
    os.makedirs(args.out, exist_ok=True)

    ativos, com_reserva = CENARIOS[args.cenario]
    reserva = 1.0 - args.rho if com_reserva else 0.0
    t_carga = time.perf_counter()
    I = Instancia(
        args.data_dir, ativos, reserva,
        usar_turno=not args.sem_turno,
        modelo_reserva=args.reserva,
        total_salas=args.salas, total_leitos_enf=args.leitos_enf, total_leitos_uti=args.leitos_uti,
        salas_urgencia=args.salas_urgencia,
    )
    compat = "sim" if (I.sala_portes or I.sala_esp) else "nao"
    print(
        f"Fila={I.n} | salas={len(I.salas)} | dias={len(I.dias)} | cenario={args.cenario} "
        f"(regras={sorted(ativos) or 'so sala'}, reserva={I.modelo_reserva}, rho={I.rho:.0%}) | "
        f"setup={SETUP_MIN} min | turno do medico={'nao' if args.sem_turno else 'sim'} | "
        f"compat_sala={compat} | carga {time.perf_counter() - t_carga:.1f}s"
    )
    if I.reserva_bloqueada and I.plano and I.modelo_reserva == "sala":
        p = next(iter(I.plano.values()))
        sl = ", ".join(f"{s} {hhmm(a)}-{hhmm(b)}" for s, a, b in p["modelo"]) or "nenhuma"
        fu = f"{p['rho_urgencia']:.1%}" if p["rho_urgencia"] else "N/A"
        origem = "forcado em --salas-urgencia" if I.salas_urgencia_fixas is not None else "pela formula"
        print(
            f"Reserva 'sala' (ex. dia 1): {len(p['salas_urgencia'])} sala(s) de urgencia ({origem}): {sl} | "
            f"urgencia {I.u['carga_sala_min']:.0f} min/dia / {p['reserva_min']} min = {fu} (< {I.rho:.0%}) | "
            f"eletivas <= {p['cap_el']} de {p['cap_salas_eletivas']} min nas outras salas | "
            f"leitos de urgencia: {I.leitos_urgencia['enfermaria']} enf, {I.leitos_urgencia['uti']} UTI; "
            f"eletivas <= {I.rho:.0%} dos outros leitos"
        )
        if p["rho_urgencia"] is not None and p["rho_urgencia"] >= I.rho:
            print(f"AVISO: com {len(p['salas_urgencia'])} sala(s) a urgencia fica em {fu}, acima de {I.rho:.0%}.")
    elif I.reserva_bloqueada and I.plano:
        p = next(iter(I.plano.values()))
        jan = ", ".join(f"{s} {hhmm(a)}-{hhmm(b)}" for s, a, b in p["modelo"])
        print(
            f"Reserva '{I.modelo_reserva}' (ex. dia 1): {p['reserva_min']} de {p['C']} min/dia "
            f"({100 * p['reserva_min'] / p['C']:.1f}%) | {p['K']} janelas de {p['L']} min: {jan} | "
            f"espera max garantida {p['W']} min | leitos eletivos <= {I.rho:.0%}"
        )
        if p["W"] > (URG_ESPERA_MAX_MIN or p["W"]):
            print(f"AVISO: com {p['K']} janelas a menor espera garantida e {p['Wmin']} min "
                  f"(> --espera-max {URG_ESPERA_MAX_MIN}); aumente a reserva (diminua --rho).")

    etapas = {}

    def registrar(nome, A, t, extra=None):
        ag = A.para_df()
        v = verificar(I, ag)
        etapas[nome] = {
            "cirurgias": len(ag),
            "violacoes": sum(v.values()),
            "tempo_s": round(t, 2),
            **(extra or {}),
        }
        print(f"   {nome:24s} {len(ag):5d} cirurgias | violacoes={sum(v.values())} | {t:.1f}s")
        return ag

    print(">>> Construtivos (referencia)")
    t = time.perf_counter()
    A_fifo = construtivo(I, ordem_fifo(I))
    registrar("construtivo_FIFO", A_fifo, time.perf_counter() - t)
    t = time.perf_counter()
    A_spt = construtivo(I, ordem_spt(I))
    registrar("construtivo_SPT", A_spt, time.perf_counter() - t)

    print(f">>> GRASP multi-start ({args.grasp} construcoes)")
    t = time.perf_counter()
    candidatos = [A_fifo, A_spt] + [grasp(I, rng) for _ in range(args.grasp)]
    A0 = max(candidatos, key=lambda a: (len(a.onde), -a.custo_espera()))
    registrar("melhor_inicial", A0, time.perf_counter() - t)

    print(f">>> Ruin & recreate + Simulated Annealing ({args.tempo:.0f}s)")
    t = time.perf_counter()
    A_fim, info = busca(I, A0, args.tempo, rng)
    ag = registrar("final", A_fim, time.perf_counter() - t, info)

    v = verificar(I, ag)
    print("=== PROVA (verificador independente) ===")
    print("   agenda final:", "VALIDA (0 violacoes)" if not v else f"INVALIDA {v}")
    assert not v, f"Agenda invalida: {v}"

    m = metricas(I, ag)
    urg = analise_urgencia(I)
    dim = dimensionamento(I)
    fat = fatores_utilizacao(I, ag)
    comp = compromisso_reserva(I)
    exportar_janelas(I, ag, os.path.join(args.out, "janelas_urgencia.csv"))
    if args.dia:
        dia = pd.to_datetime(args.dia).date()
        mapa_dia(I, ag, dia, os.path.join(args.out, "mapa_dia.png"))
    elif len(ag) > 0:
        dia = ag.groupby("data").size().idxmax()
        mapa_dia(I, ag, dia, os.path.join(args.out, "mapa_dia.png"))
    elif I.dias:
        mapa_dia(I, ag, I.dias[0], os.path.join(args.out, "mapa_dia.png"))

    sai = ag.copy()
    sai["inicio_hhmm"], sai["fim_hhmm"] = sai["inicio"].map(hhmm), sai["fim"].map(hhmm)
    sai.to_csv(os.path.join(args.out, "agenda_etapa3.csv"), index=False)

    agendadas = set(ag["id"])
    df_fila = pd.DataFrame({
        "id": I.ids, "medico": I.med, "proc": I.proc, "dur": I.dur, "prioridade": I.prio,
    })
    df_fila[~df_fila["id"].isin(agendadas)].to_csv(
        os.path.join(args.out, "fila_restante.csv"), index=False
    )

    with open(os.path.join(args.out, "resumo_etapa3.json"), "w", encoding="utf-8") as f:
        json.dump(
            {
                "cenario": args.cenario,
                "reserva": reserva,
                "modelo_reserva": I.modelo_reserva,
                "rho": I.rho,
                "total_salas": args.salas, "total_leitos_enf": args.leitos_enf,
                "total_leitos_uti": args.leitos_uti,
                "setup_min": SETUP_MIN,
                "turno_medico": not args.sem_turno,
                "seed": args.seed,
                "etapas": etapas,
                "metricas": m,
                "analise_urgencia": urg,
                "reserva_vs_demanda_urgencia": dim,
                "fatores_utilizacao": fat,
                "compromisso_reserva": comp,
            },
            f, indent=2, ensure_ascii=False, default=str,
        )

    print("=== RESUMO ===")
    print(f"{'etapa':24s} {'cirurgias':>9s} {'violacoes':>9s} {'tempo(s)':>9s}")
    for nome, e in etapas.items():
        print(f"{nome:24s} {e['cirurgias']:9d} {e['violacoes']:9d} {e['tempo_s']:9.1f}")
    ganho = etapas["final"]["cirurgias"] - max(
        etapas["construtivo_FIFO"]["cirurgias"],
        etapas["construtivo_SPT"]["cirurgias"],
    )
    print(f"Ganho da busca sobre o melhor construtivo: {ganho:+d}")
    ocup = f"{m['ocupacao_capacidade_util']:.1%}" if m["ocupacao_capacidade_util"] is not None else "N/A"
    print(f"Ocupacao da capacidade util: {ocup} | cirurgias por prioridade: {m['cirurgias_por_prioridade']}")
    if "pct_dias_em_que_a_reserva_basta" in urg:
        print(f"Reserva de urgencia basta em {urg['pct_dias_em_que_a_reserva_basta']}% dos dias do historico")
    cob = m.get("cobertura_urgencia") or {}
    if cob:
        print(
            f"Cobertura de urgencia: {cob['dias_cobertos']}/{cob['dias']} dias | instantes cobertos "
            f"{cob['pct_instantes_cobertos']}% | espera max {cob['espera_max_min']} min "
            f"(meta <= {cob['W_garantido_min']}) | espera media {cob['espera_media_min']} min"
        )
    for k in ("salas", "enfermaria", "uti"):
        if k in dim:
            x = dim[k]
            res = x.get("reserva_min_dia", x.get("leitos_reservados_medio"))
            dem = x.get("demanda_urgencia_min_dia", x.get("demanda_urgencia_leitos"))
            uso = f"{x['uso_da_reserva_pct']}%" if x["uso_da_reserva_pct"] is not None else "N/A"
            print(f"   reserva {k:10s}: {res} x demanda esperada {dem} -> usa {uso} da reserva")
    imprimir_fatores(fat, comp)
    print(
        f"Arquivos em {args.out}/ (agenda_etapa3.csv, fila_restante.csv, janelas_urgencia.csv, "
        f"resumo_etapa3.json, mapa_dia.png)"
    )


if __name__ == "__main__":
    main()