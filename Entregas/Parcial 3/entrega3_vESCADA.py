"""
Agenda Inteligente do Bloco Cirurgico - Etapa 3
================================================

Regras:
- sala: porte/especialidade compativeis, setup FIXO de SETUP_MIN entre
    cirurgias consecutivas, sem sobreposicao
- reserva de urgencia (cenario S3):
    "escada" (padrao): blocos reservados + limite de carga diaria + leitos a rho
    "fim" (antigo):    janela util = abertura + (1-RESERVA)*expediente
- medico: dia da semana disponivel, dentro do turno, sem sobreposicao
- CME: soma das caixas por (dia, caixa) <= estoque
- leitos: enfermaria/UTI ocupadas por LOS em dias corridos <= capacidade
    (dias alem da base de leitos sao considerados livres, como no entrega2)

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

RESERVA = 0.15    # 1 - rho: fracao reservada para urgencia (rho = 0.85)
SETUP_MIN = 30    # setup fixo entre cirurgias consecutivas na mesma sala
RHO_INCLUI_SETUP = True   # carga diaria da sala = duracao + setup (False: so duracao)

# --- reserva de urgencia em escada (do entrega3v2.py)
URG_SLOT_MIN = None        # None -> L = (1 sala do dia) / (numero de salas do dia)
URG_ESPERA_MAX_MIN = None  # None -> espera maxima garantida = L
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

CENARIOS = {
    "S1": (frozenset(), 0.0),                                # so sala
    "S2": (frozenset({"medico", "cme", "leitos"}), 0.0),     # operacional
    "S3": (frozenset({"medico", "cme", "leitos"}), RESERVA), # completo
}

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


class Instancia:
    """Dados ja convertidos para inteiros/listas (rapido para a busca)."""

    def __init__(self, data_dir, ativos, reserva, usar_turno=True, modelo_reserva="escada"):
        L = Leitor(data_dir)
        self.ativos, self.reserva, self.usar_turno = ativos, reserva, usar_turno
        self.rho = 1.0 - reserva
        # reserva em escada so faz sentido quando ha reserva (cenario S3)
        self.escada = modelo_reserva == "escada" and reserva > 0
        self.modelo_reserva = ("escada" if self.escada else "fim") if reserva > 0 else "nenhuma"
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
        self.dias = sorted({d for _, d in janelas})
        self.salas = sorted({s for s, _ in janelas})
        idx = {d: k for k, d in enumerate(self.dias)}
        self.ord_dia = [d.toordinal() for d in self.dias]
        self.semana = [d.isoweekday() for d in self.dias]
        self.janela = {}
        for (s, d), (ab, fe) in janelas.items():
            # reserva "fim": corta o fim do expediente; "escada": a sala toda e
            # utilizavel, a reserva vem dos blocos e do limite de carga diaria
            lim = fe if (self.escada or reserva <= 0) else ab + math.floor((1 - reserva) * (fe - ab))
            self.janela[(s, idx[d])] = (ab, lim, fe)
        self.salas_do_dia = [
            [s for s in self.salas if (s, di) in self.janela]
            for di in range(len(self.dias))
        ]

        # ---- plano de urgencia em escada (calculado sempre, aplicado so no modo escada)
        self.plano = {}
        self.cap_el = {}                    # di -> limite de carga eletiva (min)
        self.bloqueios = defaultdict(list)  # (sala, di) -> [(ini, fim)] reservados
        for di in range(len(self.dias)):
            sal = {s: self.janela[(s, di)] for s in self.salas_do_dia[di]}
            n_s = len(sal)
            if n_s == 0:
                continue
            C = sum(fe - ab for ab, _, fe in sal.values())
            res_1_sala = int(round(C / n_s))
            L = int(URG_SLOT_MIN) if URG_SLOT_MIN else int(round(res_1_sala / n_s))
            L = max(1, min(L, min(fe - ab for ab, _, fe in sal.values())))
            T0 = min(ab for ab, _, _ in sal.values())
            # salas que fecham mais cedo ficam nos degraus da manha
            ordem = sorted(sal, key=lambda s: (sal[s][2], sal[s][0], s))
            modelo = []
            for k, s in enumerate(ordem):
                ab, _, fe = sal[s]
                a = max(ab, min(T0 + k * L, fe - L))
                modelo.append((s, int(a), int(a + L)))
            W = int(URG_ESPERA_MAX_MIN) if URG_ESPERA_MAX_MIN is not None else L
            self.plano[di] = {
                "C": C, "n_salas": n_s, "reserva_1_sala": res_1_sala,
                "cap_el": min(int(math.floor(self.rho * C + 1e-9)), C - res_1_sala),
                "K": n_s, "L": L, "T0": T0, "Tcov": T0 + (n_s - 1) * L,
                "W": W,
                "modelo": modelo,
            }
            if self.escada:
                self.cap_el[di] = self.plano[di]["cap_el"]
                for s, a, b in modelo:
                    self.bloqueios[(s, di)].append((a, b))
        # bloco "estendido": a eletiva anterior precisa terminar SETUP_MIN antes dele
        self.bloqueios_ext = {k: [(a - SETUP_MIN, b) for a, b in v] for k, v in self.bloqueios.items()}
        if self.escada:
            self.reservado_min = sum(b - a for v in self.bloqueios.values() for a, b in v)
        else:
            self.reservado_min = sum(fe - lim for ab, lim, fe in self.janela.values())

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
        # cap_*_total = leitos disponiveis para cirurgia (dados);
        # cap_* = limite usado pelas regras (no modo escada, rho * total)
        self.cap_enf_total = {d.toordinal(): int(v) for d, v in zip(dl, enf_vals) if not pd.isna(d)}
        self.cap_uti_total = {d.toordinal(): int(v) for d, v in zip(dl, uti_vals) if not pd.isna(d)}
        if self.escada:
            self.cap_enf = {o: int(math.floor(self.rho * v + 1e-9)) for o, v in self.cap_enf_total.items()}
            self.cap_uti = {o: int(math.floor(self.rho * v + 1e-9)) for o, v in self.cap_uti_total.items()}
        else:
            self.cap_enf, self.cap_uti = dict(self.cap_enf_total), dict(self.cap_uti_total)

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

    if I.escada:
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
        sufixo = "acima_rho" if I.escada else "acima_capacidade"
        for occ, cap, nome in ((oe, I.cap_enf, "enfermaria"), (ou, I.cap_uti, "uti")):
            for o, n in occ.items():
                if o in cap and n > cap[o]:
                    v[f"{nome}_{sufixo}"] += 1

    if I.escada:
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
    """Para cada instante tau entre a abertura e o ultimo degrau da escada (passo
    COB_PASSO_MIN), mede a espera ate existir uma janela livre de L minutos.
    O dia 'cobre' se a espera fica <= W em todos os instantes."""
    por_dia, todas = {}, []
    for di, p in I.plano.items():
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
    """Chegadas/dia util, duracao media e permanencia esperada (enf/UTI) das urgencias."""
    u = I.urg.dropna(subset=["data"])
    if u.empty:
        return {}
    uteis = pd.bdate_range(u["data"].min(), u["data"].max())
    uw = u[u["data"].dt.weekday < 5]
    if len(uteis) == 0 or uw.empty:
        return {}
    cont = u.groupby("data").size().reindex(uteis, fill_value=0)
    F = pd.DataFrame({"proc": I.proc, "los_enf": I.los_enf, "los_uti": I.los_uti, "uti": I.uti})
    enf_proc = F.groupby("proc")["los_enf"].mean()
    uti_proc = F[F["uti"] == 1].groupby("proc")["los_uti"].mean()
    media_enf = float(F["los_enf"].mean()) if len(F) else 0.0
    media_uti = float(F.loc[F["uti"] == 1, "los_uti"].mean()) if (F["uti"] == 1).any() else 0.0
    enf = uw["proc"].map(enf_proc).fillna(media_enf)
    uti_los = uw["proc"].map(uti_proc).fillna(media_uti)
    uti_dias = np.where(uw["uti"] == 1, uti_los, 0.0)
    r = {
        "lam": float(cont.mean()),
        "tmc_min": float(uw["min"].mean()) if uw["min"].notna().any() else None,
        "tmp_enf": float(enf.mean()),
        "tmp_uti": float(np.mean(uti_dias)) if len(uti_dias) else 0.0,
        "p_uti": float((uw["uti"] == 1).mean()),
    }
    esp = uw["espera"].dropna()
    r["espera_p50_min"] = float(esp.median()) if len(esp) else None
    r[f"espera_p{URG_PERCENTIL_ESPERA}_min"] = (
        float(np.percentile(esp, URG_PERCENTIL_ESPERA)) if len(esp) else None
    )
    return r


def dimensionamento(I):
    """A reserva da conta da urgencia esperada? (salas em min/dia, leitos por Little: chegadas x permanencia)"""
    u = parametros_urgencia(I)
    if not u or not I.plano:
        return {}
    res_sala = I.reservado_min / max(len(I.dias), 1)
    dem_sala = u["lam"] * (u["tmc_min"] + SETUP_MIN) if u["tmc_min"] is not None else None
    lam_cal = u["lam"] * 5 / 7    # chegadas por dia corrido
    out = {
        "parametros_urgencia": {
            k: (round(x, 3) if isinstance(x, float) else x) for k, x in u.items()
        },
        "salas": {
            "reserva_min_dia": round(res_sala, 1),
            "demanda_urgencia_min_dia": round(dem_sala, 1) if dem_sala is not None else None,
            "uso_da_reserva_pct": (
                round(100 * dem_sala / res_sala, 1)
                if (dem_sala is not None and res_sala > 0) else None
            ),
        },
    }
    for nome, tot, cap, tmp in (
        ("enfermaria", I.cap_enf_total, I.cap_enf, u["tmp_enf"]),
        ("uti", I.cap_uti_total, I.cap_uti, u["tmp_uti"]),
    ):
        reservados = float(np.mean([tot[o] - cap[o] for o in tot])) if tot else 0.0
        demanda = lam_cal * tmp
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
                label="Reserva urgencia (escada)" if not legenda_reserva else None,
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
        f"(cores = medico; {'azul' if I.escada else 'hachurado'} = reserva de urgencia)"
    )
    plt.tight_layout()
    fig.savefig(arq, dpi=150)
    plt.close(fig)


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
        "--reserva", choices=["escada", "fim"], default="escada",
        help="modelo da reserva de urgencia no S3: escada (entrega3v2) ou fim (15%% no fim do expediente)",
    )
    ap.add_argument(
        "--espera-max", type=int, default=None,
        help="espera maxima garantida (min) para a urgencia; padrao = tamanho do bloco L",
    )
    ap.add_argument("--data-dir", default=DATA_DIR_PADRAO)
    ap.add_argument("--out", default=OUT_DIR_PADRAO)
    ap.add_argument("--dia", default=None, help="dia do mapa (AAAA-MM-DD); padrao = dia mais cheio")
    args = ap.parse_args()

    global URG_ESPERA_MAX_MIN
    if args.espera_max is not None:
        URG_ESPERA_MAX_MIN = args.espera_max

    rng = random.Random(args.seed)
    os.makedirs(args.out, exist_ok=True)

    ativos, reserva = CENARIOS[args.cenario]
    t_carga = time.perf_counter()
    I = Instancia(
        args.data_dir, ativos, reserva,
        usar_turno=not args.sem_turno,
        modelo_reserva=args.reserva,
    )
    compat = "sim" if (I.sala_portes or I.sala_esp) else "nao"
    print(
        f"Fila={I.n} | salas={len(I.salas)} | dias={len(I.dias)} | cenario={args.cenario} "
        f"(regras={sorted(ativos) or 'so sala'}, reserva={I.modelo_reserva}, rho={I.rho:.0%}) | "
        f"setup={SETUP_MIN} min | turno do medico={'nao' if args.sem_turno else 'sim'} | "
        f"compat_sala={compat} | carga {time.perf_counter() - t_carga:.1f}s"
    )
    if I.escada and I.plano:
        p = next(iter(I.plano.values()))
        print(
            f"Reserva em escada (ex. dia 1): 1 sala/dia ({p['reserva_1_sala']} min) em {p['K']} blocos "
            f"de {p['L']} min desde {hhmm(p['T0'])} | carga eletiva <= {p['cap_el']} de {p['C']} min/dia | "
            f"leitos eletivos <= {I.rho:.0%} da capacidade"
        )
        if p["W"] < p["L"]:
            print(
                f"AVISO: --espera-max ({p['W']} min) < bloco L ({p['L']} min); "
                f"a escada so garante espera <= {p['L']} min."
            )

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
                "setup_min": SETUP_MIN,
                "turno_medico": not args.sem_turno,
                "seed": args.seed,
                "etapas": etapas,
                "metricas": m,
                "analise_urgencia": urg,
                "reserva_vs_demanda_urgencia": dim,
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
    print(
        f"Arquivos em {args.out}/ (agenda_etapa3.csv, fila_restante.csv, janelas_urgencia.csv, "
        f"resumo_etapa3.json, mapa_dia.png)"
    )


if __name__ == "__main__":
    main()