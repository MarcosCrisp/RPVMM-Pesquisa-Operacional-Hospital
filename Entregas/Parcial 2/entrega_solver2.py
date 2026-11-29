"""
Agenda Inteligente do Bloco Cirurgico - Etapa 2
Versao SOLVER (OR-Tools CP-SAT, gratuito) para comparar com o construtivo.

Coloque este arquivo NA MESMA PASTA do agenda_etapa2.py. Ele REUSA de la:
  carregar()  -> mesmos dados / mesmas colunas / mesmo DATA_DIR
  verificar() -> o MESMO verificador independente (prova de validade)
  metricas(), analise_urgencia(), mapa_dia(), cota_superior() -> mesmas entregas

Instalar:  pip install ortools
Uso:       python agenda_etapa2_solver.py [--tempo 120] [--workers 8] [--dia 2026-09-21]
           [--sem-hint]  (nao da a solucao do construtivo como ponto de partida)
           [--cedo]      (desempate: entre agendas com o mesmo total, prefere dias mais cedo)

Modelo (mesmas regras do construtivo):
  x[c,s,d]  = cirurgia c na sala s no dia d          (no maximo uma por cirurgia)
  start[c,d] = minuto de inicio (compartilhado pelas salas candidatas do dia d)
  Sala:    NoOverlap com intervalos de tamanho dur+SETUP_MIN; janela [abertura, limite],
           limite = abertura + floor((1-reserva)*(fechamento-abertura))
  Medico:  disponivel no dia da semana + NoOverlap (dur+GAP_MEDICO) entre todas as salas do dia
  CME:     sum_c q[c,k]*y[c,d] <= estoque[k]   para cada (dia, caixa)
  Leitos:  ocupacao de enfermaria/UTI em dias corridos <= capacidade (politica truncar/proibir)
  Objetivo: maximizar numero de cirurgias alocadas (mesmo criterio da "ordem oficial").
"""
import os, re, math, json, argparse
from collections import defaultdict
from datetime import timedelta
import pandas as pd
from ortools.sat.python import cp_model

import entrega2 as A


# ----------------------------------------------------------------------------
# MODELO CP-SAT
# ----------------------------------------------------------------------------
def resolver(I, ativos, reserva, tempo, workers, hint=None, cedo=False,
             politica=A.POLITICA_FIM_BASE, log=False):
    """Resolve um cenario. Retorna (agenda DataFrame, info dict)."""
    m = cp_model.CpModel()
    F = I.fila.to_dict("records")

    # janelas uteis (sala, dia) -> (abertura, limite)
    jan = {(s, d): (ab, ab + math.floor((1 - reserva) * (fe - ab)))
           for (s, d), (ab, fe) in I.salas.items()}
    salas_dia = defaultdict(list)
    for (s, d) in jan:
        salas_dia[d].append(s)

    y, start, x, lo_st = {}, {}, {}, {}                    # y[i,d], start[i,d], x[i,s,d]
    por_medico_dia = defaultdict(list)          # (medico,dia) -> [(i,d)]
    por_dia = defaultdict(list)                 # dia -> [i]
    iv_sala = defaultdict(list)                 # (sala,dia) -> intervalos opcionais

    for i, c in enumerate(F):
        caixas = I.proc_cx.get(c["proc"], {})
        for d in I.dias:
            # ---- filtros por (cirurgia, dia): regras que nao dependem da sala
            if "medico" in ativos and (c["medico"], d.isoweekday()) not in I.disp:
                continue
            if "cme" in ativos and any(q > I.estoque.get(k, 0) for k, q in caixas.items()):
                continue
            if "leitos" in ativos and politica == "proibir":
                if any((d + timedelta(days=t)) not in I.cap_enf for t in range(c["los_enf"])):
                    continue
                if c["uti"] == 1 and any((d + timedelta(days=t)) not in I.cap_uti
                                         for t in range(c["los_uti"])):
                    continue
            opts = [s for s in salas_dia[d] if jan[(s, d)][1] - jan[(s, d)][0] >= c["dur"]]
            if not opts:
                continue

            lo = min(jan[(s, d)][0] for s in opts)
            hi = max(jan[(s, d)][1] for s in opts) - c["dur"]
            yi = m.NewBoolVar(f"y_{i}_{d}")
            st = m.NewIntVar(lo, hi, f"st_{i}_{d}")
            y[i, d], start[i, d], lo_st[i, d] = yi, st, lo
            xs = []
            for s in opts:
                ab, lim = jan[(s, d)]
                xv = m.NewBoolVar(f"x_{i}_{s}_{d}")
                m.Add(st >= ab).OnlyEnforceIf(xv)
                m.Add(st + c["dur"] <= lim).OnlyEnforceIf(xv)
                iv_sala[(s, d)].append(
                    m.NewOptionalFixedSizeIntervalVar(st, c["dur"] + A.SETUP_MIN, xv, f"is_{i}_{s}_{d}"))
                x[i, s, d] = xv
                xs.append(xv)
            m.Add(sum(xs) == yi)
            por_medico_dia[(c["medico"], d)].append(i)
            por_dia[d].append(i)

    # ---- cada cirurgia no maximo uma vez
    for i in range(len(F)):
        ds = [y[i, d] for d in I.dias if (i, d) in y]
        if ds:
            m.Add(sum(ds) <= 1)

    # ---- salas: sem sobreposicao, com setup entre cirurgias consecutivas
    for ivs in iv_sala.values():
        m.AddNoOverlap(ivs)

    # ---- regra 1/3: medico nao opera duas ao mesmo tempo (nem em salas diferentes)
    if "medico" in ativos:
        for (med, d), idx in por_medico_dia.items():
            if len(idx) > 1:
                m.AddNoOverlap([
                    m.NewOptionalFixedSizeIntervalVar(start[i, d], F[i]["dur"] + A.GAP_MEDICO,
                                                      y[i, d], f"im_{med}_{i}_{d}")
                    for i in idx])

    # ---- regra 4: caixas CME por dia
    if "cme" in ativos:
        for d, idx in por_dia.items():
            uso = defaultdict(list)
            for i in idx:
                for k, q in I.proc_cx.get(F[i]["proc"], {}).items():
                    uso[k].append((q, y[i, d]))
            for k, termos in uso.items():
                if sum(q for q, _ in termos) > I.estoque.get(k, 0):
                    m.Add(sum(q * v for q, v in termos) <= I.estoque.get(k, 0))

    # ---- regra 5: leitos de enfermaria e UTI (dias corridos)
    if "leitos" in ativos:
        occ_e, occ_u = defaultdict(list), defaultdict(list)
        for (i, d), v in y.items():
            c = F[i]
            for t in range(c["los_enf"]):
                dia = d + timedelta(days=t)
                if dia in I.cap_enf:                    # truncar: alem da base = livre
                    occ_e[dia].append(v)
            if c["uti"] == 1:
                for t in range(c["los_uti"]):
                    dia = d + timedelta(days=t)
                    if dia in I.cap_uti:
                        occ_u[dia].append(v)
        for occ, cap in ((occ_e, I.cap_enf), (occ_u, I.cap_uti)):
            for dia, vs in occ.items():
                if len(vs) > cap[dia]:
                    m.Add(sum(vs) <= cap[dia])

    # ---- objetivo
    if cedo:   # lexicografico: 1o total de cirurgias, 2o dias mais cedo
        idx_dia = {d: k for k, d in enumerate(I.dias)}
        W = len(F) * len(I.dias) + 1
        m.Maximize(sum((W - idx_dia[d]) * v for (i, d), v in y.items()))
    else:
        m.Maximize(sum(y.values()))

    # ---- ponto de partida (solucao do construtivo)
    if hint is not None and len(hint):
        h = {str(r.id): (str(r.sala), r.data, int(r.inicio)) for r in hint.itertuples()}
        for (i, d), v in y.items():
            hh = h.get(F[i]["id"])
            ativo = hh is not None and hh[1] == d
            m.AddHint(v, int(ativo))
            m.AddHint(start[i, d], hh[2] if ativo else lo_st[i, d])
        for (i, s, d), v in x.items():
            hh = h.get(F[i]["id"])
            m.AddHint(v, int(hh is not None and hh[1] == d and hh[0] == s))

    # ---- resolver
    solver = cp_model.CpSolver()
    solver.parameters.max_time_in_seconds = float(tempo)
    solver.parameters.num_workers = int(workers)
    linhas = []                                   # log do CP-SAT (alimenta o relatorio de metodos)

    def _cb(linha):
        linhas.extend(x.rstrip() for x in str(linha).splitlines())   # o CP-SAT manda blocos multi-linha
        if log:
            print(linha)
    solver.parameters.log_search_progress = True
    solver.parameters.log_to_stdout = False
    solver.log_callback = _cb
    status = solver.Solve(m)
    nome = solver.StatusName(status)

    cols = ["id", "sala", "data", "inicio", "fim", "medico", "proc", "dur"]
    info = {"status": nome, "tempo_s": round(solver.WallTime(), 1), "n_vars_y": len(y), "n_vars_x": len(x),
            "conflitos": solver.NumConflicts(), "ramificacoes": solver.NumBranches(), "log": linhas}
    if status not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
        info.update(cirurgias=0, limite_superior=None)
        return pd.DataFrame(columns=cols), info

    out = []
    for (i, s, d), v in x.items():
        if solver.Value(v):
            ini = solver.Value(start[i, d])
            c = F[i]
            out.append({"id": c["id"], "sala": s, "data": d, "inicio": ini, "fim": ini + c["dur"],
                        "medico": c["medico"], "proc": c["proc"], "dur": c["dur"]})
    ag = pd.DataFrame(out, columns=cols)
    info["cirurgias"] = len(ag)
    # limite superior de CIRURGIAS (valido tambem no modo --cedo, que e lexicografico)
    info["limite_superior"] = (int(math.floor(solver.BestObjectiveBound()))
                               if not cedo else None)
    info["gap_pct"] = (round(100 * (info["limite_superior"] - len(ag)) / max(info["limite_superior"], 1), 2)
                       if info["limite_superior"] is not None else None)
    return ag, info


# ----------------------------------------------------------------------------
# MAIN: mesmas entregas do agenda_etapa2.py + tabela de comparacao
# ----------------------------------------------------------------------------
# ----------------------------------------------------------------------------
# RELATORIO DE METODOS (le o log do CP-SAT e traduz para linguagem de PO)
# ----------------------------------------------------------------------------
def classificar(nome):
    """Nome interno do subsolver -> familia/descricao."""
    n = nome.lower()
    regras = [
        (lambda: n == "hint", "Solucao inicial (hint do construtivo)"),
        (lambda: n == "initial_domain", "Limite trivial vindo do dominio/presolve"),
        (lambda: "presolve" in n, "Presolve (reducao/limite derivado do modelo)"),
        (lambda: "lns" in n or n.startswith(("rins", "rens")),
         "LNS - fixa parte da solucao e re-otimiza o resto (melhoria)"),
        (lambda: "no_lp" in n, "CDCL/CP puro, SEM relaxacao linear"),
        (lambda: "max_lp" in n, "CDCL + relaxacao LP forte (simplex dual + cortes)"),
        (lambda: "reduced_costs" in n, "CDCL + LP com fixacao por custo reduzido"),
        (lambda: "pseudo_costs" in n, "Busca por pseudo-custos (estilo branch-and-bound)"),
        (lambda: "lb_tree" in n, "Busca em arvore para limite (branch-and-bound)"),
        (lambda: "default_lp" in n, "CDCL + relaxacao LP padrao (simplex dual)"),
        (lambda: "feasibility_pump" in n, "Feasibility pump (LP)"),
        (lambda: "core" in n or "objective" in n or "shaving" in n,
         "Busca por limites do objetivo / nucleos insatisfativeis"),
        (lambda: "quick_restart" in n, "CDCL com reinicios agressivos"),
        (lambda: n.startswith(("fj", "ls", "violation")) or "feasibility_jump" in n or "local" in n,
         "Busca local (feasibility jump)"),
        (lambda: "probing" in n, "Probing"),
        (lambda: "fixed" in n, "Busca com ordem fixa de variaveis"),
    ]
    for cond, desc in regras:
        if cond():
            return desc
    return "outra estrategia interna do CP-SAT"


def _bloco(linhas, prefixo):
    for k, l in enumerate(linhas):
        if l.startswith(prefixo):
            corpo = []
            for m_ in linhas[k + 1:]:
                if not m_.strip() or not m_.startswith(" "):
                    break
                corpo.append(m_.rstrip())
            return [l.rstrip()] + corpo
    return []


def _contagens(bloco):
    out = {}
    for l in bloco[1:]:
        r = re.match(r"^\s+'([^']+)':\s+(\d+)", l)
        if r:
            out[r.group(1)] = int(r.group(2))
    return out


def analisar_log(linhas):
    """Extrai do log: estrategias lancadas, quem achou solucoes, quem melhorou o limite."""
    lancadas = {}
    for l in linhas:
        r = re.match(r"^(.*subsolvers.*?)\s*:\s*\[(.*)\]\s*$", l)
        if r:
            lancadas[r.group(1).strip()] = [x.strip() for x in r.group(2).split(",") if x.strip()]
    workers = next((re.search(r"with (\d+) workers", l).group(1) for l in linhas
                    if re.search(r"with (\d+) workers", l)), "?")
    sol = _contagens(_bloco(linhas, "Solutions"))
    lim = _contagens(_bloco(linhas, "Objective bounds"))
    fam_sol = defaultdict(int)
    for nome, q in sol.items():
        fam_sol[classificar(nome)] += q
    fam_lim = defaultdict(int)
    for nome, q in lim.items():
        fam_lim[classificar(nome)] += q
    extras = {}
    for pref in ("LNS stats", "LS stats", "Lp stats", "LP stats", "LinearProgrammingConstraint",
                 "Improving bounds", "Improving solutions", "Clauses shared", "SAT stats"):
        b = _bloco(linhas, pref)
        if b:
            extras[pref] = b[:16]
    return {"workers": workers, "lancadas": lancadas, "solucoes": sol, "limites": lim,
            "familias_solucao": dict(fam_sol), "familias_limite": dict(fam_lim), "extras": extras}


def texto_relatorio(INFO, ANAL):
    L = ["# Relatorio de metodos do solver (OR-Tools CP-SAT)", "",
         "O CP-SAT NAO e um simplex nem um ponto interior unico: e uma *carteira* de estrategias",
         "rodando em paralelo (workers) que trocam solucoes e limites. Dentro dela:",
         "- **CDCL (SAT)**: busca com aprendizado de clausulas a partir de conflitos;",
         "- **LP interno**: relaxacao linear resolvida com **simplex dual** (base Glop) + cortes;",
         "  (a tabela *Lp stats* abaixo mostra as iteracoes de simplex e os cortes por estrategia);",
         "  o CP-SAT nao usa pontos interiores por padrao;",
         "- **LNS / busca local**: melhoram a melhor solucao conhecida;",
         "- o **limite superior** vem do LP, do presolve e da propagacao.", ""]
    for k in ("S1", "S2", "S3"):
        if k not in ANAL:
            continue
        a, i = ANAL[k], INFO[k]
        L += [f"## Cenario {k}", "",
              f"- Status: **{i['status']}** | tempo: {i['tempo_s']} s | workers: {a['workers']} | "
              f"conflitos: {i.get('conflitos')} | ramificacoes: {i.get('ramificacoes')}",
              f"- Cirurgias: {i.get('cirurgias')} | limite superior: {i.get('limite_superior')} | "
              f"gap: {i.get('gap_pct')}%", ""]
        if a["lancadas"]:
            L += ["**Estrategias lancadas**", ""]
            for rot, nomes in a["lancadas"].items():
                L.append(f"- {rot}: " + ", ".join(f"`{x}` ({classificar(x)})" for x in nomes))
            L.append("")
        if a["solucoes"]:
            L += ["**Quem encontrou as solucoes (melhorias do objetivo)**", "",
                  "| subsolver | n | metodo |", "|---|---|---|"]
            L += [f"| `{n}` | {q} | {classificar(n)} |"
                  for n, q in sorted(a["solucoes"].items(), key=lambda t: -t[1])]
            L.append("")
        if a["limites"]:
            L += ["**Quem melhorou o limite superior**", "",
                  "| subsolver | n | metodo |", "|---|---|---|"]
            L += [f"| `{n}` | {q} | {classificar(n)} |"
                  for n, q in sorted(a["limites"].items(), key=lambda t: -t[1])]
            L.append("")
        for t, b in a["extras"].items():
            L += [f"**{t}**", "", "```"] + b + ["```", ""]
        if not (a["solucoes"] or a["limites"] or a["lancadas"]):
            L += ["_Log sem as secoes esperadas (formato muda entre versoes do ortools); "
                  "veja o log completo em log_<cenario>.txt._", ""]
    return "\n".join(L)


def imprimir_resumo_metodos(INFO, ANAL):
    print("\n=== METODOS UTILIZADOS PELO SOLVER (resumo; detalhes em relatorio_metodos.md) ===")
    for k, a in ANAL.items():
        print(f"[{k}] status={INFO[k]['status']} | workers={a['workers']} | tempo={INFO[k]['tempo_s']}s")
        if a["familias_solucao"]:
            print("   melhorias do objetivo vieram de:")
            for f, q in sorted(a["familias_solucao"].items(), key=lambda t: -t[1]):
                print(f"      {q:4d}  {f}")
        if a["familias_limite"]:
            print("   limite superior melhorado por:")
            for f, q in sorted(a["familias_limite"].items(), key=lambda t: -t[1]):
                print(f"      {q:4d}  {f}")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dia", default=None)
    ap.add_argument("--tempo", type=float, default=120, help="segundos POR cenario")
    ap.add_argument("--workers", type=int, default=8)
    ap.add_argument("--sem-hint", action="store_true")
    ap.add_argument("--cedo", action="store_true")
    ap.add_argument("--log", action="store_true")
    args = ap.parse_args()

    out_dir = os.path.join(A.OUT_DIR, "solver")
    os.makedirs(out_dir, exist_ok=True)
    I = A.carregar()
    TODAS = {"medico", "cme", "leitos"}
    print(f"Fila={len(I.fila)} | salas={len(I.salas_ids)} | dias uteis={len(I.dias)} | "
          f"politica fim da base={A.POLITICA_FIM_BASE} | setup={A.SETUP_MIN} min | "
          f"tempo/cenario={args.tempo:.0f}s | workers={args.workers}")

    # ---------- construtivo (referencia da comparacao e ponto de partida)
    H = {}
    for nome, ordf in A.ORDENS.items():
        o = ordf(I.fila)
        H[nome] = {"S1": A.agendar(I, o, set(), 0.0),
                   "S2": A.agendar(I, o, TODAS, 0.0),
                   "S3": A.agendar(I, o, TODAS, A.RESERVA)}
    of = max(H, key=lambda n: (len(H[n]["S3"]), n == "FIFO"))
    print(f"Construtivo: ordem oficial = {of}")

    # ---------- solver nos 3 cenarios
    cen = {"S1": (set(), 0.0), "S2": (TODAS, 0.0), "S3": (TODAS, A.RESERVA)}
    R, INFO, LOGS = {}, {}, {}
    for k, (at, rs) in cen.items():
        melhor_h = max(H.values(), key=lambda r: len(r[k]))[k]
        print(f"\n>>> Resolvendo {k} (ativos={sorted(at) or 'so sala'}, reserva={rs:.0%}) ...")
        R[k], INFO[k] = resolver(I, at, rs, args.tempo, args.workers,
                                 hint=None if args.sem_hint else melhor_h,
                                 cedo=args.cedo, log=args.log)
        LOGS[k] = INFO[k].pop("log", [])
        print("   ", INFO[k])

    # ---------- prova: MESMO verificador independente
    print("\n=== PROVA: verificador independente (agendas do SOLVER) ===")
    v1 = A.verificar(I, R["S1"], 0.0, ativos=())
    v2 = A.verificar(I, R["S2"], 0.0)
    v3 = A.verificar(I, R["S3"], A.RESERVA)
    print("S1 (so sala)     :", A.total_violacoes(v1), "violacoes", v1 or "")
    print("S2 (operacional) :", A.total_violacoes(v2), "violacoes", v2 or "")
    print("S3 (completo 15%):", A.total_violacoes(v3), "violacoes", v3 or "")
    assert A.total_violacoes(v1) == 0 and A.total_violacoes(v2) == 0 and A.total_violacoes(v3) == 0, \
        "AGENDA DO SOLVER INVALIDA - modelo diferente do verificador"

    # ---------- comparacao heuristica x solver
    print("\n=== COMPARACAO: construtivo x solver (cirurgias alocadas) ===")
    print(f"{'cenario':8s} {'FIFO':>6s} {'SPT':>6s} {'solver':>7s} {'ganho':>6s} {'lim.sup.solver':>15s} "
          f"{'cota sala':>10s} {'status':>9s} {'tempo(s)':>9s}")
    comp = {}
    for k, (at, rs) in cen.items():
        h_fifo, h_spt = len(H["FIFO"][k]), len(H["SPT"][k])
        s = len(R[k])
        ganho = s - max(h_fifo, h_spt)
        ub = INFO[k].get("limite_superior")
        cota = A.cota_superior(I, rs)
        print(f"{k:8s} {h_fifo:6d} {h_spt:6d} {s:7d} {ganho:+6d} {str(ub):>15s} {cota:10d} "
              f"{INFO[k]['status']:>9s} {INFO[k]['tempo_s']:9.1f}")
        comp[k] = {"FIFO": h_fifo, "SPT": h_spt, "solver": s, "ganho_sobre_melhor_heuristica": ganho,
                   "limite_superior_solver": ub, "cota_so_sala": cota, **INFO[k]}

    # ---------- relatorio de metodos (a partir do log do CP-SAT)
    ANAL = {k: analisar_log(LOGS[k]) for k in LOGS}
    for k, lg in LOGS.items():
        open(os.path.join(out_dir, f"log_{k}.txt"), "w", encoding="utf-8").write("\n".join(lg))
    open(os.path.join(out_dir, "relatorio_metodos.md"), "w", encoding="utf-8").write(texto_relatorio(INFO, ANAL))
    imprimir_resumo_metodos(INFO, ANAL)

    # ---------- entregas (mesmas do construtivo, agora com a agenda do solver)
    S1, S2, S3 = R["S1"], R["S2"], R["S3"]
    if os.path.exists(A.ARQ_AGENDA_ETAPA1):                 # mesma logica do original
        S1 = A._norm_agenda(A.carregar_agenda_etapa1())
    ids1, ids2, ids3 = set(S1["id"].astype(str)), set(S2["id"]), set(S3["id"])
    sep = {"S1_cirurgias": len(ids1), "S2_cirurgias": len(ids2), "S3_cirurgias": len(ids3),
           "mudaram_de_lugar_saiu_da_agenda": len(ids1 - ids2),
           "mudaram_de_lugar_entrou_da_fila": len(ids2 - ids1),
           "variacao_liquida_restricoes_operacionais": len(ids2) - len(ids1),
           "deixaram_de_ser_feitas_por_causa_da_reserva": len(ids2) - len(ids3)}
    m3 = A.metricas(I, S3, A.RESERVA)
    urg = A.analise_urgencia(I)
    dia = pd.to_datetime(args.dia).date() if args.dia else S3.groupby("data").size().idxmax()
    A.mapa_dia(I, S3, dia, os.path.join(out_dir, "mapa_dia.png"), A.RESERVA)

    S3o = S3.copy()
    S3o["inicio_hhmm"], S3o["fim_hhmm"] = S3o["inicio"].map(A.hhmm), S3o["fim"].map(A.hhmm)
    S3o.to_csv(os.path.join(out_dir, "agenda_etapa2_solver.csv"), index=False)
    I.fila[~I.fila["id"].isin(ids3)].to_csv(os.path.join(out_dir, "fila_restante.csv"), index=False)
    json.dump({"comparacao": comp, "metodos": {k: {kk: vv for kk, vv in a.items() if kk != "extras"}
                                                 for k, a in ANAL.items()}, "separacao_efeitos": sep, "metricas_cenario_completo": m3,
               "analise_urgencia": urg, "verificador": {"S1": v1, "S2": v2, "S3": v3}},
              open(os.path.join(out_dir, "resumo_solver.json"), "w"),
              indent=2, ensure_ascii=False, default=str)

    print("\n=== ENTREGAS DO SOLVER (cenario completo, reserva 15%) ===")
    print(f"Cirurgias que couberam : {m3['cirurgias']}")
    print(f"Cirurgias na fila      : {m3['fila']}")
    print(f"Horas de sala: capacidade {m3['cap_total_h']:.1f}h | cirurgia {m3['horas_cirurgia']:.1f}h | "
          f"setup {m3['horas_setup']:.1f}h | espera por medico {m3['horas_espera_medico']:.1f}h | "
          f"vazias (uteis) {m3['horas_vazias_uteis']:.1f}h | reservadas {m3['horas_reservadas_urgencia']:.1f}h")
    print(f"Ocupacao: {m3['ocupacao_sobre_capacidade_total']:.1%} da capacidade total | "
          f"{m3['ocupacao_sobre_capacidade_util']:.1%} da capacidade util (85%)")
    print("\n=== SEPARACAO DOS EFEITOS ===")
    for k, v in sep.items():
        print(f"  {k:46s} {v}")
    print(f"\nMapa do dia {dia:%d/%m/%Y} salvo em {out_dir}/mapa_dia.png | demais arquivos em {out_dir}/")


if __name__ == "__main__":
    main()