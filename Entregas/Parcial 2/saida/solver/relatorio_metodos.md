# Relatorio de metodos do solver (OR-Tools CP-SAT)

O CP-SAT NAO e um simplex nem um ponto interior unico: e uma *carteira* de estrategias
rodando em paralelo (workers) que trocam solucoes e limites. Dentro dela:
- **CDCL (SAT)**: busca com aprendizado de clausulas a partir de conflitos;
- **LP interno**: relaxacao linear resolvida com **simplex dual** (base Glop) + cortes;
  (a tabela *Lp stats* abaixo mostra as iteracoes de simplex e os cortes por estrategia);
  o CP-SAT nao usa pontos interiores por padrao;
- **LNS / busca local**: melhoram a melhor solucao conhecida;
- o **limite superior** vem do LP, do presolve e da propagacao.

## Cenario S1

- Status: **FEASIBLE** | tempo: 123.9 s | workers: 8 | conflitos: 0 | ramificacoes: 0
- Cirurgias: 1152 | limite superior: 49400 | gap: 97.67%

**Estrategias lancadas**

- 6 full problem subsolvers: `core` (Busca por limites do objetivo / nucleos insatisfativeis), `default_lp` (CDCL + relaxacao LP padrao (simplex dual)), `fixed` (Busca com ordem fixa de variaveis), `max_lp_sym` (CDCL + relaxacao LP forte (simplex dual + cortes)), `no_lp` (CDCL/CP puro, SEM relaxacao linear), `quick_restart` (CDCL com reinicios agressivos)
- 2 first solution subsolvers: `fj` (Busca local (feasibility jump)), `fs_random_no_lp` (CDCL/CP puro, SEM relaxacao linear)
- 13 interleaved subsolvers: `feasibility_pump` (Feasibility pump (LP)), `graph_arc_lns` (LNS - fixa parte da solucao e re-otimiza o resto (melhoria)), `graph_cst_lns` (LNS - fixa parte da solucao e re-otimiza o resto (melhoria)), `graph_dec_lns` (LNS - fixa parte da solucao e re-otimiza o resto (melhoria)), `graph_var_lns` (LNS - fixa parte da solucao e re-otimiza o resto (melhoria)), `ls` (Busca local (feasibility jump)), `rins/rens` (LNS - fixa parte da solucao e re-otimiza o resto (melhoria)), `rnd_cst_lns` (LNS - fixa parte da solucao e re-otimiza o resto (melhoria)), `rnd_var_lns` (LNS - fixa parte da solucao e re-otimiza o resto (melhoria)), `scheduling_intervals_lns` (LNS - fixa parte da solucao e re-otimiza o resto (melhoria)), `scheduling_precedences_lns` (LNS - fixa parte da solucao e re-otimiza o resto (melhoria)), `scheduling_resource_windows_lns` (LNS - fixa parte da solucao e re-otimiza o resto (melhoria)), `scheduling_time_window_lns` (LNS - fixa parte da solucao e re-otimiza o resto (melhoria))
- 3 helper subsolvers: `neighborhood_helper` (outra estrategia interna do CP-SAT), `synchronization_agent` (outra estrategia interna do CP-SAT), `update_gap_integral` (outra estrategia interna do CP-SAT)

**Quem encontrou as solucoes (melhorias do objetivo)**

| subsolver | n | metodo |
|---|---|---|
| `complete_hint` | 2 | outra estrategia interna do CP-SAT |

**Quem melhorou o limite superior**

| subsolver | n | metodo |
|---|---|---|
| `initial_domain` | 1 | Limite trivial vindo do dominio/presolve |

**LNS stats**

```
LNS stats                             Improv/Calls  Closed  Difficulty  TimeLimit
                    'graph_arc_lns':           0/1      0%    2.93e-01       0.10
                    'graph_cst_lns':           0/0      0%    5.00e-01       0.10
                    'graph_dec_lns':           0/0      0%    5.00e-01       0.10
                    'graph_var_lns':           0/1      0%    2.93e-01       0.10
                        'rins/rens':           0/0      0%    5.00e-01       0.10
                      'rnd_cst_lns':           0/1      0%    2.93e-01       0.10
                      'rnd_var_lns':           0/1      0%    2.93e-01       0.10
         'scheduling_intervals_lns':           0/0      0%    5.00e-01       0.10
       'scheduling_precedences_lns':           0/0      0%    5.00e-01       0.10
  'scheduling_resource_windows_lns':           0/0      0%    5.00e-01       0.10
       'scheduling_time_window_lns':           0/0      0%    5.00e-01       0.10
```

**Lp stats**

```
Lp stats            Component  Iterations  AddedCuts  OPTIMAL  DUAL_F.  DUAL_U.
     'default_lp':          1           0          0        0        0        0
          'fixed':          1           0          0        0        0        0
     'max_lp_sym':          1           0          0        0        0        0
  'quick_restart':          1           0          0        0        0        0
```

**Clauses shared**

```
Clauses shared      #Exported  #Imported  #BinaryRead  #BinaryTotal
           'core':          0          0            0             0
     'default_lp':          0          0            0             0
          'fixed':          0          0            0             0
     'max_lp_sym':          0          0            0             0
          'no_lp':          0          0            0             0
  'quick_restart':          0          0            0             0
```

**SAT stats**

```
SAT stats             ClassicMinim  LitRemoved  LitRemovedBinary  LitLearned  LitForgotten  Subsumed
             'core':             0           0                 0           0             0         0
       'default_lp':             0           0                 0           0             0         0
            'fixed':             0           0                 0           0             0         0
  'fs_random_no_lp':             0           0                 0           0             0         0
       'max_lp_sym':             0           0                 0           0             0         0
            'no_lp':             0           0                 0           0             0         0
    'quick_restart':             0           0                 0           0             0         0
```

## Cenario S2

- Status: **FEASIBLE** | tempo: 122.6 s | workers: 8 | conflitos: 0 | ramificacoes: 0
- Cirurgias: 947 | limite superior: 1300 | gap: 27.15%

**Estrategias lancadas**

- 6 full problem subsolvers: `core` (Busca por limites do objetivo / nucleos insatisfativeis), `default_lp` (CDCL + relaxacao LP padrao (simplex dual)), `fixed` (Busca com ordem fixa de variaveis), `max_lp_sym` (CDCL + relaxacao LP forte (simplex dual + cortes)), `no_lp` (CDCL/CP puro, SEM relaxacao linear), `quick_restart` (CDCL com reinicios agressivos)
- 2 first solution subsolvers: `fj` (Busca local (feasibility jump)), `fs_random_no_lp` (CDCL/CP puro, SEM relaxacao linear)
- 13 interleaved subsolvers: `feasibility_pump` (Feasibility pump (LP)), `graph_arc_lns` (LNS - fixa parte da solucao e re-otimiza o resto (melhoria)), `graph_cst_lns` (LNS - fixa parte da solucao e re-otimiza o resto (melhoria)), `graph_dec_lns` (LNS - fixa parte da solucao e re-otimiza o resto (melhoria)), `graph_var_lns` (LNS - fixa parte da solucao e re-otimiza o resto (melhoria)), `ls` (Busca local (feasibility jump)), `rins/rens` (LNS - fixa parte da solucao e re-otimiza o resto (melhoria)), `rnd_cst_lns` (LNS - fixa parte da solucao e re-otimiza o resto (melhoria)), `rnd_var_lns` (LNS - fixa parte da solucao e re-otimiza o resto (melhoria)), `scheduling_intervals_lns` (LNS - fixa parte da solucao e re-otimiza o resto (melhoria)), `scheduling_precedences_lns` (LNS - fixa parte da solucao e re-otimiza o resto (melhoria)), `scheduling_resource_windows_lns` (LNS - fixa parte da solucao e re-otimiza o resto (melhoria)), `scheduling_time_window_lns` (LNS - fixa parte da solucao e re-otimiza o resto (melhoria))
- 3 helper subsolvers: `neighborhood_helper` (outra estrategia interna do CP-SAT), `synchronization_agent` (outra estrategia interna do CP-SAT), `update_gap_integral` (outra estrategia interna do CP-SAT)

**Quem encontrou as solucoes (melhorias do objetivo)**

| subsolver | n | metodo |
|---|---|---|
| `complete_hint` | 2 | outra estrategia interna do CP-SAT |

**Quem melhorou o limite superior**

| subsolver | n | metodo |
|---|---|---|
| `am1_presolve` | 1 | Presolve (reducao/limite derivado do modelo) |
| `initial_domain` | 1 | Limite trivial vindo do dominio/presolve |

**LNS stats**

```
LNS stats                             Improv/Calls  Closed  Difficulty  TimeLimit
                    'graph_arc_lns':           0/1      0%    2.93e-01       0.10
                    'graph_cst_lns':           0/1      0%    2.93e-01       0.10
                    'graph_dec_lns':           0/1      0%    2.93e-01       0.10
                    'graph_var_lns':           0/1      0%    2.93e-01       0.10
                        'rins/rens':           0/1      0%    2.93e-01       0.10
                      'rnd_cst_lns':           0/1      0%    2.93e-01       0.10
                      'rnd_var_lns':           0/1      0%    2.93e-01       0.10
         'scheduling_intervals_lns':           0/1      0%    2.93e-01       0.10
       'scheduling_precedences_lns':           0/0      0%    5.00e-01       0.10
  'scheduling_resource_windows_lns':           0/0      0%    5.00e-01       0.10
       'scheduling_time_window_lns':           0/0      0%    5.00e-01       0.10
```

**Lp stats**

```
Lp stats            Component  Iterations  AddedCuts  OPTIMAL  DUAL_F.  DUAL_U.
     'default_lp':          1      26'799         78        3       51        0
          'fixed':          1      17'299          0        1       32        0
     'max_lp_sym':          1       4'920          0        0      283        0
  'quick_restart':          1      25'876          0        1       49        0
```

**Clauses shared**

```
Clauses shared      #Exported  #Imported  #BinaryRead  #BinaryTotal
           'core':          0          0            0             0
     'default_lp':          0          0            0             0
          'fixed':          0          0            0             0
     'max_lp_sym':          0          0            0             0
          'no_lp':          0          0            0             0
  'quick_restart':          0          0            0             0
```

**SAT stats**

```
SAT stats             ClassicMinim  LitRemoved  LitRemovedBinary  LitLearned  LitForgotten  Subsumed
             'core':             0           0                 0           0             0         0
       'default_lp':             0           0                 0           0             0         0
            'fixed':             0           0                 0           0             0         0
  'fs_random_no_lp':             0           0                 0           0             0         0
       'max_lp_sym':             0           0                 0           0             0         0
            'no_lp':             0           0                 0           0             0         0
    'quick_restart':             0           0                 0           0             0         0
```

## Cenario S3

- Status: **FEASIBLE** | tempo: 123.1 s | workers: 8 | conflitos: 0 | ramificacoes: 0
- Cirurgias: 905 | limite superior: 1300 | gap: 30.38%

**Estrategias lancadas**

- 6 full problem subsolvers: `core` (Busca por limites do objetivo / nucleos insatisfativeis), `default_lp` (CDCL + relaxacao LP padrao (simplex dual)), `fixed` (Busca com ordem fixa de variaveis), `max_lp_sym` (CDCL + relaxacao LP forte (simplex dual + cortes)), `no_lp` (CDCL/CP puro, SEM relaxacao linear), `quick_restart` (CDCL com reinicios agressivos)
- 2 first solution subsolvers: `fj` (Busca local (feasibility jump)), `fs_random_no_lp` (CDCL/CP puro, SEM relaxacao linear)
- 13 interleaved subsolvers: `feasibility_pump` (Feasibility pump (LP)), `graph_arc_lns` (LNS - fixa parte da solucao e re-otimiza o resto (melhoria)), `graph_cst_lns` (LNS - fixa parte da solucao e re-otimiza o resto (melhoria)), `graph_dec_lns` (LNS - fixa parte da solucao e re-otimiza o resto (melhoria)), `graph_var_lns` (LNS - fixa parte da solucao e re-otimiza o resto (melhoria)), `ls` (Busca local (feasibility jump)), `rins/rens` (LNS - fixa parte da solucao e re-otimiza o resto (melhoria)), `rnd_cst_lns` (LNS - fixa parte da solucao e re-otimiza o resto (melhoria)), `rnd_var_lns` (LNS - fixa parte da solucao e re-otimiza o resto (melhoria)), `scheduling_intervals_lns` (LNS - fixa parte da solucao e re-otimiza o resto (melhoria)), `scheduling_precedences_lns` (LNS - fixa parte da solucao e re-otimiza o resto (melhoria)), `scheduling_resource_windows_lns` (LNS - fixa parte da solucao e re-otimiza o resto (melhoria)), `scheduling_time_window_lns` (LNS - fixa parte da solucao e re-otimiza o resto (melhoria))
- 3 helper subsolvers: `neighborhood_helper` (outra estrategia interna do CP-SAT), `synchronization_agent` (outra estrategia interna do CP-SAT), `update_gap_integral` (outra estrategia interna do CP-SAT)

**Quem encontrou as solucoes (melhorias do objetivo)**

| subsolver | n | metodo |
|---|---|---|
| `complete_hint` | 2 | outra estrategia interna do CP-SAT |

**Quem melhorou o limite superior**

| subsolver | n | metodo |
|---|---|---|
| `am1_presolve` | 1 | Presolve (reducao/limite derivado do modelo) |
| `initial_domain` | 1 | Limite trivial vindo do dominio/presolve |

**LNS stats**

```
LNS stats                             Improv/Calls  Closed  Difficulty  TimeLimit
                    'graph_arc_lns':           0/1      0%    2.93e-01       0.10
                    'graph_cst_lns':           0/1      0%    2.93e-01       0.10
                    'graph_dec_lns':           0/1      0%    2.93e-01       0.10
                    'graph_var_lns':           0/1      0%    2.93e-01       0.10
                        'rins/rens':           0/0      0%    5.00e-01       0.10
                      'rnd_cst_lns':           0/1      0%    2.93e-01       0.10
                      'rnd_var_lns':           0/1      0%    2.93e-01       0.10
         'scheduling_intervals_lns':           0/0      0%    5.00e-01       0.10
       'scheduling_precedences_lns':           0/0      0%    5.00e-01       0.10
  'scheduling_resource_windows_lns':           0/0      0%    5.00e-01       0.10
       'scheduling_time_window_lns':           0/0      0%    5.00e-01       0.10
```

**Lp stats**

```
Lp stats            Component  Iterations  AddedCuts  OPTIMAL  DUAL_F.  DUAL_U.
     'default_lp':          1      20'458          0        1       38        0
          'fixed':          1      12'362          0        1       22        0
     'max_lp_sym':          1       4'180          0        0      209        0
  'quick_restart':          1      19'333          0        1       36        0
```

**Clauses shared**

```
Clauses shared      #Exported  #Imported  #BinaryRead  #BinaryTotal
           'core':          0          0            0             0
     'default_lp':          0          0            0             0
          'fixed':          0          0            0             0
     'max_lp_sym':          0          0            0             0
          'no_lp':          0          0            0             0
  'quick_restart':          0          0            0             0
```

**SAT stats**

```
SAT stats             ClassicMinim  LitRemoved  LitRemovedBinary  LitLearned  LitForgotten  Subsumed
             'core':             0           0                 0           0             0         0
       'default_lp':             0           0                 0           0             0         0
            'fixed':             0           0                 0           0             0         0
  'fs_random_no_lp':             0           0                 0           0             0         0
       'max_lp_sym':             0           0                 0           0             0         0
            'no_lp':             0           0                 0           0             0         0
    'quick_restart':             0           0                 0           0             0         0
```
