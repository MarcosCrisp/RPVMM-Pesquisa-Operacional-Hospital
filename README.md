# RPVMM-Pesquisa-Operacional-Hospital

Repositório da disciplina RPVMM II (Unifesp - ITA). O objetivo é desenvolver algoritmos de otimização para problemas hospitalares, neste caso a **agenda do bloco cirúrgico**: alocar as cirurgias da fila em salas e dias respeitando salas, médicos, caixas da CME, leitos e reserva para urgências.

## Versão final

A versão final é a **Etapa 3**, arquivo:

```
Entregas/Parcial 3/entrega3._vFINAL.py
```

Método: construtivo multi-start (FIFO, SPT e 20 construções GRASP) seguido de Simulated Annealing com vizinhança *ruin & recreate*. No fim, um verificador independente confere a agenda. Por padrão roda o cenário S3 com uma sala dedicada à urgência, calculada pelo fator de utilização (rho) de 85%.

## Estrutura do repositório

```
RPVMM-Pesquisa-Operacional-Hospital/
├── Dados/                          # bases de entrada (planilha .xlsx e as abas exportadas em .csv)
│   ├── Base_1_etapa_13_09_2026_Rev_01.xlsx
│   ├── Base_1 - _fila_cirurgias.csv
│   ├── Base_1 - 06_sala_calendario.csv
│   ├── Base_1 - parametros.csv
│   ├── 08_medico_disponibilidade...csv
│   ├── 11_caixas_cme...csv
│   ├── 12_proc_caixa...csv
│   ├── 13_leitos_capacidade...csv
│   └── 15_urgencias_historico...csv
│
└── Entregas/
    ├── Parcial 1/                  # Etapa 1: alocação inicial por heurística de ordenação
    │   ├── Entrega_Parcial__1___RVPMM_II.pdf   # modelagem matemática
    │   ├── readme.md                           # comparação versão 1 x versão 2
    │   └── Versão 2/                           # entrega.py + resultados (alocacao_resultado.csv, mapa_dia.png)
    │
    ├── Parcial 2/                  # Etapa 2: construtivo integrado + solver
    │   ├── entrega2.py             # construtivo (list scheduling com 5 regras) + verificador
    │   ├── entrega_solver2.py      # modelo CP-SAT (OR-Tools) para comparar com o construtivo
    │   ├── agenda2_v4.ipynb        # notebook da etapa
    │   ├── Entregas.zip            # cópia compactada dos dois .py
    │   └── saida/                  # resultados do construtivo e do solver (saida/solver/)
    │
    └── Parcial 3/                  # Etapa 3: VERSÃO FINAL
        ├── entrega3._vFINAL.py     # <- versão final
        ├── entrega3._QUASE FINAL.py
        ├── entrega3(JunçãoGuis).py # junção das duas entregas da Etapa 2
        ├── entrega3_vESCADA.py
        ├── entrega(DANIEL).py      # reserva de urgência em janelas distribuídas
        ├── entrega(ESCADA).py      # reserva de urgência em escada
        └── saida/etapa3/           # resultados gerados pela versão final
```

Os arquivos de `Parcial 3` que não são o `_vFINAL` são versões intermediárias e alternativas. As ideias de reserva de urgência deles (janelas, escada, fim do expediente) foram incorporadas à versão final como opções de `--reserva`.

## Como rodar a versão final

Requisitos: Python 3.10+ com `pandas`, `numpy`, `matplotlib` e `openpyxl`.

```bash
pip install pandas numpy matplotlib openpyxl
cd "Entregas/Parcial 3"
python entrega3._vFINAL.py
```

O script lê os dados de `Dados/` automaticamente (caminho relativo ao próprio arquivo) e grava os resultados em `Entregas/Parcial 3/saida/etapa3/`:

| Arquivo | Conteúdo |
|---|---|
| `agenda_etapa3.csv` | agenda final (cirurgia, sala, data, início/fim, médico, procedimento, prioridade) |
| `fila_restante.csv` | cirurgias que não couberam no horizonte |
| `janelas_urgencia.csv` | blocos reservados para urgência |
| `resumo_etapa3.json` | métricas (cirurgias alocadas, ocupação, violações, cobertura de urgência) |
| `mapa_dia.png` | mapa de Gantt das salas no dia mais cheio |

Com os parâmetros padrão (60 s de busca) a execução leva cerca de 1 minuto e imprime no terminal a evolução da solução (FIFO, SPT, melhor inicial, final), o número de violações encontradas pelo verificador e a análise do fator de utilização.

### Opções principais

| Opção | Padrão | Descrição |
|---|---|---|
| `--cenario` | `S3` | cenário a simular |
| `--reserva` | `sala` | modelo de reserva de urgência: `sala`, `janelas`, `escada` ou `fim` |
| `--salas-urgencia N` | pela fórmula | força o número de salas de urgência (modo `sala`) |
| `--rho` | `0.85` | fator de utilização máximo |
| `--tempo` | `60` | segundos de busca do Simulated Annealing |
| `--grasp` | `20` | número de construções GRASP |
| `--seed` | `42` | semente aleatória |
| `--salas`, `--leitos-enf`, `--leitos-uti` | planilha | fixa as capacidades totais |
| `--dia AAAA-MM-DD` | dia mais cheio | dia mostrado no `mapa_dia.png` |
| `--data-dir`, `--out` | `Dados/`, `saida/etapa3/` | pastas de entrada e saída |

Exemplos:

```bash
python entrega3._vFINAL.py --reserva janelas
python entrega3._vFINAL.py --salas-urgencia 2
python entrega3._vFINAL.py --salas 7 --leitos-enf 50 --leitos-uti 9
python entrega3._vFINAL.py --rho 0.80 --tempo 300 --seed 7 --dia 2026-09-21
python entrega3._vFINAL.py --help
```

## Etapas anteriores

- **Etapa 1:** rodar `python entrega.py [caminho/base.xlsx] [DD/MM/AAAA]` dentro de `Entregas/Parcial 1/Versão 2/`. Sem argumentos, usa a planilha `Base_1_etapa_13_09_2026_Rev_01.xlsx` da mesma pasta.
- **Etapa 2:** `Entregas/Parcial 2/entrega2.py` tem o caminho dos dados fixo em `DATA_DIR` (caminho Windows); ajuste essa variável antes de rodar. `entrega_solver2.py` importa o `entrega2.py` da mesma pasta e precisa de `pip install ortools`.
