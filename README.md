# Projeto Habitta — Pareto e CSAT no Excel

Análise operacional em Excel com **Power Query** e **fórmulas dinâmicas** para separar **capacidade/volume** (onde está o peso da fila) de **dor/detratores** (onde está o risco de insatisfação), evitando decisões guiadas apenas pelo volume bruto.

## Visão executiva
Em operações de atendimento, priorizar apenas pelo maior volume esconde falhas críticas de execução:
- **Capacidade:** **327.317 atendimentos** (198.205 respostas de CSAT; média **4,02**), puxados por *Solicitação de serviço* (97.064) e *Reagendamento* (58.406).
- **Dor (CSAT ≤ 2):** **17.305 detratores** (**8,7%** geral), liderados por *Técnico atrasado* (7.259 — **41,9%** dos detratores e **30,6%** de taxa entre respondentes) e *Reclamação* (3.006 — **17,4%** dos detratores e **30,4%** de taxa).

![Dashboard Habitta - Volume de atendimento e CSAT](assets/dashboard-volume-csat.png)

## Pipeline de dados (Power Query)
As bases de **motivo de contato** e **CSAT** foram consolidadas e tratadas antes de chegar à camada visual:

1. **Correção de escala:** a coluna de CSAT vinha na escala de 50 em vez de 5; aplicada divisão por 10 (*Transformar → Padrão → Dividir por 10*) com tipagem em *Número Decimal*.
2. **Fusão e seleção de campos:** cruzamento entre as fontes mantendo apenas as colunas necessárias na expansão.
3. **Tratamento seguro de nulos (evitando erro na condicional):**
   - Flag de detrator via coluna personalizada:
     ```powerquery
     if [CSAT] = null then 0 else if [CSAT] <= 2 then 1 else 0
     ```
   - Flag de resposta de CSAT para construir um denominador honesto:
     ```powerquery
     if [CSAT] = null then 0 else 1
     ```
4. **Agrupamento (redução de carga no Excel):** em vez de levar ~327 mil linhas brutas para a planilha, a consulta foi agregada por motivo:
   - `Volume`: Contar Linhas
   - `CSAT_Respondidos`: Soma de `CSAT_Respondido_Flag`
   - `Soma_csat`: Soma de `CSAT`
   - `soma_detratores`: Soma de `Detrator`

## Modelagem e fórmulas no Excel
- **Base ordenada para o Pareto da dor (`02_Pareto_Calculos`):** tabela principal ordenada por `soma_detratores` (decrescente) para construir a curva acumulada de detratores e destacar os focos críticos (*Técnico atrasado* e *Reclamação*).
- **Métricas calculadas:**
  - `% do total`: `=B2/B15` (peso de cada motivo no volume).
  - `CSAT médio`: `=SE(C2=0; ""; D2/C2)`.
  - `% dos detratores`: `E2/$E$15` — *"qual fatia da insatisfação total veio desse motivo?"* (fecha em **100,0%**).
  - `Taxa detratores`: `E2/C2` — *"entre quem respondeu nesse motivo, qual a chance de nota ≤ 2?"* (**não se soma nem se acumula**).
  - `% acumulado` (dor): curva do Pareto de detratores (`41,9%` → `59,3%` → `74,0%` → `82,6%` nos 4 primeiros até `100,0%`).
- **Ordenação independente no gráfico de Volume:** como a tabela principal permanece travada na ordem da dor, o gráfico de *Volume vs. CSAT respondidos* usa uma tabela auxiliar com `=CLASSIFICAR(A2:C14; 2; 1)` (apenas motivo, volume e respondidos), mantendo a leitura correta sem quebrar o Pareto.

## Análise de negócio e decisões
- **Escala vs. severidade:** *Solicitação de serviço* domina a fila (97.064), mas tem taxa baixa de detratores (**4,3%**). Já *Técnico atrasado* (30,6%) e *Reclamação* (30,4%) têm severidade ~7x maior entre quem avalia.
- **Ação de capacidade:** prever fila, automação e dimensionamento para motivos de alto volume.
- **Ação de causa raiz:** atacar atraso em campo, roteamento, comunicação proativa e tratamento de reclamações — onde está o risco real de churn.
