# Documentação Técnica e Catálogo Funcional do Dashboard — Gestão da Laminação

Este documento detalha a arquitetura técnica, as regras de negócio de controle de processos e o funcionamento dos visuais que compõem o painel **`projetoOEE_Laminacao_Completo.pbix`**.

---

## 1. Visão Geral da Arquitetura Integrada

O projeto foi estruturado como um **ecossistema completo de Controle de Processos e Gestão da Rotina (SGL / SGI)**, unindo a padronização de coleta em Excel + VBA à modelagem analítica no Power BI:
- **Formato Moderno PBIR + Tema Personalizado (`Tema_Gestao_Laminacao.json`):** Paleta industrial sóbria para leitura executiva rápida (Azul Aço `#26436C`, Azul Petróleo `#3B627E`, Bronze `#A8997A` e semáforo operacional `#1E7E5A` / `#B91C1C`).
- **Camada Gráfica Vetorial Full HD (`1920 × 1080`):** Fundos leves em SVG registrados nativamente nas 3 páginas, com visuais transparentes encaixados sobre os cartões.
- **Modelagem *Star Schema* Multi-Fato:** 5 dimensões conformadas (`dCalendario`, `dProdutos`, `dEquipamentos`, `dTurnosGestores` e `dMotivosParada`) filtrando 4 tabelas fato (`fApontamentos`, `fParada`, `fRotinas_SGL_5S` e `fPlano_acao`).
- **Rigor Estatístico e Ponderação Real:** OEE, Disponibilidade, Performance (`t/h`), Qualidade e Aderência à Rotina utilizam razões de somas ponderadas (`DIVIDE(SUM, SUM)`), evitando distorções matemáticas entre bitolas de velocidades distintas.

---

## 2. Catálogo Funcional das 3 Páginas (35 Visuais)

### Controles Globais de Cabeçalho (Presentes nas 3 páginas)
- **Navegador de Páginas (`pageNavigator`):** Alternância rápida entre `1. Performance`, `2. Paradas e Bitolas` e `3. Rotinas SGL e 5S`.
- **Segmentadores Suspensos (`slicer`):** Filtros globais por `fase_projeto`, `gestor_turno` e `equipamento`.

### Página 1 — `1. Performance` (Visão Executiva & OEE)
- **5 Cartões KPI:** `OEE %` (`54,5% ➔ 78,9%`), `Produção Boa (t)` (`205.409 t`), `Aderência ao PCP %` (`73,0% ➔ 105,2%`), `Produtividade Efetiva (t/h)` (`52,8 ➔ 60,8 t/h`) e `Saving Mensal Recorrente (R$)` (`R$ 1,40M/mês`).
- **Evolução Mensal do OEE vs. Meta (75%):** Série temporal (`Mai/26` a `Jan/27`) contrastada com a meta operacional.
- **Decomposição dos 3 Pilares do OEE por Fase:** Evolução comparativa de Disponibilidade, Performance e Qualidade ao longo das 3 fases de maturação.
- **Análise por Turno e Gestor + Termômetro de Meta:** Tabela analítica lado a lado com gráfico comparativo de OEE vs. Meta de 75%, evidenciando o ganho de padronização no **Turno C Noturno** (`42,9% ➔ 76,6%`).

### Página 2 — `2. Paradas e Bitolas` (Engenharia de Confiabilidade & Mix)
- **4 Cartões de Perdas:** `Paradas Não Planejadas (h)`, `Setup Médio Troca de Bitola (min)` (`57,2 ➔ 25,6 min`), `Paradas por Cobble (h)` e `Índice de Sucata %` (`4,87% ➔ 1,60%`).
- **Diagrama de Pareto 80/20 Dinâmico (`ALLSELECTED`):** Demonstra que Setup de Bitola + *Cobble* (engaiolamento) + Falha Mecânica concentravam **76,2%** das perdas de disponibilidade, orientando a priorização de SMED e manutenção preventiva.
- **Paradas por Equipamento e Fase:** Destaca a redução expressiva de indisponibilidade no **Trem Intermediário e Acabador** (`452,0 h ➔ 100,3 h`).
- **Desempenho por Mix de Bitolas:** Compara ritmo real (`t/h`), volume aprovado e taxa de sucata entre `CA-50 10mm`, `CA-50 12,5mm`, `CA-60 5,0mm` e `Fio-Máquina 6,35mm`.

### Página 3 — `3. Rotinas SGL e 5S` (Governança Diária & Sustentação)
- **4 Cartões de Governança:** `Aderência Agenda dos Gestores %` (`65,3% ➔ 96,0%`), `Nota Auditoria 5S` (`67,3 ➔ 89,6 pts`), `Planos FCA Concluídos no Prazo %` (`81,3%`) e `Planos FCA Atrasados` (`2 planos`).
- **Disciplina de Ritos por Gestor:** Acompanhamento das Reuniões de Passagem de Turno, Diárias e Semanais.
- **Evolução 5S por Equipamento:** Monitoramento setorial frente à meta de `85 pts`.
- **Farol de Planos de Ação FCA (PDCA):** Alimentado pela planilha automatizada em Excel + VBA, lista fatos, causas raízes, ações, ganhos financeiros estimados e alerta automaticamente tratativas com prazo vencido para tomada de decisão imediata.

---

## 3. Como os Indicadores Orientam a Tomada de Decisão

1. **Identificação do Desvio Macro (Página 1):** O gestor visualiza rapidamente se a perda de produção decorre de parada física (*Disponibilidade*), queda de velocidade (*Performance*) ou refugo metálico (*Qualidade*), além de identificar assimetrias entre turnos.
2. **Isolamento da Causa Crítica (Página 2):** Pelo filtro cruzado entre equipamento, motivo de parada (Pareto 80/20) e bitola laminada, prioriza-se onde atuar com engenharia de processo (ex.: gabarito óptico e SMED nas bitolas mais críticas).
3. **Garantia de Execução e Sustentação (Página 3):** Transforma o diagnóstico em ação rastreável via FCA/PDCA e acompanha a disciplina de rotina (5S e reuniões diárias), impedindo que o processo retorne ao patamar anterior de perdas.
