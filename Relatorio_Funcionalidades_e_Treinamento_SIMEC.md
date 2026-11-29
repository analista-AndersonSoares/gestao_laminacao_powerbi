# Relatório de Funcionalidades do Dashboard & Treinamento de Entrevista — Grupo SIMEC (Laminação)

Este documento está dividido em **duas partes**:
1. **Relatório Técnico e Funcional Completo** de tudo o que o arquivo `projetoOEE_SIMEC_Completo.pbix` faz por trás dos bastidores e em cada visual.
2. **Treinamento Intensivo de Entrevista** (vocabulário de laminação siderúrgica, *pitch* guiado clique a clique, perguntas difíceis de gestores e postura para a vaga de **Analista de Gestão Jr — Laminação** em Pindamonhangaba).

---

# PARTE 1 — Relatório Completo de Funcionalidades do Dashboard

## 1. Visão Geral da Arquitetura Integrada

O projeto simula um **ecossistema real de Gestão Industrial (SGL / SGI)** conectando apontamentos operacionais de chão de fábrica e controles internos em Excel + VBA ao Power BI:
- **Formato Moderno PBIR + Tema Corporativo (`Tema_SIMEC_Laminacao.json`):** Identidade visual do Grupo SIMEC (Azul Aço `#26436C`, Azul Petróleo `#3B627E`, Bronze `#A8997A` e cores semafóricas `#1E7E5A` / `#B91C1C`).
- **Camada Gráfica em SVG Full HD (`1920 × 1080`):** Fundos vetoriais leves em SVG registrados nativamente nas 3 páginas, com visuais transparentes encaixados sobre os cartões.
- **Modelagem *Star Schema* Multi-Fato:** 5 dimensões (`dCalendario`, `dProdutos`, `dEquipamentos`, `dTurnosGestores` e `dMotivosParada`) filtrando 4 fatos (`fApontamentos`, `fParada`, `fRotinas_SGL_5S` e `fPlano_acao`).
- **Cálculos Ponderados Reais:** OEE, Disponibilidade, Performance (`t/h`), Qualidade e Aderência SGL usam somas ponderadas (`DIVIDE(SUM, SUM)`).

---

## 2. Catálogo Funcional das 3 Páginas (34 Visuais)

### Controles Globais de Cabeçalho (Presentes nas 3 páginas)
- **Navegador de Páginas (`pageNavigator`):** Alternância rápida entre `1. Performance`, `2. Paradas e Bitolas` e `3. Rotinas SGL e 5S`.
- **Segmentadores Suspensos (`slicer`):** `fase_projeto`, `gestor_turno` e `equipamento`.

### Página 1 — `1. Performance`
- **5 Cartões KPI:** `OEE %` (`54,5% ➔ 78,9%`), `Produção Boa (t)` (`205.409 t`), `Aderência ao PCP %` (`73,0% ➔ 105,2%`), `Produtividade Efetiva (t/h)` (`52,8 ➔ 60,8 t/h`) e `Saving Mensal Recorrente (R$)` (`R$ 1,40M/mês`).
- **Evolução Mensal do OEE vs. Meta 75%:** Colunas mensais (`Mai/26` a `Jan/27`) + linha de meta corporativa.
- **3 Pilares do OEE por Fase:** Evolução de Disponibilidade, Performance e Qualidade.
- **Matriz por Turno e Gestor + Termômetro SVG:** Destaca a recuperação do **Turno C Noturno (Ricardo Souza)** de `42,9%` para `76,6%`.

### Página 2 — `2. Paradas e Bitolas`
- **4 Cartões de Perdas:** `Paradas Não Planejadas (h)`, `Setup Médio Troca de Bitola (min)` (`57,2 ➔ 25,6 min`), `Paradas por Cobble (h)` e `Índice de Sucata %` (`4,87% ➔ 1,60%`).
- **Pareto 80/20 Dinâmico (`ALLSELECTED`):** Evidencia que Setup de Bitola + *Cobble* + Falha Mecânica representam **76,2%** das paradas.
- **Paradas por Equipamento e Fase:** Mostra a queda de paradas no **Trem Intermediário e Acabador** (`452,0 h ➔ 100,3 h`).
- **Tabela de Mix de Bitolas:** Compara `CA-50 10mm`, `CA-50 12,5mm`, `CA-60 5,0mm` e `Fio-Máquina 6,35mm`.

### Página 3 — `3. Rotinas SGL e 5S`
- **4 Cartões de Governança:** `Aderência Agenda dos Gestores %` (`65,3% ➔ 96,0%`), `Nota Auditoria 5S` (`67,3 ➔ 89,6 pts`), `Planos FCA Concluídos no Prazo %` (`81,3%`) e `Planos FCA Atrasados` (`2 planos`).
- **Aderência às Reuniões por Gestor:** Passagem de Turno, Reunião Diária e Geral SGL.
- **Evolução 5S por Equipamento:** Comparativo por área frente à meta de `85 pts`.
- **Tabela de Planos de Ação FCA:** Integrada via macro Excel + VBA, destacando desvios, ações, ganhos e prazos vencidos (`FCA-017` e `FCA-020`).

---

# PARTE 2 — Resumo Rápido do Roteiro de Entrevista (4 Minutos)

1. **Abertura (30s):** Apresente o projeto como uma ponte entre **Excel + VBA** (controles internos de rotina SGL/5S/FCA) e **Power BI** (performance operacional da Laminação).
2. **Página 1 (1 min):** Mostre o salto de OEE (`54,5% ➔ 78,9%`), a recuperação do **Turno C Noturno** (`42,9% ➔ 76,6%`), a aderência ao PCP (`105,2%`) e o *saving* de **R$ 1,40M/mês**.
3. **Página 2 (1 min):** Mostre o Pareto 80/20 (Setup, *Cobble* e Falha Mecânica = 76% das perdas), clique no **Trem Intermediário e Acabador** para demonstrar o filtro cruzado e comente a redução de *cobble* nas bitolas finas (`CA-60 5mm` e `Fio-Máquina 6,35mm`).
4. **Página 3 + VBA (1 min 30s):** Mostre como a sustentação veio da disciplina na **Agenda dos Gestores (`96%`)** e no **5S (`89,6 pts`)**, aponte os **2 FCAs atrasados** prontos para escalonamento na reunião diária e feche explicando a macro VBA que valida cadastros e exporta os CSVs em UTF-8 sem retrabalho manual.
