<div align="center">

![Banner Hero - Torre de Gestão da Laminação](./docs/imagens/banner_hero.svg)

[![Power BI](https://img.shields.io/badge/Power%20BI-Star%20Schema%20%2B%20DAX-F2C811?style=for-the-badge&logo=powerbi&logoColor=black)](./projetoOEE_Laminacao_Completo.pbix)
[![Excel VBA](https://img.shields.io/badge/Excel%20%2B%20VBA-Automa%C3%A7%C3%A3o%20SGL-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)](./excel_vba/Modulo_Automacao_SGL_Laminacao.bas)
[![Siderurgia](https://img.shields.io/badge/Dom%C3%ADnio-Lamina%C3%A7%C3%A3o%20de%20A%C3%A7os%20Longos-26436C?style=for-the-badge)](./dados_csv)
[![Metodologia](https://img.shields.io/badge/Gest%C3%A3o-SGL%20%7C%20SGI%20%7C%205S%20%7C%20SMED-A8997A?style=for-the-badge&logoColor=black)](./Documentacao_Tecnica_e_Funcionalidades.md)

</div>

---

## Sobre o Projeto

Este repositório apresenta uma solução **end-to-end de Inteligência Operacional e Governança da Rotina (SGL / SGI)** aplicada ao processo siderúrgico de **Laminação a Quente de Aços Longos** (*Vergalhões CA-50/CA-60 e Fio-Máquina*).

Na indústria pesada, os dados de produção e paradas nascem em sistemas industriais (MES/ Historiadores), enquanto ritos essenciais de gestão — como **Auditorias 5S, Verificação da Agenda dos Gestores e Planos de Ação (FCA: Fato-Causa-Ação)** — frequentemente operam em planilhas descentralizadas. Este projeto resolve essa lacuna conectando:

1. **Automação em Excel + VBA:** Validação cadastral na entrada, cálculo automático de atrasos de planos de ação e exportação padronizada em `CSV UTF-8` com um clique.
2. **Modelagem *Star Schema* Multi-Fato no Power BI:** Cruzamento simultâneo de eficiência de equipamentos (`OEE`), ritmo horário (`t/h`), perdas metálicas (*cobble*/sucata), aderência ao PCP e disciplina de gestão por turno e supervisor.

> *Nota: Todos os dados deste repositório foram modelados sinteticamente respeitando parâmetros reais de engenharia de laminação (taxas nominais em `t/h` por bitola, perdas por engaiolamento/cobble e curvas de maturação Lean/SMED).*

---

## Principais Resultados do Case (Baseline vs. Pós-Melhoria)

| Indicador Operacional / Governança | Baseline (Mai–Set/26) | Implantação SGL (Out/26) | Pós-Melhoria (Nov/26–Jan/27) | Impacto Obtido |
| :--- | :---: | :---: | :---: | :---: |
| **OEE Global da Laminação** *(Meta: 75%)* | `54,5%` | `65,9%` | **`78,9%`** | **+24,4 p.p.** |
| **Disponibilidade Física** | `68,6%` | `77,7%` | **`87,2%`** | **+18,6 p.p.** |
| **Produtividade Efetiva (`t/h`)** | `52,8 t/h` | `56,0 t/h` | **`60,8 t/h`** | **+8,0 t/h (+15%)** |
| **Aderência ao Plano do PCP** | `73,0%` | `88,0%` | **`105,2%`** | **+32,2 p.p.** |
| **Setup Médio de Troca de Bitola (SMED)** | `57,2 min` | `42,3 min` | **`25,6 min`** | **-55%** |
| **Índice de Sucata / *Cobble*** *(Meta: ≤ 2%)* | `4,87%` | `3,25%` | **`1,60%`** | **-3,27 p.p.** |
| **Horas Extras Acionadas (Média/Mês)** | `41,6 h/mês` | `16,0 h/mês` | **`5,3 h/mês`** | **-87%** |
| **Aderência à Agenda dos Gestores (SGL)** | `65,3%` | `85,4%` | **`96,0%`** | **+30,7 p.p.** |
| **Nota Média de Auditoria 5S** *(Meta: 85 pts)* | `67,3 pts` | `83,0 pts` | **`89,6 pts`** | **+22,3 pts** |
| **Perda Financeira Mensal (Sucata + HE)** | `R$ 2,40M/mês` | `R$ 1,81M/mês` | **`R$ 1,00M/mês`** | **Saving: R$ 1,40M/mês** |

---

## Tour Visual pelas 3 Páginas do Dashboard

### Página 1 — Performance Operacional da Laminação (`OEE`, `t/h`, `PCP` & *Hard Savings*)
Visão executiva consolidando os 5 KPIs estratégicos, a curva mensal de maturação da melhoria contínua frente à meta corporativa de **75%**, a decomposição ponderada dos 3 pilares do OEE e a análise por **Turno e Gestor** — evidenciando a recuperação do **Turno C Noturno**, que saltou de **42,9%** para **76,6%** após a padronização operacional.

![Página 1 - Performance da Laminação](./docs/imagens/preview_p1_performance.svg)

---

### Página 2 — Diagnóstico de Engenharia: Paradas, Equipamentos & Mix de Bitolas
Análise de causa raiz aplicando o **Diagrama de Pareto 80/20 dinâmico** sobre horas não planejadas, cruzado por equipamento do trem laminador (*Forno, Desbastador, Acabador, Bloco Thermex e Leito*) e complexidade de produto:
- **76,2% das paradas** concentravam-se em **Troca de Bitola/Guias (Setup)**, ***Cobble* (engaiolamento na linha)** e **Falhas Mecânicas** no *Trem Intermediário e Acabador*.
- Bitolas mais finas (`CA-60 5,0 mm` e `Fio-Máquina 6,35 mm`) apresentavam mais de **6,2% de sucata** no Baseline, reduzida para a faixa de **~2,0%** com a implantação de gabarito óptico pós-setup.

![Página 2 - Paradas, Equipamentos e Bitolas](./docs/imagens/preview_p2_paradas.svg)

---

### Página 3 — Governança SGL / SGI: Agenda dos Gestores, 5S & Planos de Ação (FCA)
Painel dedicado à sustentação dos resultados pela **Gestão da Rotina do Dia a Dia**:
- Monitoramento semanal de presença e execução das **Reuniões de Passagem de Turno, Diárias e Semanais** por gestor.
- Evolução das notas de **Auditoria 5S** nos 5 setores da laminação (meta de `85 pts`).
- Farol de **Planos de Ação FCA**, destacando automaticamente tratativas em atraso para escalonamento imediato nas reuniões gerenciais.

![Página 3 - Governança SGL, Agenda e 5S](./docs/imagens/preview_p3_sgl.svg)

---

## Arquitetura de Dados (*Star Schema* Multi-Fato)

Para evitar duplicidade de granularidades distintas (apontamentos por turno, múltiplas paradas por turno, auditorias semanais e planos de ação com ciclo próprio), o modelo foi desenhado em **Esquema Estrela (*Star Schema*)** com **5 Dimensões conformadas** e **4 Tabelas Fato**:

```mermaid
flowchart TD
    dCal["dCalendario (id_data)"]
    dProd["dProdutos (id_produto)"]
    dTurn["dTurnosGestores (id_turno)"]
    dEq["dEquipamentos (id_equipamento)"]
    dMot["dMotivosParada (id_motivo)"]

    fApo["fApontamentos (658 turnos)"]
    fPar["fParada (2.632 registros)"]
    fRot["fRotinas_SGL_5S (585 auditorias)"]
    fFCA["fPlano_acao (20 planos FCA)"]

    dCal -->|1 : N| fApo
    dCal -->|1 : N| fPar
    dCal -->|1 : N| fRot

    dProd -->|1 : N| fApo
    dProd -->|1 : N| fPar

    dTurn -->|1 : N| fApo
    dTurn -->|1 : N| fPar
    dTurn -->|1 : N| fRot
    dTurn -->|1 : N| fFCA

    dEq -->|1 : N| fPar
    dEq -->|1 : N| fRot
    dEq -->|1 : N| fFCA

    dMot -->|1 : N| fPar
    dMot -->|1 : N| fFCA
```

---

## Destaques Técnicos: DAX & Automação Excel + VBA

### 1. Rigor Matemático em DAX ([`Medidas_DAX_projetoOEE_Ajustado.dax`](./powerbi_kit/Medidas_DAX_projetoOEE_Ajustado.dax))
- **Ponderação Real (`DIVIDE(SUM, SUM)`):** Como diferentes bitolas possuem ritmos nominais distintos (`CA-50 12,5 mm` a `75 t/h` vs. `CA-60 5,0 mm` a `54 t/h`), todas as taxas de Disponibilidade, Performance, Qualidade e OEE utilizam agregações ponderadas, eliminando distorções de médias simples.
- **Iteradores Financeiros (`SUMX` + `RELATED`):** Cálculo exato do custo de sucata por tonelada de cada liga/bitola e do custo de hora extra diferenciado para adicional noturno, sem criar colunas calculadas desnecessárias na memória (*VertiPaq*).
- **Pareto Dinâmico (`ALLSELECTED`):** Recalcula a curva acumulada 80/20 em tempo real ao filtrar qualquer turno, fase ou equipamento.

### 2. Integração Automatizada em VBA ([`Modulo_Automacao_SGL_Laminacao.bas`](./excel_vba/Modulo_Automacao_SGL_Laminacao.bas))
- **`Registrar_Novo_Plano_FCA`:** Valida campos obrigatórios antes de gravar novos desvios na planilha de controle interno.
- **`Atualizar_Status_Planos_FCA`:** Audita automaticamente os prazos frente à data do sistema, classificando itens como *Concluído no Prazo*, *Concluído com Atraso*, *Em Andamento* ou *Atrasado*.
- **`Exportar_Bases_Para_PowerBI`:** Utiliza `ADODB.Stream` para exportar relatórios limpos em **`UTF-8`** delimitados por `;` direto para a pasta conectada ao Power Query, preservando acentuação e eliminando retrabalho manual.

---

## Estrutura do Repositório

```text
├── projetoOEE_Laminacao_Completo.pbix          # Arquivo Power BI completo (3 páginas, 35 visuais)
├── Documentacao_Tecnica_e_Funcionalidades.md   # Arquitetura funcional e guia de indicadores
├── dados_csv/                                  # 9 tabelas CSV UTF-8 do modelo Star Schema
│   ├── dCalendario.csv
│   ├── dProdutos.csv
│   ├── dEquipamentos.csv
│   ├── dTurnosGestores.csv
│   ├── dMotivosParada.csv
│   ├── fApontamentos_Laminacao.csv
│   ├── fParadas_Equipamentos.csv
│   ├── fRotinas_SGL_5S.csv
│   └── fPlanos_Acao_FCA.csv
├── excel_vba/                                  # Automação de controles internos SGL/5S/FCA
│   ├── Modulo_Automacao_SGL_Laminacao.bas
│   └── Guia_Planilha_Excel_VBA.md
├── powerbi_kit/                                # Assets visuais, tema JSON, DAX e protótipo HTML
│   ├── Tema_Gestao_Laminacao.json
│   ├── Medidas_DAX_Laminacao.dax
│   ├── Medidas_DAX_projetoOEE_Ajustado.dax
│   ├── Prototipo_Interativo_PowerBI.html
│   └── fundos_svg/
└── docs/imagens/                               # Previews vetoriais e card de apresentação
```

---

## Como Executar Localmente

1. Clone este repositório:
   ```bash
   git clone https://github.com/analista-AndersonSoares/gestao_laminacao_powerbi.git
   ```
2. Abra o arquivo **`projetoOEE_Laminacao_Completo.pbix`** no **Power BI Desktop** *(para explorar sem Power BI instalado, abra `powerbi_kit/Prototipo_Interativo_PowerBI.html` direto no navegador)*.
3. Caso mova a pasta de lugar no computador e queira atualizar os dados no Power Query, vá em *Transformar dados > Configurações da fonte de dados* e aponte para a pasta local `dados_csv/`.
4. Para testar a automação **Excel + VBA**, siga as instruções em [`excel_vba/Guia_Planilha_Excel_VBA.md`](./excel_vba/Guia_Planilha_Excel_VBA.md).

---

## Autor

**Anderson Pereira Miranda Soares**  
*Análise de Dados, Gestão Operacional & Melhoria Contínua (Power BI • Excel + VBA • SGL/SGI)*

