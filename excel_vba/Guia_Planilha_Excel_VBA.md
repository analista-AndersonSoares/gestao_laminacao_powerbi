# Guia da Planilha Automatizada (Excel + VBA) — Controles Internos de Rotina & Laminação

Este guia documenta a arquitetura da **ponte de integração Excel + VBA ➔ Power BI**, utilizada para padronizar apontamentos internos de gestão da rotina (auditorias 5S, ritos diários e planos de ação FCA) e alimentar automaticamente o modelo analítico.

---

## 1. Estrutura da Pasta de Trabalho (`Controle_Rotinas_SGL_Laminacao.xlsm`)

Crie um arquivo Excel Habilitado para Macros (`.xlsm`) dentro da pasta `excel_vba/` com **3 abas**:

| Aba | Papel no Controle de Processos | Colunas / Estrutura |
| :--- | :--- | :--- |
| **`Form_Controle`** | Interface padronizada usada nas reuniões operacionais para registrar novos **FCAs (Fato-Causa-Ação)** sem erros de digitação | Células `C5:C14` com validação de dados (listas suspensas para Turno `T1/T2/T3`, Equipamento `EQ_01..EQ_05` e Motivo `M02..M07`) + 3 Botões vinculados às macros |
| **`Base_Planos_FCA`** | Repositório estruturado dos Planos de Ação (PDCA / FCA) | Importe os dados iniciais de `../dados_csv/fPlanos_Acao_FCA.csv` (`A1:O21`) |
| **`Base_Rotinas_5S`** | Registro semanal de Auditoria 5S e Agenda de Gestão Diária (Reuniões de Turno, Diárias e Semanais) | Importe os dados iniciais de `../dados_csv/fRotinas_SGL_5S.csv` |

---

## 2. Layout da Aba `Form_Controle`

Configure as células abaixo na aba `Form_Controle` para integração direta com o módulo [`Modulo_Automacao_SGL_Laminacao.bas`](./Modulo_Automacao_SGL_Laminacao.bas):

| Célula Rótulo (`B`) | Célula Entrada (`C`) | Exemplo de Preenchimento |
| :--- | :--- | :--- |
| `B5`: Origem da Rotina | `C5` *(Lista)* | `Reunião Diária SGL`, `Auditoria 5S`, `Análise OEE`, `Kaizen SMED` |
| `B6`: Turno / Gestor (`id_turno`) | `C6` *(Lista)* | `T1`, `T2`, `T3` |
| `B7`: Equipamento (`id_equipamento`) | `C7` *(Lista)* | `EQ_01`, `EQ_02`, `EQ_03`, `EQ_04`, `EQ_05` |
| `B8`: Motivo Associado (`id_motivo`) | `C8` *(Lista)* | `M02`, `M03`, `M04`, `M05`, `M06`, `M07` |
| `B9`: Fato / Desvio Identificado | `C9` *(Texto)* | `Aumento de cobble na partida de CA-60 5,0 mm` |
| `B10`: Causa Raiz (5 Porquês) | `C10` *(Texto)* | `Desgaste na guia de entrada do bloco acabador` |
| `B11`: Ação Proposta (5W2H) | `C11` *(Texto)* | `Padronizar inspeção óptica de guia a cada troca de cilindro` |
| `B12`: Data de Prazo | `C12` *(Data)* | `15/02/2027` |
| `B13`: Investimento Estimado (R\$) | `C13` *(Número)* | `4500` |
| `B14`: Ganho Estimado Mensal (R\$) | `C14` *(Número)* | `32000` |

### Como importar o módulo VBA:
1. No Excel, pressione `ALT + F11` para abrir o Editor do Visual Basic.
2. Clique em **Arquivo > Importar Arquivo...** e selecione `Modulo_Automacao_SGL_Laminacao.bas`.
3. Na aba `Form_Controle`, insira **3 botões** (`#26436C`) e clique com o botão direito > **Atribuir Macro**:
   - **Botão 1:** `Registrar_Novo_Plano_FCA` *(Valida campos obrigatórios, gera código sequencial automático e grava na base)*
   - **Botão 2:** `Atualizar_Status_Planos_FCA` *(Audita prazos vencidos vs. datas de conclusão e contabiliza pendências críticas)*
   - **Botão 3:** `Exportar_Bases_Para_PowerBI` *(Exporta as bases em `.csv` UTF-8 separado por `;` diretamente para `dados_csv/`)*

---

## 3. Papel Estratégico da Automação no Controle de Processos

No ambiente industrial, dados de máquina (produção, paradas, sensores) costumam vir do MES/historiador, mas os **ritos de governança operacional** — auditorias 5S, presença em reuniões de passagem de turno e tratativas de planos de ação (FCA) — frequentemente nascem em planilhas descentralizadas sujeitas a inconsistências. A automação em VBA atua como **camada de integridade na entrada**, garantindo chaves válidas e exportação limpa em UTF-8 para atualização imediata do Power BI.
