# Guia da Planilha Automatizada (Excel + VBA) — Controles Internos SGL / Laminação

Este guia explica como montar ou demonstrar na entrevista a **ponte Excel + VBA ➔ Power BI**, cobrindo exatamente o requisito obrigatório da vaga de **Analista de Gestão Jr — Laminação (Grupo SIMEC)**:

> *"Habilidade com Excel + VBA e PowerBI... desenvolvimento de planilhas automatizadas com VBA (Excel + Macros) para apoiar controles internos, como apontamentos, auditorias, planos de ação e checklists, integração de dados entre sistemas (ex: exportação/importação automatizada de relatórios)"*

---

## 1. Estrutura da Pasta de Trabalho (`Controle_Rotinas_SGL_SIMEC.xlsm`)

Crie um arquivo Excel Habilitado para Macros (`.xlsm`) dentro da pasta `excel_vba/` com **3 abas simples**:

| Aba | Papel no Processo da Laminação | Colunas / Estrutura |
| :--- | :--- | :--- |
| **`Form_Controle`** | Tela amigável usada pelos Supervisores/Analista nas reuniões de rotina para abrir um novo **FCA (Fato-Causa-Ação)** | Células `C5:C14` com validação de dados (listas suspensas para Turno `T1/T2/T3`, Equipamento `EQ_01..EQ_05` e Motivo `M02..M07`) + 3 Botões ligados às macros |
| **`Base_Planos_FCA`** | Banco interno dos Planos de Ação (SGL/SGI) | Importe os dados iniciais de `../dados_csv/fPlanos_Acao_FCA.csv` (`A1:O21`) |
| **`Base_Rotinas_5S`** | Registro semanal de Auditoria 5S e Agenda dos Gestores (Reuniões de Turno, Diárias e Semanais) | Importe os dados iniciais de `../dados_csv/fRotinas_SGL_5S.csv` |

---

## 2. Layout Rápido da Aba `Form_Controle`

Configure as células abaixo na aba `Form_Controle` para funcionar direto com o módulo [Modulo_Automacao_SGL_SIMEC.bas](./Modulo_Automacao_SGL_SIMEC.bas):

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

### Como importar o código VBA em 30 segundos:
1. No Excel, pressione `ALT + F11` para abrir o Editor VBA.
2. Clique em **Arquivo > Importar Arquivo...** e selecione `Modulo_Automacao_SGL_SIMEC.bas`.
3. Na aba `Form_Controle`, insira **3 botões (Formas Retangulares)** nas cores SIMEC (`#26436C`) e clique com o botão direito > **Atribuir Macro**:
   - **Botão 1:** `Registrar_Novo_Plano_FCA` *(Valida campos obrigatórios, gera código `FCA-021` automático e grava na tabela)*
   - **Botão 2:** `Atualizar_Status_Planos_FCA` *(Varre prazos vencidos vs. datas de conclusão e conta quantos planos precisam ser cobrados na reunião diária)*
   - **Botão 3:** `Exportar_Bases_Para_PowerBI` *(Converte as abas em `.csv` UTF-8 separado por `;` direto na pasta `dados_csv/` do Power BI!)*

---

## 3. Como falar dessa automação na entrevista da SIMEC

> *"Na rotina de laminação, os dados de máquina (produção, paradas, pirômetros) costumam vir do sistema industrial/MES ou banco de dados, mas a **governança SGL/SGI** — como auditoria 5S, presença nas reuniões de turno e acompanhamento de planos de ação (FCA) — muitas vezes nasce no Excel e sofre com erros de digitação ou arquivos espalhados. Por isso criei uma planilha padronizada com **validação em VBA** que bloqueia cadastros incompletos, audita prazos atrasados automaticamente e **exporta os relatórios limpos em CSV UTF-8 com 1 clique** direto para o diretório que alimenta o Power BI."*
