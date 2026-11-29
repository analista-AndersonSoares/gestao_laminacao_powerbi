Attribute VB_Name = "Modulo_Automacao_SGL_Laminacao"
Option Explicit

' ==========================================================================================
' PROJETO: Sistema Integrado de Rotinas de Gestao da Laminacao (SGL / SGI)
' MODULO : Automacao de Apontamentos, Auditoria 5S/Agenda e Exportacao para Power BI
' ESCOPO : Controle de Processos, Apontamentos, Auditoria 5S e Integracao BI
' ==========================================================================================
' O QUE ESTE MODULO FAZ:
' 1. Valida e registra novos Planos de Acao (FCA - Fato, Causa, Acao) a partir de formulario
' 2. Valida e registra Auditorias Semanais de Agenda dos Gestores e Checklist 5S
' 3. Calcula automaticamente o Status dos Planos (No Prazo, Atrasado, Concluido)
' 4. Exporta automaticamente as abas de controle para CSV UTF-8 separado por ";" na pasta
'    do Power BI, permitindo integracao direta entre planilhas internas e o Dashboard!
' ==========================================================================================

Private Const PASTA_INTEGRACAO_PBI As String = "\dados_csv\"

' ------------------------------------------------------------------------------------------
' 1. MACRO DE REGISTRO DE PLANO DE ACAO (FCA) COM VALIDACAO DE REGRAS DE NEGOCIO
' ------------------------------------------------------------------------------------------
Public Sub Registrar_Novo_Plano_FCA()
    Dim wsForm As Worksheet
    Dim wsBase As Worksheet
    Dim proximaLinha As Long
    Dim novoId As Long
    Dim codigoFCA As String
    
    On Error GoTo TratamentoErro
    
    Set wsForm = ThisWorkbook.Sheets("Form_Controle")
    Set wsBase = ThisWorkbook.Sheets("Base_Planos_FCA")
    
    ' Validacao de campos obrigatorios antes de gravar
    If Trim(wsForm.Range("C6").Value) = "" Or _
       Trim(wsForm.Range("C7").Value) = "" Or _
       Trim(wsForm.Range("C9").Value) = "" Or _
       Trim(wsForm.Range("C11").Value) = "" Then
        MsgBox "Atencao! Preencha todos os campos obrigatorios do FCA:" & vbCrLf & _
               "- Turno / Gestor Responsavel" & vbCrLf & _
               "- Equipamento da Laminacao" & vbCrLf & _
               "- Fato / Desvio Identificado" & vbCrLf & _
               "- Acao Proposta e Prazo", vbExclamation, "Validacao SGL - Controle de Processos"
        Exit Sub
    End If
    
    If Not IsDate(wsForm.Range("C12").Value) Then
        MsgBox "Informe uma Data de Prazo valida (DD/MM/AAAA).", vbExclamation, "Validacao de Data"
        Exit Sub
    End If
    
    Application.ScreenUpdating = False
    
    proximaLinha = wsBase.Cells(wsBase.Rows.Count, "A").End(xlUp).Row + 1
    novoId = proximaLinha - 1
    codigoFCA = "FCA-" & Format(novoId, "000")
    
    With wsBase
        .Cells(proximaLinha, 1).Value = novoId                         ' id_acao
        .Cells(proximaLinha, 2).Value = codigoFCA                      ' codigo_fca
        .Cells(proximaLinha, 3).Value = Format(Date, "yyyy-mm-dd")     ' data_abertura
        .Cells(proximaLinha, 4).Value = Format(CDate(wsForm.Range("C12").Value), "yyyy-mm-dd") ' data_prazo
        .Cells(proximaLinha, 5).Value = ""                             ' data_conclusao
        .Cells(proximaLinha, 6).Value = wsForm.Range("C6").Value       ' id_turno
        .Cells(proximaLinha, 7).Value = wsForm.Range("C7").Value       ' id_equipamento
        .Cells(proximaLinha, 8).Value = wsForm.Range("C8").Value       ' id_motivo
        .Cells(proximaLinha, 9).Value = wsForm.Range("C5").Value       ' origem_rotina
        .Cells(proximaLinha, 10).Value = wsForm.Range("C9").Value      ' fato_desvio
        .Cells(proximaLinha, 11).Value = wsForm.Range("C10").Value     ' causa_raiz
        .Cells(proximaLinha, 12).Value = wsForm.Range("C11").Value     ' acao_proposta
        .Cells(proximaLinha, 13).Value = "Em Andamento"                ' status_acao
        .Cells(proximaLinha, 14).Value = Val(wsForm.Range("C13").Value) ' investimento_brl
        .Cells(proximaLinha, 15).Value = Val(wsForm.Range("C14").Value) ' ganho_estimado_mes_brl
    End With
    
    ' Limpar campos do formulario mantendo listas suspensas
    wsForm.Range("C9:C14").ClearContents
    Application.ScreenUpdating = True
    
    MsgBox "Plano de Acao " & codigoFCA & " registrado com sucesso na base SGL!", _
           vbInformation, "Controle SGL - Laminacao"
    Exit Sub

TratamentoErro:
    Application.ScreenUpdating = True
    MsgBox "Erro ao registrar FCA: " & Err.Description, vbCritical, "Erro VBA"
End Sub

' ------------------------------------------------------------------------------------------
' 2. MACRO DE AUDITORIA AUTOMATICA DE PRAZOS E FAROL DOS PLANOS DE ACAO
' ------------------------------------------------------------------------------------------
Public Sub Atualizar_Status_Planos_FCA()
    Dim wsBase As Worksheet
    Dim ultimaLinha As Long
    Dim i As Long
    Dim dtPrazo As Date
    Dim strConclusao As String
    Dim dtConclusao As Date
    Dim qtdAtrasados As Long
    
    Set wsBase = ThisWorkbook.Sheets("Base_Planos_FCA")
    ultimaLinha = wsBase.Cells(wsBase.Rows.Count, "A").End(xlUp).Row
    qtdAtrasados = 0
    
    Application.ScreenUpdating = False
    
    For i = 2 To ultimaLinha
        dtPrazo = CDate(wsBase.Cells(i, 4).Value)
        strConclusao = Trim(CStr(wsBase.Cells(i, 5).Value))
        
        If strConclusao <> "" And IsDate(strConclusao) Then
            dtConclusao = CDate(strConclusao)
            If dtConclusao <= dtPrazo Then
                wsBase.Cells(i, 13).Value = "Concluído no Prazo"
            Else
                wsBase.Cells(i, 13).Value = "Concluído com Atraso"
            End If
        Else
            If Date > dtPrazo Then
                wsBase.Cells(i, 13).Value = "Atrasado"
                qtdAtrasados = qtdAtrasados + 1
            Else
                wsBase.Cells(i, 13).Value = "Em Andamento"
            End If
        End If
    Next i
    
    Application.ScreenUpdating = True
    
    MsgBox "Auditoria de prazos concluida!" & vbCrLf & _
           "Total de planos analisados: " & (ultimaLinha - 1) & vbCrLf & _
           "Planos em atraso exigindo escalonamento na Reuniao Diaria: " & qtdAtrasados, _
           vbInformation, "Auditoria SGL - Agenda dos Gestores"
End Sub

' ------------------------------------------------------------------------------------------
' 3. INTEGRACAO AUTOMATIZADA: EXPORTA RELATORIOS CSV PADRONIZADOS PARA O POWER BI
' ------------------------------------------------------------------------------------------
Public Sub Exportar_Bases_Para_PowerBI()
    Dim pastaDestino As String
    Dim dtInicio As Double
    
    On Error GoTo ErroExportacao
    dtInicio = Timer
    
    ' Atualiza status antes de exportar para garantir integridade no Dashboard
    Call Atualizar_Status_Planos_FCA
    
    pastaDestino = Left(ThisWorkbook.Path, InStrRev(ThisWorkbook.Path, "\") - 1) & PASTA_INTEGRACAO_PBI
    If Dir(pastaDestino, vbDirectory) = "" Then
        pastaDestino = ThisWorkbook.Path & "\"
    End If
    
    ExportarAbaParaCSVUTF8 ThisWorkbook.Sheets("Base_Planos_FCA"), pastaDestino & "fPlanos_Acao_FCA.csv"
    ExportarAbaParaCSVUTF8 ThisWorkbook.Sheets("Base_Rotinas_5S"), pastaDestino & "fRotinas_SGL_5S.csv"
    
    MsgBox "Integracao concluida em " & Format(Timer - dtInicio, "0.00") & "s!" & vbCrLf & _
           "Arquivos atualizados para o Power BI em:" & vbCrLf & pastaDestino & vbCrLf & vbCrLf & _
           "Basta clicar em 'Atualizar' no Power BI Desktop.", _
           vbInformation, "Pipeline Excel -> Power BI (Laminacao)"
    Exit Sub

ErroExportacao:
    MsgBox "Falha na exportacao para o Power BI: " & Err.Description, vbCritical, "Erro de Integracao"
End Sub

' Funcao auxiliar que grava CSV em UTF-8 com separador ";" e virgula decimal (Padrao PT-BR)
Private Sub ExportarAbaParaCSVUTF8(ByVal ws As Worksheet, ByVal caminhoArquivo As String)
    Dim ultLinha As Long, ultCol As Long
    Dim r As Long, c As Long
    Dim linhaTexto As String
    Dim valorCelula As String
    Dim stm As Object
    
    ultLinha = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    ultCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2 ' adTypeText
    stm.Charset = "utf-8"
    stm.Open
    
    For r = 1 To ultLinha
        linhaTexto = ""
        For c = 1 To ultCol
            If IsNumeric(ws.Cells(r, c).Value) And Not IsEmpty(ws.Cells(r, c).Value) And r > 1 And c >= 12 Then
                valorCelula = Replace(CStr(ws.Cells(r, c).Value), ".", ",")
            Else
                valorCelula = Replace(CStr(ws.Cells(r, c).Text), ";", ",")
            End If
            
            If c = 1 Then
                linhaTexto = valorCelula
            Else
                linhaTexto = linhaTexto & ";" & valorCelula
            End If
        Next c
        stm.WriteText linhaTexto & vbCrLf
    Next r
    
    stm.SaveToFile caminhoArquivo, 2 ' adSaveCreateOverWrite
    stm.Close
    Set stm = Nothing
End Sub
