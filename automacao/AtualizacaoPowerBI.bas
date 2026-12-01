Attribute VB_Name = "AtualizacaoPowerBI"
'===========================================================================
' Atualização semanal dos dados do Power BI
' Botão "ATUALIZAR DADOS POWER BI" na aba Capa chama AtualizarDadosPowerBI.
'
' - Período: aba "Automação" (B4 = início, B5 = fim). Se vazio, usa a semana
'   corrente: segunda 00:00 até domingo 23:59.
' - Pasta da automação: aba "Automação" B3 (padrão C:\AutomacaoGMA).
' - Roda o Python em segundo plano (janela oculta, navegador headless),
'   lê o resultado.tsv e grava os valores na coluna do mês de cada aba.
' - Log de cada aba fica na aba "Automação".
'===========================================================================
Option Explicit

Private Const ABA_CTRL As String = "Automação"

Public Sub AtualizarDadosPowerBI()
    Dim wsC As Worksheet, pasta As String, dIni As Date, dFim As Date
    Set wsC = GarantirAbaControle()

    pasta = Trim$(CStr(wsC.Range("B3").Value))
    If pasta = "" Then pasta = "C:\AutomacaoGMA"
    If Right$(pasta, 1) = "\" Then pasta = Left$(pasta, Len(pasta) - 1)
    If Dir(pasta & "\atualizar.py") = "" Then
        MsgBox "Não encontrei " & pasta & "\atualizar.py" & vbCrLf & _
               "Ajuste o caminho na aba '" & ABA_CTRL & "' (célula B3).", vbExclamation
        Exit Sub
    End If

    ' Padrão: segunda-feira da semana atual 00:00 até hoje (agora).
    ' Clique numa segunda-feira fecha a semana anterior (seg 00:00 a dom 23:59).
    If Weekday(Date, vbMonday) = 1 Then
        dIni = Date - 7: dFim = Date - 1
    Else
        dIni = Date - Weekday(Date, vbMonday) + 1
        dFim = Date
    End If
    If IsDate(wsC.Range("B4").Value) Then dIni = CDate(wsC.Range("B4").Value)
    If IsDate(wsC.Range("B5").Value) Then dFim = CDate(wsC.Range("B5").Value)

    If MsgBox("Atualizar dados do Power BI (acumulado do mês) até:" & vbCrLf & _
              "Semana de referência: " & Format(dIni, "dd/mm/yyyy") & " 00:00  até  " & _
              IIf(dFim >= Date, "agora (" & Format(Now, "dd/mm/yyyy hh:nn") & ")", Format(dFim, "dd/mm/yyyy") & " 23:59") & " ?" & vbCrLf & vbCrLf & _
              "A captura roda em segundo plano e pode levar alguns minutos.", _
              vbQuestion + vbYesNo, "Atualização Power BI") <> vbYes Then Exit Sub

    Dim saida As String, cmd As String, sh As Object, rc As Long
    saida = Environ$("TEMP") & "\resultado_gma_" & Format(Now, "yyyymmdd_hhnnss") & ".tsv"
    cmd = "cmd /c cd /d """ & pasta & """ && python atualizar.py --inicio " & Format(dIni, "yyyy-mm-dd") & _
          " --fim " & Format(dFim, "yyyy-mm-dd") & " --saida """ & saida & """ > """ & pasta & "\ultimo_log.txt"" 2>&1"

    Application.StatusBar = "Capturando dados do Power BI em segundo plano... aguarde."
    Application.Cursor = xlWait
    Set sh = CreateObject("WScript.Shell")
    rc = sh.Run(cmd, 0, True)        ' 0 = janela oculta, True = aguarda terminar
    Application.Cursor = xlDefault
    Application.StatusBar = False

    If Dir(saida) = "" Then
        MsgBox "A captura não gerou resultado. Veja " & pasta & "\ultimo_log.txt", vbCritical
        Exit Sub
    End If

    Dim nOk As Long, nPend As Long, nErr As Long
    AplicarResultado saida, wsC, nOk, nPend, nErr
    wsC.Range("B6").Value = Now
    wsC.Range("B7").Value = Format(dIni, "dd/mm/yyyy") & " 00:00 a " & _
        IIf(dFim >= Date, Format(Now, "dd/mm/yyyy hh:nn"), Format(dFim, "dd/mm/yyyy") & " 23:59")
    ' Datas manuais valem só para UMA execução: limpa para que na próxima
    ' semana o período volte a ser calculado pelo dia do clique.
    wsC.Range("B4:B5").ClearContents

    MsgBox "Atualização concluída." & vbCrLf & _
           "Valores gravados: " & nOk & vbCrLf & _
           "Abas pendentes/sem acesso: " & nPend & vbCrLf & _
           "Erros: " & nErr & vbCrLf & vbCrLf & _
           "Detalhes na aba '" & ABA_CTRL & "'.", vbInformation
End Sub

Private Sub AplicarResultado(ByVal arq As String, wsC As Worksheet, nOk As Long, nPend As Long, nErr As Long)
    Dim stm As Object, txt As String, linhas() As String, i As Long, c() As String
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2: stm.Charset = "utf-8": stm.Open: stm.LoadFromFile arq
    txt = stm.ReadText: stm.Close
    linhas = Split(Replace(txt, vbCr, ""), vbLf)

    Dim rLog As Long
    wsC.Range("A10:E2000").ClearContents
    wsC.Range("A10:E10").Value = Array("Data/hora", "Aba", "Status", "Mensagem", "Valor")
    rLog = 11

    Dim ws As Worksheet, col As Long, v As Variant
    For i = 1 To UBound(linhas)
        If Len(linhas(i)) = 0 Then GoTo prox
        c = Split(linhas(i), vbTab)
        If UBound(c) < 7 Then GoTo prox
        Select Case c(0)
        Case "MES", "CEL"
            Set ws = Nothing
            On Error Resume Next: Set ws = ThisWorkbook.Worksheets(c(1)): On Error GoTo 0
            If ws Is Nothing Then
                EscreverLog wsC, rLog, c(1), "ERRO", "Aba não encontrada", "": nErr = nErr + 1
            Else
                v = ConverterValor(c(5))
                If c(0) = "MES" Then
                    col = ColunaDoMes(ws, c(3))
                    If Val(c(4)) <> 0 And Val(c(4)) <> AnoDaPlanilha() Then
                        EscreverLog wsC, rLog, c(1), "IGNORADO", c(3) & "/" & c(4) & " pertence a outra planilha anual (esta é " & AnoDaPlanilha() & ")", c(5)
                        col = -1
                    End If
                    If col = -1 Then
                        ' já registrado
                    ElseIf col = 0 Then
                        EscreverLog wsC, rLog, c(1), "ERRO", "Coluna do mês " & c(3) & " não encontrada", "": nErr = nErr + 1
                    ElseIf ws.Cells(CLng(c(2)), col).HasFormula Then
                        EscreverLog wsC, rLog, c(1), "IGNORADO", "Célula " & ws.Cells(CLng(c(2)), col).Address(0, 0) & " tem fórmula", c(5)
                    Else
                        ws.Cells(CLng(c(2)), col).Value = v: nOk = nOk + 1
                    End If
                Else
                    ws.Range(c(4)).Value = v: nOk = nOk + 1
                End If
            End If
        Case "LOG"
            EscreverLog wsC, rLog, c(1), c(6), c(7), ""
            If c(6) = "PENDENTE" Or c(6) = "SEM_ACESSO" Then nPend = nPend + 1
            If c(6) = "ERRO" Then nErr = nErr + 1
        End Select
prox:
    Next i
End Sub

Private Function ConverterValor(ByVal s As String) As Variant
    Dim d As Double
    If s Like "*[!0-9.eE+-]*" Or s = "" Then
        ConverterValor = s
    Else
        d = Val(s)              ' Val usa ponto decimal independente da região
        ConverterValor = d
    End If
End Function

Private Function AnoDaPlanilha() As Long
    ' Ano da planilha: aba Automação B8, senão o ano escrito em Capa!A24 (ex.: "Novembro 2026")
    Dim s As String, m As Object
    On Error Resume Next
    s = CStr(ThisWorkbook.Worksheets(ABA_CTRL).Range("B8").Value)
    If Not s Like "####" Then s = CStr(ThisWorkbook.Worksheets("Capa").Range("A24").Value)
    On Error GoTo 0
    Set m = CreateObject("VBScript.RegExp"): m.Pattern = "(20\d\d)"
    If m.Test(s) Then AnoDaPlanilha = CLng(m.Execute(s)(0).SubMatches(0)) Else AnoDaPlanilha = Year(Date)
End Function

Private Function ColunaDoMes(ws As Worksheet, ByVal mes As String) As Long
    Dim r As Long, cc As Long
    For r = 1 To 12
        For cc = 1 To 20
            If UCase$(Trim$(CStr(ws.Cells(r, cc).Value))) = UCase$(mes) Then ColunaDoMes = cc: Exit Function
        Next cc
    Next r
End Function

Private Sub EscreverLog(wsC As Worksheet, r As Long, aba As String, st As String, msg As String, val As String)
    wsC.Cells(r, 1).Value = Now: wsC.Cells(r, 2).Value = aba
    wsC.Cells(r, 3).Value = st: wsC.Cells(r, 4).Value = msg: wsC.Cells(r, 5).Value = val
    r = r + 1
End Sub

Private Function GarantirAbaControle() As Worksheet
    Dim ws As Worksheet
    On Error Resume Next: Set ws = ThisWorkbook.Worksheets(ABA_CTRL): On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = ABA_CTRL
        ws.Range("A1").Value = "AUTOMAÇÃO - ATUALIZAÇÃO POWER BI"
        ws.Range("A3:A7").Value = Application.Transpose(Array("Pasta da automação", "Início manual (opcional, uso único)", "Fim manual (opcional, uso único)", "Última execução", "Período usado"))
        ws.Range("C4").Value = "Vazio = segunda-feira da semana do clique, 00:00"
        ws.Range("C5").Value = "Vazio = dia/hora do clique. As datas manuais são apagadas após cada execução."
        ws.Range("B3").Value = "C:\AutomacaoGMA"
        ws.Range("A8").Value = "Ano da planilha (vazio = ano da Capa!A24)"
    End If
    Set GarantirAbaControle = ws
End Function
