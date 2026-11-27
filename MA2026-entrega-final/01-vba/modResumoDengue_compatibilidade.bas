Attribute VB_Name = "modResumoDengue"
Option Explicit

' Etapas 10-11: gera resumo mensal a partir da aba Base_Dados.
' A macro não altera os dados originais.
Public Sub GerarResumoMensalDengue()
    Dim wsBase As Worksheet, wsOut As Worksheet
    Dim ultimaLinha As Long, ultimaColuna As Long
    Dim colData As Long, colEst As Long, colCasos As Long
    Dim colInc As Long, colRt As Long, i As Long
    Dim chave As String, dt As Date
    Dim dict As Object, item As Variant, arr As Variant
    Dim linha As Long, k As Variant

    On Error GoTo TrataErro
    Set wsBase = ThisWorkbook.Worksheets("Base_Dados")
    ultimaLinha = wsBase.Cells(wsBase.Rows.Count, 1).End(xlUp).Row
    ultimaColuna = wsBase.Cells(1, wsBase.Columns.Count).End(xlToLeft).Column

    colData = LocalizarColuna(wsBase, "data_iniSE")
    colEst = LocalizarColuna(wsBase, "casos_est")
    colCasos = LocalizarColuna(wsBase, "casos")
    colInc = LocalizarColuna(wsBase, "p_inc100k")
    colRt = LocalizarColuna(wsBase, "Rt")

    If colData = 0 Or colEst = 0 Or colCasos = 0 Or colInc = 0 Or colRt = 0 Then
        Err.Raise vbObjectError + 100, , "Não foram encontradas todas as colunas necessárias."
    End If

    Set dict = CreateObject("Scripting.Dictionary")
    For i = 2 To ultimaLinha
        If IsDate(wsBase.Cells(i, colData).Value) Then
            dt = CDate(wsBase.Cells(i, colData).Value)
            chave = Format$(dt, "yyyy-mm")
            If Not dict.Exists(chave) Then
                ' 0=casos estimados; 1=casos registrados; 2=soma incidência;
                ' 3=contagem incidência; 4=Rt máximo; 5=semanas
                dict.Add chave, Array(0#, 0#, 0#, 0&, 0#, 0&)
            End If
            arr = dict(chave)
            If IsNumeric(wsBase.Cells(i, colEst).Value) Then arr(0) = arr(0) + CDbl(wsBase.Cells(i, colEst).Value)
            If IsNumeric(wsBase.Cells(i, colCasos).Value) Then arr(1) = arr(1) + CDbl(wsBase.Cells(i, colCasos).Value)
            If IsNumeric(wsBase.Cells(i, colInc).Value) Then
                arr(2) = arr(2) + CDbl(wsBase.Cells(i, colInc).Value)
                arr(3) = arr(3) + 1
            End If
            If IsNumeric(wsBase.Cells(i, colRt).Value) Then
                If CDbl(wsBase.Cells(i, colRt).Value) > arr(4) Then arr(4) = CDbl(wsBase.Cells(i, colRt).Value)
            End If
            arr(5) = arr(5) + 1
            dict(chave) = arr
        End If
    Next i

    Application.DisplayAlerts = False
    On Error Resume Next
    ThisWorkbook.Worksheets("Resumo_Dengue_VBA").Delete
    On Error GoTo TrataErro
    Application.DisplayAlerts = True

    Set wsOut = ThisWorkbook.Worksheets.Add(After:=wsBase)
    wsOut.Name = "Resumo_Dengue_VBA"
    wsOut.Range("A1:G1").Value = Array("Mês", "Casos estimados (soma semanal)", _
        "Casos registrados (soma semanal)", "Incidência média / 100 mil", _
        "Rt máximo", "Semanas com dados", "Indicador")
    linha = 2

    For Each k In dict.Keys
        arr = dict(k)
        wsOut.Cells(linha, 1).Value = DateSerial(CInt(Left$(k, 4)), CInt(Right$(k, 2)), 1)
        wsOut.Cells(linha, 1).NumberFormat = "mmm/yyyy"
        wsOut.Cells(linha, 2).Value = arr(0)
        wsOut.Cells(linha, 3).Value = arr(1)
        If arr(3) > 0 Then wsOut.Cells(linha, 4).Value = arr(2) / arr(3)
        wsOut.Cells(linha, 5).Value = arr(4)
        wsOut.Cells(linha, 6).Value = arr(5)
        If arr(4) > 1 Then
            wsOut.Cells(linha, 7).Value = "Rt acima de 1"
        Else
            wsOut.Cells(linha, 7).Value = "Rt até 1"
        End If
        linha = linha + 1
    Next k

    With wsOut
        .Rows(1).Font.Bold = True
        .Rows(1).AutoFilter
        .Columns("A:G").AutoFit
        .Range("B:C").NumberFormat = "#,##0"
        .Range("D:E").NumberFormat = "0.00"
        .Range("A1:G" & linha - 1).Borders.LineStyle = xlContinuous
    End With
    MsgBox "Resumo mensal criado com " & dict.Count & " meses.", vbInformation
    Exit Sub

TrataErro:
    Application.DisplayAlerts = True
    MsgBox "Erro ao gerar resumo: " & Err.Description, vbExclamation
End Sub

Private Function LocalizarColuna(ByVal ws As Worksheet, ByVal nome As String) As Long
    Dim c As Long, ultima As Long
    ultima = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To ultima
        If LCase$(Trim$(CStr(ws.Cells(1, c).Value))) = LCase$(nome) Then
            LocalizarColuna = c
            Exit Function
        End If
    Next c
    LocalizarColuna = 0
End Function
