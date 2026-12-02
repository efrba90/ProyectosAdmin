Option Explicit

' Crea una hoja "Liq_EMPxx" por empleado a partir de la hoja "Gastos octubre".
' Los importes aprobados se toman de la columna I, que calcula con las tarifas de "Parámetros":
' Kilometraje siempre a la tarifa de empresa; sin justificante no se paga (salvo km, hoja de ruta).
' Si se cambia una tarifa, volver a ejecutar la macro: borra y regenera las hojas Liq_.

Sub CrearLiquidaciones()
    Dim wsG As Worksheet, wsP As Worksheet, wsL As Worksheet, sh As Worksheet
    Dim ultima As Long, i As Long, j As Long, k As Long, fila As Long
    Dim emps() As String, nEmps As Long, existe As Boolean
    Dim EUR As String
    Dim totDecl As Double, totAprob As Double, nAjustes As Long, filaIni As Long

    EUR = ChrW(8364)   ' símbolo del euro
    Set wsG = ThisWorkbook.Worksheets("Gastos octubre")
    Set wsP = ThisWorkbook.Worksheets("Parámetros")
    Application.Calculate

    ultima = wsG.Cells(wsG.Rows.Count, 1).End(-4162).Row   ' -4162 = xlUp
    If ultima < 2 Then
        MsgBox "No hay gastos en la hoja 'Gastos octubre'.", vbExclamation
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    For i = ThisWorkbook.Worksheets.Count To 1 Step -1
        If Left(ThisWorkbook.Worksheets(i).Name, 4) = "Liq_" Then ThisWorkbook.Worksheets(i).Delete
    Next i
    Application.DisplayAlerts = True

    ' Lista de empleados sin repetir, ordenada
    nEmps = 0
    ReDim emps(1 To ultima)
    For i = 2 To ultima
        existe = False
        For j = 1 To nEmps
            If emps(j) = CStr(wsG.Cells(i, 3).Value) Then existe = True: Exit For
        Next j
        If Not existe And CStr(wsG.Cells(i, 3).Value) <> "" Then
            nEmps = nEmps + 1
            emps(nEmps) = CStr(wsG.Cells(i, 3).Value)
        End If
    Next i
    Dim tmp As String
    For i = 1 To nEmps - 1
        For j = i + 1 To nEmps
            If emps(j) < emps(i) Then tmp = emps(i): emps(i) = emps(j): emps(j) = tmp
        Next j
    Next i

    For k = 1 To nEmps
        Set wsL = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        wsL.Name = "Liq_" & emps(k)

        wsL.Range("A1").Value = "Liquidación de gastos · " & wsG.Name
        wsL.Range("A1").Font.Bold = True
        wsL.Range("A1").Font.Size = 14
        wsL.Range("A3").Value = "Empleado:"
        wsL.Range("B3").Value = emps(k)
        wsL.Range("A4").Value = "Departamento:"
        wsL.Range("A5").Value = "Tarifa km aplicada (" & EUR & "/km):"
        wsL.Range("B5").Value = wsP.Range("B2").Value
        wsL.Range("A6").Value = "Generado el:"
        wsL.Range("B6").Value = Now
        wsL.Range("B6").NumberFormat = "dd/mm/yyyy hh:mm"
        wsL.Range("A3:A6").Font.Bold = True

        fila = 8
        wsL.Range("A8:H8").Value = Array("ID", "Fecha", "Tipo de gasto", "Km", "Declarado (" & EUR & ")", "Justificante", "Aprobado (" & EUR & ")", "Motivo ajuste")
        wsL.Range("A8:H8").Font.Bold = True
        wsL.Range("A8:H8").Interior.Color = RGB(221, 235, 247)
        filaIni = 9
        totDecl = 0: totAprob = 0: nAjustes = 0

        For i = 2 To ultima
            If CStr(wsG.Cells(i, 3).Value) = emps(k) Then
                fila = fila + 1
                wsL.Range("B4").Value = wsG.Cells(i, 4).Value
                wsL.Cells(fila, 1).Value = wsG.Cells(i, 1).Value
                wsL.Cells(fila, 2).Value = wsG.Cells(i, 2).Value
                wsL.Cells(fila, 3).Value = wsG.Cells(i, 5).Value
                wsL.Cells(fila, 4).Value = wsG.Cells(i, 6).Value
                wsL.Cells(fila, 5).Value = wsG.Cells(i, 7).Value
                wsL.Cells(fila, 6).Value = wsG.Cells(i, 8).Value
                wsL.Cells(fila, 7).Value = wsG.Cells(i, 9).Value
                wsL.Cells(fila, 8).Value = wsG.Cells(i, 10).Value
                totDecl = totDecl + wsG.Cells(i, 7).Value
                totAprob = totAprob + wsG.Cells(i, 9).Value
                If CStr(wsG.Cells(i, 10).Value) <> "" Then nAjustes = nAjustes + 1
            End If
        Next i
        wsL.Range(wsL.Cells(filaIni, 2), wsL.Cells(fila, 2)).NumberFormat = "dd/mm/yyyy"
        wsL.Range(wsL.Cells(filaIni, 5), wsL.Cells(fila + 1, 5)).NumberFormat = "#,##0.00"
        wsL.Range(wsL.Cells(filaIni, 7), wsL.Cells(fila + 1, 7)).NumberFormat = "#,##0.00"

        fila = fila + 1
        wsL.Cells(fila, 1).Value = "TOTAL"
        wsL.Cells(fila, 5).Value = Round(totDecl, 2)
        wsL.Cells(fila, 7).Value = Round(totAprob, 2)
        wsL.Range(wsL.Cells(fila, 1), wsL.Cells(fila, 8)).Font.Bold = True
        wsL.Range(wsL.Cells(fila, 1), wsL.Cells(fila, 8)).Borders(8).LineStyle = 1   ' 8 = xlEdgeTop

        fila = fila + 2
        wsL.Cells(fila, 1).Value = "TOTAL APROBADO A PAGAR (" & EUR & ")"
        wsL.Cells(fila, 1).Font.Bold = True
        wsL.Cells(fila, 4).Value = Round(totAprob, 2)
        wsL.Cells(fila, 4).NumberFormat = "#,##0.00"
        wsL.Cells(fila, 4).Font.Bold = True
        fila = fila + 1
        wsL.Cells(fila, 1).Value = "Diferencia con lo declarado (" & EUR & ")"
        wsL.Cells(fila, 4).Value = Round(totAprob - totDecl, 2)
        wsL.Cells(fila, 4).NumberFormat = "#,##0.00"

        fila = fila + 2
        wsL.Cells(fila, 1).Value = "Ajustes (" & nAjustes & ")"
        wsL.Cells(fila, 1).Font.Bold = True
        If nAjustes = 0 Then
            wsL.Cells(fila + 1, 1).Value = "Sin ajustes: se aprueba todo lo declarado."
        Else
            fila = fila + 1
            wsL.Range(wsL.Cells(fila, 1), wsL.Cells(fila, 4)).Value = Array("ID", "Motivo", "", "Ajuste (" & EUR & ")")
            wsL.Range(wsL.Cells(fila, 1), wsL.Cells(fila, 4)).Font.Bold = True
            For i = filaIni To filaIni + 200
                If wsL.Cells(i, 1).Value = "TOTAL" Then Exit For
                If CStr(wsL.Cells(i, 8).Value) <> "" Then
                    fila = fila + 1
                    wsL.Cells(fila, 1).Value = wsL.Cells(i, 1).Value
                    wsL.Cells(fila, 2).Value = wsL.Cells(i, 8).Value
                    wsL.Cells(fila, 4).Value = Round(wsL.Cells(i, 7).Value - wsL.Cells(i, 5).Value, 2)
                    wsL.Cells(fila, 4).NumberFormat = "#,##0.00"
                End If
            Next i
        End If

        wsL.Columns("A:H").AutoFit
    Next k

    wsG.Activate
    Application.ScreenUpdating = True
    MsgBox nEmps & " hojas de liquidación creadas (Liq_...).", vbInformation
End Sub
