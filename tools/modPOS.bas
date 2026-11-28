Attribute VB_Name = "modPOS"
Option Explicit

Public Sub NuevoTicket()
    Dim wsCaja As Worksheet
    Set wsCaja = ThisWorkbook.Worksheets("10_Caja")

    wsCaja.Range("E9:F13").ClearContents
    wsCaja.Range("B5").Value = "Público general"
    wsCaja.Range("B6").ClearContents
    wsCaja.Activate
    wsCaja.Range("E9").Select
End Sub

Public Sub CobrarTicket()
    Dim wsCaja As Worksheet
    Dim wsVentas As Worksheet
    Dim wsProductos As Worksheet
    Dim wsVendedores As Worksheet
    Dim tbl As ListObject
    Dim nuevaFila As ListRow
    Dim i As Long
    Dim folio As Long
    Dim fecha As Date
    Dim idCliente As String
    Dim idVendedor As String
    Dim idMetodo As String
    Dim producto As String
    Dim cantidad As Double
    Dim lineas As Long
    Dim v As Variant

    Set wsCaja = ThisWorkbook.Worksheets("10_Caja")
    Set wsVentas = ThisWorkbook.Worksheets("08_Ventas")
    Set wsProductos = ThisWorkbook.Worksheets("03_Productos")
    Set wsVendedores = ThisWorkbook.Worksheets("05_Vendedores")
    Set tbl = wsVentas.ListObjects("Ventas")

    If Len(Trim(CStr(wsCaja.Range("B6").Value))) = 0 Then
        MsgBox "Selecciona un método de pago.", vbExclamation
        Exit Sub
    End If

    If wsCaja.Range("I15").Value <= 0 Then
        MsgBox "Agrega al menos un producto con cantidad.", vbExclamation
        Exit Sub
    End If

    folio = CLng(wsCaja.Range("B2").Value)
    fecha = CDate(wsCaja.Range("B3").Value)
    idCliente = CStr(wsCaja.Range("C5").Value)
    idVendedor = CStr(wsCaja.Range("C4").Value)
    idMetodo = CStr(wsCaja.Range("C6").Value)

    lineas = 0
    For i = 9 To 13
        producto = Trim(CStr(wsCaja.Cells(i, 5).Value))
        If Len(producto) > 0 Then
            cantidad = Val(wsCaja.Cells(i, 6).Value)
            If cantidad > 0 Then
                Set nuevaFila = tbl.ListRows.Add
                With nuevaFila.Range
                    .Cells(1, 1).Value = folio
                    .Cells(1, 2).Value = fecha
                    .Cells(1, 3).Value = idCliente
                    .Cells(1, 4).Value = idVendedor
                    .Cells(1, 5).Value = idMetodo
                    .Cells(1, 6).Value = producto
                    .Cells(1, 7).Value = cantidad
                    .Cells(1, 8).Value = wsCaja.Cells(i, 7).Value
                    .Cells(1, 9).Value = wsCaja.Cells(i, 8).Value
                    .Cells(1, 10).Value = wsCaja.Cells(i, 9).Value
                    .Cells(1, 11).Value = wsCaja.Cells(i, 11).Value
                    v = Application.VLookup(producto, wsProductos.Range("A2:K81"), 2, False)
                    If Not IsError(v) Then .Cells(1, 12).Value = v
                    v = Application.VLookup(producto, wsProductos.Range("A2:K81"), 3, False)
                    If Not IsError(v) Then .Cells(1, 13).Value = v
                    v = Application.VLookup(idVendedor, wsVendedores.Range("A2:B7"), 2, False)
                    If Not IsError(v) Then .Cells(1, 14).Value = v
                    .Cells(1, 15).Value = Month(fecha)
                End With
                lineas = lineas + 1
            End If
        End If
    Next i

    If lineas = 0 Then
        MsgBox "No hay líneas válidas para cobrar.", vbExclamation
        Exit Sub
    End If

    Application.CalculateFull
    ThisWorkbook.RefreshAll
    MsgBox "Ticket " & folio & " registrado con " & lineas & " línea(s).", vbInformation
    NuevoTicket
End Sub

Public Sub ActualizarTablero()
    Application.CalculateFull
    ThisWorkbook.RefreshAll
    MsgBox "Tablero actualizado.", vbInformation
End Sub

Public Sub ExportarTablero()
    Dim ruta As String
    Dim ws As Worksheet

    Set ws = ThisWorkbook.Worksheets("13_Dashboard")
    ruta = ThisWorkbook.Path & "\Tablero_" & Format(Now, "yyyymmdd_hhnnss") & ".pdf"
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=ruta, Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, IgnorePrintAreas:=False, OpenAfterPublish:=True
    MsgBox "Tablero exportado: " & ruta, vbInformation
End Sub
