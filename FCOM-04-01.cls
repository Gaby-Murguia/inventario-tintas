VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Hoja3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Private Sub bFiltrar_Click()
    Dim wsOrigen As Worksheet
    Dim wsListado As Worksheet
    Dim wsHistorial As Worksheet
    Dim hoja As Worksheet
    Dim ultimaFilaOrigen As Long
    Dim ultimaFilaListado As Long
    Dim ultimaFilaHistorial As Long
    Dim filaOrigen As Long
    Dim filaListado As Long
    Dim filaHistorial As Long
    Dim filaInicioHistorial As Long
    Dim filaInicioDatos As Long
    Dim totalRegistros As Long
    Dim nombreProveedor As Variant
    
    On Error GoTo ManejoError
    
    ' 1. CONFIGURACIÓN DE HOJAS
    Set wsOrigen = ThisWorkbook.Sheets("FCOM-04-01")
    Set wsListado = ThisWorkbook.Sheets("Listado-Requisiciones")
    
    For Each hoja In ThisWorkbook.Worksheets
        If InStr(1, LCase(Trim(hoja.Name)), "requisiciones-tintas") > 0 Then
            Set wsHistorial = hoja
            Exit For
        End If
    Next hoja
    
    If wsHistorial Is Nothing Then
        MsgBox "No se encontró la hoja 'Requisiciones-Tintas'. Revisa el nombre en la pestaña.", vbCritical, "Error"
        Exit Sub
    End If
    
    filaInicioDatos = 5
    Application.ScreenUpdating = False
    
    ' =========================================================================
    ' PASO 1: FILTRAR DE "FCOM-04-01" HACIA "Listado-Requisiciones"
    ' =========================================================================
    ultimaFilaListado = wsListado.Cells(wsListado.Rows.Count, "C").End(xlUp).Row
    If ultimaFilaListado >= filaInicioDatos Then
        wsListado.Rows(filaInicioDatos & ":" & ultimaFilaListado).Delete Shift:=xlUp
    End If
    
    ultimaFilaOrigen = wsOrigen.Cells(wsOrigen.Rows.Count, "B").End(xlUp).Row
    If wsOrigen.Cells(wsOrigen.Rows.Count, "C").End(xlUp).Row > ultimaFilaOrigen Then
        ultimaFilaOrigen = wsOrigen.Cells(wsOrigen.Rows.Count, "C").End(xlUp).Row
    End If
    
    filaListado = filaInicioDatos
    
    For filaOrigen = filaInicioDatos To ultimaFilaOrigen
        If Trim(wsOrigen.Cells(filaOrigen, "B").Value) <> "" Or Trim(wsOrigen.Cells(filaOrigen, "C").Value) <> "" Then
            If IsNumeric(wsOrigen.Cells(filaOrigen, "G").Value) And wsOrigen.Cells(filaOrigen, "G").Value > 0 Then
                
                nombreProveedor = wsOrigen.Cells(filaOrigen, "A").MergeArea.Cells(1, 1).Value
                
                wsOrigen.Rows(filaOrigen).Copy Destination:=wsListado.Rows(filaListado)
                With wsListado.Cells(filaListado, "A")
                    .UnMerge
                    .Value = nombreProveedor
                    .Interior.ColorIndex = xlNone
                End With
                wsListado.Rows(filaListado).RowHeight = wsOrigen.Rows(filaOrigen).RowHeight
                
                filaListado = filaListado + 1
            End If
        End If
    Next filaOrigen
    
    totalRegistros = filaListado - filaInicioDatos
    
    If totalRegistros = 0 Then
        Application.CutCopyMode = False
        Application.ScreenUpdating = True
        MsgBox "No se encontraron registros por filtrar...", vbInformation, "Sin resultados"
        Exit Sub
    End If
    
    ' Centrar TODOS los textos y valores de la tabla en "Listado-Requisiciones" (Columnas A a G)
    With wsListado.Range("A" & filaInicioDatos & ":G" & (filaListado - 1))
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
    End With
    
    ' Dibujar bordes normales en la Columna A de "Listado-Requisiciones"
    With wsListado.Range("A" & filaInicioDatos & ":A" & (filaListado - 1)).Borders
        .LineStyle = xlContinuous
        .Weight = xlThin
        .ColorIndex = xlAutomatic
    End With
    
    ' =========================================================================
    ' PASO 2: APILAR EN "Requisiciones-Tintas" Y FORMATEAR COLUMNAS H A J
    ' =========================================================================
    wsHistorial.Rows("5:5000").Hidden = False
    
    ultimaFilaHistorial = wsHistorial.Cells(wsHistorial.Rows.Count, "C").End(xlUp).Row
    If ultimaFilaHistorial < filaInicioDatos Then
        filaHistorial = filaInicioDatos
    Else
        filaHistorial = ultimaFilaHistorial + 1
    End If
    filaInicioHistorial = filaHistorial
    
    ' Copiar las filas ya centradas desde "Listado-Requisiciones" al final del historial
    wsListado.Rows(filaInicioDatos & ":" & (filaListado - 1)).Copy _
        Destination:=wsHistorial.Rows(filaInicioHistorial)
    
    ' Estampar la fecha en la columna H
    With wsHistorial.Range("H" & filaInicioHistorial & ":H" & (filaInicioHistorial + totalRegistros - 1))
        .Value = Date
        .NumberFormat = "dd/mm/yyyy"
    End With
    
    ' Formato base para columnas H y J (Arial 11 normal, fondo blanco, centrado y bordes)
    With wsHistorial.Range("H" & filaInicioHistorial & ":J" & (filaInicioHistorial + totalRegistros - 1))
        .Font.Name = "Arial"
        .Font.Size = 11
        .Font.Bold = False
        .Interior.Color = RGB(255, 255, 255)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Orientation = 0
        With .Borders
            .LineStyle = xlContinuous
            .Weight = xlThin
            .ColorIndex = xlAutomatic
        End With
    End With
    
    ' Formato específico para la Columna I (ENTRADA): Igual que la Columna G (Arial 12, Negritas, centrado)
    With wsHistorial.Range("I" & filaInicioHistorial & ":I" & (filaInicioHistorial + totalRegistros - 1))
        .Font.Name = "Arial"
        .Font.Size = 12
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Orientation = 0
    End With
    
    ' Formato de fecha listo en la columna J (Fecha de Entrada)
    wsHistorial.Range("J" & filaInicioHistorial & ":J" & (filaInicioHistorial + totalRegistros - 1)).NumberFormat = "dd/mm/yyyy"
    
    ' Quitar vista gris de salto de página en "Requisiciones-Tintas" sin cambiar de hoja
    wsHistorial.DisplayPageBreaks = False
    
    ' Activar y dejar seleccionada la hoja "Listado-Requisiciones"
    wsListado.Activate
    ActiveWindow.View = xlNormalView
    wsListado.DisplayPageBreaks = False
    
    Application.CutCopyMode = False
    Application.ScreenUpdating = True
    
    ThisWorkbook.Save
    
    wsListado.Range("A5").Select
    MsgBox "¡Proceso completado correctamente!" & vbCrLf & _
           "Se filtraron " & totalRegistros & " registro(s)'", vbInformation, "Listo"
    Exit Sub

ManejoError:
    Application.ScreenUpdating = True
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "Error de ejecución"
End Sub


