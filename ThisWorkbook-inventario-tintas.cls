VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Private Sub Workbook_Open()
    ' --- MOSTRAR FIRMA EN BARRA DE ESTADO ---
    Application.StatusBar = "Firmado por: Gaby Murguia - Automatización de procesos de ciencia de datos"
    
    Call ImportarListaStockTintas
    
    ' --- REFORMATEAR COLUMNA G DE "FCOM-04-01" DESPUÉS DE CARGAR LA TABLA ---
    Dim wsFCOM As Worksheet
    Dim ultimaFilaFCOM As Long
    
    Set wsFCOM = ThisWorkbook.Sheets("FCOM-04-01")
    
    ' Detectar hasta qué fila llegaron los registros reales (usando Columna B y C)
    ultimaFilaFCOM = wsFCOM.Cells(wsFCOM.Rows.Count, "B").End(xlUp).Row
    If wsFCOM.Cells(wsFCOM.Rows.Count, "C").End(xlUp).Row > ultimaFilaFCOM Then
        ultimaFilaFCOM = wsFCOM.Cells(wsFCOM.Rows.Count, "C").End(xlUp).Row
    End If
    
    ' Aplicar Arial 12, Negritas, centrado y orientación normal desde G5 hasta el final
    If ultimaFilaFCOM >= 5 Then
        With wsFCOM.Range("G5:G" & ultimaFilaFCOM)
            .Font.Name = "Arial"
            .Font.Size = 12
            .Font.Bold = True
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Orientation = 0 ' Orientación normal (horizontal)
        End With
    End If
End Sub

Private Sub Workbook_Activate()
    ' Muestra tu firma cada vez que entres o regreses a este archivo
    Application.StatusBar = "Firmado por: Gaby Murguia - Automatización de procesos de ciencia de datos"
End Sub

Private Sub Workbook_Deactivate()
    ' Quita la firma al cambiar a cualquier otro libro de Excel abierto
    Application.StatusBar = False
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    ' Limpia la barra de estado al cerrar este archivo
    Application.StatusBar = False
End Sub

