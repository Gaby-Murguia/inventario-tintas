VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Hoja5"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Private Sub bFiltrar_Click()
    Dim wsOrigen As Worksheet
    Dim wsDestino As Worksheet
    Dim ultimaFilaOrigen As Long
    Dim ultimaFilaDestino As Long
    Dim filaOrigen As Long
    Dim filaDestino As Long
    Dim filaInicioDatos As Long
    
    ' 1. CONFIGURACIÓN INICIAL
    Set wsOrigen = Me ' Hace referencia a la misma hoja donde está el botón
    Set wsDestino = ThisWorkbook.Sheets("Listado-Requisiciones")
    filaInicioDatos = 5 ' Fila donde empiezan los datos en ambas hojas (debajo de tus encabezados)
    
    Application.ScreenUpdating = False
    
    ' 2. BORRAR DATOS PREVIOS EN LA HOJA DESTINO A PARTIR DE LA FILA 5
    ultimaFilaDestino = wsDestino.Cells(wsDestino.Rows.Count, "A").End(xlUp).Row
    ' Si la columna A está vacía, revisamos también la columna G por seguridad
    If wsDestino.Cells(wsDestino.Rows.Count, "G").End(xlUp).Row > ultimaFilaDestino Then
        ultimaFilaDestino = wsDestino.Cells(wsDestino.Rows.Count, "G").End(xlUp).Row
    End If
    
    If ultimaFilaDestino >= filaInicioDatos Then
        wsDestino.Rows(filaInicioDatos & ":" & ultimaFilaDestino).Delete Shift:=xlUp
    End If
    
    ' 3. BUSCAR EN TODAS LAS FILAS DE LA HOJA ORIGEN DONDE COLUMNA G > 0
    ultimaFilaOrigen = wsOrigen.Cells(wsOrigen.Rows.Count, "G").End(xlUp).Row
    filaDestino = filaInicioDatos
    
    For filaOrigen = filaInicioDatos To ultimaFilaOrigen
        ' Verificamos que la celda en columna G sea un número y sea mayor a 0
        If IsNumeric(wsOrigen.Cells(filaOrigen, "G").Value) And wsOrigen.Cells(filaOrigen, "G").Value > 0 Then
            
            ' Copiar la fila completa con todo su formato, fórmulas y bordes
            wsOrigen.Rows(filaOrigen).Copy Destination:=wsDestino.Rows(filaDestino)
            
            ' Asegurar que el alto de la fila quede exactamente igual
            wsDestino.Rows(filaDestino).RowHeight = wsOrigen.Rows(filaOrigen).RowHeight
            
            ' Avanzar a la siguiente fila en la hoja destino
            filaDestino = filaDestino + 1
        End If
    Next filaOrigen
    
    ' Limpiar el portapapeles y quitar paginación visual
    Application.CutCopyMode = False
    wsDestino.DisplayPageBreaks = False
    
    Application.ScreenUpdating = True
    
    ' 4. AVISO FINAL AL USUARIO
    If filaDestino = filaInicioDatos Then
        MsgBox "No se encontraron registros con cantidad mayor a cero en la columna G.", vbInformation, "Sin datos"
    Else
        wsDestino.Activate
        wsDestino.Range("A5").Select
        MsgBox "Se copiaron " & (filaDestino - filaInicioDatos) & " registros correctamente.", vbInformation, "Exportación lista"
    End If
End Sub

