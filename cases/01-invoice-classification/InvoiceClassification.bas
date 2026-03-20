VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Hoja1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Sub ClasificarAlumnos()

' Variables
Dim i As Integer
Dim ultimaFila As Long

' Activar hoja
Sheets("Datos").Activate

ultimaFila = Sheets("Datos").Cells(Rows.Count, 1).End(xlUp).Row
Cells(1, 3) = "Dato"

' Condiciones
For i = 2 To ultimaFila
    If Cells(i, 2) >= 60 Then
        Cells(i, 3) = "Aprobado"
    ElseIf Cells(i, 2) < 60 Then
        Cells(i, 3) = "Desaprobado"
    End If
Next i

MsgBox "Clasificacion completa"
End Sub
