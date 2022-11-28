Welcome to the excel wiki!
Sub Example5()
'Declara celdafecha como numero entero
Dim celdafecha As Integer
'Declara FechaActual como el dia de hoy
Dim FechaActual As Date
    FechaActual = Date
'Declara ws como hoja de calculo
Dim ws As Worksheet
'Declara FoundCell como Rango
Dim FoundCell As Range
'Le da valor ws como hoja1
Set ws = Worksheets("Hoja1")
'Le da valor a found cell como el valor encontrado con find de la fecha actual
Set FoundCell = ws.Range("A:A").Find(What:=FechaActual)
'A la celda encontrada le da el valor de numero de fila
celdafecha = FoundCell.Row
'Selecciona la Hoja2 donde estarán los datos copiados
        Sheets("Hoja2").Select
'Selecciona el rango a copiar
        Range("B1:C1").Select
'Lo copia
        Selection.Copy
'Selecciona la hoja donde vamos a pegar
        Sheets("Hoja1").Select
'Pega en la celda con la columna encontrada anteriormente
        ws.Cells(celdafecha, 2).Select
        ActiveSheet.Paste
        MsgBox "Copiado y pegado realizado el dia " & celdafecha

End Sub