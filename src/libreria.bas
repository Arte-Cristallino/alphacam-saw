'------------------- extractAfter ----------------------------------------------------'
Public Function extractAfter(ByVal strMain As String, str As String) As String
    Dim i As Integer, j As Integer, Temp As Variant
    On Error GoTo errhandler:
    i = InStr(1, strMain, str)
    If i = 0 Then GoTo errhandler:
        i = i + Len(str) - 1
        extractAfter = Right(strMain, Len(strMain) - i)
        Exit Function
errhandler:
        'chiave non trovata: testo vuoto (prima qui c'era End, che fermava tutta la macro senza dire niente)
        extractAfter = ""
End Function
'----------------------- str2dou -------------------------------------------------------'
Public Function str2dou(ByVal num As String) As Double
    ' numero scritto con la virgola o con il punto, qualunque siano le impostazioni di Windows
    str2dou = Val(Replace(Trim$(num), ",", "."))
End Function
'------- stampo matrice di stringhe su file  --------------------------------'
Public Function esporta(apri As String, B() As String)
    Dim Pout As Integer: Pout = FreeFile()
    Open apri For Output As #Pout
    For i = 0 To UBound(B)
        Print #Pout, B(i)
    Next
    Close #Pout
End Function
