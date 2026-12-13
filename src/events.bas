Option Explicit
'------------funzione per creare menu e icona con bottone-----------------'
Function InitAlphacamAddIn(AcamVersion As Long) As Integer
    Dim frm As Frame
    Set frm = App.Frame
    frm.AddMenuItem2 "Lama Squadratura", "show_Form", acamMenuNEW, "NASCONDI" 'creo nuovo menu e metto li la funzione'
    frm.AddButton frm.CreateButtonBar("Squadratura Lama"), "Saw.bmp", frm.LastMenuCommandID 'creo bottone con icona'
    InitAlphacamAddIn = 1
End Function
'------------funzione che lancia il form (poi la scelta)-------------------'
Function show_Form()
    main.Run
End Function
