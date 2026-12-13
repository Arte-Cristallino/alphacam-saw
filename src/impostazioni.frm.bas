Option Explicit

'-------- inizializzo form -------------------------------'
Private Sub UserForm_Activate()
    Squadra_Offset.Value = INFO.Offset
    Squadra_Pretaglio.Value = INFO.Pretaglio
End Sub
'--------------- offset ----------------------------------'
Private Sub Squadra_Offset_AfterUpdate()
    INFO.Offset = CDbl(Replace(Squadra_Offset.Value, ".", ","))
End Sub
'------------ pretaglio ----------------------------------'
Private Sub Squadra_Pretaglio_AfterUpdate()
    INFO.Pretaglio = Squadra_Pretaglio.Value
End Sub
'--------- aggiorna impostazioni -------------------------'
Private Sub SALVA_Click()
    main.setSettings MyDir, INFO
End Sub
'-------- vai --------------------------------------------'
Private Sub VAI_Click()
    GO = True
    Me.Hide
End Sub
