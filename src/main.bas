Option Explicit

Public INFO As infoLAMA
Public GO As Boolean
Public MyDir As String

'------------ squadratura lama ----------------------------------------------------'
Public Function Run()
  '-------------- directory ----------------------------------------'
  MyDir = App.LicomdatPath + "LICOMDIR\VBMacros\Startup\Saw"
  On Error GoTo errore
  '-------------- leggo disegno ------------------------------------'
  Dim drw As Drawing: Set drw = App.ActiveDrawing
  Dim SOLID(5) As Double
  '----- leggo solido o grezzo -------------------------------------'
  If drw.SolidParts.Count > 0 Then
    SOLID(0) = drw.SolidParts(1).minX
    SOLID(1) = drw.SolidParts(1).minY
    SOLID(2) = drw.SolidParts(1).minZ
    SOLID(3) = drw.SolidParts(1).maxX
    SOLID(4) = drw.SolidParts(1).maxY
    SOLID(5) = drw.SolidParts(1).maxZ
  Else
    Dim lyr As Layer, GREZZO As Boolean
    For Each lyr In drw.Layers
        If lyr.Name = "MATERIALE GREZZO" Then
            lyr.Geometries(1).GetFeedExtentXYG SOLID(0), SOLID(1), SOLID(3), SOLID(4)
            SOLID(2) = lyr.Geometries(1).Attribute("LicomUKDMBGeoZLevelBottom")
            SOLID(5) = lyr.Geometries(1).Attribute("LicomUKDMBGeoZLevelTop")
            GREZZO = True
        End If
    Next lyr
    If Not GREZZO Then
        MsgBox ("inserisci solido o grezzo")
        Exit Function
    End If
  End If
  '-------------- carico impostazioni ------------------------------'
  getSettings MyDir, INFO
  On Error GoTo errore
  '--------- APRO FORM ---------------------------------------------'
  GO = False
  impostazioni.VAI.SetFocus
  impostazioni.Show
  '--------- lancio eseguibile -------------------------------------'
  If GO Then
    SquadraLama drw, SOLID, INFO
    On Error GoTo errore
  End If
  
  GoTo fine
errore:
  MsgBox ("errore")
fine:

End Function
'-------------- faccio squadratura ---------------------------------'
Public Function SquadraLama(ByRef drw As Drawing, ByRef SOLID() As Double, INFO As infoLAMA)
  '---------------seleziono utensile = Lama ------------------------'
  App.SelectTool App.LicomdatPath & "LICOMDAT\RTools.Alp\Frese mie\LAMA-160.art"
  '-------------- dichiaro variabili -------------------------------'
  Dim MD As MillData
  Set MD = App.CreateMillData
  Dim lyr As Layer: Set lyr = drw.CreateLayer("LAMA")
  Dim PS As Paths
  Dim PTS As Paths: Set PTS = drw.CreatePathCollection
  Dim P As Path
  '-------------- creo geometrie -----------------------------------'
  If INFO.Pretaglio Then
    'lato 3
    PTS.Add drw.Create2DLine(SOLID(0) - 10, SOLID(1) - INFO.Offset, SOLID(3) + 60, SOLID(1) - INFO.Offset)
    PTS.Add drw.Create2DLine(SOLID(3) + 60, SOLID(1) - INFO.Offset, SOLID(0) - 10, SOLID(1) - INFO.Offset)
    'lato 1
    PTS.Add drw.Create2DLine(SOLID(0) - 10, SOLID(4) + INFO.Offset, SOLID(3) + 60, SOLID(4) + INFO.Offset)
    PTS.Add drw.Create2DLine(SOLID(3) + 60, SOLID(4) + INFO.Offset, SOLID(0) - 10, SOLID(4) + INFO.Offset)
    'lato 2
    PTS.Add drw.Create2DLine(SOLID(3) + INFO.Offset, SOLID(4) + 60, SOLID(3) + INFO.Offset, SOLID(1) - 60)
    PTS.Add drw.Create2DLine(SOLID(3) + INFO.Offset, SOLID(1) - 60, SOLID(3) + INFO.Offset, SOLID(4) + 60)
    'lato 4
    PTS.Add drw.Create2DLine(SOLID(0) - INFO.Offset, SOLID(4) + 60, SOLID(0) - INFO.Offset, SOLID(1) - 60)
    PTS.Add drw.Create2DLine(SOLID(0) - INFO.Offset, SOLID(1) - 60, SOLID(0) - INFO.Offset, SOLID(4) + 60)
  Else
    'lato 3
    PTS.Add drw.Create2DLine(SOLID(0) - 10, SOLID(1) - INFO.Offset, SOLID(3) + 60, SOLID(1) - INFO.Offset)
    'lato 1
    PTS.Add drw.Create2DLine(SOLID(0) - 10, SOLID(4) + INFO.Offset, SOLID(3) + 60, SOLID(4) + INFO.Offset)
    'lato 2
    PTS.Add drw.Create2DLine(SOLID(3) + INFO.Offset, SOLID(4) + 60, SOLID(3) + INFO.Offset, SOLID(1) - 60)
    'lato 4
    PTS.Add drw.Create2DLine(SOLID(0) - INFO.Offset, SOLID(4) + 60, SOLID(0) - INFO.Offset, SOLID(1) - 60)
  End If
  '----------- LUT per posizione lama ------------------------------'
  Dim i As Integer: i = 1
  Dim LUT_Saw() As Variant
  If INFO.Pretaglio Then
    ReDim LUT_Saw(1 To 8)
    LUT_Saw(1) = acamSawHeadLEFT
    LUT_Saw(2) = acamSawHeadRIGHT
    LUT_Saw(3) = acamSawHeadRIGHT
    LUT_Saw(4) = acamSawHeadLEFT
    LUT_Saw(5) = acamSawHeadRIGHT
    LUT_Saw(6) = acamSawHeadLEFT
    LUT_Saw(7) = acamSawHeadLEFT
    LUT_Saw(8) = acamSawHeadRIGHT
  Else
    ReDim LUT_Saw(1 To 4)
    LUT_Saw(1) = acamSawHeadLEFT
    LUT_Saw(2) = acamSawHeadRIGHT
    LUT_Saw(3) = acamSawHeadRIGHT
    LUT_Saw(4) = acamSawHeadLEFT
  End If
  '------------------- setto MillData ------------------------------'
  While i <= PTS.Count
      Set MD = App.CreateMillData
      PTS(i).SetLayer lyr
      PTS(i).ToolInOut = acamOUTSIDE
      PTS(i).Selected = True
      MD.SawOpenEnds = acamSawCUT_ON
      MD.SawHeadPosition = LUT_Saw(i)
      MD.FinalDepth = SOLID(2) - 3
      MD.NumberOfCuts = 1
      MD.OpNo = 0
      MD.OpGroup = 1
      Set PS = MD.Saw
      PTS(i).Selected = False
      i = i + 1
      If INFO.Pretaglio Then
          Set MD = App.CreateMillData
          PTS(i).SetLayer lyr
          PTS(i).ToolInOut = acamOUTSIDE
          PTS(i).Selected = True
          MD.SawOpenEnds = acamSawCUT_ON
          MD.SawHeadPosition = LUT_Saw(i)
          MD.FinalDepth = SOLID(2) / 2
          MD.NumberOfCuts = 1
          MD.OpNo = 0
          MD.OpGroup = 1
          Set PS = MD.Saw
          PTS(i).Selected = False
          i = i + 1
      End If
  Wend
    
End Function
'------------ leggo settaggi generali -----------------------------'
Public Function getSettings(MyDir As String, ByRef INFO As infoLAMA)
    Dim Pin As Integer: Pin = FreeFile()
    Open MyDir + "\DATA" For Input As #Pin
        Dim A() As String: A = Split(Input$(LOF(Pin), #Pin), vbNewLine)
    Close #Pin
    Dim i As Long
    For i = 0 To UBound(A)
        If InStr(A(i), "PRETAGLIO") <> 0 Then
            INFO.Pretaglio = CBool(extractAfter(A(i), "PRETAGLIO = "))
        ElseIf InStr(A(i), "OFF") <> 0 Then
            INFO.Offset = CDbl(Replace(extractAfter(A(i), "OFF = "), ".", ","))
        End If
    Next
End Function

'-------------- aggiorno database con informazioni cambiate ------'
Public Function setSettings(MyDir As String, ByRef INFO As infoLAMA)
    Dim i As Integer
    Dim DATABASE() As String
    ReDim Preserve DATABASE(0)
    DATABASE(0) = "PRETAGLIO = " + CStr(INFO.Pretaglio)
    ReDim Preserve DATABASE(1)
    DATABASE(1) = "OFF = " + CStr(INFO.Offset)
    '------salvo i valori nel database--------------------'
    esporta MyDir + "\DATA", DATABASE()
 End Function
