VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledASDHistoryCheckpoint"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' Принятый префикс полей и материальные снимки трёх станций ASD
' ==========================================================================
' Снимок работает только с той же редакцией подготовленных операторов и
' с полным точным совпадением последовательности принятого префикса.
Private mOperators As CCoupledElasticState, mOperatorRevision As Long
Private mFields As Collection
Private mStations(-1 To 1) As CCoupledASDStationHistory

' Копирует поля и фиксирует три неизменяемых снимка одной принятой ступени.
Friend Sub Initialize(ByVal operators As CCoupledElasticState, ByVal fields As Collection, _
        ByVal minusSide As CCoupledASDStationHistory, ByVal center As CCoupledASDStationHistory, _
        ByVal plusSide As CCoupledASDStationHistory)
    If Not mOperators Is Nothing Then Err.Raise 5, "CCoupledASDHistoryCheckpoint", "Снимок префикса ASD уже создан."
    If operators Is Nothing Or fields Is Nothing Or minusSide Is Nothing Or center Is Nothing Or plusSide Is Nothing Then _
        Err.Raise 5, "CCoupledASDHistoryCheckpoint", "Для снимка префикса нужны поле и три материальные станции."
    Set mOperators = operators: mOperatorRevision = operators.ConfigurationRevision
    Set mFields = New Collection
    Dim index As Long
    For index = 1 To fields.Count
        mFields.Add fields(index)
    Next index
    Set mStations(-1) = minusSide: Set mStations(0) = center: Set mStations(1) = plusSide
End Sub

' Сверяет все поля в исходном порядке. Сходство последнего поля недостаточно.
Friend Function MatchesPrefix(ByVal operators As CCoupledElasticState, ByVal fields As Collection, ByVal last As Long) As Boolean
    If mFields Is Nothing Or fields Is Nothing Or operators Is Nothing Then Exit Function
    If Not (operators Is mOperators) Or operators.ConfigurationRevision <> mOperatorRevision Then Exit Function
    If last < 1 Or last <> mFields.Count Or last > fields.Count Then Exit Function
    Dim index As Long, degree As Long, stored() As Double, expected() As Double
    For index = 1 To last
        stored = mFields(index): expected = fields(index)
        If LBound(expected) <> LBound(stored) Or UBound(expected) <> UBound(stored) Then Exit Function
        For degree = LBound(stored) To UBound(stored)
            If expected(degree) <> stored(degree) Then Exit Function
        Next degree
    Next index
    MatchesPrefix = True
End Function

' Возвращает неизменяемую историю станции в порядке -1, 0, +1.
Friend Function Station(ByVal side As Long) As CCoupledASDStationHistory
    Set Station = mStations(side)
End Function
