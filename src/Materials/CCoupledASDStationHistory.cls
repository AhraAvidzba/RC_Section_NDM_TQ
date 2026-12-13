VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledASDStationHistory"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' Снимок принятой истории бетона и арматуры одной станции ASD
' ==========================================================================
' Хранит копии состояния стали и показателей предельных деформаций.
' Динамические буферы и касательная принимающего материала остаются у него.
Private mSource As CCoupledReinforcedResponse, mSourceRevision As Long
Private mConcrete As CCoupledConcreteStateSnapshot
Private mSteel() As Double, mSteelRevisions() As Long
Private mUse() As Double, mPoint() As Long, mConcreteKind As ECoupledPhysicalLimitKind

' Запоминает снимок только один раз. Диапазон стальных точек сохраняется в массивах.
Friend Sub Initialize(ByVal source As CCoupledReinforcedResponse, ByVal sourceRevision As Long, _
        ByVal concrete As CCoupledConcreteStateSnapshot, ByRef steel() As Double, ByRef steelRevisions() As Long, _
        ByRef utilization() As Double, ByRef points() As Long, ByVal concreteKind As ECoupledPhysicalLimitKind)
    If Not mSource Is Nothing Then Err.Raise 5, "CCoupledASDStationHistory", "Снимок станции ASD уже создан."
    If source Is Nothing Or concrete Is Nothing Then Err.Raise 5, "CCoupledASDStationHistory", "Подготовьте материал станции ASD."
    Set mSource = source: mSourceRevision = sourceRevision: Set mConcrete = concrete
    mSteel = steel: mSteelRevisions = steelRevisions
    mUse = utilization: mPoint = points: mConcreteKind = concreteKind
End Sub

' Возвращает исходный материал, пока действует редакция его схемы армирования.
Friend Function Source() As CCoupledReinforcedResponse
    If mSource Is Nothing Then Exit Function
    If mSource.ConfigurationRevision = mSourceRevision Then Set Source = mSource
End Function

' Передаёт неизменяемый снимок бетона и его привязку к владельцу.
Friend Property Get Concrete() As CCoupledConcreteStateSnapshot
    Set Concrete = mConcrete
End Property

' Возвращает редакцию диаграммы, использованную при расчёте этого стержня.
Friend Function SteelRevision(ByVal point As Long) As Long
    SteelRevision = mSteelRevisions(point)
End Function

' Передаёт копии принятых значений для загрузки в независимые буферы.
Friend Sub CopyAcceptedSteel(ByRef steel() As Double, ByRef utilization() As Double, ByRef points() As Long, _
        ByRef concreteKind As ECoupledPhysicalLimitKind)
    steel = mSteel: utilization = mUse: points = mPoint: concreteKind = mConcreteKind
End Sub
