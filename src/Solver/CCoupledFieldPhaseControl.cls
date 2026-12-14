VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledFieldPhaseControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Линейная управляющая плоскость физических степеней свободы.
' Геометрический масштаб задаёт владелец тензорной метрики, не закон материала.
Implements ICoupledFieldConstraint
Private mProjection() As Double, mTarget As Double, mReady As Boolean

' Копирует нормаль и уровень; коэффициенты и физическая история не меняются.
Friend Sub Initialize(ByRef projection() As Double, ByVal target As Double)
    If mReady Then Err.Raise 5, "CCoupledFieldPhaseControl", "Управляющая плоскость уже подготовлена."
    If LBound(projection) <> 1 Or UBound(projection) < 1 Or Not IsFiniteDouble(target) Then _
        Err.Raise 5, "CCoupledFieldPhaseControl", "Передайте физическую нормаль и конечный уровень управляющей плоскости."
    Dim i As Long, nonzero As Boolean
    For i = 1 To UBound(projection)
        If Not IsFiniteDouble(projection(i)) Then Err.Raise 5, "CCoupledFieldPhaseControl", "Нормаль содержит неконечный коэффициент."
        If projection(i) <> 0# Then nonzero = True
    Next i
    If Not nonzero Then Err.Raise 5, "CCoupledFieldPhaseControl", "Нормаль управляющей плоскости не может быть нулевой."
    mProjection = projection: mTarget = target: mReady = True
End Sub

' Возвращает невязку в той же единице, что физическая мера поля.
Private Function ICoupledFieldConstraint_Residual(ByRef field() As Double) As Double
    RequireField field
    Dim i As Long, value As Double
    For i = 1 To UBound(field): value = value + mProjection(i) * field(i): Next i
    ICoupledFieldConstraint_Residual = value - mTarget
End Function

' Передаёт независимую копию постоянной производной.
Private Sub ICoupledFieldConstraint_CopyGradient(ByRef field() As Double, ByRef gradient() As Double)
    RequireField field
    gradient = mProjection
End Sub

' Проверяет размер до вычисления дополнительной строки.
Private Sub RequireField(ByRef field() As Double)
    If Not mReady Then Err.Raise 5, "CCoupledFieldPhaseControl", "Управляющая плоскость не подготовлена."
    If LBound(field) <> 1 Or UBound(field) <> UBound(mProjection) Then _
        Err.Raise 5, "CCoupledFieldPhaseControl", "Размер физического поля не совпадает с управляющей плоскостью."
End Sub
