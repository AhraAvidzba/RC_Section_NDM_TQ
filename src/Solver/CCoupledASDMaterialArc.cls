VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledASDMaterialArc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' Интегральная длина приращения необратимых деформаций задаёт координату прогноза.
Implements ICoupledFieldConstraint
Private mHalfStep As Double

Private mOperators As CCoupledElasticState
Private mStations(-1 To 1) As CCoupledReinforcedResponse
Private mWeight() As Double, mSlope() As Double, mTarget As Double
Private mCount As Long, mWidth As Long

' Сохраняет операторы трёх станций и производные для точек с ненулевой площадью.
Friend Sub Initialize(ByVal operators As CCoupledElasticState, ByVal minus As CCoupledReinforcedResponse, _
        ByVal center As CCoupledReinforcedResponse, ByVal plus As CCoupledReinforcedResponse, ByVal halfStep As Double)
    mHalfStep = halfStep
    Set mOperators = operators
    Set mStations(-1) = minus: Set mStations(0) = center: Set mStations(1) = plus
    mCount = operators.pointCount: mWidth = operators.DegreeCount
    Dim area As Double, length As Double, x As Double, y As Double, weight As Double
    Dim point As Long, degree As Long, component As Long, unit() As Double, slope(1 To 6) As Double
    operators.CopyResultantResidualScales area, length
    ReDim mWeight(1 To mCount), mSlope(1 To 6, 1 To mWidth, 1 To mCount), unit(1 To mWidth)
    For point = 1 To mCount
        operators.point point, x, y, weight: mWeight(point) = weight / (3# * area)
        If weight > 0# Then
            For degree = 1 To mWidth
                unit(degree) = 1#: operators.AxialGradientAtPoint point, unit, slope: unit(degree) = 0#
                For component = 1 To 6: mSlope(component, degree, point) = slope(component): Next component
            Next degree
        End If
    Next point
End Sub

' Задаёт положительный шаг от последней принятой истории.
Friend Sub SetTarget(ByVal increment As Double)
    If increment <= 0# Then Err.Raise 5, , "Для прогноза требуется положительное приращение материальной координаты."
    mTarget = increment
End Sub

' Вычисляет среднеквадратичное приращение и по запросу его градиент по полю.
Friend Function Measure(ByRef field() As Double, ByVal withGradient As Boolean, ByRef gradient() As Double) As Double
    Dim p As Long, s As Long, i As Long, j As Long, strain(1 To 6) As Double, pointGradient(1 To 6) As Double
    Dim value As Double, accumulated As Double, z As Double, w As Double
    If withGradient Then ReDim gradient(1 To mWidth)
    For p = 1 To mCount
        w = mWeight(p)
        If w > 0# Then
            For s = -1 To 1
                z = mHalfStep * s
                mOperators.PointStrainAtStation p, field, z, strain
                value = mStations(s).IrreversibleIncrementSquare(p, strain, withGradient, pointGradient)
                accumulated = accumulated + w * value
                If withGradient And value > 0# Then
                    For i = 1 To 6: pointGradient(i) = w * pointGradient(i): Next i
                    mOperators.AddCentralStrainGradient p, pointGradient, gradient
                    If s <> 0 Then
                        For j = 1 To mWidth
                            gradient(j) = gradient(j) + z * (pointGradient(3) * mSlope(3, j, p) + pointGradient(5) * mSlope(5, j, p) + pointGradient(6) * mSlope(6, j, p))
                        Next j
                    End If
                End If
            Next s
        End If
    Next p
    Measure = Sqr(accumulated)
    If withGradient And Measure > 0# Then
        For j = 1 To mWidth: gradient(j) = gradient(j) / Measure: Next j
    End If
End Function

' Отклонение от заданной длины приращения в пространстве истории.
Private Function ICoupledFieldConstraint_Residual(ByRef field() As Double) As Double
    Dim unused() As Double: ICoupledFieldConstraint_Residual = Measure(field, False, unused) - mTarget
End Function

' Производная ограничения по всем неизвестным сечения.
Private Sub ICoupledFieldConstraint_CopyGradient(ByRef field() As Double, ByRef gradient() As Double)
    Call Measure(field, True, gradient)
End Sub
