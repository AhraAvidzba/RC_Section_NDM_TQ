VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledDistributedCompression"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements ICoupledFieldConstraint

' Четвёртая степенная средняя текущего сжатия по площади бетона и трём станциям.
' Используется как координата продолжения. Предел по-прежнему проверяется в отдельных материальных точках.
Private mOperators As CCoupledElasticState, mOwner As CCoupledNewtonSolver
Private mStations(-1 To 1) As CCoupledReinforcedResponse
Private mHalfStep As Double, mTarget As Double
Private mPoints() As Long, mWeight() As Double, mWidth As Long, mCount As Long
Private mValue As Double, mField() As Double, mGradient() As Double, mRevision As Long
Private mCached As Boolean, mHasGradient As Boolean

' Сохраняет только бетонные точки, участвующие в интегрировании средних деформаций.
Friend Sub Initialize(ByVal owner As CCoupledNewtonSolver, ByVal operators As CCoupledElasticState, _
        ByVal minus As CCoupledReinforcedResponse, ByVal center As CCoupledReinforcedResponse, _
        ByVal plus As CCoupledReinforcedResponse, ByVal halfStep As Double)
    If owner Is Nothing Or operators Is Nothing Or minus Is Nothing Or center Is Nothing Or plus Is Nothing Or halfStep <= 0# Then _
        Err.Raise 5, "CCoupledDistributedCompression", "Для распределённой меры сжатия требуются три подготовленные станции ASD."
    Dim area As Double, length As Double, count As Long, point As Long, x As Double, y As Double, weight As Double
    operators.CopyResultantResidualScales area, length
    If area <= 0# Then Err.Raise 5, "CCoupledDistributedCompression", "Для средней деформации нужна положительная площадь бетона."
    count = operators.ConcretePointCount
    mCount = 0: mCached = False: mHasGradient = False
    ReDim mPoints(1 To count), mWeight(1 To count)
    For point = 1 To count
        operators.Point point, x, y, weight
        If weight > 0# Then
            mCount = mCount + 1
            mPoints(mCount) = point: mWeight(mCount) = weight / (3# * area)
        End If
    Next point
    If mCount = 0 Then Err.Raise 5, "CCoupledDistributedCompression", "В бетонной квадратуре отсутствуют точки с положительным весом."
    Set mOwner = owner: Set mOperators = operators
    Set mStations(-1) = minus: Set mStations(0) = center: Set mStations(1) = plus
    mHalfStep = halfStep: mWidth = operators.DegreeCount
End Sub

' Задаёт целевую среднюю деформацию. Смена цели не меняет меру пробного поля.
Friend Sub SetTarget(ByVal target As Double)
    mTarget = target
End Sub

' Читает скалярный прогноз без продвижения истории материала.
Friend Function ValueAt(ByRef field() As Double) As Double
    EvaluateMaterial field, False
    ValueAt = mValue
End Function

' Вычисляет меру и производную на одной ревизии трёх принятых историй.
Private Sub EvaluateMaterial(ByRef field() As Double, ByVal withGradient As Boolean)
    Dim i As Long, same As Boolean, revision As Long
    revision = mOwner.AcceptedRevision
    same = mCached And mRevision = revision
    If same Then
        For i = 1 To mWidth
            If field(i) <> mField(i) Then same = False: Exit For
        Next i
    End If
    If same And (Not withGradient Or mHasGradient) Then Exit Sub
    Dim p As Long, point As Long, side As Long, strain(1 To 6) As Double, gradient(1 To 6) As Double
    Dim value As Double, sum As Double, z As Double, weight As Double, coefficient As Double
    If withGradient Then ReDim mGradient(1 To mWidth)
    For p = 1 To mCount
        point = mPoints(p): weight = mWeight(p)
        For side = -1 To 1
            z = mHalfStep * side
            mOperators.PointStrainAtStation point, field, z, strain
            If Not mStations(side).TryReadASDCompressionDrive(point, strain, value, gradient, withGradient) Then _
                Err.Raise 5, "CCoupledDistributedCompression", "Недоступна текущая мера сжатия бетона в точке " & CStr(point) & _
                    " на станции " & CStr(side) & "."
            If value > 0# Then
                coefficient = weight * value ^ 3
                sum = sum + coefficient * value
                If withGradient Then
                    For i = 1 To 6: gradient(i) = coefficient * gradient(i): Next i
                    mOperators.AddStationStrainGradient point, z, gradient, mGradient
                End If
            End If
        Next side
    Next p
    mValue = Sqr(Sqr(sum))
    If withGradient And mValue > 0# Then
        coefficient = mValue ^ 3
        For i = 1 To mWidth: mGradient(i) = mGradient(i) / coefficient: Next i
    End If
    mField = field: mRevision = revision: mCached = True: mHasGradient = withGradient
End Sub

' Возвращает невязку материального уравнения для штатного корректора.
Private Function ICoupledFieldConstraint_Residual(ByRef field() As Double) As Double
    ICoupledFieldConstraint_Residual = ValueAt(field) - mTarget
End Function

' Возвращает производную невязки по степеням свободы сечения.
Private Sub ICoupledFieldConstraint_CopyGradient(ByRef field() As Double, ByRef gradient() As Double)
    EvaluateMaterial field, True
    gradient = mGradient
End Sub
