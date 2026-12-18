VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledASDMeanTension"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements ICoupledFieldConstraint

' Средняя эквивалентная деформация растяжения ASD на выбранной станции, взвешенная по площади бетона.
Private mConcrete As CCoupledConcreteResponse, mOperators As CCoupledElasticState
Private mCrack As Double, mPosition As Double
Private mPoint() As Long, mWeight() As Double, mCount As Long
Private mTarget As Double, mScale As Double, mField() As Double, mGradient() As Double
Private mValue As Double, mCached As Boolean, mHasGradient As Boolean

' Подготавливает точки бетона и нормирует их веса для осреднения деформации растяжения.
Friend Sub Initialize(ByVal concrete As CCoupledConcreteResponse, ByVal operators As CCoupledElasticState, _
        Optional ByVal position As Double = 0#)
    If concrete Is Nothing Or operators Is Nothing Then Err.Raise 5, "CCoupledASDMeanTension", "Для управления по бетону требуются материал и геометрия."
    If Not concrete.HasPrincipalBoundaries Then Err.Raise 5, "CCoupledASDMeanTension", "Материал бетона не поддерживает эквивалентную деформацию ASD."
    Dim p As Long, x As Double, y As Double, area As Double, total As Double
    mCount = 0: mCached = False: mHasGradient = False
    ReDim mPoint(1 To operators.ConcretePointCount): ReDim mWeight(1 To operators.ConcretePointCount)
    For p = 1 To operators.ConcretePointCount
        operators.point p, x, y, area
        If area > 0# Then
            mCount = mCount + 1: mPoint(mCount) = p: mWeight(mCount) = area: total = total + area
        End If
    Next p
    If total <= 0# Then Err.Raise 5, "CCoupledASDMeanTension", "Для средней деформации нужна положительная площадь бетона."
    For p = 1 To mCount: mWeight(p) = mWeight(p) / total: Next p
    Set mConcrete = concrete: Set mOperators = operators: mPosition = position
End Sub

' Читает пробу без продвижения истории. Градиент собирает транспонированный оператор того же сечения.
Friend Function Measure(ByRef field() As Double, ByVal needGradient As Boolean, ByRef gradient() As Double) As Double
    Dim p As Long, c As Long, strain(1 To 6) As Double, weightedGradient(1 To 6) As Double
    Dim tension As Double
    If needGradient Then ReDim gradient(1 To mOperators.DegreeCount)
    For p = 1 To mCount
        mOperators.PointStrainAtStation mPoint(p), field, mPosition, strain
        If Not mConcrete.TryReadASDTensionMeasure(mPoint(p), strain, tension, weightedGradient, needGradient) Then InvalidResponse
        Measure = Measure + mWeight(p) * tension
        If needGradient Then
            For c = 1 To 6: weightedGradient(c) = weightedGradient(c) * mWeight(p): Next c
            mOperators.AddStationStrainGradient mPoint(p), mPosition, weightedGradient, gradient
        End If
    Next p
End Function

' Начинает шаг с заново принятой историей или другим уровнем материальной координаты.
Friend Sub BeginTrial(ByVal target As Double, ByVal rowScale As Double)
    If rowScale <= 0# Then Err.Raise 5, "CCoupledASDMeanTension", "Масштаб управляющего уравнения должен быть положительным."
    mTarget = target: mScale = rowScale: mCached = False: mHasGradient = False
End Sub

' Вычисляет эквивалентную деформацию пробного поля и при необходимости её производную.
Private Sub EvaluateTrial(ByRef field() As Double, ByVal needGradient As Boolean)
    Dim i As Long, same As Boolean
    same = mCached
    If same Then
        For i = 1 To UBound(field)
            If field(i) <> mField(i) Then same = False: Exit For
        Next i
    End If
    If same And (Not needGradient Or mHasGradient) Then Exit Sub
    mValue = Measure(field, needGradient, mGradient)
    mField = field: mHasGradient = needGradient: mCached = True
End Sub

' Возвращает отклонение средней пробной деформации от заданного значения с масштабом уравнения.
Private Function ICoupledFieldConstraint_Residual(ByRef field() As Double) As Double
    EvaluateTrial field, False
    ICoupledFieldConstraint_Residual = (mValue - mTarget) * mScale
End Function

' Копирует производную невязки по степеням свободы с учётом масштаба уравнения.
Private Sub ICoupledFieldConstraint_CopyGradient(ByRef field() As Double, ByRef gradient() As Double)
    Dim i As Long
    EvaluateTrial field, True
    gradient = mGradient
    For i = 1 To UBound(gradient): gradient(i) = gradient(i) * mScale: Next i
End Sub

' Сообщает о недоступном отклике ASD в точке интегрирования.
Private Sub InvalidResponse()
    Err.Raise 5, "CCoupledASDMeanTension", "Не удалось прочитать пробную эквивалентную деформацию растяжения бетона."
End Sub
' Находит начало нисходящей ветви заданной диаграммы растяжения. При плато используется её первая вершина.
Friend Sub ReadCrackingCoordinate(ByVal modulus As Double)
    Dim strain() As Double, stress() As Double, i As Long, peak As Long
    mConcrete.CopyCalibrationPoints False, modulus, strain, stress
    peak = LBound(stress)
    For i = peak + 1 To UBound(stress)
        If stress(i) > stress(peak) Then peak = i
    Next i
    mCrack = strain(peak)
End Sub

' Возвращает эквивалентную деформацию при вершине диаграммы растяжения.
Friend Property Get CrackingCoordinate() As Double
    CrackingCoordinate = mCrack
End Property

' Читает среднюю и наибольшую эквивалентные деформации растяжения из принятого состояния бетона.
Friend Function AcceptedMean(ByRef highest As Double, Optional ByRef governingPoint As Long = 0) As Double
    Dim i As Long, tension As Double, compression As Double
    highest = 0#: governingPoint = 0
    For i = 1 To mCount
        If Not mConcrete.TryReadBufferedASDStrains(mPoint(i), True, tension, compression) Then InvalidResponse
        AcceptedMean = AcceptedMean + mWeight(i) * tension
        If tension > highest Then highest = tension: governingPoint = mPoint(i)
    Next i
End Function
