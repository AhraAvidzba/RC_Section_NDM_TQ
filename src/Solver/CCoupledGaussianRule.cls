VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledGaussianRule"
Option Explicit

' ==========================================================================
' Неизменяемые узлы и веса Гаусса–Лежандра на единичном интервале
' ==========================================================================
' Пятиузловое правило вычисляется по замкнутой формуле. Другие порядки используют
' нули полинома Лежандра и положительные веса; подготовка выполняется один раз.
' Класс не задаёт точность нелинейного интеграла и не меняет закон материала.

Private mReady As Boolean, mOrder As Long
Private mNode() As Double, mWeight() As Double

' Готовит правило порядка1..15; ограниченные итерации относятся только к корням полинома.
Friend Sub Initialize(ByVal order As Long)
    If mReady Then Err.Raise 5, "CCoupledGaussianRule", "Подготовленное правило Гаусса неизменяемо."
    If order < 1 Or order > 15 Then Err.Raise 5, "CCoupledGaussianRule", "Порядок правила Гаусса должен быть от1 до15."
    mOrder = order: ReDim mNode(1 To order): ReDim mWeight(1 To order)
    If order = 5 Then
        PrepareFive
    Else
        PrepareRoots
    End If
    Dim i As Long, total As Double
    For i = 1 To order
        If mNode(i) <= 0# Or mNode(i) >= 1# Or mWeight(i) <= 0# Then Err.Raise 5, "CCoupledGaussianRule", _
            "Не удалось подготовить положительное правило Гаусса внутри интервала."
        total = total + mWeight(i)
    Next i
    If Abs(total - 1#) > 0.00000000000004 Then Err.Raise 5, "CCoupledGaussianRule", "Веса правила Гаусса не сохраняют длину интервала."
    mReady = True
End Sub

' Возвращает готовность только после проверки узлов и полной длины интервала.
Friend Property Get IsReady() As Boolean
    IsReady = mReady
End Property

' Возвращает число узлов подготовленного правила.
Friend Property Get order() As Long
    order = mOrder
End Property

' Возвращает одну координату внутри единичного интервала без выдачи изменяемого массива.
Friend Property Get UnitNode(ByVal index As Long) As Double
    RequireIndex index
    UnitNode = mNode(index)
End Property

' Возвращает положительный вес того же узла.
Friend Property Get UnitWeight(ByVal index As Long) As Double
    RequireIndex index
    UnitWeight = mWeight(index)
End Property

' Копирует подготовленное правило в динамические массивы вызывающего кода.
Friend Sub CopyUnitRule(ByRef node() As Double, ByRef weight() As Double)
    If Not mReady Then Err.Raise 5, "CCoupledGaussianRule", "Подготовьте правило Гаусса."
    node = mNode: weight = mWeight
End Sub

' Вычисляет пять узлов и весов по замкнутой формуле с симметричным заполнением.
Private Sub PrepareFive()
    Dim innerNode As Double, outerNode As Double, radical As Double
    radical = 2# * Sqr(10# / 7#)
    outerNode = Sqr(5# + radical) / 3#: innerNode = Sqr(5# - radical) / 3#
    mNode(1) = 0.5 * (1# - outerNode): mNode(5) = 1# - mNode(1)
    mNode(2) = 0.5 * (1# - innerNode): mNode(4) = 1# - mNode(2)
    mNode(3) = 0.5
    radical = 13# * Sqr(70#)
    mWeight(1) = (322# - radical) / 1800#: mWeight(5) = mWeight(1)
    mWeight(2) = (322# + radical) / 1800#: mWeight(4) = mWeight(2)
    mWeight(3) = 64# / 225#
End Sub

' Находит симметричные нули полинома; переменная z относится к интервалу[-1;1].
Private Sub PrepareRoots()
    Dim i As Long, iteration As Long, z As Double, nextZ As Double, value As Double, derivative As Double
    Dim converged As Boolean, weight As Double
    For i = 1 To (mOrder + 1) \ 2
        z = Cos(GEOM_PI * (i - 0.25) / (mOrder + 0.5)): converged = False
        For iteration = 1 To 32
            EvaluateLegendre mOrder, z, value, derivative
            nextZ = z - value / derivative
            If Abs(nextZ - z) <= 0.000000000000002 Then converged = True
            z = nextZ
            If converged Then Exit For
        Next iteration
        If Not converged Then Err.Raise 5, "CCoupledGaussianRule", "Не удалось найти узел правила Гаусса за ограниченное число итераций."
        EvaluateLegendre mOrder, z, value, derivative
        mNode(i) = 0.5 * (1# - z): mNode(mOrder + 1 - i) = 1# - mNode(i)
        weight = 1# / ((1# - z * z) * derivative * derivative) ' Вес на[0;1] равен половине веса на[-1;1].
        mWeight(i) = weight: mWeight(mOrder + 1 - i) = weight
    Next i
End Sub

' Вычисляет Pn и его производную по трёхчленной рекуррентной формуле, без разностной производной.
Private Sub EvaluateLegendre(ByVal order As Long, ByVal z As Double, ByRef value As Double, ByRef derivative As Double)
    Dim previous As Double, current As Double, nextValue As Double, degree As Long
    previous = 1#: current = z
    For degree = 2 To order
        nextValue = ((2# * degree - 1#) * z * current - (degree - 1#) * previous) / degree
        previous = current: current = nextValue
    Next degree
    value = current
    derivative = order * (z * current - previous) / (z * z - 1#)
End Sub

' Проверяет подготовку и границы массива до чтения узла.
Private Sub RequireIndex(ByVal index As Long)
    If Not mReady Or index < 1 Or index > mOrder Then Err.Raise 5, "CCoupledGaussianRule", "Проверьте подготовку правила Гаусса и номер узла."
End Sub
