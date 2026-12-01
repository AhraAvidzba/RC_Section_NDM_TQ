VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledIntegrationGuide"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' Неизменяемое поле для направленного разбиения расчётной квадратуры
' ==========================================================================
' epsilon0 относится к originX/originY; kappaX умножается на y, kappaY — на x.
' Подсказка определяет только размещение интеграционных точек, не материал и не
' критерий прочности. Разбиение само по себе не является оценкой погрешности.

Private mReady As Boolean, mDepth As Long
Private mEpsilon0 As Double, mKappaX As Double, mKappaY As Double
Private mOriginX As Double, mOriginY As Double
Private mPartition As Boolean, mCells() As Double
Private mCellMinX As Double, mCellMinY As Double, mCellMaxX As Double, mCellMaxY As Double

' Сохраняет один конечный набор параметров до подготовки операторов и кэшей.
Friend Sub Initialize(ByVal epsilon0 As Double, ByVal kappaX As Double, ByVal kappaY As Double, _
        ByVal originX As Double, ByVal originY As Double, Optional ByVal maximumDepth As Long = 4)
    If mReady Then Err.Raise 5, "CCoupledIntegrationGuide", "Подсказка квадратуры неизменяема. Создайте новое поле разбиения."
    If Not FiniteValue(epsilon0) Or Not FiniteValue(kappaX) Or Not FiniteValue(kappaY) Or _
            Not FiniteValue(originX) Or Not FiniteValue(originY) Then _
        Err.Raise 5, "CCoupledIntegrationGuide", "Поле разбиения квадратуры содержит неконечные деформации или координаты."
    If maximumDepth < 1 Or maximumDepth > 12 Then Err.Raise 5, "CCoupledIntegrationGuide", _
        "Глубина разбиения квадратуры должна быть от 1 до 12."
    mEpsilon0 = epsilon0: mKappaX = kappaX: mKappaY = kappaY
    mOriginX = originX: mOriginY = originY: mDepth = maximumDepth: mReady = True
End Sub

' Подтверждает, что параметры уже заданы и больше не меняются.
Friend Property Get IsReady() As Boolean
    IsReady = mReady
End Property

' Делит только прямоугольник, в котором поле меняет знак; при косой линии
' выбирает направление наибольшего изменения деформации. Предел глубины
' и геометрический допуск исключают бесконечное дробление полосы у границы.
Friend Function TrySplitCell(ByVal minX As Double, ByVal minY As Double, ByVal maxX As Double, _
        ByVal maxY As Double, ByVal depth As Long, ByRef splitAlongX As Boolean, ByRef position As Double) As Boolean
    If Not mReady Then Err.Raise 5, "CCoupledIntegrationGuide", "Подготовьте поле разбиения квадратуры."
    If mPartition Then Exit Function
    If depth >= mDepth Then Exit Function
    If maxX <= minX Or maxY <= minY Then Err.Raise 5, "CCoupledIntegrationGuide", "Участок квадратуры имеет неположительные размеры."
    Dim width As Double, height As Double, centerX As Double, centerY As Double
    width = maxX - minX: height = maxY - minY
    If GeomMin(width, height) <= 4# * GEOM_TOLERANCE Then Exit Function
    centerX = minX + 0.5 * width: centerY = minY + 0.5 * height
    Dim value As Double, halfRange As Double, geometricSlack As Double, slope As Double, low As Double, high As Double
    value = mEpsilon0 + mKappaX * (centerY - mOriginY) + mKappaY * (centerX - mOriginX)
    halfRange = 0.5 * (Abs(mKappaX) * height + Abs(mKappaY) * width)
    geometricSlack = 4# * GEOM_TOLERANCE * (Abs(mKappaX) + Abs(mKappaY)) ' Допуск положения линии, не допускаемая ошибка напряжений.
    If value - halfRange >= -geometricSlack Or value + halfRange <= geometricSlack Then Exit Function
    splitAlongX = (Abs(mKappaY) * width >= Abs(mKappaX) * height)
    If splitAlongX Then
        slope = mKappaY: low = minX: high = maxX: position = centerX
    Else
        slope = mKappaX: low = minY: high = maxY: position = centerY
    End If
    position = position - value / slope ' Нуль поля на средней линии поперечного направления.
    If position <= low + 4# * GEOM_TOLERANCE Or position >= high - 4# * GEOM_TOLERANCE Then _
        position = low + 0.5 * (high - low) ' Косая линия может пересечь только угол; середина сохраняет обе части.
    TrySplitCell = True
End Function

' Отклоняет NaN и бесконечность без изменения допустимых физических деформаций.
Private Function FiniteValue(ByVal value As Double) As Boolean
    If value <> value Then Exit Function
    If Abs(value) > 1.79769313486231E+308 Then Exit Function
    FiniteValue = True
End Function



' Сохраняет неперекрывающееся прямоугольное разбиение всей области интегрирования.
' Площади и пустоты фактического сечения затем обрабатывает общий геометрический компонент.
Friend Sub InitializePartition(ByRef bounds() As Double)
    If mReady Then Err.Raise 5, "CCoupledIntegrationGuide", "Подготовленная квадратура неизменяема. Создайте новое разбиение."
    If LBound(bounds, 1) <> 1 Or LBound(bounds, 2) <> 1 Or (UBound(bounds, 2) <> 4 And UBound(bounds, 2) <> 6) Then Err.Raise 5, "CCoupledIntegrationGuide", _
        "Для разбиения задайте четыре границы и необязательные целые порядки поX/Y."
    Dim count As Long: count = UBound(bounds, 1)
    If count < 1 Or count > 4096 Then Err.Raise 5, "CCoupledIntegrationGuide", "Разбиение квадратуры должно содержать от1 до4096 прямоугольников."
    Dim i As Long, j As Long, k As Long, area As Double, width As Double, height As Double
    Dim lowX As Double, lowY As Double, highX As Double, highY As Double
    lowX = bounds(1, 1): lowY = bounds(1, 2): highX = bounds(1, 3): highY = bounds(1, 4)
    For i = 1 To count
        For k = 1 To UBound(bounds, 2)
            If Not FiniteValue(bounds(i, k)) Then Err.Raise 5, "CCoupledIntegrationGuide", "Границы квадратуры содержат неконечное значение."
        Next k
        If UBound(bounds, 2) = 6 Then
            For k = 5 To 6
                If bounds(i, k) < 4# Or bounds(i, k) > 13# Then Err.Raise 5, "CCoupledIntegrationGuide", "Порядок квадратуры должен быть целым числом от4 до13."
                If bounds(i, k) <> CLng(bounds(i, k)) Then Err.Raise 5, "CCoupledIntegrationGuide", "Порядок квадратуры должен быть целым числом от4 до13."
            Next k
        End If
        width = bounds(i, 3) - bounds(i, 1): height = bounds(i, 4) - bounds(i, 2)
        If width <= 4# * GEOM_TOLERANCE Or height <= 4# * GEOM_TOLERANCE Then Err.Raise 5, "CCoupledIntegrationGuide", _
            "Прямоугольник квадратуры имеет неположительные или слишком малые размеры."
        area = area + width * height
        lowX = GeomMin(lowX, bounds(i, 1)): lowY = GeomMin(lowY, bounds(i, 2))
        highX = GeomMax(highX, bounds(i, 3)): highY = GeomMax(highY, bounds(i, 4))
        For j = 1 To i - 1
            width = GeomMin(bounds(i, 3), bounds(j, 3)) - GeomMax(bounds(i, 1), bounds(j, 1))
            height = GeomMin(bounds(i, 4), bounds(j, 4)) - GeomMax(bounds(i, 2), bounds(j, 2))
            If width > GEOM_TOLERANCE And height > GEOM_TOLERANCE Then Err.Raise 5, "CCoupledIntegrationGuide", _
                "Прямоугольники квадратуры перекрываются."
        Next j
    Next i
    If Abs(area - (highX - lowX) * (highY - lowY)) > 0.000000001 * area Then Err.Raise 5, "CCoupledIntegrationGuide", _
        "Разбиение квадратуры содержит незаполненные промежутки."
    mCells = bounds: mCellMinX = lowX: mCellMinY = lowY: mCellMaxX = highX: mCellMaxY = highY
    mPartition = True: mReady = True
End Sub

' Указывает явное неизменяемое разбиение вместо направляющего аффинного поля.
Friend Property Get HasPartition() As Boolean
    HasPartition = mPartition
End Property

' Копирует границы без выдачи изменяемого внутреннего массива вызывающему коду.
Friend Sub CopyPartition(ByRef bounds() As Double)
    If Not mReady Or Not mPartition Then Err.Raise 5, "CCoupledIntegrationGuide", "Подготовьте явное разбиение квадратуры."
    bounds = mCells
End Sub

' Проверяет привязку разбиения к фактическому габариту до изменения массивов операторов.
Friend Sub ValidateRegionBounds(ByVal minX As Double, ByVal minY As Double, ByVal maxX As Double, ByVal maxY As Double)
    If Not mReady Then Err.Raise 5, "CCoupledIntegrationGuide", "Подготовьте разбиение квадратуры."
    If Not mPartition Then Exit Sub
    If Abs(minX - mCellMinX) > 4# * GEOM_TOLERANCE Or Abs(minY - mCellMinY) > 4# * GEOM_TOLERANCE Or _
            Abs(maxX - mCellMaxX) > 4# * GEOM_TOLERANCE Or Abs(maxY - mCellMaxY) > 4# * GEOM_TOLERANCE Then Err.Raise 5, "CCoupledIntegrationGuide", _
        "Разбиение квадратуры не соответствует габариту бетонного сечения."
End Sub




' Возвращает целые порядки по двум осям; четырёхколоночный план используетGauss5 по обеим осям.
Friend Sub PartitionOrders(ByVal index As Long, ByRef orderX As Long, ByRef orderY As Long)
    If Not mReady Or Not mPartition Then Err.Raise 5, "CCoupledIntegrationGuide", "Подготовьте явное разбиение квадратуры."
    If index < 1 Or index > UBound(mCells, 1) Then Err.Raise 5, "CCoupledIntegrationGuide", "Проверьте номер участка квадратуры."
    orderX = 5: orderY = 5
    If UBound(mCells, 2) = 6 Then orderX = CLng(mCells(index, 5)): orderY = CLng(mCells(index, 6))
End Sub




