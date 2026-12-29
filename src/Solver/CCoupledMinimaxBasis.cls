VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledMinimaxBasis"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Допустимые приращения поля с единичной среднеквадратичной деформацией.
' Первым индексом матриц уравнений служит неизвестная, вторым — уравнение.
Private mBasis() As Double, mPhysical As Long, mFree As Long

' Выделяет ядро кинематических связей отражениями Хаусхолдера и ортонормирует его в тензорной метрике сечения.
Friend Function Prepare(ByVal physical As Long, ByVal gauges As Long, ByRef jacobian() As Double, _
        ByRef metric() As Double, ByRef scales() As Double, Optional ByVal scaleGaugeColumns As Boolean = False) As Boolean
    Dim reflector() As Double, beta() As Double, normal() As Double
    Dim i As Long, j As Long, k As Long, col As Long, pass As Long, dot As Double, norm As Double, initial As Double
    mPhysical = physical: mFree = physical - gauges
    If mFree < 1 Then Exit Function
    ReDim reflector(1 To physical, 1 To gauges), beta(1 To gauges)
    For k = 1 To gauges
        For i = 1 To physical
            reflector(i, k) = jacobian(i, physical + k)
            If scaleGaugeColumns Then reflector(i, k) = reflector(i, k) * scales(i) ' Ядро связей строится в координатах D, как и метрика.
        Next i
    Next k
    For k = 1 To gauges
        norm = 0#
        For i = k To physical: norm = norm + reflector(i, k) ^ 2: Next i
        If norm = 0# Then Exit Function
        norm = Sqr(norm)
        If reflector(k, k) < 0# Then norm = -norm
        reflector(k, k) = reflector(k, k) + norm
        beta(k) = 1# / (norm * reflector(k, k))
        For j = k + 1 To gauges
            dot = 0#
            For i = k To physical: dot = dot + reflector(i, k) * reflector(i, j): Next i
            dot = dot * beta(k)
            For i = k To physical: reflector(i, j) = reflector(i, j) - dot * reflector(i, k): Next i
        Next j
    Next k
    ReDim mBasis(1 To physical, 1 To mFree), normal(1 To physical, 1 To mFree)
    For col = 1 To mFree
        mBasis(gauges + col, col) = 1#
        For k = gauges To 1 Step -1
            dot = 0#
            For i = k To physical: dot = dot + reflector(i, k) * mBasis(i, col): Next i
            dot = dot * beta(k)
            For i = k To physical: mBasis(i, col) = mBasis(i, col) - dot * reflector(i, k): Next i
        Next k
        ' В координатах решателя метрическая матрица равна D*G*D, где D переводит их в физическое поле.
        For j = 1 To physical
            dot = mBasis(j, col) * scales(j)
            For i = 1 To physical: normal(i, col) = normal(i, col) + metric(j, i) * dot: Next i
        Next j
        initial = 0#
        For i = 1 To physical
            normal(i, col) = normal(i, col) * scales(i)
            initial = initial + normal(i, col) * mBasis(i, col)
        Next i
        If initial <= 0# Then Exit Function
        For pass = 1 To 2
            For j = 1 To col - 1
                dot = 0#
                For i = 1 To physical: dot = dot + normal(i, j) * mBasis(i, col): Next i
                For i = 1 To physical
                    mBasis(i, col) = mBasis(i, col) - dot * mBasis(i, j)
                    normal(i, col) = normal(i, col) - dot * normal(i, j)
                Next i
            Next j
        Next pass
        norm = 0#
        For i = 1 To physical: norm = norm + normal(i, col) * mBasis(i, col): Next i
        If norm <= 0.00000000000001 * initial Then Exit Function
        norm = Sqr(norm)
        For i = 1 To physical
            mBasis(i, col) = mBasis(i, col) / norm: normal(i, col) = normal(i, col) / norm
        Next i
    Next col
    Prepare = True
End Function

' Формирует правую проекцию поля и множителя. Строки реакций заполняет левый проектор.
Friend Sub CopyFieldLoadProjection(ByVal strainStep As Double, ByRef projection() As Double)
    Dim gauges As Long, rows As Long, columns As Long, i As Long, j As Long
    gauges = mPhysical - mFree: rows = mPhysical + gauges + 1: columns = mFree + 1
    ReDim projection(1 To rows, 1 To columns)
    For j = 1 To mFree
        For i = 1 To mPhysical: projection(i, j) = strainStep * mBasis(i, j): Next i
    Next j
    projection(rows, columns) = 1#
End Sub

' Переводит касательную в независимые направления. Последние столбцы — реакции связей и множитель нагрузки.
Friend Sub Reduce(ByRef matrix() As Double, ByVal strainStep As Double, ByRef reduced() As Double)
    Dim i As Long, j As Long, row As Long, size As Long, rows As Long, dot As Double
    rows = UBound(matrix, 2): size = mFree + UBound(matrix, 1) - mPhysical
    ReDim reduced(1 To size, 1 To rows)
    For row = 1 To rows
        For j = 1 To mFree
            dot = 0#
            For i = 1 To mPhysical: dot = dot + matrix(i, row) * mBasis(i, j): Next i
            reduced(j, row) = strainStep * dot
        Next j
        For j = mFree + 1 To size: reduced(j, row) = matrix(mPhysical + j - mFree, row): Next j
    Next row
End Sub

' Возвращает полную поправку, включая реакции и множитель нагрузки, для проверки исходными уравнениями.
Friend Sub Expand(ByRef reduced() As Double, ByVal strainStep As Double, ByRef full() As Double)
    Dim i As Long, j As Long, value As Double, size As Long: size = UBound(reduced)
    ReDim full(1 To mPhysical + size - mFree)
    For i = 1 To mPhysical
        value = 0#
        For j = 1 To mFree: value = value + mBasis(i, j) * reduced(j): Next j
        full(i) = strainStep * value
    Next i
    For j = mFree + 1 To size: full(mPhysical + j - mFree) = reduced(j): Next j
End Sub
