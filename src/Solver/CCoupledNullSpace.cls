VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledNullSpace"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' Ортогональное дополнение столбцов постоянных линейных связей
' ==========================================================================
' QR с отражениями Хаусхолдера и выбором столбца не образует нормальные
' уравнения. Матрица имеет полный столбцовый ранг; первый индекс — столбец.
' Масштабирование и перестановки учитываются при обеих обратных подстановках.
Private Const MIN_RELATIVE_PIVOT As Double = 0.000000000001
Private mRows As Long, mColumns As Long
Private mQ() As Double, mR() As Double, mScale() As Double, mOrder() As Long

' Подготавливает базис один раз; неудачная подготовка исключает чтение прежнего базиса.
Friend Function Prepare(ByRef columns() As Double, ByVal rowCount As Long, ByVal columnCount As Long) As Boolean
    mRows = 0: mColumns = 0
    Erase mQ: Erase mR: Erase mScale: Erase mOrder
    If columnCount < 1 Or rowCount <= columnCount Then Exit Function
    If LBound(columns, 1) <> 1 Or UBound(columns, 1) <> columnCount Or _
            LBound(columns, 2) <> 1 Or UBound(columns, 2) <> rowCount Then _
        Err.Raise 5, "CCoupledNullSpace", "Размер матрицы связей не совпадает с заданными числами строк и столбцов."
    Dim work() As Double, reflection() As Double
    Dim i As Long, j As Long, k As Long, pivot As Long, index As Long
    Dim value As Double, largest As Double, candidate As Double, norm As Double, alpha As Double
    work = columns
    ReDim mQ(1 To rowCount, 1 To rowCount): ReDim mScale(1 To columnCount): ReDim mOrder(1 To columnCount)
    ReDim reflection(1 To rowCount)
    For i = 1 To rowCount: mQ(i, i) = 1#: Next i
    For j = 1 To columnCount
        For i = 1 To rowCount: mScale(j) = GeomMax(mScale(j), Abs(work(j, i))): Next i
        If mScale(j) = 0# Then Exit Function
        For i = 1 To rowCount: work(j, i) = work(j, i) / mScale(j): Next i
        mOrder(j) = j
    Next j
    For k = 1 To columnCount
        largest = -1#: pivot = k
        For j = k To columnCount
            candidate = 0#
            For i = k To rowCount: candidate = candidate + work(j, i) * work(j, i): Next i
            If candidate > largest Then largest = candidate: pivot = j
        Next j
        If Sqr(GeomMax(largest, 0#)) <= MIN_RELATIVE_PIVOT Then Exit Function
        If pivot <> k Then
            For i = 1 To rowCount
                value = work(k, i): work(k, i) = work(pivot, i): work(pivot, i) = value
            Next i
            index = mOrder(k): mOrder(k) = mOrder(pivot): mOrder(pivot) = index
        End If
        norm = Sqr(largest): alpha = -norm
        If work(k, k) < 0# Then alpha = norm
        For i = k To rowCount: reflection(i) = work(k, i) / norm: Next i
        reflection(k) = reflection(k) - alpha / norm ' Знак исключает вычитание близких чисел в ведущей компоненте.
        value = 0#
        For i = k To rowCount: value = value + reflection(i) * reflection(i): Next i
        value = Sqr(value)
        For i = k To rowCount: reflection(i) = reflection(i) / value: Next i
        For j = k To columnCount
            value = 0#
            For i = k To rowCount: value = value + reflection(i) * work(j, i): Next i
            For i = k To rowCount: work(j, i) = work(j, i) - 2# * reflection(i) * value: Next i
        Next j
        work(k, k) = alpha
        For i = k + 1 To rowCount: work(k, i) = 0#: Next i
        For i = 1 To rowCount
            value = 0#
            For j = k To rowCount: value = value + mQ(j, i) * reflection(j): Next j
            For j = k To rowCount: mQ(j, i) = mQ(j, i) - 2# * value * reflection(j): Next j
        Next i
    Next k
    mR = work: mRows = rowCount: mColumns = columnCount
    Prepare = True
End Function

' Возвращает размер ортогонального дополнения; ноль означает отсутствие подготовленной факторизации.
Friend Property Get Count() As Long
    If mRows > 0 Then Count = mRows - mColumns
End Property

' Копирует ортонормированный базис ядра транспонированной исходной матрицы.
Friend Sub CopyNullBasis(ByRef basis() As Double)
    RequirePrepared
    ReDim basis(1 To Count, 1 To mRows)
    Dim i As Long, j As Long
    For j = 1 To Count
        For i = 1 To mRows: basis(j, i) = mQ(mColumns + j, i): Next i
    Next j
End Sub

' Восстанавливает единичный отражатель одноуравневой факторизации для быстрых проекций.
Friend Sub CopySingleReflector(ByRef vector() As Double)
    RequirePrepared
    If mColumns <> 1 Then Err.Raise 5, "CCoupledNullSpace", "Для одного отражателя нужна одна линейная связь."
    ReDim vector(1 To mRows)
    Dim i As Long
    vector(1) = Sqr(0.5 * (1# - mQ(1, 1)))
    For i = 2 To mRows: vector(i) = -mQ(1, i) / (2# * vector(1)): Next i
End Sub

' Находит коэффициенты проекции в исходных столбцах, учитывая их масштабы и перестановку.
Friend Sub FitColumns(ByRef values() As Double, ByRef coefficients() As Double)
    RequirePrepared
    If LBound(values) <> 1 Or UBound(values) <> mRows Then _
        Err.Raise 5, "CCoupledNullSpace", "Размер проецируемого вектора не совпадает с числом физических координат."
    Dim work() As Double, i As Long, j As Long
    ReDim work(1 To mColumns): ReDim coefficients(1 To mColumns)
    For j = 1 To mColumns
        For i = 1 To mRows: work(j) = work(j) + mQ(j, i) * values(i): Next i
    Next j
    For i = mColumns To 1 Step -1
        For j = i + 1 To mColumns: work(i) = work(i) - mR(j, i) * work(j): Next j
        work(i) = work(i) / mR(i, i)
        coefficients(mOrder(i)) = work(i) / mScale(mOrder(i))
    Next i
End Sub

' Возвращает решение минимальной нормы для транспонированной системы связей без возведения обусловленности в квадрат.
Friend Sub SolveTranspose(ByRef rightHandSide() As Double, ByRef solution() As Double)
    RequirePrepared
    If LBound(rightHandSide) <> 1 Or UBound(rightHandSide) <> mColumns Then _
        Err.Raise 5, "CCoupledNullSpace", "Размер правой части не совпадает с числом линейных связей."
    Dim work() As Double, i As Long, j As Long
    ReDim work(1 To mColumns): ReDim solution(1 To mRows)
    For i = 1 To mColumns
        work(i) = rightHandSide(mOrder(i)) / mScale(mOrder(i))
        For j = 1 To i - 1: work(i) = work(i) - mR(i, j) * work(j): Next j
        work(i) = work(i) / mR(i, i)
    Next i
    For j = 1 To mColumns
        For i = 1 To mRows: solution(i) = solution(i) + mQ(j, i) * work(j): Next i
    Next j
End Sub

' Запрещает использование незавершённой или сброшенной факторизации.
Private Sub RequirePrepared()
    If mRows = 0 Then Err.Raise 5, "CCoupledNullSpace", "Ортогональный базис линейных связей не подготовлен."
End Sub

' Преобразует координаты к ортонормированным колонкам факторизованной матрицы.
' Подстановка учитывает перестановку и масштабирование исходных столбцов.
Friend Sub CopyWhiteningTransform(ByRef transform() As Double)
    RequirePrepared
    Dim column As Long, row As Long, j As Long, work() As Double
    ReDim transform(1 To mColumns, 1 To mColumns), work(1 To mColumns)
    For column = 1 To mColumns
        For row = mColumns To 1 Step -1
            work(row) = 0#
            If row = column Then work(row) = 1#
            For j = row + 1 To mColumns: work(row) = work(row) - mR(j, row) * work(j): Next j
            work(row) = work(row) / mR(row, row)
        Next row
        For row = 1 To mColumns: transform(column, mOrder(row)) = work(row) / mScale(mOrder(row)): Next row
    Next column
End Sub
