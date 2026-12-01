VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledIntegrationError"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' Накопление погрешности интегрирования всех уравнений и шести усилий
' ==========================================================================
' Получает интегралы участков, заранее приведённые к МПа: силовые уравнения,
' уравнения связей с их масштабом и шесть результирующих после деления на A/AL.
' Для каждой новой точки производитель интегралов воспроизводит полную историю.
' Класс не решает НДС, не располагает точки и не определяет физический отказ.

Private mReady As Boolean, mFaulted As Boolean
Private mStates As Long, mComponents As Long, mCells As Long
Private mBudget() As Double
Private mLow() As Double, mHigh() As Double, mError() As Double
Private mLowCorrection() As Double, mHighCorrection() As Double, mErrorCorrection() As Double
Private mCellError() As Double

' Копирует отдельный бюджет дискретизации каждого состояния; число компонент равно числу уравнений плюс шесть усилий.
Friend Sub Initialize(ByVal equationCount As Long, ByRef normalizedBudgets() As Double)
    If mReady Then Err.Raise 5, "CCoupledIntegrationError", "Для другой истории создайте новый оценщик интегрирования."
    On Error GoTo Failed
    If equationCount < 1 Then Err.Raise 5, , "Для оценки интегрирования нужны силовые уравнения."
    If LBound(normalizedBudgets) <> 1 Or UBound(normalizedBudgets) < 1 Then Err.Raise 5, , "Передайте бюджеты всех состояний с индексами от одного."
    Dim state As Long
    For state = 1 To UBound(normalizedBudgets)
        RequireFinite normalizedBudgets(state)
        If normalizedBudgets(state) <= 0# Then Err.Raise 5, , "Бюджет погрешности интегрирования должен быть положительным."
    Next state
    mStates = UBound(normalizedBudgets): mComponents = equationCount + 6
    mBudget = normalizedBudgets
    ReDim mLow(1 To mStates, 1 To mComponents): ReDim mHigh(1 To mStates, 1 To mComponents)
    ReDim mError(1 To mStates, 1 To mComponents): ReDim mCellError(1 To mStates, 1 To mComponents)
    ReDim mLowCorrection(1 To mStates, 1 To mComponents): ReDim mHighCorrection(1 To mStates, 1 To mComponents)
    ReDim mErrorCorrection(1 To mStates, 1 To mComponents)
    mCells = 0: mFaulted = False: mReady = True
    Exit Sub
Failed:
    Dim reason As String: reason = Err.description
    mReady = False
    Err.Raise 5, "CCoupledIntegrationError", "Не удалось подготовить оценку интегрирования: " & reason
End Sub

' Добавляет один участок без взаимного погашения ошибок соседних участков; старший контроль оценивает чувствительность опорного интеграла.
Friend Sub AddNormalizedCell(ByRef coarse() As Double, ByRef reference() As Double, ByRef check() As Double)
    RequireReady
    On Error GoTo Failed
    RequireShape coarse: RequireShape reference: RequireShape check
    Dim state As Long, component As Long
    For component = 1 To mComponents
        For state = 1 To mStates
            RequireFinite coarse(state, component): RequireFinite reference(state, component): RequireFinite check(state, component)
            mCellError(state, component) = Abs(coarse(state, component) - reference(state, component)) + _
                Abs(reference(state, component) - check(state, component)) ' Сумма по участкам не допускает скрытой компенсации ошибок.
        Next state
    Next component
    For component = 1 To mComponents
        For state = 1 To mStates
            Accumulate coarse(state, component), mLow(state, component), mLowCorrection(state, component)
            Accumulate reference(state, component), mHigh(state, component), mHighCorrection(state, component)
            Accumulate mCellError(state, component), mError(state, component), mErrorCorrection(state, component)
        Next state
    Next component
    mCells = mCells + 1
    Exit Sub
Failed:
    Dim reason As String: reason = Err.description
    mFaulted = True ' Частично обработанный либо непригодный участок исключает выдачу положительного результата.
    Err.Raise 5, "CCoupledIntegrationError", "Не удалось оценить участок интегрирования: " & reason
End Sub

' Возвращает наибольшее отношение индикатора к бюджету по всей истории и всем компонентам.
' Это индикатор дискретизации, не коэффициент запаса и не строгая граница ошибки непрерывного решения.
Friend Function MaximumRatio(ByRef worstState As Long, ByRef worstComponent As Long) As Double
    RequireData
    worstState = 1: worstComponent = 1
    Dim state As Long, component As Long, ratio As Double
    For component = 1 To mComponents
        For state = 1 To mStates
            ratio = mError(state, component) / mBudget(state)
            If ratio > MaximumRatio Then
                MaximumRatio = ratio: worstState = state: worstComponent = component
            End If
        Next state
    Next component
End Function

' Копирует суммы интегралов и индикаторы; изменение выданных массивов не меняет накопленный результат.
Friend Sub CopyTotals(ByRef coarse() As Double, ByRef reference() As Double, ByRef estimatedError() As Double)
    RequireData
    coarse = mLow: reference = mHigh: estimatedError = mError
End Sub

' Возвращает число полностью обработанных участков без обращения к Excel.
Friend Property Get CellCount() As Long
    RequireReady
    CellCount = mCells
End Property

' Суммирует с компенсацией округления; знакопеременные интегралы не теряют малые остатки при накоплении участков.
Private Sub Accumulate(ByVal value As Double, ByRef total As Double, ByRef correction As Double)
    Dim adjusted As Double, updated As Double
    adjusted = value - correction: updated = total + adjusted
    correction = (updated - total) - adjusted: total = updated
End Sub

' Проверяет согласованную матрицу «состояние x компонента» до изменения сумм.
Private Sub RequireShape(ByRef values() As Double)
    If LBound(values, 1) <> 1 Or UBound(values, 1) <> mStates Or LBound(values, 2) <> 1 Or UBound(values, 2) <> mComponents Then _
        Err.Raise 5, "CCoupledIntegrationError", "Число состояний или компонент участка не совпадает с подготовленным оценщиком."
End Sub

' Отсекает NaN и бесконечности; арифметическое переполнение передаётся общему обработчику оценки.
Private Sub RequireFinite(ByVal value As Double)
    Dim zero As Double
    If value <> value Then Err.Raise 5, "CCoupledIntegrationError", "В интеграле или бюджете получено неопределённое число."
    zero = value - value
    If zero <> 0# Then Err.Raise 5, "CCoupledIntegrationError", "В интеграле или бюджете получено неконечное число."
End Sub

' Исключает чтение неполной либо повреждённой оценки.
Private Sub RequireReady()
    If Not mReady Or mFaulted Then Err.Raise 5, "CCoupledIntegrationError", "Подготовьте пригодный оценщик интегрирования."
End Sub

' Пустая оценка не означает выполненного контроля точности.
Private Sub RequireData()
    RequireReady
    If mCells = 0 Then Err.Raise 5, "CCoupledIntegrationError", "Для контроля точности не обработан ни один участок."
End Sub
