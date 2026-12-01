VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledProgressGuard"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' Контроль заметного продвижения при исследовании деформационной ветви
' ==========================================================================
' Сравнивает нагрузку, полное тензорное поле и использование материалов.
' Не определяет разрушение. Уточнение пика/материальной границы исключается;
' новая мера или восстановленная история начинают собственное окно.

Private mSolver As CCoupledNewtonSolver
Private mTolerance As Double, mWindow As Long, mSteps As Long
Private mHasReference As Boolean, mStopped As Boolean
Private mHistoryIndex As Long, mControlRevision As Long
Private mLambda As Double, mMaterialUse As Double, mField() As Double
Private mReason As String, mDetails As String

' Подключает неизменную геометрическую метрику; порог не крупнее заданной точности lambda или 0,1%.
Friend Sub Initialize(ByVal solver As CCoupledNewtonSolver, ByVal tolerance As Double, Optional ByVal window As Long = 8)
    If solver Is Nothing Or tolerance <= 0# Or window < 2 Then _
        Err.Raise 5, "CCoupledProgressGuard", "Для контроля продвижения нужны решатель, положительный допуск и не менее двух шагов."
    Set mSolver = solver
    mTolerance = GeomMin(tolerance, 0.001): mWindow = window
    mHasReference = False: mStopped = False: mSteps = 0
    Erase mField: mReason = vbNullString: mDetails = vbNullString
End Sub

' Наблюдает только принятые исследовательские шаги, сохраняя самостоятельную семантику физических критериев.
Friend Function Observe(ByVal lambda As Double, ByVal materialUse As Double, ByRef field() As Double, _
        ByVal historyIndex As Long, ByVal controlRevision As Long, Optional ByVal deliberateRefinement As Boolean = False) As Boolean
    If mSolver Is Nothing Then Err.Raise 5, "CCoupledProgressGuard", "Контроль продвижения не подготовлен."
    If deliberateRefinement Or materialUse >= 1# - mTolerance Then
        ResetReference lambda, materialUse, field, historyIndex, controlRevision
        Exit Function
    End If
    If Not mHasReference Then
        ResetReference lambda, materialUse, field, historyIndex, controlRevision
        Exit Function
    End If
    If historyIndex <> mHistoryIndex + 1 Or controlRevision <> mControlRevision Then
        ResetReference lambda, materialUse, field, historyIndex, controlRevision
        Exit Function
    End If
    If mStopped Then Observe = True: Exit Function
    mHistoryIndex = historyIndex: mSteps = mSteps + 1
    If mSteps < mWindow Then Exit Function

    Dim zero() As Double: ReDim zero(LBound(field) To UBound(field))
    Dim loadAdvance As Double, fieldAdvance As Double, materialAdvance As Double, fieldLevel As Double
    loadAdvance = Abs(lambda - mLambda) / GeomMax(1#, GeomMax(Abs(lambda), Abs(mLambda)))
    fieldLevel = GeomMax(mSolver.SpatialFieldDistance(zero, field), mSolver.SpatialFieldDistance(zero, mField))
    fieldAdvance = mSolver.SpatialFieldDistance(mField, field) / GeomMax(0.000000000001, fieldLevel)
    materialAdvance = Abs(materialUse - mMaterialUse)
    If loadAdvance < mTolerance And fieldAdvance < mTolerance And materialAdvance < mTolerance Then
        mStopped = True: Observe = True
        mReason = "Продолжение остановлено из-за отсутствия заметного продвижения. Физический предел не установлен."
        mDetails = "Принятых шагов в окне: " & CStr(mWindow) & "; относительное изменение lambda: " & CStr(loadAdvance) & _
            "; относительное изменение тензорного поля: " & CStr(fieldAdvance) & "; изменение использования материала: " & _
            CStr(materialAdvance) & "; порог наблюдения: " & CStr(mTolerance)
        Exit Function
    End If
    ResetReference lambda, materialUse, field, historyIndex, controlRevision
End Function

' Заменяет только численную точку наблюдения; материальная история решателя остаётся неизменной.
Private Sub ResetReference(ByVal lambda As Double, ByVal materialUse As Double, ByRef field() As Double, _
        ByVal historyIndex As Long, ByVal controlRevision As Long)
    mLambda = lambda: mMaterialUse = materialUse: mField = field
    mHistoryIndex = historyIndex: mControlRevision = controlRevision
    mSteps = 0: mHasReference = True: mStopped = False
    mReason = vbNullString: mDetails = vbNullString
End Sub

' Возвращает понятную причину численного останова, не объявляя материал разрушенным.
Friend Property Get reason() As String
    reason = mReason
End Property

' Возвращает измеренные величины окна для воспроизводимой диагностики.
Friend Property Get details() As String
    details = mDetails
End Property




