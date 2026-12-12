VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledWallBudget"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' Общий бюджет длительности расчётной операции
' ==========================================================================
' Использует системный Timer без обращений к Excel. Пересечение полуночи
' учитывается для операций короче суток. Истечение не означает разрушение.

Private mReady As Boolean, mCounting As Boolean, mStart As Double, mElapsed As Double, mSeconds As Double
Private mLimitComment As String

' Фиксирует общий предел один раз; уже начатая операция не продлевается.
Friend Sub Initialize(ByVal MaximumSeconds As Double, Optional ByVal parent As CCoupledWallBudget = Nothing, _
        Optional ByVal startImmediately As Boolean = True)
    If mReady Then Err.Raise 5, "CCoupledWallBudget", "Начатый бюджет времени не изменяется."
    If MaximumSeconds <> MaximumSeconds Then Err.Raise 5, "CCoupledWallBudget", "Предел времени содержит неопределённое число."
    If MaximumSeconds <= 0# Or MaximumSeconds >= 86400# Then Err.Raise 5, "CCoupledWallBudget", "Предел времени должен быть положительным и меньше суток."
    mStart = Timer: mSeconds = MaximumSeconds
    mLimitComment = "Лимит " & CStr(MaximumSeconds) & " с"
    If Not parent Is Nothing Then
        Dim remaining As Double: remaining = parent.SecondsRemainingAt(mStart)
        If remaining <= mSeconds Then mSeconds = remaining: mLimitComment = parent.LimitComment
    End If
    mReady = True: mCounting = startImmediately
End Sub

' Начинает очередной этап с сохранением времени уже выполненных этапов.
Friend Sub ResumeCounting()
    If Not mReady Then Err.Raise 5, "CCoupledWallBudget", "Подготовьте бюджет времени."
    If mCounting Then Exit Sub
    mStart = Timer: mCounting = True
End Sub

' Останавливает отсчёт между этапами, сохраняя израсходованный срок.
Friend Sub SuspendCounting()
    If Not mCounting Then Exit Sub
    mElapsed = ElapsedSeconds: mCounting = False
End Sub

' Возвращает накопленную длительность расчётных этапов без округления.
Friend Property Get ElapsedSeconds() As Double
    ElapsedSeconds = ElapsedAt(CDbl(Timer))
End Property

' Считает срок дочернего этапа по той же отметке, с которой этап начинает отсчёт.
Friend Function SecondsRemainingAt(ByVal currentSecond As Double) As Double
    SecondsRemainingAt = GeomMax(0#, mSeconds - ElapsedAt(currentSecond))
End Function

Private Function ElapsedAt(ByVal currentSecond As Double) As Double
    If Not mReady Then Err.Raise 5, "CCoupledWallBudget", "Подготовьте бюджет времени."
    ElapsedAt = mElapsed
    If Not mCounting Then Exit Function
    Dim elapsed As Double: elapsed = currentSecond - mStart
    If elapsed < 0# Then elapsed = elapsed + 86400#
    ElapsedAt = ElapsedAt + elapsed
End Function

' Проверяет общий срок до продолжения материальных обновлений или новой пробы.
Friend Sub RequireAvailable()
    If ElapsedSeconds >= mSeconds Then Err.Raise vbObjectError + 1874, "CCoupledWallBudget", _
        "Достигнут предел времени операции. Физический предел сечения этим не подтверждается."
End Sub



' Сообщает истечение срока без исключения, чтобы результат сохранял корректную причину прерывания.
Friend Property Get IsExpired() As Boolean
    IsExpired = (ElapsedSeconds >= mSeconds)
End Property

' Возвращает фактический неизменяемый срок операции для короткого сообщения.
Friend Property Get MaximumSeconds() As Double
    If Not mReady Then Err.Raise 5, "CCoupledWallBudget", "Подготовьте бюджет времени."
    MaximumSeconds = mSeconds
End Property

' Возвращает исходный ограничивающий срок, даже если этапу достался только его остаток.
Friend Property Get LimitComment() As String
    If Not mReady Then Err.Raise 5, "CCoupledWallBudget", "Подготовьте бюджет времени."
    LimitComment = mLimitComment
End Property




