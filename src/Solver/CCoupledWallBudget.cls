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

Private mReady As Boolean, mStart As Double, mSeconds As Double

' Фиксирует общий предел один раз; уже начатая операция не продлевается.
Friend Sub Initialize(ByVal MaximumSeconds As Double)
    If mReady Then Err.Raise 5, "CCoupledWallBudget", "Начатый бюджет времени не изменяется."
    If MaximumSeconds <> MaximumSeconds Then Err.Raise 5, "CCoupledWallBudget", "Предел времени содержит неопределённое число."
    If MaximumSeconds <= 0# Or MaximumSeconds >= 86400# Then Err.Raise 5, "CCoupledWallBudget", "Предел времени должен быть положительным и меньше суток."
    mStart = Timer: mSeconds = MaximumSeconds: mReady = True
End Sub

' Возвращает фактическую длительность без округления и переустановки начала.
Friend Property Get ElapsedSeconds() As Double
    If Not mReady Then Err.Raise 5, "CCoupledWallBudget", "Подготовьте бюджет времени."
    ElapsedSeconds = CDbl(Timer) - mStart
    If ElapsedSeconds < 0# Then ElapsedSeconds = ElapsedSeconds + 86400#
End Property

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




