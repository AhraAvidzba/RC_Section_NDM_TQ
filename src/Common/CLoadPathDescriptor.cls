VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CLoadPathDescriptor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' Разбор заданного способа изменения нагрузки
' ==========================================================================
' Преобразует явный выбор LoadPath в зависимость Target(lambda) = Offset + lambda*Base.
' Выбор Auto оставляет решение о траектории вызывающей модели расчёта.
' Отделяет постоянную часть усилий от масштабируемой и сохраняет признаки
' для выбора численного метода, включая осевую силовую траекторию.

Private Const KEY_NONE As String = "None" ' Начальное состояние описателя до назначения нагрузки.
Private Const KEY_AUTO As String = "Auto" ' Общий поиск выбирает и последовательно пробует допустимые способы изменения нагрузки.
Private Const KEY_MX As String = "LambdaMx" ' Масштабируется только пользовательский Mx.
Private Const KEY_MY As String = "LambdaMy" ' Масштабируется только пользовательский My.
Private Const KEY_MXY As String = "LambdaMxy" ' Масштабируется пользовательский вектор Mx/My.
Private Const KEY_N As String = "LambdaN" ' Масштабируется N вместе с моментом от эксцентриситета N.
Private Const KEY_NMXY As String = "LambdaNMxy" ' Масштабируется весь расчётный вектор N/Mx/My.
Private Const KEY_T As String = "LambdaT" ' Масштабируется кручение в пользовательской точке.
Private Const KEY_QX As String = "LambdaQx" ' Масштабируется Qx и её вклад в кручение относительно центра расчёта.
Private Const KEY_QY As String = "LambdaQy" ' Масштабируется Qy и её вклад в кручение относительно центра расчёта.
Private Const KEY_ALL6 As String = "LambdaAll6" ' Масштабируются все шесть усилий.

Private mRawText As String ' Исходная строка из таблицы сочетаний.
Private mKey As String ' Нормализованный внутренний ключ lambda-траектории.
Private mValid As Boolean ' False только при явном неизвестном значении пользователя.
Private mErrorMessage As String ' Человекочитаемая причина InputErr.
Private mHasPath As Boolean ' True, если путь удалось выбрать явно или по умолчанию.
Private mHasScaledLoad As Boolean ' True, если выбранный путь содержит ненулевую масштабируемую компоненту.
Private mForceOnly As Boolean ' True для lambda*N и lambda*NMxy без пользовательских Mx/My.
Private mMask As Long ' Биты 1, 2, 4, 8, 16, 32 выбирают N, Mx, My, T, Qx, Qy в пользовательской точке.

Private mPath As CLoadPathVector ' Постоянная и масштабируемая части усилий для зависимости Offset + lambda*Base.

' Задает безопасное начальное состояние: путь отсутствует, объект вектора уже создан.
Private Sub Class_Initialize()
    mValid = True
    mKey = KEY_NONE
    Set mPath = New CLoadPathVector
End Sub

' Разбирает выбранный способ изменения нагрузки через общий объект CSectionLoadState.
' Тот учитывает эксцентриситет продольной силы и фильтр малых моментов,
' а здесь нагрузка только разделяется на постоянную и масштабируемую части.
Public Sub InitializeFromLoadState(ByVal rawPath As String, ByVal loadState As CSectionLoadState)
    If loadState Is Nothing Then _
        Err.Raise vbObjectError + 3821, "CLoadPathDescriptor", "Не переданы продольная сила, изгибающие моменты и точка приложения нагрузки (CSectionLoadState)."

    Clear
    mRawText = Trim$(rawPath)

    mKey = NormalizeKey(mRawText)
    If Len(mKey) = 0 Then
        mValid = False
        mErrorMessage = LoadPathChoices
        Exit Sub
    End If

    mMask = ComponentMaskForKey(mKey)
    If mKey = KEY_AUTO Then mMask = 7 ' Внутренний Auto подбирает плоскую траекторию. Явные флаги обрабатываются отдельно.
    mHasPath = True
    If mKey = KEY_AUTO Then mHasPath = (loadState.N <> 0# Or loadState.LoadPointMx <> 0# Or loadState.LoadPointMy <> 0#)
    If Not mHasPath Then Exit Sub

    Dim loaded As Long: loaded = LoadedComponents(loadState)
    mHasScaledLoad = (mMask And loaded) <> 0
    mForceOnly = mKey <> KEY_AUTO And ScalesN And (loaded And 6) = 0 And (mMask And loaded And 56) = 0
    Set mPath = SpatialVectorAboutPoint(loadState, 0#, 0#)
End Sub

' Выделяет ненулевые усилия в точке приложения после общего фильтра Mx и My.
Private Function LoadedComponents(ByVal loadState As CSectionLoadState) As Long
    Dim bits As Long
    If loadState.N <> 0# Then bits = bits Or 1
    If loadState.LoadPointMx <> 0# Then bits = bits Or 2
    If loadState.LoadPointMy <> 0# Then bits = bits Or 4
    If loadState.LoadPointTorque <> 0# Then bits = bits Or 8
    If loadState.Qx <> 0# Then bits = bits Or 16
    If loadState.Qy <> 0# Then bits = bits Or 32
    LoadedComponents = bits
End Function

' Строит постоянный ключ для результатов и снимков из флагов в порядке N, Mx, My, T, Qx, Qy.
Public Function KeyForComponentMask(ByVal componentMask As Long) As String
    Select Case componentMask
        Case 1: KeyForComponentMask = KEY_N
        Case 2: KeyForComponentMask = KEY_MX
        Case 4: KeyForComponentMask = KEY_MY
        Case 6: KeyForComponentMask = KEY_MXY
        Case 7: KeyForComponentMask = KEY_NMXY
        Case 8: KeyForComponentMask = KEY_T
        Case 16: KeyForComponentMask = KEY_QX
        Case 32: KeyForComponentMask = KEY_QY
        Case 63: KeyForComponentMask = KEY_ALL6
        Case 1 To 63
            Dim labels As Variant, index As Long, components As String
            labels = Array("N", "Mx", "My", "T", "Qx", "Qy")
            For index = 0 To 5
                If (componentMask And CLng(2 ^ index)) <> 0 Then components = components & "+" & labels(index)
            Next index
            KeyForComponentMask = "Lambda(" & Mid$(components, 2) & ")"
        Case Else
            Err.Raise vbObjectError + 3822, "CLoadPathDescriptor", "Отметьте хотя бы одно из шести усилий для масштабирования."
    End Select
End Function

' Распознаёт сохранённый ключ или его отображаемое имя. Пустое поле старого формата и Auto выбирают все шесть усилий.
Public Function ComponentMaskForKey(ByVal rawPath As String) As Long
    Dim value As String
    value = LCase$(Replace$(Trim$(rawPath), " ", vbNullString))
    value = Replace$(value, ChrW$(&H3BB), "lambda")
    If value = "auto" Or Len(value) = 0 Then ComponentMaskForKey = 63: Exit Function
    If Left$(value, 6) = "lambda" Then
        value = Mid$(value, 7)
        If Left$(value, 1) = "*" Then value = Mid$(value, 2)
        If Len(value) = 0 Then Exit Function
    End If
    Select Case value
        Case "nload", "n": ComponentMaskForKey = 1
        Case "mx": ComponentMaskForKey = 2
        Case "my": ComponentMaskForKey = 4
        Case "mxy": ComponentMaskForKey = 6
        Case "nmxy", "all": ComponentMaskForKey = 7
        Case "t": ComponentMaskForKey = 8
        Case "qx": ComponentMaskForKey = 16
        Case "qy": ComponentMaskForKey = 32
        Case "all6": ComponentMaskForKey = 63
        Case Else
            If Left$(value, 1) <> "(" Or Right$(value, 1) <> ")" Then Exit Function
            Dim tokens As Variant, token As Variant, componentBit As Long, bits As Long
            tokens = Split(Mid$(value, 2, Len(value) - 2), "+")
            For Each token In tokens
                Select Case token
                    Case "n": componentBit = 1
                    Case "mx": componentBit = 2
                    Case "my": componentBit = 4
                    Case "t": componentBit = 8
                    Case "qx": componentBit = 16
                    Case "qy": componentBit = 32
                    Case Else: Exit Function
                End Select
                If (bits And componentBit) <> 0 Then Exit Function
                bits = bits Or componentBit
            Next token
            ComponentMaskForKey = bits
    End Select
End Function

' Сохраняет внутренний Auto плоского поиска и нормализует любой явный набор компонент.
Public Function NormalizeKey(ByVal rawPath As String) As String
    If Len(Trim$(rawPath)) = 0 Or StrComp(Trim$(rawPath), KEY_AUTO, vbTextCompare) = 0 Then
        NormalizeKey = KEY_AUTO
    Else
        Dim bits As Long: bits = ComponentMaskForKey(rawPath)
        If bits <> 0 Then NormalizeKey = KeyForComponentMask(bits)
    End If
End Function

' Возвращает явный ключ пути для пользовательского сочетания.
Friend Function CombinationKey(ByVal rawPath As String) As String
    Dim bits As Long: bits = ComponentMaskForKey(rawPath)
    If bits <> 0 Then CombinationKey = KeyForComponentMask(bits)
End Function

' Возвращает правило ввода флагов для диагностики.
Friend Property Get LoadPathChoices() As String
    LoadPathChoices = "Укажите 1 в столбцах масштабируемых усилий N, Mx, My, T, Qx, Qy."
End Property

' Выделяет пути, меняющие исключительно пространственные составляющие.
Friend Function IsSpatialOnlyKey(ByVal normalizedKey As String) As Boolean
    Dim bits As Long: bits = ComponentMaskForKey(normalizedKey)
    IsSpatialOnlyKey = bits <> 0 And (bits And 7) = 0
End Function

' Для нормальных трещин остаются выбранные N, Mx и My. Чисто пространственный путь использует внутренний плоский Auto.
Friend Function NormalCrackKey(ByVal rawPath As String, ByVal loadState As CSectionLoadState) As String
    NormalCrackKey = NormalizeKey(rawPath)
    If Len(NormalCrackKey) = 0 Or NormalCrackKey = KEY_AUTO Then Exit Function
    Dim bits As Long, planar As Long
    bits = ComponentMaskForKey(NormalCrackKey)
    planar = bits And 7
    If planar = 0 Then
        NormalCrackKey = KEY_AUTO
    Else
        NormalCrackKey = KeyForComponentMask(planar)
        If (bits And 56) <> 0 And Not loadState Is Nothing Then
            Dim effective As Long: effective = bits And LoadedComponents(loadState)
            If (effective And 7) = 0 And (effective And 56) <> 0 Then NormalCrackKey = KEY_AUTO ' При фактически переменных только T/Q плоский поиск использует N и M исходного сочетания.
        End If
    End If
End Function

' Сообщает о выбранной нулевой пространственной нагрузке в точке приложения.
Friend Property Get MissingSpatialLoadReason() As String
    If (mMask And 7) = 0 And mHasPath And Not mHasScaledLoad Then _
        MissingSpatialLoadReason = "Поиск предела по " & DisplayName & " не выполняется: каждое выбранное усилие в точке приложения равно нулю."
End Property

' Делит нагрузки в заданной пользователем точке и отдельно переносит две части к центру интегрирования.
Friend Function SpatialVectorAboutPoint(ByVal loadState As CSectionLoadState, _
        ByVal pointX As Double, ByVal pointY As Double) As CLoadPathVector
    Dim total() As Double, result As New CLoadPathVector
    loadState.LoadAboutPoint pointX, pointY, total
    Dim offset(1 To 6) As Double, direction(1 To 6) As Double
    SplitComponent ScalesN, loadState.N, offset(1), direction(1)
    SplitBending ScalesMx, loadState.LoadPointMx, loadState.AxialMxAboutPoint(pointY), total(2), offset(2), direction(2)
    SplitBending ScalesMy, loadState.LoadPointMy, loadState.AxialMyAboutPoint(pointX), total(3), offset(3), direction(3)
    SplitComponent ((mMask And 8) <> 0), loadState.LoadPointTorque, offset(4), direction(4)
    SplitComponent ((mMask And 16) <> 0), loadState.Qx, offset(5), direction(5)
    SplitComponent ((mMask And 32) <> 0), loadState.Qy, offset(6), direction(6)
    offset(4) = loadState.TranslateLoadPointTorque(offset(4), offset(5), offset(6), pointX, pointY)
    direction(4) = loadState.TranslateLoadPointTorque(direction(4), direction(5), direction(6), pointX, pointY)
    result.Initialize offset(1), direction(1), offset(2), direction(2), offset(3), direction(3), _
        offset(4), direction(4), offset(5), direction(5), offset(6), direction(6)
    Set SpatialVectorAboutPoint = result
End Function

' Получает постоянную и переменную части отдельного усилия в точке приложения.
Private Sub SplitComponent(ByVal selected As Boolean, ByVal value As Double, ByRef offset As Double, ByRef direction As Double)
    If selected Then
        direction = value
    Else
        offset = value
    End If
End Sub

' Сохраняет связь эксцентрического момента с N и общий фильтр малых моментов.
Private Sub SplitBending(ByVal scaleMoment As Boolean, ByVal momentAtLoadPoint As Double, _
        ByVal eccentricMoment As Double, ByVal totalMoment As Double, ByRef offset As Double, ByRef direction As Double)
    If totalMoment <> momentAtLoadPoint + eccentricMoment Then eccentricMoment = totalMoment - momentAtLoadPoint ' Фильтр малых моментов нелинеен. При раздельном выборе весь остаток переноса относится к N, чтобы при lambda=1 получить усилие прямого расчёта.
    If ScalesN = scaleMoment Then
        SplitComponent scaleMoment, totalMoment, offset, direction
    ElseIf ScalesN Then
        offset = momentAtLoadPoint: direction = eccentricMoment
    Else
        offset = eccentricMoment: direction = momentAtLoadPoint
    End If
End Sub

' Сбрасывает разобранный путь перед чтением новой строки сочетания нагрузок.
Private Sub Clear()
    mRawText = vbNullString
    mKey = KEY_NONE
    mValid = True
    mErrorMessage = vbNullString
    mHasPath = False
    mHasScaledLoad = False
    mForceOnly = False
    mMask = 0
    Set mPath = New CLoadPathVector
End Sub

' Возвращает название способа изменения нагрузки в виде, принятом на Results.
' Используется для вывода и не меняет расчётную зависимость усилий.
Public Function DisplayNameForKey(ByVal loadPathKey As String) As String
    If Left$(loadPathKey, 6) = "Lambda" Then
        DisplayNameForKey = ChrW$(&H3BB) & "*" & Mid$(loadPathKey, 7)
    Else
        DisplayNameForKey = loadPathKey
    End If
End Function

' Нормализованный внутренний ключ lambda-траектории.
Public Property Get Key() As String
    Key = mKey
End Property

' Возвращает название выбранной траектории нагрузки для вывода пользователю.
Public Property Get DisplayName() As String
    DisplayName = DisplayNameForKey(mKey)
End Property

' False только при явном неизвестном значении пользователя.
Public Property Get Valid() As Boolean
    Valid = mValid
End Property

' Человекочитаемая причина InputErr.
Public Property Get ErrorMessage() As String
    ErrorMessage = mErrorMessage
End Property

' True, если путь удалось выбрать явно или по умолчанию.
Public Property Get HasPath() As Boolean
    HasPath = mHasPath
End Property

' True, если выбранный путь содержит ненулевую масштабируемую компоненту.
Public Property Get HasScaledLoad() As Boolean
    HasScaledLoad = mHasScaledLoad
End Property

' True для осевых путей N, NMxy и All6 при отсутствии переменных моментов и поперечных усилий.
Public Property Get ForceOnly() As Boolean
    ForceOnly = mForceOnly
End Property

' Масштабируется ли продольная сила N.
Public Property Get ScalesN() As Boolean
    ScalesN = (mMask And 1) <> 0
End Property

' Масштабируется ли пользовательский Mx.
Public Property Get ScalesMx() As Boolean
    ScalesMx = (mMask And 2) <> 0
End Property

' Масштабируется ли пользовательский My.
Public Property Get ScalesMy() As Boolean
    ScalesMy = (mMask And 4) <> 0
End Property

' Возвращает постоянную часть продольной силы в N = NOffset + lambda*NBase, Н.
Public Property Get NOffset() As Double
    NOffset = mPath.NOffset
End Property

' Возвращает масштабируемую часть продольной силы в N = NOffset + lambda*NBase, Н.
Public Property Get NBase() As Double
    NBase = mPath.NBase
End Property

' Возвращает постоянную часть момента в Mx = MxOffset + lambda*MxBase, Н*мм.
Public Property Get MxOffset() As Double
    MxOffset = mPath.MxOffset
End Property

' Возвращает масштабируемую часть момента в Mx = MxOffset + lambda*MxBase, Н*мм.
Public Property Get MxBase() As Double
    MxBase = mPath.MxBase
End Property

' Возвращает постоянную часть момента в My = MyOffset + lambda*MyBase, Н*мм.
Public Property Get MyOffset() As Double
    MyOffset = mPath.MyOffset
End Property

' Возвращает масштабируемую часть момента в My = MyOffset + lambda*MyBase, Н*мм.
Public Property Get MyBase() As Double
    MyBase = mPath.MyBase
End Property

' Вычисляет N, Mx, My при заданном множителе lambda по формуле Offset + lambda*Base.
' Все сочетания используют этот метод, чтобы одинаково формировать пробную нагрузку.
Public Sub Target(ByVal lambdaValue As Double, ByRef nValue As Double, _
        ByRef mxValue As Double, ByRef myValue As Double)
    mPath.Target lambdaValue, nValue, mxValue, myValue
End Sub

' Возвращает отдельный объект с постоянной и масштабируемой частями нагрузки.
' Изменение пробных точек при поиске не затрагивает исходное описание сочетания.
Public Function Vector() As CLoadPathVector
    Dim result As New CLoadPathVector, offset() As Double, direction() As Double
    mPath.Components offset, direction
    result.Initialize offset(1), direction(1), offset(2), direction(2), offset(3), direction(3), _
        offset(4), direction(4), offset(5), direction(5), offset(6), direction(6)
    Set Vector = result
End Function
