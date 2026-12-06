VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledDiscretization"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' Неизменяемая дискретизация пространственного поля и бетонной квадратуры
' ==========================================================================
' Интервалы относятся к кубическому базису по осям сечения. Число делений, кратное пяти, задаёт подынтервалы интегрирования. Пять узлов
' Гаусса на каждый подынтервал заменяют только полные бетонные области; у границ остаются
' центры и точные площади контурных ячеек. Физические параметры не задаёт.

Private mSpansX As Long, mSpansY As Long, mPoints As Long
Private mFullSpanGauss5 As Boolean, mReady As Boolean
Private mBoundaryPoints As Boolean
Private mBoundaryPointTarget As Long
Private mGuide As CCoupledIntegrationGuide

' Сохраняет явные параметры один раз, чтобы кэш операторов не зависел от изменяемой настройки.
Friend Sub Initialize(ByVal spansX As Long, ByVal spansY As Long, ByVal pointsPerSpan As Long, _
        Optional ByVal useFullSpanGauss5 As Boolean = False, Optional ByVal includeBoundaryPoints As Boolean = False, _
        Optional ByVal integrationGuide As CCoupledIntegrationGuide = Nothing, Optional ByVal boundaryPointTarget As Long = 0)
    If mReady Then Err.Raise 5, "CCoupledDiscretization", "Подготовленная дискретизация неизменяема. Создайте новый набор."
    If spansX < 1 Or spansY < 1 Or pointsPerSpan < 4 Then Err.Raise 5, "CCoupledDiscretization", _
        "Задайте хотя бы один интервал базиса и не менее четырёх делений квадратуры на интервал."
    If useFullSpanGauss5 And pointsPerSpan Mod 5 <> 0 Then Err.Raise 5, "CCoupledDiscretization", _
        "Для составной квадратуры Гаусса5 задайте число делений на интервал, кратное пяти."
    If includeBoundaryPoints Then
        If boundaryPointTarget <> 0 And (boundaryPointTarget < 4 Or boundaryPointTarget > 100000) Then _
            Err.Raise 5, "CCoupledDiscretization", "Целевое число граничных точек должно быть от 4 до 100000; ноль задаёт шаг 1/64 интервала сплайна."
    End If
    If Not integrationGuide Is Nothing Then
        If Not integrationGuide.IsReady Or Not useFullSpanGauss5 Then Err.Raise 5, "CCoupledDiscretization", _
            "Направленное интегрирование требует подготовленного поля и составного правила Гаусса."
        Set mGuide = integrationGuide
    End If
    mSpansX = spansX: mSpansY = spansY: mPoints = pointsPerSpan
    mFullSpanGauss5 = useFullSpanGauss5: mBoundaryPoints = includeBoundaryPoints
    If includeBoundaryPoints Then mBoundaryPointTarget = boundaryPointTarget
    mReady = True
End Sub

' Подтверждает завершённую подготовку перед подключением к расчёту.
Friend Property Get IsReady() As Boolean
    IsReady = mReady
End Property

' Возвращает число интервалов кубического базиса по X.
Friend Property Get spansX() As Long
    spansX = mSpansX
End Property

' Возвращает число интервалов кубического базиса по Y.
Friend Property Get spansY() As Long
    spansY = mSpansY
End Property

' Возвращает число делений квадратуры внутри интервала по каждой оси.
Friend Property Get pointsPerSpan() As Long
    pointsPerSpan = mPoints
End Property

' Указывает замену полных внутренних интервалов тензорным правилом Гаусса.
Friend Property Get useFullSpanGauss5() As Boolean
    useFullSpanGauss5 = mFullSpanGauss5
End Property





' Указывает контроль материала на наружных границах и отверстиях без вклада в силовые интегралы.
Friend Property Get includeBoundaryPoints() As Boolean
    includeBoundaryPoints = mBoundaryPoints
End Property




' Возвращает неизменяемую подсказку; новое поле требует нового расчёта с новым кэшем операторов.
Friend Property Get integrationGuide() As CCoupledIntegrationGuide
    Set integrationGuide = mGuide
End Property





' Возвращает закреплённую цель; выключенный контроль не использует её значение.
' Ноль означает шаг 1/64 интервала сплайна, положительное число — цель по общему периметру.
Friend Property Get boundaryPointTarget() As Long
    boundaryPointTarget = mBoundaryPointTarget
End Property






' Фиксирует пользовательскую цель общего числа силовых точек до начала нагружения.
' Полные интервалы базиса используют составное правило Гаусса5: округление вверх сохраняет не менее заданной цели.
' Сложные границы и отверстия обрабатывает общий геометрический механизм; фактическое число публикуется отдельно.
Friend Sub InitializeUserTarget(ByVal spansX As Long, ByVal spansY As Long, ByVal forcePointTarget As Long, _
        ByVal boundaryPointTarget As Long)
    If spansX < 1 Or spansY < 1 Then Err.Raise 5, "CCoupledDiscretization", "Задайте хотя бы один интервал базиса по каждой оси."
    If forcePointTarget < 25 Or forcePointTarget > 100000 Then Err.Raise 5, "CCoupledDiscretization", _
        "Целевое число силовых точек должно быть целым числом от 25 до 100000."
    Dim perAxis As Double, points As Long
    perAxis = Sqr(CDbl(forcePointTarget) / (CDbl(spansX) * spansY))
    points = 5 * CLng(-Int(-perAxis / 5#)) ' На каждом подынтервале нужны пять узлов; вниз цель не округляется.
    If points < 5 Then points = 5
    Initialize spansX, spansY, points, True, True, boundaryPointTarget:=boundaryPointTarget
End Sub

' Подготавливает опорную квадратуру из двух третей составных интервалов Гаусса.
' Геометрический базис и границы материалов совпадают с целевым расчётом.
Friend Function CreateCapacityGuidePlan(Optional ByVal allowTwoIntervals As Boolean = False) As CCoupledDiscretization
    If Not mReady Or Not mFullSpanGauss5 Or Not mGuide Is Nothing Then Exit Function
    Dim intervals As Long: intervals = mPoints \ 5
    If intervals < 2 Or (intervals = 2 And Not allowTwoIntervals) Then Exit Function
    Dim guide As New CCoupledDiscretization
    guide.Initialize mSpansX, mSpansY, 5 * ((2 * intervals) \ 3), True, mBoundaryPoints, boundaryPointTarget:=mBoundaryPointTarget
    Set CreateCapacityGuidePlan = guide
End Function
