VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledFieldMaterialControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==========================================================================
' Материальная координата физических степеней свободы на одной принятой истории
' ==========================================================================
' Сжатие бетона: текущая эквивалентная координата ASD. Растяжение бетона:
' явно включённая эквивалентная мера ASD. Сталь: деформация вдоль участка
' со знаком выбранного предела. Никакая из координат не принимает историю.
Implements ICoupledFieldConstraint

Private mOwner As CCoupledNewtonSolver, mOperators As CCoupledElasticState
Private mResponse As CCoupledReinforcedResponse, mConcrete As CCoupledConcreteResponse
Private mPoint As Long, mSide As Long, mKind As ECoupledPhysicalLimitKind
Private mRevision As Long, mConfiguration As Long, mGeometry As Long, mCount As Long
Private mStation As Double, mLimit As Double, mTarget As Double, mSign As Double
Private mProjection() As Double, mReady As Boolean

' Фиксирует точку, физический предел и независимую историю выбранной станции.
Friend Sub Initialize(ByVal owner As CCoupledNewtonSolver, ByVal operators As CCoupledElasticState, _
        ByVal response As CCoupledReinforcedResponse, ByVal point As Long, ByVal side As Long, _
        ByVal station As Double, ByVal kind As ECoupledPhysicalLimitKind, ByVal signedLimit As Double)
    If mReady Then InvalidInput "Материальная координата уже подготовлена."
    If owner Is Nothing Or operators Is Nothing Or response Is Nothing Then _
        InvalidInput "Для материальной координаты нужны решатель, операторы и отклик."
    If point < 1 Or point > operators.PointCount Or side < -1 Or side > 1 Then _
        InvalidInput "Точка или станция материальной координаты находится вне модели."
    If Not IsFiniteDouble(station) Or Not IsFiniteDouble(signedLimit) Or signedLimit = 0# Then _
        InvalidInput "Станция и ненулевой физический предел должны быть конечными."
    Select Case kind
        Case cplSteel
            If point <= operators.ConcretePointCount Then InvalidInput "Для деформации стали выбрана бетонная точка."
        Case cplConcreteCompression, cplConcreteTension
            If point > operators.ConcretePointCount Or signedLimit <= 0# Then _
                InvalidInput "Для эквивалентной деформации бетона нужны бетонная точка и положительный предел."
            Set mConcrete = response.OutputConcrete
            If mConcrete Is Nothing Then InvalidInput "В выбранной станции отсутствует закон бетона ASD."
        Case Else
            InvalidInput "Вид материального ограничения не поддерживается."
    End Select
    Set mOwner = owner: Set mOperators = operators: Set mResponse = response
    mPoint = point: mSide = side: mStation = station: mKind = kind
    mCount = operators.DegreeCount: mLimit = Abs(signedLimit): mSign = Sgn(signedLimit)
    mRevision = owner.AcceptedRevision: mConfiguration = response.ConfigurationRevision
    mGeometry = operators.ConfigurationRevision
    If kind = cplSteel Then
        operators.CopySteelStrainProjection point, mProjection, station
        ReDim Preserve mProjection(1 To mCount)
        Dim i As Long
        For i = 1 To mCount: mProjection(i) = mSign * mProjection(i): Next i
    End If
    mTarget = mLimit: mReady = True
End Sub

' Задаёт численную цель в физических единицах, не расширяя допустимый предел.
Friend Sub SetTarget(ByVal target As Double)
    RequireCurrent
    If Not IsFiniteDouble(target) Or target <= 0# Or target > mLimit Then _
        InvalidInput "Цель материальной координаты должна быть положительной и не превышать физический предел."
    mTarget = target
End Sub

' Возвращает меру выбранного механизма без записи пробных или принятых буферов.
Friend Function ValueAt(ByRef field() As Double) As Double
    Dim unused() As Double
    ValueAt = ReadMeasure(field, unused, False)
End Function

' Считывает меру в прогнозном поле и допускает отказ вычисления координаты.
Friend Function TryValueAt(ByRef field() As Double, ByRef value As Double) As Boolean
    Dim unused() As Double
    TryValueAt = TryReadMeasure(field, value, unused, False)
End Function

' Возвращает положительную величину исходного физического ограничения.
Friend Property Get LimitValue() As Double
    RequireCurrent
    LimitValue = mLimit
End Property

' Возвращает идентификатор выбранной точки общего набора материалов.
Friend Property Get Point() As Long
    RequireCurrent
    Point = mPoint
End Property

' Возвращает станцию, определившую выбор ограничения.
Friend Property Get Side() As Long
    RequireCurrent
    Side = mSide
End Property

' Возвращает механизм без смешивания стали и бетона в отчёте.
Friend Property Get Kind() As ECoupledPhysicalLimitKind
    RequireCurrent
    Kind = mKind
End Property

' Вычисляет дополнительную строку в единицах относительной деформации.
Private Function ICoupledFieldConstraint_Residual(ByRef field() As Double) As Double
    ICoupledFieldConstraint_Residual = ValueAt(field) - mTarget
End Function

' Возвращает производную той же меры по физическим степеням свободы.
Private Sub ICoupledFieldConstraint_CopyGradient(ByRef field() As Double, ByRef gradient() As Double)
    Dim value As Double
    value = ReadMeasure(field, gradient, True)
End Sub

' Использует фактическое направление стали либо спектральную производную бетона.
Private Function ReadMeasure(ByRef field() As Double, ByRef gradient() As Double, ByVal withGradient As Boolean) As Double
    If Not TryReadMeasure(field, ReadMeasure, gradient, withGradient) Then _
        InvalidInput "Недоступна эквивалентная координата выбранного материального ограничения ASD."
End Function

Private Function TryReadMeasure(ByRef field() As Double, ByRef value As Double, _
        ByRef gradient() As Double, ByVal withGradient As Boolean) As Boolean
    RequireCurrent
    If LBound(field) <> 1 Or UBound(field) <> mCount Then _
        InvalidInput "Размер физического поля не совпадает с материальной координатой."
    Dim i As Long
    value = 0#
    If mKind = cplSteel Then
        For i = 1 To mCount: value = value + mProjection(i) * field(i): Next i
        If withGradient Then gradient = mProjection
        TryReadMeasure = True
        Exit Function
    End If
    Dim strain(1 To 6) As Double, localGradient(1 To 6) As Double, available As Boolean
    mOperators.PointStrainAtStation mPoint, field, mStation, strain
    If mKind = cplConcreteCompression Then
        available = mResponse.TryReadASDCompressionDrive(mPoint, strain, value, localGradient, withGradient)
    Else
        available = mConcrete.TryReadASDTensionMeasure(mPoint, strain, value, localGradient, withGradient)
    End If
    If Not available Then Exit Function
    If withGradient Then
        ReDim gradient(1 To mCount)
        mOperators.AddStationStrainGradient mPoint, mStation, localGradient, gradient
    End If
    TryReadMeasure = True
End Function

' Запрещает повторное использование после принятия шага или изменения материала.
Private Sub RequireCurrent()
    If Not mReady Then InvalidInput "Материальная координата не подготовлена."
    If mRevision <> mOwner.AcceptedRevision Or mConfiguration <> mResponse.ConfigurationRevision Or _
            mGeometry <> mOperators.ConfigurationRevision Then _
        InvalidInput "Принятая история или конфигурация материальной координаты изменилась."
End Sub

' Сообщает ошибку с указанием расчётного компонента.
Private Sub InvalidInput(ByVal reason As String)
    Err.Raise 5, "CCoupledFieldMaterialControl", reason
End Sub
