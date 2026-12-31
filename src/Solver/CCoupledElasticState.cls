VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CCoupledElasticState"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private mAssembly() As Double
Private mFlatKernel As CCoupledFlatAssemblyKernel
Private mNativeBatchEnabled As Boolean, mQueuedPointCount As Long
Private mQueuedPoints() As Long, mQueuedCenter() As Double, mQueuedDerivative() As Double, mQueuedSlope() As Double
Private mPointKinematics() As Double ' Центральный тензор и три ненулевые продольные производные на точку.
Private Declare PtrSafe Sub CopyTensorBytes Lib "kernel32" Alias "RtlMoveMemory" (ByVal destination As LongPtr, _
        ByVal source As LongPtr, ByVal size As LongPtr)

' ==========================================================================
' Упругое состояние сечения при шести усилиях
' ==========================================================================
' Реализует слабое равновесие локальной модели Bairan для однородной
' изотропной среды. Используется для верификации кинематики и границ.
' Арматура даёт направленный вклад с вычитанием объёма замещённого бетона.
' Прочность и история материала определяются отдельно.

Private Const PLANE_DOF As Long = 4
Private Const STRESS_COMPONENTS As Long = 6
Private Const SHAPE_COUNT As Long = 16
Private Const GAUGES As Long = 4
Private Const WARP_GAUGE_OFFSET As Long = 3
Private Const LOCAL_DOF As Long = PLANE_DOF + 3 * SHAPE_COUNT
Private Const STRAIN_BYTES As Long = STRESS_COMPONENTS * 8
Private Const TANGENT_BYTES As Long = STRESS_COMPONENTS * STRESS_COMPONENTS * 8

Private Type TOutputKinematicPoint
    x As Double
    y As Double
    count As Long
    degree(1 To SHAPE_COUNT) As Long
    value(1 To SHAPE_COUNT) As Double
    slopeX(1 To SHAPE_COUNT) As Double
    slopeY(1 To SHAPE_COUNT) As Double
End Type
Private mOutputKinematics() As TOutputKinematicPoint
Private mOutputSection As CSectionModel
Private mOutputSectionRevision As Long

Private Type TSteelPointMatrix
    ready As Boolean
    tangent(1 To 6, 1 To 6) As Double
    entryCount As Long
    rows() As Long
    columns() As Long
    increments() As Double
    tractionCount As Long
    tractionRows() As Long
    tractionColumns() As Long
    shapes() As Double
    tractionWeights() As Double
End Type
Private mSteelMatrices() As TSteelPointMatrix
Private Type TBarOrder
    x As Double
    y As Double
    area As Double
    diameter As Double
    grade As String
End Type
Private mRebarByPoint() As Long, mPointByRebar() As Long


Private mQuadrature As CCoupledSectionQuadrature
Private mContourPlan As CCoupledContourQuadrature
Private mDof As Long
Private mGradientBase As Long
Private mGaugeBase As Long
Private mPointCount As Long
Private mConcreteCount As Long
Private mForcePointSnapshot As CCoupledForcePointSnapshot
Private mSteelModulus() As Double, mSteelDirection() As Double
Private mSteelClass() As String
Private mTransverseGroup() As Long ' Номер группы в блоке Transverse, ноль у продольных стержней.
Private mSupport() As Long
' Активные локальные и глобальные степени подготовлены один раз для каждой точки.
Private mActiveCount() As Long, mActiveLocal() As Long, mActiveGlobal() As Long
Private mSectionDof() As Long
Private mx() As Double, my() As Double, mWeight() As Double
Private mFirstComponent(1 To LOCAL_DOF) As Long, mSecondComponent(1 To LOCAL_DOF) As Long
Private mOperators() As Double ' Не более двух ненулевых коэффициентов B на локальную степень свободы.
Private mShape() As Double ' Значение функции перемещений для правой части межволоконного равновесия.
Private mElastic(1 To 6, 1 To 6) As Double
Private mMatrix() As Double
Private mSystem As CCoupledLinearSystem
Private mLength As Double, mArea As Double
Private mMeta As CResultMeta
Private mPreparationMeta As CResultMeta
Private mIntegrationProbe As Boolean, mReferenceModulus As Double
Private mConfigurationRevision As Long

' Подготавливает упругую систему и её геометрические операторы один раз.
' Координаты, обобщённые перемещения и силы нормированы по длине и площади.
Public Sub PrepareModel(ByVal section As CSectionModel, ByVal modulus As Double, ByVal poisson As Double, _
        ByVal spansX As Long, ByVal spansY As Long, ByVal pointsPerSpan As Long, _
        Optional ByVal transverse As CTransverseRebarLayout = Nothing, _
        Optional ByVal steelModulus As Double = 0#, Optional ByVal SteelModels As Object = Nothing, _
        Optional ByVal importedGrade As String = vbNullString, Optional ByVal useFullSpanGauss5 As Boolean = False, _
        Optional ByVal includeBoundaryPoints As Boolean = False, _
        Optional ByVal integrationGuide As CCoupledIntegrationGuide = Nothing, Optional ByVal boundaryPointTarget As Long = 0, _
        Optional ByVal contourPlan As CCoupledContourQuadrature = Nothing, Optional ByVal userForcePointTarget As Long = 0, _
        Optional ByVal budget As CCoupledWallBudget = Nothing)
    mConfigurationRevision = mConfigurationRevision + 1
    Set mOutputSection = Nothing: Erase mOutputKinematics
    Set mMeta = New CResultMeta: Set mPreparationMeta = Nothing
    mIntegrationProbe = False: mReferenceModulus = modulus
    mArea = 0#: Set mContourPlan = Nothing: Set mForcePointSnapshot = Nothing
    If modulus <= 0# Or poisson <= -1# Or poisson >= 0.5 Then
        Err.Raise vbObjectError + 1776, "CCoupledElasticState", _
            "Для упругого расчёта задайте E больше нуля и коэффициент Пуассона между -1 и 0,5."
    End If
    Set mQuadrature = New CCoupledSectionQuadrature
    mQuadrature.Initialize section, spansX, spansY
    If userForcePointTarget > 0 Then
        If Not contourPlan Is Nothing Or Not useFullSpanGauss5 Or Not integrationGuide Is Nothing Then _
            Err.Raise 5, "CCoupledElasticState", "Целевое число точек требует фиксированной квадратуры без готового плана."
        Set contourPlan = mQuadrature.CreateUserContourPlan(pointsPerSpan \ 5, userForcePointTarget, budget)
        If Not budget Is Nothing Then budget.RequireAvailable
    End If
    mLength = mQuadrature.frame.lengthScale
    CoupledElasticTensor modulus, poisson, mElastic
    Dim indices() As Long, dx() As Double, dy() As Double
    mQuadrature.Prepare pointsPerSpan, mx, my, mWeight, indices, mShape, dx, dy, useFullSpanGauss5, _
        includeBoundaryPoints, integrationGuide, boundaryPointTarget, contourPlan
    mConcreteCount = UBound(mWeight)
    mPointCount = mConcreteCount
    PrepareReinforcement section, transverse, steelModulus, SteelModels, importedGrade, indices, dx, dy
    PrepareOperators indices, dx, dy
    Assemble
    Set mSystem = New CCoupledLinearSystem
    If Not mSystem.factor(mMatrix, mDof) Then
        mMeta.SetSolverFailure mSystem.failureCode, rkDirectState, _
            "Не удалось подготовить линейную систему связанного сечения.", True
    End If
    Set mPreparationMeta = mMeta.Clone
    Set mContourPlan = contourPlan
End Sub

' Передаёт неизменяемые координаты и веса для следующих материальных профилей того же сечения.
Friend Property Get ContourPlan() As CCoupledContourQuadrature
    Set ContourPlan = mContourPlan
End Property

' Делает непригодными снимки истории при любой новой подготовке операторов.
Friend Property Get ConfigurationRevision() As Long
    ConfigurationRevision = mConfigurationRevision
End Property

' Решает при заданных усилиях относительно численного начала.
' Усилия и напряжения записывает после проверки невязки исходных уравнений.
Public Function Solve(ByVal n As Double, ByVal mx As Double, ByVal my As Double, _
        ByVal torque As Double, ByVal qx As Double, ByVal qy As Double, _
        ByRef deformation() As Double, ByRef recovered() As Double, _
        ByRef pointStress() As Double, Optional ByRef solvedField As Variant) As Boolean
    If mIntegrationProbe Then Err.Raise 5, "CCoupledElasticState", "Контрольная проекция интегрирования не решает НДС."
    mMeta.Clear
    Erase deformation: Erase recovered: Erase pointStress
    If Not IsMissing(solvedField) Then solvedField = Empty
    Dim rhs() As Double, applied() As Double, i As Long
    LoadEquations n, mx, my, torque, qx, qy, rhs
    applied = rhs
    If Not mSystem.SolveFactored(rhs) Then
        mMeta.SetSolverFailure mSystem.failureCode, rkDirectState, _
            "Не удалось решить упругие уравнения связанного сечения. Проверьте разрешение базиса и геометрию.", True
        Exit Function
    End If
    If Not EquilibriumVerified(rhs, applied) Then
        mMeta.SetSolverFailure sfcNumericalFailure, rkDirectState, _
            "Упругие поля связанного сечения не прошли проверку внутреннего равновесия.", True
        Exit Function
    End If
    RecoverFields rhs, recovered, pointStress
    If Not ResultantsVerified(recovered, n, mx, my, torque, qx, qy) Then
        Erase recovered: Erase pointStress
        mMeta.SetSolverFailure sfcNumericalFailure, rkDirectState, _
            "Интегралы напряжений связанного сечения не совпали с заданными усилиями.", True
        Exit Function
    End If
    ReDim deformation(1 To 4)
    deformation(1) = rhs(1)
    For i = 2 To 4
        deformation(i) = rhs(i) / mLength
    Next i
    If Not IsMissing(solvedField) Then solvedField = rhs ' Передаётся только подтверждённое поле того же сечения.
    mMeta.SetResult rsSuccess, rcNone, rkDirectState
    Solve = True
End Function

' Возвращает координаты точки в исходных осях и её вес, мм?.
' После бетонных точек идут поправки замещения бетона объёмом арматуры.
Friend Sub point(ByVal index As Long, ByRef x As Double, ByRef y As Double, ByRef area As Double)
    x = mx(index) * mLength + mQuadrature.frame.originX
    y = my(index) * mLength + mQuadrature.frame.originY
    area = mWeight(index) * mArea
End Sub

' Возвращает исходную группу поперечной арматуры для материальной точки.
Friend Property Get TransverseGroupAt(ByVal point As Long) As Long
    TransverseGroupAt = mTransverseGroup(point)
End Property

' Возвращает структурированную причину результата в общем формате проекта.
Friend Property Get ResultMeta() As CResultMeta
    Set ResultMeta = mMeta.clone
End Property

' Сохраняет статус подготовки кешируемых операторов независимо от результата последней упругой пробы.
Friend Property Get PreparationMeta() As CResultMeta
    Set PreparationMeta = mPreparationMeta.Clone
End Property

' Добавляет точки продольных стержней из CSectionModel и точки хомутов.
' Вес каждой точки стали одновременно вычитает бетон в той же кинематике.
Private Sub PrepareReinforcement(ByVal section As CSectionModel, ByVal transverse As CTransverseRebarLayout, _
        ByVal steelModulus As Double, ByVal SteelModels As Object, ByVal importedGrade As String, _
        ByRef indices() As Long, ByRef dx() As Double, ByRef dy() As Double)
    Erase mSteelModulus: Erase mSteelDirection: Erase mSteelClass: Erase mTransverseGroup
    Dim bars As New CTransverseRebarQuadrature
    If Not transverse Is Nothing Then bars.Prepare transverse, mQuadrature
    Dim last As Long, i As Long, point As Long, k As Long
    last = mConcreteCount + section.rebarCount + bars.count
    PrepareBarOrder section, importedGrade
    If last = mConcreteCount Then Exit Sub
    If SteelModels Is Nothing And steelModulus <= 0# Then Err.Raise vbObjectError + 1779, "CCoupledElasticState", _
        "Для упругой проверки армированного сечения задайте положительный модуль стали."
    ReDim Preserve mx(1 To last): ReDim Preserve my(1 To last): ReDim Preserve mWeight(1 To last)
    ReDim Preserve indices(1 To SHAPE_COUNT, 1 To last): ReDim Preserve mShape(1 To SHAPE_COUNT, 1 To last)
    ReDim Preserve dx(1 To SHAPE_COUNT, 1 To last): ReDim Preserve dy(1 To SHAPE_COUNT, 1 To last)
    ReDim mSteelModulus(mConcreteCount + 1 To last)
    ReDim mSteelClass(mConcreteCount + 1 To last)
    ReDim mTransverseGroup(mConcreteCount + 1 To last)
    ReDim mSteelDirection(1 To STRESS_COMPONENTS, mConcreteCount + 1 To last)

    Dim frame As CSectionNumericalFrame, region As CConcreteRegion, query As New CSectionGeometryQuery
    Set frame = mQuadrature.frame
    Set region = mQuadrature.region
    Dim x As Double, y As Double, area As Double, diameter As Double, gradeModel As CCoupledSteelModel
    Dim txx As Double, tyy As Double, txy As Double, group As Long
    Dim localIndices(1 To SHAPE_COUNT) As Long, localValues(1 To SHAPE_COUNT) As Double
    Dim localX(1 To SHAPE_COUNT) As Double, localY(1 To SHAPE_COUNT) As Double
    For point = mConcreteCount + 1 To last
        i = point - mConcreteCount
        If i <= section.rebarCount Then
            i = mRebarByPoint(i)
            section.RebarElementForSolver i, x, y, area
            diameter = section.RebarDiameter(i)
            If Not query.ContainsPoint(region, x, y, False) Or _
                    query.boundaryDistance(region, x, y) < diameter / 2# - GEOM_BOUNDARY_TOLERANCE Then
                Err.Raise vbObjectError + 1779, "CCoupledElasticState", _
                    "Продольный стержень " & section.RebarID(i) & " не помещается в области бетона."
            End If
            x = x - frame.originX: y = y - frame.originY
            mSteelDirection(3, point) = 1#
            mSteelClass(point) = section.RebarSteelClassForMaterial(i, importedGrade)
        Else
            bars.point i - section.rebarCount, x, y, area, txx, tyy, txy, group
            mSteelDirection(1, point) = txx
            mSteelDirection(2, point) = tyy
            mSteelDirection(4, point) = txy
            mSteelClass(point) = transverse.steelClass(group)
            mTransverseGroup(point) = group
        End If
        mx(point) = x: my(point) = y: mWeight(point) = area
        If SteelModels Is Nothing Then
            mSteelModulus(point) = steelModulus
        Else
            If Not SteelModels.Exists(mSteelClass(point)) Then Err.Raise vbObjectError + 1779, "CCoupledElasticState", _
                "Для класса «" & mSteelClass(point) & "» не назначена модель арматуры."
            Set gradeModel = SteelModels.item(mSteelClass(point))
            mSteelModulus(point) = gradeModel.elasticModulus
            If mSteelModulus(point) <= 0# Then Err.Raise vbObjectError + 1779, "CCoupledElasticState", _
                "Для класса «" & mSteelClass(point) & "» не задан положительный модуль Es."
        End If
        mQuadrature.EvaluateShape x, y, localIndices, localValues, localX, localY
        For k = 1 To SHAPE_COUNT
            indices(k, point) = localIndices(k)
            mShape(k, point) = localValues(k)
            dx(k, point) = localX(k)
            dy(k, point) = localY(k)
        Next k
    Next point
    mPointCount = last
End Sub

' Подставляет в рабочую матрицу закон Гука либо приращение материала
' от замены объёма бетона одноосной арматурой. Бетон учитывается один раз.
Private Sub PointTangent(ByVal point As Long, ByRef tangent() As Double)
    Dim j As Long, k As Long
    If point <= mConcreteCount Then
        For j = 1 To STRESS_COMPONENTS
            For k = 1 To STRESS_COMPONENTS
                tangent(j, k) = mElastic(j, k)
            Next k
        Next j
    Else
        For j = 1 To STRESS_COMPONENTS
            For k = 1 To STRESS_COMPONENTS
                tangent(j, k) = mSteelModulus(point) * mSteelDirection(j, point) * mSteelDirection(k, point) - mElastic(j, k)
            Next k
        Next j
    End If
End Sub

' Нумерует базис с ненулевой опорой и сохраняет его локальные производные.
' Физические градиенты переводятся к коэффициентам u/L, v/L и w/L.
Private Sub PrepareOperators(ByRef indices() As Long, ByRef dx() As Double, ByRef dy() As Double)
    ReDim mSupport(1 To mQuadrature.BasisCount)
    Dim i As Long, k As Long, globalIndex As Long, active As Long
    For i = 1 To mPointCount
        If i <= mConcreteCount Then mArea = mArea + mWeight(i)
        If mWeight(i) <> 0# Then ' Нулевой вес контролирует материал, но не создаёт неизвестных с нулевой жёсткостью.
        For k = 1 To SHAPE_COUNT
            globalIndex = indices(k, i)
            If mSupport(globalIndex) = 0 Then
                If mShape(k, i) <> 0# Or dx(k, i) <> 0# Or dy(k, i) <> 0# Then mSupport(globalIndex) = -1
            End If
        Next k
        End If
    Next i
    For globalIndex = 1 To UBound(mSupport)
        If mSupport(globalIndex) = -1 Then
            active = active + 1
            mSupport(globalIndex) = active
        End If
    Next globalIndex
    mGradientBase = PLANE_DOF + 3 * active
    mGaugeBase = mGradientBase + PLANE_DOF
    mDof = mGaugeBase + GAUGES

    BuildPointOperators indices, dx, dy
End Sub

' Раскрывает подготовленное отображение опор в локальные операторы без изменения базиса и площади нормирования.
Private Sub BuildPointOperators(ByRef indices() As Long, ByRef dx() As Double, ByRef dy() As Double)
    Dim i As Long, k As Long, globalIndex As Long
    Set mFlatKernel = Nothing: mNativeBatchEnabled = False: mQueuedPointCount = 0
    Erase mQueuedPoints: Erase mQueuedCenter: Erase mQueuedDerivative: Erase mQueuedSlope
    Erase mSteelMatrices: Erase mPointKinematics
    If mPointCount > mConcreteCount Then ReDim mSteelMatrices(mConcreteCount + 1 To mPointCount)
    ReDim mActiveCount(1 To mPointCount)
    ReDim mActiveLocal(1 To LOCAL_DOF, 1 To mPointCount), mActiveGlobal(1 To LOCAL_DOF, 1 To mPointCount)
    ReDim mSectionDof(1 To LOCAL_DOF, 1 To mPointCount)
    ReDim mOperators(1 To 2, 1 To LOCAL_DOF, 1 To mPointCount)
    Dim u As Long, v As Long, w As Long
    Dim gx As Double, gy As Double
    For k = 1 To 3
        mFirstComponent(k) = 3: mSecondComponent(k) = 4 ' Продольная деформация. Второй коэффициент равен нулю.
    Next k
    mFirstComponent(4) = 5: mSecondComponent(4) = 6 ' Кручение входит в два продольных сдвига.
    For u = PLANE_DOF + 1 To LOCAL_DOF Step 3
        mFirstComponent(u) = 1: mSecondComponent(u) = 4
        mFirstComponent(u + 1) = 2: mSecondComponent(u + 1) = 4
        mFirstComponent(u + 2) = 5: mSecondComponent(u + 2) = 6
    Next u
    For i = 1 To mPointCount
        mWeight(i) = mWeight(i) / mArea
        mx(i) = mx(i) / mLength
        my(i) = my(i) / mLength
        For k = 1 To 4
            mSectionDof(k, i) = k
        Next k
        mOperators(1, 1, i) = 1#
        mOperators(1, 2, i) = my(i)
        mOperators(1, 3, i) = mx(i)
        mOperators(1, 4, i) = -my(i)
        mOperators(2, 4, i) = mx(i)
        For k = 1 To SHAPE_COUNT
            globalIndex = mSupport(indices(k, i))
            If globalIndex > 0 Then
                u = PLANE_DOF + 3 * k - 2
                v = u + 1: w = u + 2
                mSectionDof(u, i) = PLANE_DOF + 3 * globalIndex - 2
                mSectionDof(v, i) = mSectionDof(u, i) + 1
                mSectionDof(w, i) = mSectionDof(u, i) + 2
                gx = dx(k, i) * mLength: gy = dy(k, i) * mLength
                mOperators(1, u, i) = gx: mOperators(2, u, i) = gy
                mOperators(1, v, i) = gy: mOperators(2, v, i) = gx
                mOperators(1, w, i) = gx: mOperators(2, w, i) = gy
            End If
        Next k
        Dim degree As Long, count As Long
        count = 0
        For degree = 1 To LOCAL_DOF
            If mSectionDof(degree, i) > 0 Then
                count = count + 1
                mActiveLocal(count, i) = degree: mActiveGlobal(count, i) = mSectionDof(degree, i)
            End If
        Next degree
        mActiveCount(i) = count
    Next i
End Sub

' Собирает интегралы B^T D B, уравнения производных усилий и четыре условия
' ортогональности. Члены ?'zx, ?'zy, ?'zz берутся из D Bp d, где d = L dq/dz.
Private Sub Assemble()
    ReDim mMatrix(1 To mDof, 1 To mDof)
    Dim point As Long
    Dim tangent(1 To STRESS_COMPONENTS, 1 To STRESS_COMPONENTS) As Double
    For point = 1 To mPointCount
        PointTangent point, tangent
        AddPointTangent point, tangent, mMatrix
        If point <= mConcreteCount Then AddPointGauges point
    Next point
End Sub

' Вводит множитель точного ограничения без штрафной жёсткости.
Private Sub AddGauge(ByVal row As Long, ByVal gauge As Long, ByVal factor As Double)
    mMatrix(gauge, row) = mMatrix(gauge, row) + factor
    mMatrix(row, gauge) = mMatrix(row, gauge) + factor
End Sub

' Проверяет исходные уравнения, включая ортогональность и слабое равновесие.
Private Function EquilibriumVerified(ByRef solution() As Double, ByRef applied() As Double) As Boolean
    Dim i As Long, j As Long, term As Double, residual As Double, equationScale As Double
    For i = 1 To mDof
        residual = -applied(i): equationScale = Abs(applied(i))
        For j = 1 To mDof
            term = mMatrix(j, i) * solution(j)
            residual = residual + term
            equationScale = equationScale + Abs(term)
        Next j
        If Abs(residual) > 0.0000000001 * equationScale + 0.0000000000001 Then Exit Function
    Next i
    EquilibriumVerified = True
End Function

' Независимо от строк матрицы интегрирует индикаторы полного силового винта.
Private Sub RecoverFields(ByRef solution() As Double, ByRef recovered() As Double, ByRef stress() As Double)
    ReDim recovered(1 To 6)
    ReDim stress(1 To STRESS_COMPONENTS, 1 To mPointCount)
    Dim point As Long, j As Long, k As Long
    Dim strain(1 To STRESS_COMPONENTS) As Double, localStress(1 To STRESS_COMPONENTS) As Double
    Dim tangent(1 To STRESS_COMPONENTS, 1 To STRESS_COMPONENTS) As Double
    For point = 1 To mPointCount
        PointTangent point, tangent
        PointStrain point, solution, strain
        For j = 1 To STRESS_COMPONENTS
            localStress(j) = 0#
            For k = 1 To STRESS_COMPONENTS
                localStress(j) = localStress(j) + tangent(j, k) * strain(k)
            Next k
            stress(j, point) = localStress(j)
        Next j
        AccumulateResultants point, localStress, recovered
    Next point
End Sub

' Возвращает полную размерность уравнений до конденсации.
Friend Property Get DegreeCount() As Long
    DegreeCount = mDof
End Property

' Возвращает число уравнений равновесия перед блоком продольных градиентов.
Friend Property Get AxialGradientRowOffset() As Long
    AxialGradientRowOffset = mGradientBase
End Property

' Возвращает координаты и вес в том же масштабе, в котором собираются слабые продольные уравнения.
Friend Sub CopyAxialIntegrationPoint(ByVal point As Long, ByRef x As Double, ByRef y As Double, ByRef weight As Double)
    x = mx(point): y = my(point): weight = mWeight(point)
End Sub

' Возвращает число точек интегрирования бетона и поправок от стали.
Friend Property Get pointCount() As Long
    pointCount = mPointCount
End Property

' Возвращает число материальных точек бетона, включая контроль границ с нулевым весом, до поправок замещения.
Friend Property Get ConcretePointCount() As Long
    ConcretePointCount = mConcreteCount
End Property

' Создаёт общий снимок квадратуры только при публикации первого принятого НДС.
Friend Property Get ForcePointSnapshot() As CCoupledForcePointSnapshot
    If mForcePointSnapshot Is Nothing Then
        Dim snapshot As New CCoupledForcePointSnapshot
        snapshot.Capture Me
        Set mForcePointSnapshot = snapshot
    End If
    Set ForcePointSnapshot = mForcePointSnapshot
End Property

' Сообщает о дополнительных узлах внутреннего поля сверх одного кубического интервала.
' Признак относится к базису геометрии, а не к числу точек интегрирования.
Friend Property Get HasRefinedField() As Boolean
    HasRefinedField = (mQuadrature.BasisCount > SHAPE_COUNT)
End Property

' Расшифровывает строку силового равновесия в журнале. Номер строки
' зависит от разрешения базиса. Ограничители перемещений идут после сил.
Friend Function EquilibriumEquationDescription(ByVal row As Long) As String
    Dim component As Long, prefix As String
    If row < 1 Or row > mGaugeBase Then Exit Function
    If row <= PLANE_DOF Then
        component = row
        prefix = "равновесие по "
    ElseIf row > mGradientBase Then
        component = row - mGradientBase
        prefix = "продольный градиент "
    Else
        Select Case (row - PLANE_DOF - 1) Mod 3
            Case 0: EquilibriumEquationDescription = "внутреннее равновесие по перемещению u"
            Case 1: EquilibriumEquationDescription = "внутреннее равновесие по перемещению v"
            Case 2: EquilibriumEquationDescription = "внутреннее равновесие по депланации w"
        End Select
        Exit Function
    End If
    Select Case component
        Case 1: EquilibriumEquationDescription = prefix & "N"
        Case 2: EquilibriumEquationDescription = prefix & "Mx"
        Case 3: EquilibriumEquationDescription = prefix & "My"
        Case 4: EquilibriumEquationDescription = prefix & "T"
    End Select
End Function

' Готовит правые части равновесия в масштабе напряжений.
' Моменты заданы относительно подготовленного численного начала.
Friend Sub LoadEquations(ByVal force As Double, ByVal mx As Double, ByVal my As Double, _
        ByVal torque As Double, ByVal qx As Double, ByVal qy As Double, ByRef external() As Double)
    ReDim external(1 To mDof)
    external(1) = force / mArea
    external(2) = mx / mArea / mLength
    external(3) = my / mArea / mLength
    external(4) = torque / mArea / mLength
    external(mGradientBase + 2) = qy / mArea
    external(mGradientBase + 3) = qx / mArea
End Sub


' Вычисляет тензор в точке сечения на продольной станции z/L.
Friend Sub PointStrainAtStation(ByVal point As Long, ByRef field() As Double, ByVal position As Double, ByRef strain() As Double)
    PointStrain point, field, strain
    If position = 0# Then Exit Sub
    Dim slope(1 To 6) As Double, i As Long
    AxialGradientAtPoint point, field, slope
    For i = 1 To 6: strain(i) = strain(i) + position * slope(i): Next i
End Sub

' Проверяет, нужны ли касательные столбцы для продольного градиента напряжений.
Friend Function HasAxialGradient(ByRef field() As Double) As Boolean
    Dim i As Long
    For i = mGradientBase + 1 To mGaugeBase
        If field(i) <> 0# Then
            HasAxialGradient = True
            Exit Function
        End If
    Next i
End Function

' Возвращает Bp·d для данной точки в безразмерных координатах модели.
' Из кинематики продольная производная ненулевая только в zz, xz и yz.
Friend Sub AxialGradientAtPoint(ByVal point As Long, ByRef field() As Double, ByRef gradient() As Double)
    gradient(3) = field(mGradientBase + 1) + _
        my(point) * field(mGradientBase + 2) + mx(point) * field(mGradientBase + 3)
    gradient(5) = -my(point) * field(mGradientBase + 4)
    gradient(6) = mx(point) * field(mGradientBase + 4)
End Sub

' Готовит линейные меры средних инженерных сдвигов по площади бетона.
' Вес бетона относится к полной области, включая места расположения стержней.
Friend Sub MeanShearProjections(ByRef alongX() As Double, ByRef alongY() As Double)
    ReDim alongX(1 To mDof), alongY(1 To mDof)
    Dim point As Long, localIndex As Long, degree As Long, weight As Double
    For point = 1 To mConcreteCount
        weight = mWeight(point)
        For localIndex = PLANE_DOF To LOCAL_DOF Step 3 ' Кручение и продольные перемещения w.
            degree = mSectionDof(localIndex, point)
            If degree > 0 Then
                alongX(degree) = alongX(degree) + weight * mOperators(1, localIndex, point)
                alongY(degree) = alongY(degree) + weight * mOperators(2, localIndex, point)
            End If
        Next localIndex
    Next point
End Sub

' Деформации материальной точки от общих деформаций и внутренних полей.
' Порядок ?xx, ?yy, ?zz, ?xy, ?xz, ?yz. Вызывающий переиспользует массив.
Friend Sub PointStrain(ByVal point As Long, ByRef field() As Double, ByRef strain() As Double)
    Dim x As Double, y As Double
    x = mx(point): y = my(point)
    strain(1) = 0#: strain(2) = 0#: strain(3) = field(1) + y * field(2) + x * field(3)
    strain(4) = 0#: strain(5) = -y * field(4): strain(6) = x * field(4)

    Dim localIndex As Long, degree As Long, gx As Double, gy As Double
    Dim u As Double, v As Double, w As Double
    ' BuildPointOperators записывает три перемещения каждой функции подряд, с общими производными формы.
    For localIndex = PLANE_DOF + 1 To LOCAL_DOF Step 3
        degree = mSectionDof(localIndex, point)
        If degree > 0 Then
            gx = mOperators(1, localIndex, point): gy = mOperators(2, localIndex, point)
            u = field(degree): v = field(degree + 1): w = field(degree + 2)
            strain(1) = strain(1) + gx * u
            strain(2) = strain(2) + gy * v
            strain(4) = strain(4) + gy * u + gx * v
            strain(5) = strain(5) + gx * w
            strain(6) = strain(6) + gy * w
        End If
    Next localIndex
End Sub

' Готовит деформации текущей пробы из тех же операторов. Силовая проба пропускает точки без веса.
Friend Function PreparePointKinematics(ByRef field() As Double, ByVal onlyWeighted As Boolean) As Boolean
    If mFlatKernel Is Nothing Then Exit Function
    If Not mFlatKernel.PointStrainAvailable Then Exit Function
    PreparePointKinematics = mFlatKernel.TryPointStrains(mPointCount, UBound(field), mGradientBase, onlyWeighted, _
        VarPtr(field(1)), VarPtr(mx(1)), VarPtr(my(1)), VarPtr(mWeight(1)), VarPtr(mOperators(1, 1, 1)), _
        VarPtr(mActiveCount(1)), VarPtr(mActiveLocal(1, 1)), VarPtr(mActiveGlobal(1, 1)), VarPtr(mPointKinematics(1, 1)))
End Function

' Читает центральный тензор после успешной подготовки текущей пробы.
Friend Sub PreparedPointStrain(ByVal point As Long, ByRef strain() As Double)
    CopyTensorBytes VarPtr(strain(1)), VarPtr(mPointKinematics(1, point)), STRAIN_BYTES
End Sub

' Заполняет три ненулевые компоненты градиента в изначально нулевом массиве точки.
Friend Sub PreparedAxialGradient(ByVal point As Long, ByRef gradient() As Double)
    gradient(3) = mPointKinematics(7, point): gradient(5) = mPointKinematics(8, point): gradient(6) = mPointKinematics(9, point)
End Sub

' Добавляет произведение транспонированного оператора B на вектор v для центральной станции по тем же ненулевым коэффициентам, что PointStrain.
Friend Sub AddCentralStrainGradient(ByVal point As Long, ByRef localGradient() As Double, ByRef gradient() As Double)
    Dim localIndex As Long, degree As Long
    For localIndex = 1 To LOCAL_DOF
        degree = mSectionDof(localIndex, point)
        If degree > 0 Then
            gradient(degree) = gradient(degree) + mOperators(1, localIndex, point) * localGradient(mFirstComponent(localIndex)) _
                    + mOperators(2, localIndex, point) * localGradient(mSecondComponent(localIndex))
        End If
    Next localIndex
End Sub

' Добавляет транспонированный оператор деформаций на заданной продольной станции.
' От центра отличаются только четыре коэффициента продольного градиента.
Friend Sub AddStationStrainGradient(ByVal point As Long, ByVal position As Double, _
        ByRef localGradient() As Double, ByRef gradient() As Double)
    AddCentralStrainGradient point, localGradient, gradient
    If position = 0# Then Exit Sub
    gradient(mGradientBase + 1) = gradient(mGradientBase + 1) + position * localGradient(3)
    gradient(mGradientBase + 2) = gradient(mGradientBase + 2) + position * (localGradient(3) * my(point))
    gradient(mGradientBase + 3) = gradient(mGradientBase + 3) + position * (localGradient(3) * mx(point))
    gradient(mGradientBase + 4) = gradient(mGradientBase + 4) + position * (localGradient(5) * -my(point) + localGradient(6) * mx(point))
End Sub

' Возвращает оператор максимального приращения деформации по трём станциям.
' Для точки идут ?xx, ?yy, ?xy, затем пары ?/+ для ?zz, ?xz и ?yz.
' Центральные значения трёх пар лежат между крайними; связи и lambda не входят в деформации.
Friend Sub CopySpatialStrainCoefficients(ByVal axialHalfStep As Double, ByRef coefficients() As Double)
    Const ROWS_PER_POINT As Long = 9
    ReDim coefficients(1 To mDof + 1, 1 To ROWS_PER_POINT * mPointCount)
    Dim lower(1 To STRESS_COMPONENTS) As Long, upper(1 To STRESS_COMPONENTS) As Long
    lower(1) = 1: upper(1) = 1
    lower(2) = 2: upper(2) = 2
    lower(4) = 3: upper(4) = 3
    lower(3) = 4: upper(3) = 5
    lower(5) = 6: upper(5) = 7
    lower(6) = 8: upper(6) = 9
    Dim point As Long, rowOffset As Long, localIndex As Long, degree As Long
    Dim first As Long, second As Long, firstValue As Double, secondValue As Double
    For point = 1 To mPointCount
        rowOffset = ROWS_PER_POINT * (point - 1)
        For localIndex = 1 To LOCAL_DOF
            degree = mSectionDof(localIndex, point)
            If degree > 0 Then
                first = mFirstComponent(localIndex): second = mSecondComponent(localIndex)
                firstValue = mOperators(1, localIndex, point)
                secondValue = mOperators(2, localIndex, point)
                coefficients(degree, rowOffset + lower(first)) = firstValue
                coefficients(degree, rowOffset + upper(first)) = firstValue
                coefficients(degree, rowOffset + lower(second)) = secondValue
                coefficients(degree, rowOffset + upper(second)) = secondValue
            End If
        Next localIndex
        For localIndex = 1 To PLANE_DOF ' Первые четыре оператора также задают кинематику продольного градиента.
            degree = mGradientBase + localIndex
            first = mFirstComponent(localIndex): second = mSecondComponent(localIndex)
            firstValue = axialHalfStep * mOperators(1, localIndex, point)
            secondValue = axialHalfStep * mOperators(2, localIndex, point)
            coefficients(degree, rowOffset + lower(first)) = -firstValue
            coefficients(degree, rowOffset + upper(first)) = firstValue
            If lower(second) <> upper(second) Then
                coefficients(degree, rowOffset + lower(second)) = -secondValue
                coefficients(degree, rowOffset + upper(second)) = secondValue
            End If
        Next localIndex
    Next point
End Sub

' Снимает продольное перемещение w в мм в исходных координатах сечения.
' В поле передаются общие, внутренние и служебные степени свободы этой сетки.
Friend Function WarpingAt(ByVal x As Double, ByVal y As Double, ByRef field() As Double) As Double
    Dim fieldStrain(1 To STRESS_COMPONENTS) As Double, warping As Double
    KinematicsAt x, y, field, fieldStrain, warping
    WarpingAt = warping
End Function

' Определяет деформации и продольное перемещение в исходной точке x,y.
' Использует те же функции и нормирование, что операторы материальных точек.
Friend Sub KinematicsAt(ByVal x As Double, ByVal y As Double, ByRef field() As Double, _
        ByRef strain() As Double, ByRef warping As Double)
    Dim point As TOutputKinematicPoint
    PrepareKinematicPoint x, y, point
    ApplyKinematicPoint point, field, strain, warping
End Sub

' Сохраняет геометрию центров ячеек при неизменных сечении и базисе.
Friend Sub PrepareConcreteOutputKinematics(ByVal section As CSectionModel, ByVal budget As CCoupledWallBudget)
    If mOutputSection Is section Then
        If mOutputSectionRevision = section.revision Then Exit Sub
    End If
    Set mOutputSection = Nothing
    ReDim mOutputKinematics(1 To section.ConcreteCount)
    Dim i As Long
    For i = 1 To section.ConcreteCount
        If i Mod 64 = 1 Then
            If Not budget Is Nothing Then budget.RequireAvailable
        End If
        PrepareKinematicPoint section.ConcreteX(i), section.ConcreteY(i), mOutputKinematics(i)
    Next i
    mOutputSectionRevision = section.revision
    Set mOutputSection = section
End Sub

' Считывает кинематику центра ячейки из подготовленного оператора.
Friend Sub ConcreteOutputKinematics(ByVal index As Long, ByRef field() As Double, _
        ByRef strain() As Double, ByRef warping As Double)
    ApplyKinematicPoint mOutputKinematics(index), field, strain, warping
End Sub

' Вычисляет форму и производные без участия материала или траектории.
Private Sub PrepareKinematicPoint(ByVal x As Double, ByVal y As Double, ByRef point As TOutputKinematicPoint)
    Dim indices(1 To SHAPE_COUNT) As Long, values(1 To SHAPE_COUNT) As Double
    Dim dx(1 To SHAPE_COUNT) As Double, dy(1 To SHAPE_COUNT) As Double
    Dim k As Long, active As Long, count As Long
    point.x = x - mQuadrature.frame.originX: point.y = y - mQuadrature.frame.originY
    mQuadrature.EvaluateShape point.x, point.y, indices, values, dx, dy
    For k = 1 To SHAPE_COUNT
        active = mSupport(indices(k))
        If active > 0 Then
            count = count + 1
            point.degree(count) = PLANE_DOF + 3 * active
            point.value(count) = values(k)
            point.slopeX(count) = dx(k) * mLength
            point.slopeY(count) = dy(k) * mLength
        End If
    Next k
    point.count = count
End Sub

' Применяет общий оператор с исходным порядком сложения деформаций.
Private Sub ApplyKinematicPoint(ByRef point As TOutputKinematicPoint, ByRef field() As Double, _
        ByRef strain() As Double, ByRef warping As Double)
    strain(1) = 0#: strain(2) = 0#: strain(4) = 0#: warping = 0#
    strain(3) = field(1) + (field(2) * point.y + field(3) * point.x) / mLength
    strain(5) = -field(4) * point.y / mLength: strain(6) = field(4) * point.x / mLength
    Dim k As Long, active As Long, u As Double, v As Double, w As Double, gx As Double, gy As Double
    For k = 1 To point.count
        active = point.degree(k)
        u = field(active - 2): v = field(active - 1): w = field(active)
        gx = point.slopeX(k): gy = point.slopeY(k)
        strain(1) = strain(1) + gx * u
        strain(2) = strain(2) + gy * v
        strain(4) = strain(4) + gy * u + gx * v
        strain(5) = strain(5) + gx * w
        strain(6) = strain(6) + gy * w
        warping = warping + point.value(k) * w
    Next k
    warping = warping * mLength ' Коэффициенты внутренних перемещений нормированы по габариту.
End Sub

' Возвращает обобщённые деформации в начале координат модели и закручивание.
Friend Sub GeneralizedDeformation(ByRef field() As Double, ByRef epsilon0 As Double, ByRef kappaX As Double, _
        ByRef kappaY As Double, ByRef twist As Double)
    kappaX = field(2) / mLength: kappaY = field(3) / mLength: twist = field(4) / mLength
    epsilon0 = mQuadrature.frame.OriginalStrain(field(1), kappaX, kappaY)
End Sub

' Возвращает класс материала конкретного продольного или поперечного стержня.
Friend Property Get SteelClassAt(ByVal point As Long) As String
    SteelClassAt = mSteelClass(point)
End Property

' Возвращает проекцию деформации на ось стержня. Точка находится после бетона.
Friend Sub steelProjection(ByVal point As Long, ByRef direction() As Double)
    Dim j As Long
    For j = 1 To STRESS_COMPONENTS
        direction(j) = mSteelDirection(j, point)
    Next j
End Sub

' Подбирает поправку множителя среднего продольного перемещения при заданной невязке.
' Пересекает интервалы допустимых поправок по слабым уравнениям, не меняя поле и нагрузку.
Friend Function TryWarpGaugeCorrection(ByRef residual() As Double, ByVal tolerance As Double, _
        ByRef gauge As Long, ByRef change As Double) As Boolean
    If tolerance <= 0# Then Exit Function
    Dim row As Long, gaugeIndex As Long, weight As Double, value As Double
    Dim lower As Double, upper As Double, rowLower As Double, rowUpper As Double, bounded As Boolean
    gaugeIndex = mGaugeBase + WARP_GAUGE_OFFSET
    On Error GoTo Unavailable
    For row = 1 To mGaugeBase
        weight = mMatrix(gaugeIndex, row): value = residual(row)
        If weight = 0# Then
            If Abs(value) > tolerance Then Exit Function
        Else
            If weight < 0# Then Exit Function ' Интегралы функций среднего перемещения неотрицательны.
            rowLower = (-tolerance - value) / weight: rowUpper = (tolerance - value) / weight
            If bounded Then
                lower = GeomMax(lower, rowLower): upper = GeomMin(upper, rowUpper)
                If lower > upper Then Exit Function
            Else
                lower = rowLower: upper = rowUpper: bounded = True
            End If
        End If
    Next row
    If Not bounded Then Exit Function
    Dim midpoint As Double: midpoint = 0.5 * lower + 0.5 * upper
    If midpoint = 0# Then Exit Function
    gauge = gaugeIndex: change = midpoint
    TryWarpGaugeCorrection = True
    Exit Function

Unavailable:
    If Err.number <> 6 And Err.number <> 11 Then Err.Raise Err.number, Err.source, Err.description
End Function

' Готовит буфер нелинейных уравнений и добавляет четыре точных ограничения.
' Материальные вклады накапливаются вызовами AddPointEquilibrium.
Friend Sub StartEquations(ByRef field() As Double, ByRef external() As Double, ByRef residual() As Double, _
        ByRef linearized() As Double, ByVal assembleMatrix As Boolean)
    ReDim residual(1 To mDof)
    If assembleMatrix Then ReDim linearized(1 To mDof, 1 To mDof)
    Dim row As Long, gauge As Long, value As Double
    For row = 1 To mDof
        residual(row) = -external(row)
    Next row
    For gauge = mGaugeBase + 1 To mDof
        For row = 1 To mGaugeBase
            value = mMatrix(gauge, row)
            If value <> 0# Then
                residual(row) = residual(row) + value * field(gauge)
                residual(gauge) = residual(gauge) + value * field(row)
                If assembleMatrix Then
                    linearized(gauge, row) = value
                    linearized(row, gauge) = value
                End If
            End If
        Next row
    Next gauge
End Sub

' Добавляет слабое равновесие для напряжения и продольного градиента D Bp d.
' D и история материала фиксируются на данной линеаризации. После каждой
' пробы вызывающий пересобирает невязку по фактическим напряжениям и D.
Friend Sub AddPointEquilibrium(ByVal point As Long, ByRef field() As Double, _
        ByRef stress() As Double, ByRef tangent() As Double, ByRef residual() As Double, _
        ByRef linearized() As Double, ByVal assembleMatrix As Boolean, ByRef resultants() As Double, _
        Optional ByVal useAxialGradient As Boolean = True)
    Dim axialGradient(1 To STRESS_COMPONENTS) As Double
    Dim weightedGradient(1 To STRESS_COMPONENTS) As Double
    If useAxialGradient Then
        Dim j As Long, weight As Double: weight = mWeight(point)
        AxialGradientAtPoint point, field, axialGradient
        For j = 1 To STRESS_COMPONENTS
            weightedGradient(j) = weight * (tangent(j, 3) * axialGradient(3) + tangent(j, 5) * axialGradient(5) + tangent(j, 6) * axialGradient(6))
        Next j
    End If
    AccumulatePointEquilibrium point, stress, weightedGradient, residual, resultants
    If assembleMatrix Then AddPointTangent point, tangent, linearized
End Sub

' Добавляет равновесие по центральным напряжениям и секущему продольному
' градиенту. Касательная разделяет производные по полю и по его уклонам.
Friend Sub AddSpatialPointEquilibrium(ByVal point As Long, ByRef stress() As Double, _
        ByRef centerTangent() As Double, ByRef stressGradient() As Double, ByRef strainTangent() As Double, _
        ByRef slopeTangent() As Double, ByRef residual() As Double, ByRef linearized() As Double, _
        ByVal assembleMatrix As Boolean, ByRef resultants() As Double, _
        Optional ByVal flatAssembly As Boolean = False)
    Dim weightedGradient(1 To STRESS_COMPONENTS) As Double
    Dim j As Long, weight As Double: weight = mWeight(point)
    For j = 1 To STRESS_COMPONENTS
        weightedGradient(j) = weight * stressGradient(j)
    Next j
    AccumulatePointEquilibrium point, stress, weightedGradient, residual, resultants
    If Not assembleMatrix Then Exit Sub
    If point > mConcreteCount Then
        If AddUniformSteelMatrix(point, centerTangent, strainTangent, slopeTangent, linearized, mSteelMatrices(point), flatAssembly) Then Exit Sub
    End If
    If flatAssembly Then
        If mNativeBatchEnabled Then
            mQueuedPointCount = mQueuedPointCount + 1
            mQueuedPoints(mQueuedPointCount) = point
            CopyTensorBytes VarPtr(mQueuedCenter(1, 1, mQueuedPointCount)), VarPtr(centerTangent(1, 1)), TANGENT_BYTES
            CopyTensorBytes VarPtr(mQueuedDerivative(1, 1, mQueuedPointCount)), VarPtr(strainTangent(1, 1)), TANGENT_BYTES
            CopyTensorBytes VarPtr(mQueuedSlope(1, 1, mQueuedPointCount)), VarPtr(slopeTangent(1, 1)), TANGENT_BYTES
        Else
            AddSpatialFlatTangent point, centerTangent, strainTangent, slopeTangent
        End If
    Else
        AddSpatialCenterGradientTangent point, centerTangent, strainTangent, slopeTangent, linearized
    End If
End Sub

' Проецирует напряжения и взвешенный продольный градиент в общие уравнения.
' Шесть физических усилий вычисляются по напряжениям центральной точки.
Private Sub AccumulatePointEquilibrium(ByVal point As Long, ByRef stress() As Double, _
        ByRef weightedGradient() As Double, ByRef residual() As Double, ByRef resultants() As Double)
    Dim weight As Double, x As Double, y As Double
    Dim sx As Double, sy As Double, sz As Double, sxy As Double, sxz As Double, syz As Double
    Dim dz As Double, dxz As Double, dyz As Double
    weight = mWeight(point): x = mx(point): y = my(point)
    sx = stress(1) * weight: sy = stress(2) * weight: sz = stress(3) * weight
    sxy = stress(4) * weight: sxz = stress(5) * weight: syz = stress(6) * weight
    dz = weightedGradient(3): dxz = weightedGradient(5): dyz = weightedGradient(6)
    residual(1) = residual(1) + sz
    residual(2) = residual(2) + y * sz
    residual(3) = residual(3) + x * sz
    residual(4) = residual(4) + (-y * sxz + x * syz)
    residual(mGradientBase + 1) = residual(mGradientBase + 1) + dz
    residual(mGradientBase + 2) = residual(mGradientBase + 2) + y * dz
    residual(mGradientBase + 3) = residual(mGradientBase + 3) + x * dz
    residual(mGradientBase + 4) = residual(mGradientBase + 4) + (-y * dxz + x * dyz)

    Dim localIndex As Long, shapeIndex As Long, row As Long, gx As Double, gy As Double, shape As Double
    localIndex = PLANE_DOF + 1
    For shapeIndex = 1 To SHAPE_COUNT
        row = mSectionDof(localIndex, point)
        If row > 0 Then
            gx = mOperators(1, localIndex, point): gy = mOperators(2, localIndex, point)
            shape = mShape(shapeIndex, point)
            residual(row) = residual(row) + (gx * sx + gy * sxy - shape * dxz)
            residual(row + 1) = residual(row + 1) + (gy * sy + gx * sxy - shape * dyz)
            residual(row + 2) = residual(row + 2) + (gx * sxz + gy * syz - shape * dz)
        End If
        localIndex = localIndex + 3
    Next shapeIndex
    AccumulateResultants point, stress, resultants
End Sub

' Проецирует производную градиента напряжений в слабое равновесие.
' Для уклонов используются только четыре обобщённые компоненты, для
' деформации центрального сечения также участвуют внутренние перемещения.
Friend Sub AddPointGradientTangent(ByVal point As Long, ByRef stressGradientDerivative() As Double, _
        ByRef linearized() As Double, Optional ByVal useGradientDofs As Boolean = False)
    Dim weighted(1 To STRESS_COMPONENTS, 1 To LOCAL_DOF) As Double
    Dim a As Long, b As Long, row As Long, col As Long, first As Long, second As Long
    Dim value As Double, shapeValue As Double, traction As Long, coeffFirst As Double, coeffSecond As Double
    Dim columnCount As Long, columnOffset As Long
    columnCount = LOCAL_DOF
    If useGradientDofs Then
        columnCount = PLANE_DOF: columnOffset = mGradientBase
    End If
    WeightTangentColumns point, stressGradientDerivative, weighted, columnCount
    For a = 1 To LOCAL_DOF
        row = mSectionDof(a, point)
        If row > 0 Then
            If a <= PLANE_DOF Then
                row = mGradientBase + a
                first = mFirstComponent(a): second = mSecondComponent(a)
                coeffFirst = mOperators(1, a, point): coeffSecond = mOperators(2, a, point)
                For b = 1 To columnCount
                    col = mSectionDof(b, point)
                    If col > 0 Then
                        value = coeffFirst * weighted(first, b) + coeffSecond * weighted(second, b)
                        col = col + columnOffset
                        linearized(col, row) = linearized(col, row) + value
                    End If
                Next b
            Else
                traction = TractionComponent(a)
                shapeValue = mShape((a - PLANE_DOF - 1) \ 3 + 1, point)
                For b = 1 To columnCount
                    col = mSectionDof(b, point)
                    If col > 0 Then
                        col = col + columnOffset
                        linearized(col, row) = linearized(col, row) - shapeValue * weighted(traction, b)
                    End If
                Next b
            End If
        End If
    Next a
End Sub

' Добавляет блок B? D B для напряжений центральной точки. При локальном
' описании градиента Dg также заполняет производную этого члена по уклонам.
Private Sub AddPointTangent(ByVal point As Long, ByRef tangent() As Double, ByRef linearized() As Double, _
        Optional ByVal includeGradientColumns As Boolean = True)
    Dim weighted(1 To STRESS_COMPONENTS, 1 To LOCAL_DOF) As Double
    Dim a As Long, b As Long, row As Long, col As Long, traction As Long, first As Long, second As Long
    Dim value As Double, shapeValue As Double, coeffFirst As Double, coeffSecond As Double
    WeightTangentColumns point, tangent, weighted
    For a = 1 To LOCAL_DOF
        row = mSectionDof(a, point)
        If row > 0 Then
            first = mFirstComponent(a): second = mSecondComponent(a)
            coeffFirst = mOperators(1, a, point): coeffSecond = mOperators(2, a, point)
            For b = 1 To LOCAL_DOF
                col = mSectionDof(b, point)
                If col > 0 Then
                    value = coeffFirst * weighted(first, b) + coeffSecond * weighted(second, b)
                    linearized(col, row) = linearized(col, row) + value
                    If includeGradientColumns And a <= PLANE_DOF And b <= PLANE_DOF Then
                        linearized(mGradientBase + b, mGradientBase + a) = _
                            linearized(mGradientBase + b, mGradientBase + a) + value
                    End If
                End If
            Next b
            If includeGradientColumns And a > PLANE_DOF Then
                traction = TractionComponent(a)
                shapeValue = mShape((a - PLANE_DOF - 1) \ 3 + 1, point)
                For b = 1 To PLANE_DOF
                    linearized(mGradientBase + b, row) = linearized(mGradientBase + b, row) - _
                        shapeValue * weighted(traction, b)
                Next b
            End If
        End If
    Next a
End Sub

' Умножает D на два сохранённых коэффициента каждой колонки B и вес точки.
' Порядок слагаемых совпадает с порядком компонент тензора напряжений.
Private Sub WeightTangentColumns(ByVal point As Long, ByRef tangent() As Double, ByRef weighted() As Double, _
        Optional ByVal columnCount As Long = LOCAL_DOF)
    Dim b As Long, j As Long, first As Long, second As Long
    Dim weight As Double, coeffFirst As Double, coeffSecond As Double
    weight = mWeight(point)
    For b = 1 To columnCount
        If mSectionDof(b, point) > 0 Then
            first = mFirstComponent(b): second = mSecondComponent(b)
            coeffFirst = mOperators(1, b, point): coeffSecond = mOperators(2, b, point)
            For j = 1 To STRESS_COMPONENTS
                weighted(j, b) = (tangent(j, first) * coeffFirst + tangent(j, second) * coeffSecond) * weight
            Next j
        End If
    Next b
End Sub

' Возвращает компоненту вектора напряжений на продольной площадке.
Private Function TractionComponent(ByVal localDegree As Long) As Long
    Select Case (localDegree - PLANE_DOF - 1) Mod 3
        Case 0: TractionComponent = 5
        Case 1: TractionComponent = 6
        Case 2: TractionComponent = 3
    End Select
End Function

' Суммирует шесть физических усилий относительно численного начала.
Private Sub AccumulateResultants(ByVal point As Long, ByRef stress() As Double, ByRef resultants() As Double)
    Dim area As Double, momentWeight As Double
    area = mArea * mWeight(point)
    momentWeight = area * mLength
    resultants(1) = resultants(1) + area * stress(3)
    resultants(2) = resultants(2) + momentWeight * stress(3) * my(point)
    resultants(3) = resultants(3) + momentWeight * stress(3) * mx(point)
    resultants(4) = resultants(4) + momentWeight * (mx(point) * stress(6) - my(point) * stress(5))
    resultants(5) = resultants(5) + area * stress(5)
    resultants(6) = resultants(6) + area * stress(6)
End Sub

' Сверяет компоненты с общим приводимым масштабом сил и плечом mLength.
Private Function ResultantsVerified(ByRef recovered() As Double, ByVal n As Double, ByVal mx As Double, _
        ByVal my As Double, ByVal torque As Double, ByVal qx As Double, ByVal qy As Double) As Boolean
    Dim forceScale As Double, momentScale As Double
    forceScale = Abs(n) + Abs(qx) + Abs(qy) + (Abs(mx) + Abs(my) + Abs(torque)) / mLength
    forceScale = 0.00000001 * forceScale + 0.0000001
    momentScale = forceScale * mLength
    ResultantsVerified = Abs(recovered(1) - n) <= forceScale And Abs(recovered(2) - mx) <= momentScale And _
        Abs(recovered(3) - my) <= momentScale And Abs(recovered(4) - torque) <= momentScale And _
        Abs(recovered(5) - qx) <= forceScale And Abs(recovered(6) - qy) <= forceScale
End Function

' Приводит слабые строки к шести знаковым невязкам усилий в МПа.
' Столбцы соответствуют слабым уравнениям, строки идут в порядке N, Mx, My, T, Qx, Qy.
' Линейные пробы w берутся от центра бетонной квадратуры, который может отличаться от численного начала.
Friend Sub CopyResultantResidualProjection(ByRef projection() As Double)
    ReDim projection(1 To mGaugeBase, 1 To STRESS_COMPONENTS)
    Dim row As Long, basis As Long, warp As Long, warpGauge As Long
    For row = 1 To PLANE_DOF
        projection(row, row) = 1#
    Next row
    Dim alongX() As Double, alongY() As Double
    mQuadrature.CopyCoordinateCoefficients alongX, alongY
    warpGauge = mGaugeBase + WARP_GAUGE_OFFSET ' Закрепление среднего продольного перемещения использует только бетон.
    Dim weight As Double, weightSum As Double, centerX As Double, centerY As Double
    For basis = 1 To UBound(mSupport)
        If mSupport(basis) > 0 Then
            warp = PLANE_DOF + 3 * mSupport(basis)
            projection(warp, 5) = alongX(basis)
            projection(warp, 6) = alongY(basis)
            weight = mMatrix(warpGauge, warp)
            weightSum = weightSum + weight
            centerX = centerX + weight * alongX(basis)
            centerY = centerY + weight * alongY(basis)
        End If
    Next basis
    centerX = centerX / weightSum: centerY = centerY / weightSum
    For warp = PLANE_DOF + 3 To mGradientBase Step 3
        projection(warp, 5) = projection(warp, 5) - centerX
        projection(warp, 6) = projection(warp, 6) - centerY
    Next warp
    projection(mGradientBase + 3, 5) = 1# ' Градиент My добавляет заданное Qx и компенсирует производную sigmazz.
    projection(mGradientBase + 2, 6) = 1# ' Для Qy используется градиент Mx.
    projection(mGradientBase + 1, 5) = -centerX ' Учитываем перенос линейного поля от начала к центру квадратуры.
    projection(mGradientBase + 1, 6) = -centerY
End Sub

' Возвращает площадь квадратуры бетона, мм?, и характерное плечо, мм,
' приводящие силовые и моментные невязки к одному масштабу МПа.
Friend Sub CopyResultantResidualScales(ByRef area As Double, ByRef lengthScale As Double)
    area = mArea
    lengthScale = mLength
End Sub

' Строит квадратичное подпространство внутренних перемещений с сохранением
' общих координат, продольных градиентов и четырёх множителей связей.
' Геометрия и отверстия учитываются подготовленным отображением опор.
Friend Sub CopyQuadraticProjection(ByRef projection() As Double)
    Dim coefficients() As Double, basis As Long, active As Long, i As Long, component As Long
    mQuadrature.CopyQuadraticCoefficients coefficients
    ReDim projection(1 To 39, 1 To mDof)
    For i = 1 To PLANE_DOF: projection(i, i) = 1#: Next i
    For basis = 1 To UBound(mSupport)
        active = mSupport(basis)
        If active > 0 Then
            For i = 1 To 9
                For component = 1 To 3
                    projection(4 + 3 * (i - 1) + component, 4 + 3 * (active - 1) + component) = coefficients(i, basis)
                Next component
            Next i
        End If
    Next basis
    For i = 1 To PLANE_DOF
        projection(31 + i, mGradientBase + i) = 1#
        projection(35 + i, mGaugeBase + i) = 1#
    Next i
End Sub

' Проверяет независимые интегралы всех шести напряжений в масштабе МПа.
' Моменты делятся на характерное плечо, все компоненты на бетонную площадь.
Friend Function ResultantResidualNorm(ByRef actual() As Double, ByRef expected() As Double) As Double
    Dim i As Long, difference As Double
    For i = 1 To 6
        difference = Abs(actual(i) - expected(i)) / mArea
        If i >= 2 And i <= 4 Then difference = difference / mLength
        If difference > ResultantResidualNorm Then ResultantResidualNorm = difference
    Next i
End Function

' Возвращает линейный оператор продольной деформации стержня по координатам поля.
' Кинематические множители связей не входят в проекцию.
Friend Sub CopySteelStrainProjection(ByVal point As Long, ByRef projection() As Double, _
        Optional ByVal axialPosition As Double = 0#)
    ReDim projection(1 To mGaugeBase)
    Dim localIndex As Long, degree As Long
    For localIndex = 1 To LOCAL_DOF
        degree = mSectionDof(localIndex, point)
        If degree > 0 Then
            projection(degree) = projection(degree) + _
                mSteelDirection(mFirstComponent(localIndex), point) * mOperators(1, localIndex, point) + _
                mSteelDirection(mSecondComponent(localIndex), point) * mOperators(2, localIndex, point)
        End If
    Next localIndex
    projection(mGradientBase + 1) = projection(mGradientBase + 1) + axialPosition * mSteelDirection(3, point)
    projection(mGradientBase + 2) = projection(mGradientBase + 2) + axialPosition * my(point) * mSteelDirection(3, point)
    projection(mGradientBase + 3) = projection(mGradientBase + 3) + axialPosition * mx(point) * mSteelDirection(3, point)
    projection(mGradientBase + 4) = projection(mGradientBase + 4) + axialPosition * _
        (-my(point) * mSteelDirection(5, point) + mx(point) * mSteelDirection(6, point)) ' Та же продольная производная, что у AxialGradientAtPoint.
End Sub








' Добавляет только геометрические связи одной бетонной точки; используется основной и контрольной квадратурой.
Private Sub AddPointGauges(ByVal point As Long)
    Dim a As Long, degree As Long, axis As Long, shapeValue As Double
    For a = PLANE_DOF + 1 To UBound(mSectionDof, 1)
        degree = mSectionDof(a, point)
        If degree > 0 Then
            axis = (a - PLANE_DOF - 1) Mod 3 + 1
            shapeValue = mShape((a - PLANE_DOF - 1) \ 3 + 1, point) * mWeight(point)
            AddGauge degree, mGaugeBase + axis, shapeValue
            If axis = 1 Then AddGauge degree, mGaugeBase + 4, -my(point) * shapeValue
            If axis = 2 Then AddGauge degree, mGaugeBase + 4, mx(point) * shapeValue
        End If
    Next a
End Sub

' Создаёт численную проекцию заданных бетонных точек для контроля интегрирования.
' Сохраняет начало, площадь нормирования и все активные функции исходного базиса; не решает новое НДС.
Friend Function CreateIntegrationProbe(ByRef coordinates() As Double) As CCoupledElasticState
    Dim prepared As New CCoupledElasticState
    prepared.InitializeIntegrationProbe mQuadrature, mArea, mLength, mSupport, mDof, mGradientBase, mGaugeBase, mReferenceModulus, coordinates
    Set CreateIntegrationProbe = prepared
End Function

' Отличает контрольную проекцию с выделенными материальными историями от подготовленного решателя.
Friend Property Get IsIntegrationProbe() As Boolean
    IsIntegrationProbe = mIntegrationProbe
End Property

' Готовит локальные операторы без поиска опор, изменения базиса и факторизации матрицы.
' Координаты заданы в мм WCS, веса в мм2; непригодная точка требует исправления плана квадратуры.
Friend Sub InitializeIntegrationProbe(ByVal sourceQuadrature As CCoupledSectionQuadrature, ByVal sourceArea As Double, _
        ByVal sourceLength As Double, ByRef sourceSupport() As Long, ByVal sourceDof As Long, _
        ByVal sourceGradientBase As Long, ByVal sourceGaugeBase As Long, ByVal sourceModulus As Double, ByRef coordinates() As Double)
    If Not mQuadrature Is Nothing Then Err.Raise 5, "CCoupledElasticState", "Контрольная проекция подготавливается в новом экземпляре операторов."
    mConfigurationRevision = mConfigurationRevision + 1
    If LBound(coordinates, 1) <> 1 Or LBound(coordinates, 2) <> 1 Or UBound(coordinates, 2) <> 3 Then _
        Err.Raise 5, "CCoupledElasticState", "Передайте координаты X/Y и площадь каждой точки интегрирования."
    Dim count As Long: count = UBound(coordinates, 1)
    If count < 1 Or sourceArea <= 0# Then Err.Raise 5, "CCoupledElasticState", "Для контрольных точек подготовьте исходный базис сечения."
    Set mMeta = New CResultMeta: Set mPreparationMeta = New CResultMeta
    Set mQuadrature = sourceQuadrature
    mIntegrationProbe = True: mReferenceModulus = sourceModulus
    mArea = sourceArea: mLength = sourceLength: mSupport = sourceSupport
    mDof = sourceDof: mGradientBase = sourceGradientBase: mGaugeBase = sourceGaugeBase
    mPointCount = count: mConcreteCount = count
    ReDim mx(1 To count): ReDim my(1 To count): ReDim mWeight(1 To count)
    ReDim mShape(1 To SHAPE_COUNT, 1 To count)
    Dim indices() As Long, dx() As Double, dy() As Double
    ReDim indices(1 To SHAPE_COUNT, 1 To count): ReDim dx(1 To SHAPE_COUNT, 1 To count): ReDim dy(1 To SHAPE_COUNT, 1 To count)
    Dim point As Long, k As Long, component As Long, x As Double, y As Double
    Dim localIndex(1 To SHAPE_COUNT) As Long, shape(1 To SHAPE_COUNT) As Double
    Dim localX(1 To SHAPE_COUNT) As Double, localY(1 To SHAPE_COUNT) As Double
    Dim query As New CSectionGeometryQuery
    For point = 1 To count
        For component = 1 To 3: RequireFiniteProbeValue coordinates(point, component): Next component
        x = coordinates(point, 1): y = coordinates(point, 2)
        If coordinates(point, 3) < 0# Then Err.Raise 5, "CCoupledElasticState", "Площадь контрольной точки не может быть отрицательной."
        If Not query.ContainsPoint(mQuadrature.region, x, y) Then _
            Err.Raise 5, "CCoupledElasticState", "Контрольная точка " & CStr(point) & " находится вне бетонной области. Проверьте контуры и отверстия."
        mx(point) = x - mQuadrature.frame.originX: my(point) = y - mQuadrature.frame.originY
        mWeight(point) = coordinates(point, 3)
        mQuadrature.EvaluateShape mx(point), my(point), localIndex, shape, localX, localY
        For k = 1 To SHAPE_COUNT
            If mSupport(localIndex(k)) = 0 Then
                If shape(k) <> 0# Or localX(k) <> 0# Or localY(k) <> 0# Then _
                    Err.Raise 5, "CCoupledElasticState", "Уточнение требует новых функций базиса. Повторите подготовку сечения и расчёт из ненагруженного состояния."
            End If
            indices(k, point) = localIndex(k): mShape(k, point) = shape(k)
            dx(k, point) = localX(k): dy(k, point) = localY(k)
        Next k
    Next point
    BuildPointOperators indices, dx, dy
    ReDim mMatrix(1 To mDof, 1 To mDof)
    For point = 1 To count: AddPointGauges point: Next point
End Sub

' Приводит интегралы уравнений и шесть усилий к МПа с исходными площадью, плечом и модулем.
' Множители четырёх геометрических связей используют тот же масштаб E, что контроль основного решателя.
Friend Sub CopyNormalizedIntegrationValues(ByRef equations() As Double, ByRef resultants() As Double, ByRef values() As Double)
    If Not mIntegrationProbe Then Err.Raise 5, "CCoupledElasticState", "Нормирование интегранта требует подготовленной контрольной проекции."
    If LBound(equations) <> 1 Or UBound(equations) <> mDof Or LBound(resultants) <> 1 Or UBound(resultants) <> 6 Then _
        Err.Raise 5, "CCoupledElasticState", "Размер интегралов не совпадает с подготовленным базисом."
    ReDim values(1 To mDof + 6)
    Dim row As Long, normalizingScale As Double
    For row = 1 To mDof
        values(row) = equations(row)
        If row > mGaugeBase Then values(row) = values(row) * mReferenceModulus
    Next row
    For row = 1 To 6
        normalizingScale = mArea
        If row >= 2 And row <= 4 Then normalizingScale = normalizingScale * mLength
        values(mDof + row) = resultants(row) / normalizingScale
    Next row
End Sub

' Отсекает неконечные значения до подготовки геометрических операторов.
Private Sub RequireFiniteProbeValue(ByVal value As Double)
    Dim zero As Double
    If value <> value Then Err.Raise 5, "CCoupledElasticState", "Контрольная квадратура содержит неопределённое значение."
    zero = value - value
    If zero <> 0# Then Err.Raise 5, "CCoupledElasticState", "Контрольная квадратура содержит неконечное значение."
End Sub



' Возвращает исходное разбиение габарита по узлам сплайнов для автоматического контроля квадратуры.
Friend Sub CopyIntegrationCells(ByRef bounds() As Double)
    If mQuadrature Is Nothing Then Err.Raise 5, "CCoupledElasticState", "Подготовьте базис связанного расчёта."
    mQuadrature.CopyIntegrationCells bounds
End Sub

' Создаёт отдельные точки материала на части сечения без изменения исходной сетки и активных неизвестных.
' Пустое пересечение с бетоном возвращает Nothing; веса и контуры готовит общий построитель конечной квадратуры.
Friend Function CreateCellIntegrationProbe(ByVal minX As Double, ByVal minY As Double, ByVal maxX As Double, ByVal maxY As Double, _
        ByVal orderX As Long, ByVal orderY As Long) As CCoupledElasticState
    If mQuadrature Is Nothing Then Err.Raise 5, "CCoupledElasticState", "Подготовьте базис связанного расчёта."
    Dim coordinates() As Double, count As Long
    mQuadrature.PrepareIntegrationCell minX, minY, maxX, maxY, orderX, orderY, coordinates, count
    If count = 0 Then Exit Function
    Set CreateCellIntegrationProbe = CreateIntegrationProbe(coordinates)
End Function



' Возвращает точные координаты поля: численный масштаб, узловые интервалы и отображение всех опор.
' Число и веса точек, включая их суммарную площадь нормирования уравнений, в сигнатуру координат не входят.
Friend Sub CopyFieldCoordinateSignature(ByRef signature() As Double)
    Dim bounds() As Double, cell As Long, component As Long, node As Long, index As Long
    mQuadrature.CopyIntegrationCells bounds
    ReDim signature(1 To 10 + 4 * UBound(bounds, 1) + UBound(mSupport))
    signature(1) = mDof: signature(2) = mGradientBase: signature(3) = mGaugeBase
    signature(4) = PLANE_DOF: signature(5) = mLength
    signature(6) = mQuadrature.frame.originX: signature(7) = mQuadrature.frame.originY
    signature(8) = mReferenceModulus: signature(9) = UBound(mSupport): signature(10) = UBound(bounds, 1)
    index = 10
    For cell = 1 To UBound(bounds, 1)
        For component = 1 To 4
            index = index + 1: signature(index) = bounds(cell, component)
        Next component
    Next cell
    For node = 1 To UBound(mSupport)
        index = index + 1: signature(index) = mSupport(node)
    Next node
End Sub


' Собирает центральную и градиентную касательные с четырьмя продольными уклонами.
' Операторы задают различные глобальные индексы и тройки перемещений активных опор.
' В общей ячейке сначала складывается центральный вклад и затем учитывается градиентный.
Private Sub AddSpatialCenterGradientTangent(ByVal point As Long, ByRef centerTangent() As Double, _
        ByRef strainTangent() As Double, ByRef slopeTangent() As Double, ByRef linearized() As Double)
    Dim columns(1 To LOCAL_DOF) As Long
    Dim center(1 To STRESS_COMPONENTS, 1 To LOCAL_DOF) As Double
    Dim gradient(3 To STRESS_COMPONENTS, 1 To LOCAL_DOF) As Double
    Dim slope(3 To STRESS_COMPONENTS, 1 To PLANE_DOF) As Double
    Dim a As Long, b As Long, component As Long, degree As Long, count As Long
    Dim row As Long, col As Long, gradientRow As Long, first As Long, second As Long
    Dim coeffFirst As Double, coeffSecond As Double, shapeValue As Double, value As Double, weight As Double
    count = mActiveCount(point): weight = mWeight(point)
    For b = 1 To count
        columns(b) = mActiveGlobal(b, point): degree = mActiveLocal(b, point)
        first = mFirstComponent(degree): second = mSecondComponent(degree)
        coeffFirst = mOperators(1, degree, point): coeffSecond = mOperators(2, degree, point)
        For component = 1 To STRESS_COMPONENTS
            center(component, b) = (centerTangent(component, first) * coeffFirst + centerTangent(component, second) * coeffSecond) * weight
        Next component
        For component = 3 To STRESS_COMPONENTS ' Только напряжения продольной площадки и нулевой коэффициент при компоненте 4.
            gradient(component, b) = (strainTangent(component, first) * coeffFirst + strainTangent(component, second) * coeffSecond) * weight
        Next component
    Next b
    For a = 1 To PLANE_DOF
        row = mActiveGlobal(a, point): gradientRow = mGradientBase + a
        first = mFirstComponent(a): second = mSecondComponent(a)
        coeffFirst = mOperators(1, a, point): coeffSecond = mOperators(2, a, point)
        For component = 3 To STRESS_COMPONENTS
            slope(component, a) = (slopeTangent(component, first) * coeffFirst + slopeTangent(component, second) * coeffSecond) * weight
        Next component
        For b = 1 To count
            col = columns(b)
            value = coeffFirst * center(first, b) + coeffSecond * center(second, b)
            linearized(col, row) = linearized(col, row) + value
            value = coeffFirst * gradient(first, b) + coeffSecond * gradient(second, b)
            linearized(col, gradientRow) = linearized(col, gradientRow) + value
        Next b
    Next a
    For a = 1 To PLANE_DOF
        gradientRow = mGradientBase + a
        first = mFirstComponent(a): second = mSecondComponent(a)
        coeffFirst = mOperators(1, a, point): coeffSecond = mOperators(2, a, point)
        For b = 1 To PLANE_DOF
            col = mGradientBase + b
            value = coeffFirst * slope(first, b) + coeffSecond * slope(second, b)
            linearized(col, gradientRow) = linearized(col, gradientRow) + value
        Next b
    Next a
    For a = PLANE_DOF + 1 To count Step 3 ' BuildPointOperators помещает активные перемещения x, y, z подряд.
        degree = mActiveLocal(a, point): row = mActiveGlobal(a, point)
        coeffFirst = mOperators(1, degree, point): coeffSecond = mOperators(2, degree, point)
        shapeValue = mShape((degree - PLANE_DOF - 1) \ 3 + 1, point)
        For b = 1 To count
            col = columns(b)
            value = coeffFirst * center(1, b) + coeffSecond * center(4, b)
            value = linearized(col, row) + value
            linearized(col, row) = value - shapeValue * gradient(5, b)
            value = coeffSecond * center(2, b) + coeffFirst * center(4, b)
            value = linearized(col, row + 1) + value
            linearized(col, row + 1) = value - shapeValue * gradient(6, b)
            value = coeffFirst * center(5, b) + coeffSecond * center(6, b)
            value = linearized(col, row + 2) + value
            linearized(col, row + 2) = value - shapeValue * gradient(3, b)
        Next b
        For b = 1 To PLANE_DOF
            col = mGradientBase + b
            linearized(col, row) = linearized(col, row) - shapeValue * slope(5, b)
            linearized(col, row + 1) = linearized(col, row + 1) - shapeValue * slope(6, b)
            linearized(col, row + 2) = linearized(col, row + 2) - shapeValue * slope(3, b)
        Next b
    Next a
End Sub

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Проверяет взаимнооднозначность положительных индексов локальных степеней и отделение их от строк продольных уклонов.
Friend Function TestLocalDegreesUnique() As Boolean
    If mPointCount < 1 Then Exit Function
    Dim point As Long, first As Long, second As Long, degree As Long
    For point = 1 To mPointCount
        For first = 1 To LOCAL_DOF
            degree = mSectionDof(first, point)
            If degree < 0 Or degree > mGradientBase Then Exit Function
            If degree > 0 Then
                For second = 1 To first - 1
                    If degree = mSectionDof(second, point) Then Exit Function
                Next second
            End If
        Next first
    Next point
    TestLocalDegreesUnique = True
End Function





' Собирает точный неизменившийся вклад стержня, когда три станции имеют одинаковую касательную.
Private Function AddUniformSteelMatrix(ByVal point As Long, ByRef center() As Double, ByRef derivative() As Double, _
        ByRef slope() As Double, ByRef linearized() As Double, ByRef cache As TSteelPointMatrix, ByVal flatAssembly As Boolean) As Boolean
    Dim i As Long, j As Long, matches As Boolean
    matches = cache.ready
    For j = 1 To STRESS_COMPONENTS
        For i = 1 To STRESS_COMPONENTS
            If derivative(i, j) <> 0# Or center(i, j) <> slope(i, j) Then Exit Function
            If center(i, j) <> cache.tangent(i, j) Then matches = False
        Next i
    Next j
    If Not matches Then BuildUniformSteelMatrix point, center, cache
    Dim row As Long, col As Long, index As Long
    If flatAssembly Then
        If mQueuedPointCount > 0 Then FlushFlatPoints ' Стержень из кэша прибавляется после всех предыдущих точек.
        For i = 1 To cache.entryCount
            index = (cache.rows(i) - 1) * mGaugeBase + cache.columns(i)
            mAssembly(index) = mAssembly(index) + cache.increments(i)
        Next i
        For i = 1 To cache.tractionCount
            index = (cache.tractionRows(i) - 1) * mGaugeBase + cache.tractionColumns(i)
            mAssembly(index) = mAssembly(index) - cache.shapes(i) * cache.tractionWeights(i)
        Next i
        AddUniformSteelMatrix = True: Exit Function
    End If
    For i = 1 To cache.entryCount
        col = cache.columns(i): row = cache.rows(i)
        linearized(col, row) = linearized(col, row) + cache.increments(i)
    Next i
    For i = 1 To cache.tractionCount
        col = cache.tractionColumns(i): row = cache.tractionRows(i)
        linearized(col, row) = linearized(col, row) - cache.shapes(i) * cache.tractionWeights(i)
    Next i
    AddUniformSteelMatrix = True
End Function

Private Sub StoreSteelIncrement(ByRef cache As TSteelPointMatrix, ByVal col As Long, ByVal row As Long, ByVal value As Double)
    If value = 0# Then Exit Sub
    cache.entryCount = cache.entryCount + 1
    cache.columns(cache.entryCount) = col: cache.rows(cache.entryCount) = row
    cache.increments(cache.entryCount) = value
End Sub

Private Sub BuildUniformSteelMatrix(ByVal point As Long, ByRef tangent() As Double, ByRef cache As TSteelPointMatrix)
    Dim maximum As Long: maximum = LOCAL_DOF * (LOCAL_DOF + PLANE_DOF)
    ReDim cache.columns(1 To maximum), cache.rows(1 To maximum), cache.increments(1 To maximum)
    Dim tractionCapacity As Long: tractionCapacity = PLANE_DOF * (LOCAL_DOF - PLANE_DOF)
    ReDim cache.tractionColumns(1 To tractionCapacity), cache.tractionRows(1 To tractionCapacity)
    ReDim cache.shapes(1 To tractionCapacity), cache.tractionWeights(1 To tractionCapacity)
    cache.entryCount = 0: cache.tractionCount = 0: cache.ready = False
    Dim weighted(1 To STRESS_COMPONENTS, 1 To LOCAL_DOF) As Double
    WeightTangentColumns point, tangent, weighted
    Dim a As Long, b As Long, col As Long, row As Long, first As Long, second As Long
    Dim c1 As Double, c2 As Double, value As Double, shape As Double, traction As Long
    For a = 1 To LOCAL_DOF
        row = mSectionDof(a, point)
        If row > 0 Then
            first = mFirstComponent(a): second = mSecondComponent(a)
            c1 = mOperators(1, a, point): c2 = mOperators(2, a, point)
            For b = 1 To LOCAL_DOF
                col = mSectionDof(b, point)
                If col > 0 Then
                    value = c1 * weighted(first, b) + c2 * weighted(second, b)
                    StoreSteelIncrement cache, col, row, value
                    If a <= PLANE_DOF And b <= PLANE_DOF Then StoreSteelIncrement cache, mGradientBase + col, mGradientBase + a, value
                End If
            Next b
            If a > PLANE_DOF Then
                traction = TractionComponent(a)
                shape = mShape((a - PLANE_DOF - 1) \ 3 + 1, point)
                For b = 1 To PLANE_DOF
                    col = mSectionDof(b, point)
                    If col > 0 And shape <> 0# And weighted(traction, b) <> 0# Then
                        cache.tractionCount = cache.tractionCount + 1
                        cache.tractionColumns(cache.tractionCount) = mGradientBase + col: cache.tractionRows(cache.tractionCount) = row
                        cache.shapes(cache.tractionCount) = shape: cache.tractionWeights(cache.tractionCount) = weighted(traction, b)
                    End If
                Next b
            End If
        End If
    Next a
    If cache.entryCount > 0 Then
        ReDim Preserve cache.columns(1 To cache.entryCount), cache.rows(1 To cache.entryCount), cache.increments(1 To cache.entryCount)
    Else
        Erase cache.columns: Erase cache.rows: Erase cache.increments
    End If
    If cache.tractionCount > 0 Then
        ReDim Preserve cache.tractionColumns(1 To cache.tractionCount), cache.tractionRows(1 To cache.tractionCount)
        ReDim Preserve cache.shapes(1 To cache.tractionCount), cache.tractionWeights(1 To cache.tractionCount)
    Else
        Erase cache.tractionColumns: Erase cache.tractionRows: Erase cache.shapes: Erase cache.tractionWeights
    End If
    For b = 1 To STRESS_COMPONENTS
        For a = 1 To STRESS_COMPONENTS: cache.tangent(a, b) = tangent(a, b): Next a
    Next b
    cache.ready = True
End Sub

' Индексы таблицы и расчётных точек различны. Вывод результатов использует исходные идентификаторы стержней.
Friend Function PointForRebar(ByVal bar As Long) As Long
    PointForRebar = mPointByRebar(bar)
End Function

' Возвращает исходный стержень, которому принадлежит продольная материальная точка.
Friend Function RebarForPoint(ByVal point As Long) As Long
    RebarForPoint = mRebarByPoint(point - mConcreteCount)
End Function

' Упорядочивает численную сборку по точной геометрии, затем по площади, диаметру и классу.
Private Sub PrepareBarOrder(ByVal section As CSectionModel, ByVal importedGrade As String)
    Erase mRebarByPoint: Erase mPointByRebar
    Dim count As Long: count = section.RebarCount
    If count = 0 Then Exit Sub
    ReDim mRebarByPoint(1 To count): ReDim mPointByRebar(1 To count)
    Dim bars() As TBarOrder, scratch() As Long, i As Long
    ReDim bars(1 To count): ReDim scratch(1 To count)
    For i = 1 To count
        section.RebarElementForSolver i, bars(i).x, bars(i).y, bars(i).area
        bars(i).diameter = section.RebarDiameter(i)
        bars(i).grade = section.RebarSteelClassForMaterial(i, importedGrade)
        mRebarByPoint(i) = i
    Next i
    OrderBarInterval bars, scratch, 1, count
    For i = 1 To count: mPointByRebar(mRebarByPoint(i)) = mConcreteCount + i: Next i
End Sub

' Стабильное слияние выполняется один раз при подготовке сечения. Точки материалов в итерациях больше не переставляются.
Private Sub OrderBarInterval(ByRef bars() As TBarOrder, ByRef scratch() As Long, ByVal first As Long, ByVal last As Long)
    If last <= first Then Exit Sub
    Dim middle As Long: middle = first + (last - first) \ 2
    OrderBarInterval bars, scratch, first, middle
    OrderBarInterval bars, scratch, middle + 1, last
    Dim a As Long, b As Long, i As Long, takeRight As Boolean
    a = first: b = middle + 1
    For i = first To last
        If a > middle Then
            takeRight = True
        ElseIf b > last Then
            takeRight = False
        Else
            takeRight = BarPrecedes(bars(mRebarByPoint(b)), bars(mRebarByPoint(a)))
        End If
        If takeRight Then
            scratch(i) = mRebarByPoint(b): b = b + 1
        Else
            scratch(i) = mRebarByPoint(a): a = a + 1
        End If
    Next i
    For i = first To last: mRebarByPoint(i) = scratch(i): Next i
End Sub

' Горизонтальные ряды обходятся сверху вниз, внутри ряда слева направо.
Private Function BarPrecedes(ByRef a As TBarOrder, ByRef b As TBarOrder) As Boolean
    If a.y <> b.y Then BarPrecedes = (a.y > b.y): Exit Function
    If a.x <> b.x Then BarPrecedes = (a.x < b.x): Exit Function
    If a.area <> b.area Then BarPrecedes = (a.area < b.area): Exit Function
    If a.diameter <> b.diameter Then BarPrecedes = (a.diameter < b.diameter): Exit Function
    BarPrecedes = (StrComp(a.grade, b.grade, vbBinaryCompare) < 0)
End Function


' Накопление только материального блока, геометрические связи остаются в штатной матрице.
Friend Sub BeginSpatialFlatAssembly()
    ReDim mAssembly(1 To mGaugeBase * mGaugeBase)
    mQueuedPointCount = 0: mNativeBatchEnabled = False
    If Not mFlatKernel Is Nothing Then mNativeBatchEnabled = mFlatKernel.Available
End Sub

' Заканчивает последний пакет перед выгрузкой материального блока.
Friend Sub FinishSpatialFlatAssembly(ByRef linearized() As Double)
    If mQueuedPointCount > 0 Then FlushFlatPoints
    Dim col As Long, row As Long, index As Long
    For row = 1 To mGaugeBase
        For col = 1 To mGaugeBase
            index = index + 1
            linearized(col, row) = mAssembly(index)
        Next col
    Next row
End Sub

' Подготавливает переиспользуемый буфер для всех точек с ненулевым силовым весом.
Friend Sub UseFlatAssemblyKernel(ByVal kernel As CCoupledFlatAssemblyKernel)
    If kernel Is Nothing Or mPointCount < 1 Then Exit Sub
    If Not kernel.Available Then Exit Sub
    Set mFlatKernel = kernel
    ReDim mQueuedPoints(1 To mPointCount)
    ReDim mQueuedCenter(1 To 6, 1 To 6, 1 To mPointCount)
    ReDim mQueuedDerivative(1 To 6, 1 To 6, 1 To mPointCount), mQueuedSlope(1 To 6, 1 To 6, 1 To mPointCount)
    If kernel.PointStrainAvailable Then ReDim mPointKinematics(1 To 9, 1 To mPointCount)
End Sub

' Даёт корректору уравнений тот же проверенный вычислительный модуль сечения.
Friend Property Get FlatAssemblyKernel() As CCoupledFlatAssemblyKernel
    Set FlatAssemblyKernel = mFlatKernel
End Property

' Считает пакет в отдельном накопителе. При отказе повторяет те же вклады обычной сборкой VBA.
Private Sub FlushFlatPoints()
    Dim accumulated() As Double: accumulated = mAssembly
    If mFlatKernel.TryAssemble(mQueuedPointCount, mPointCount, mGaugeBase, mGradientBase, _
            VarPtr(mQueuedPoints(1)), VarPtr(mActiveCount(1)), VarPtr(mActiveLocal(1, 1)), VarPtr(mActiveGlobal(1, 1)), _
            VarPtr(mFirstComponent(1)), VarPtr(mSecondComponent(1)), VarPtr(mWeight(1)), VarPtr(mOperators(1, 1, 1)), _
            VarPtr(mShape(1, 1)), VarPtr(mQueuedCenter(1, 1, 1)), VarPtr(mQueuedDerivative(1, 1, 1)), _
            VarPtr(mQueuedSlope(1, 1, 1)), VarPtr(accumulated(1))) Then
        mAssembly = accumulated: mQueuedPointCount = 0
        Exit Sub
    End If
    mNativeBatchEnabled = False
    Dim i As Long, center(1 To 6, 1 To 6) As Double, derivative(1 To 6, 1 To 6) As Double, slope(1 To 6, 1 To 6) As Double
    For i = 1 To mQueuedPointCount
        CopyTensorBytes VarPtr(center(1, 1)), VarPtr(mQueuedCenter(1, 1, i)), TANGENT_BYTES
        CopyTensorBytes VarPtr(derivative(1, 1)), VarPtr(mQueuedDerivative(1, 1, i)), TANGENT_BYTES
        CopyTensorBytes VarPtr(slope(1, 1)), VarPtr(mQueuedSlope(1, 1, i)), TANGENT_BYTES
        AddSpatialFlatTangent mQueuedPoints(i), center, derivative, slope
    Next i
    mQueuedPointCount = 0
End Sub

' Накопляет материальную касательную с одномерным доступом к проекциям компонентов.
' В строках перемещений два вклада прибавляются по очереди, чтобы сохранить порядок округления.
Private Sub AddSpatialFlatTangent(ByVal point As Long, ByRef centerTangent() As Double, _
        ByRef strainTangent() As Double, ByRef slopeTangent() As Double)
    Dim columns(1 To LOCAL_DOF) As Long
    Dim centerXX(1 To LOCAL_DOF) As Double, centerYY(1 To LOCAL_DOF) As Double, centerZZ(1 To LOCAL_DOF) As Double
    Dim centerXY(1 To LOCAL_DOF) As Double, centerXZ(1 To LOCAL_DOF) As Double, centerYZ(1 To LOCAL_DOF) As Double
    Dim gradientZZ(1 To LOCAL_DOF) As Double, gradientXY(1 To LOCAL_DOF) As Double
    Dim gradientXZ(1 To LOCAL_DOF) As Double, gradientYZ(1 To LOCAL_DOF) As Double
    Dim slope(3 To STRESS_COMPONENTS, 1 To PLANE_DOF) As Double
    Dim a As Long, b As Long, component As Long, degree As Long, count As Long
    Dim rowOffset As Long, gradientOffset As Long, index As Long, indexY As Long, indexZ As Long
    Dim first As Long, second As Long
    Dim coeffFirst As Double, coeffSecond As Double, shapeValue As Double, value As Double, weight As Double
    count = mActiveCount(point): weight = mWeight(point)
    For b = 1 To count
        columns(b) = mActiveGlobal(b, point): degree = mActiveLocal(b, point)
        first = mFirstComponent(degree): second = mSecondComponent(degree)
        coeffFirst = mOperators(1, degree, point): coeffSecond = mOperators(2, degree, point)
        centerXX(b) = (centerTangent(1, first) * coeffFirst + centerTangent(1, second) * coeffSecond) * weight
        centerYY(b) = (centerTangent(2, first) * coeffFirst + centerTangent(2, second) * coeffSecond) * weight
        centerZZ(b) = (centerTangent(3, first) * coeffFirst + centerTangent(3, second) * coeffSecond) * weight
        centerXY(b) = (centerTangent(4, first) * coeffFirst + centerTangent(4, second) * coeffSecond) * weight
        centerXZ(b) = (centerTangent(5, first) * coeffFirst + centerTangent(5, second) * coeffSecond) * weight
        centerYZ(b) = (centerTangent(6, first) * coeffFirst + centerTangent(6, second) * coeffSecond) * weight
        gradientZZ(b) = (strainTangent(3, first) * coeffFirst + strainTangent(3, second) * coeffSecond) * weight
        gradientXY(b) = (strainTangent(4, first) * coeffFirst + strainTangent(4, second) * coeffSecond) * weight
        gradientXZ(b) = (strainTangent(5, first) * coeffFirst + strainTangent(5, second) * coeffSecond) * weight
        gradientYZ(b) = (strainTangent(6, first) * coeffFirst + strainTangent(6, second) * coeffSecond) * weight
    Next b
    For a = 1 To PLANE_DOF
        rowOffset = (mActiveGlobal(a, point) - 1) * mGaugeBase
        gradientOffset = (mGradientBase + a - 1) * mGaugeBase
        first = mFirstComponent(a): second = mSecondComponent(a)
        coeffFirst = mOperators(1, a, point): coeffSecond = mOperators(2, a, point)
        For component = 3 To STRESS_COMPONENTS
            slope(component, a) = (slopeTangent(component, first) * coeffFirst + slopeTangent(component, second) * coeffSecond) * weight
        Next component
        If a < PLANE_DOF Then ' Первые три строки BuildPointOperators соответствуют zz. Веса xy в них равны нулю.
            For b = 1 To count
                index = rowOffset + columns(b)
                value = coeffFirst * centerZZ(b) + coeffSecond * centerXY(b)
                mAssembly(index) = mAssembly(index) + value
                index = gradientOffset + columns(b)
                value = coeffFirst * gradientZZ(b) + coeffSecond * gradientXY(b)
                mAssembly(index) = mAssembly(index) + value
            Next b
        Else ' Строка кручения соответствует xz и yz.
            For b = 1 To count
                index = rowOffset + columns(b)
                value = coeffFirst * centerXZ(b) + coeffSecond * centerYZ(b)
                mAssembly(index) = mAssembly(index) + value
                index = gradientOffset + columns(b)
                value = coeffFirst * gradientXZ(b) + coeffSecond * gradientYZ(b)
                mAssembly(index) = mAssembly(index) + value
            Next b
        End If
    Next a
    For a = 1 To PLANE_DOF
        gradientOffset = (mGradientBase + a - 1) * mGaugeBase
        first = mFirstComponent(a): second = mSecondComponent(a)
        coeffFirst = mOperators(1, a, point): coeffSecond = mOperators(2, a, point)
        For b = 1 To PLANE_DOF
            index = gradientOffset + mGradientBase + b
            value = coeffFirst * slope(first, b) + coeffSecond * slope(second, b)
            mAssembly(index) = mAssembly(index) + value
        Next b
    Next a
    For a = PLANE_DOF + 1 To count Step 3 ' BuildPointOperators помещает активные перемещения x, y, z подряд.
        degree = mActiveLocal(a, point): rowOffset = (mActiveGlobal(a, point) - 1) * mGaugeBase
        coeffFirst = mOperators(1, degree, point): coeffSecond = mOperators(2, degree, point)
        shapeValue = mShape((degree - PLANE_DOF - 1) \ 3 + 1, point)
        For b = 1 To count
            index = rowOffset + columns(b): indexY = index + mGaugeBase: indexZ = indexY + mGaugeBase
            value = coeffFirst * centerXX(b) + coeffSecond * centerXY(b)
            value = mAssembly(index) + value
            mAssembly(index) = value - shapeValue * gradientXZ(b)
            value = coeffSecond * centerYY(b) + coeffFirst * centerXY(b)
            value = mAssembly(indexY) + value
            mAssembly(indexY) = value - shapeValue * gradientYZ(b)
            value = coeffFirst * centerXZ(b) + coeffSecond * centerYZ(b)
            value = mAssembly(indexZ) + value
            mAssembly(indexZ) = value - shapeValue * gradientZZ(b)
        Next b
        For b = 1 To PLANE_DOF
            index = rowOffset + mGradientBase + b: indexY = index + mGaugeBase: indexZ = indexY + mGaugeBase
            mAssembly(index) = mAssembly(index) - shapeValue * slope(5, b)
            mAssembly(indexY) = mAssembly(indexY) - shapeValue * slope(6, b)
            mAssembly(indexZ) = mAssembly(indexZ) - shapeValue * slope(3, b)
        Next b
    Next a
End Sub

' Возвращает точный вклад шести напряжений выбранной станции в слабые уравнения и физические усилия.
Friend Sub CopyTerminalStressTransfer(ByVal point As Long, ByVal station As Long, ByVal halfStep As Double, _
        ByVal tolerance As Double, ByRef transfer() As Double)
    Dim unitStress(1 To 6) As Double, unitGradient(1 To 6) As Double, residual() As Double, loads() As Double
    Dim i As Long, row As Long, normalization As Double
    ReDim transfer(1 To 6, 1 To mGaugeBase + 6)
    For i = 1 To 6
        ReDim residual(1 To mDof), loads(1 To 6)
        If station = 0 Then unitStress(i) = 1# Else unitGradient(i) = mWeight(point) * station / (2# * halfStep)
        AccumulatePointEquilibrium point, unitStress, unitGradient, residual, loads
        unitStress(i) = 0#: unitGradient(i) = 0#
        For row = 1 To mGaugeBase: transfer(i, row) = residual(row) / tolerance: Next row
        For row = 1 To 6
            normalization = mArea * tolerance
            If row >= 2 And row <= 4 Then normalization = normalization * mLength
            transfer(i, mGaugeBase + row) = loads(row) / normalization
        Next row
    Next i
End Sub
