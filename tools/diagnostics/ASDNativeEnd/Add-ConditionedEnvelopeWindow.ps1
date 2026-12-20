# ДЛЯ ТЕСТОВ. Временно подключает фазу по диссипации огибающих к штатному оконному корректору.
param(
    [Parameter(Mandatory)][System.Collections.IDictionary]$Codes
)
$ErrorActionPreference = 'Stop'

function Edit-Once([string]$Code, [string]$Before, [string]$After) {
    if ([regex]::Matches($Code, [regex]::Escape($Before)).Count -ne 1) {
        throw "Недоступна точка подключения фазы диссипации: $Before"
    }
    return $Code.Replace($Before, $After.Replace("`r`n", "`n"))
}

$backbone = $Codes['CCoupledConcreteBackbone']
$site = 'Private mCachedInterval As Long'
$backbone = Edit-Once $backbone $site ($site + "`n" + 'Private mTestEnvelopeWork() As Double, mTestEnvelopeWorkReady As Boolean')
$Codes['CCoupledConcreteBackbone'] = $backbone + @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Интегрирует заданную номинальную диаграмму, вычитая обратимую энергию в текущей точке.
Friend Function TestEnvelopeDissipation(ByVal coordinate As Double, ByVal modulus As Double) As Double
    If coordinate <= 0# Then Exit Function
    If Not mReady Or modulus <= 0# Then Err.Raise 5, , "Для огибающей нужны таблица и модуль упругости."
    Dim index As Long, left As Long, nominal As Double, effective As Double, x As Double, fraction As Double
    If Not mTestEnvelopeWorkReady Then
        ReDim mTestEnvelopeWork(1 To mCount)
        For index = 2 To mCount
            mTestEnvelopeWork(index) = mTestEnvelopeWork(index - 1) + _
                0.5 * (mNominal(index - 1) + mNominal(index)) * (mStrain(index) - mStrain(index - 1))
        Next index
        mTestEnvelopeWorkReady = True
    End If
    x = GeomMin(coordinate, mStrain(mCount))
    index = FindInterval(x)
    If x > mStrain(index) And index < mCount Then index = index + 1
    left = index - 1
    fraction = (x - mStrain(left)) / (mStrain(left + 1) - mStrain(left))
    nominal = mNominal(left) + fraction * (mNominal(left + 1) - mNominal(left))
    effective = mEffective(left) + fraction * (mEffective(left + 1) - mEffective(left))
    TestEnvelopeDissipation = mTestEnvelopeWork(left) + 0.5 * (mNominal(left) + nominal) * (x - mStrain(left)) _
        - nominal * effective / (2# * modulus)
End Function
'@

$Codes['CCoupledASDFlow'] += @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Суммирует необратимые части работы двух одноосных огибающих.
Friend Function TestEnvelopeDensity(ByVal tension As Double, ByVal compression As Double) As Double
    TestEnvelopeDensity = mTension.TestEnvelopeDissipation(tension, modulus) + _
        mCompression.TestEnvelopeDissipation(compression, modulus)
End Function
'@

$Codes['CCoupledConcreteResponse'] += @'

' -------------------- ДЛЯ ТЕСТОВ --------------------
' Читает диссипацию пробного поля и принятой истории без пробной записи материала.
Friend Function TestReadEnvelopeDensity(ByVal point As Long, ByRef strain() As Double, _
        ByRef density As Double, Optional ByVal accepted As Boolean = False) As Boolean
    Dim tension As Double, compression As Double
    If accepted Then
        If Not TryReadAcceptedASDStrains(point, tension, compression) Then Exit Function
    Else
        If Not TryReadASDStrains(point, strain, tension, compression) Then Exit Function
    End If
    density = mASDFlow.TestEnvelopeDensity(tension, compression)
    TestReadEnvelopeDensity = True
End Function
'@

$newton = $Codes['CCoupledNewtonSolver']
$site = 'Private mFieldMetric As CCoupledSpatialMetric'
$newton = Edit-Once $newton $site ($site + "`n" + 'Private mTestEnvelopeMetric As CCoupledLinearSystem')
$site = '    Set mSection = section: Set mFieldMetric = Nothing: Set mResponse = response: Set mTensionEquation = Nothing'
$newton = Edit-Once $newton $site ($site + "`n" + '    Set mTestEnvelopeMetric = Nothing')
$Codes['CCoupledNewtonSolver'] = $newton + "`n" +
    (Get-Content -LiteralPath (Join-Path $PSScriptRoot 'TestConditionedEnvelopePhase.txt') -Raw -Encoding UTF8)

$continuation = $Codes['CCoupledFieldContinuation']
$site = 'Private mWindowResultantRejections As Long'
$continuation = Edit-Once $continuation $site ($site + "`n" + 'Private mTestEnvelopeStarted As Boolean, mTestEnvelopeWidth As Double')
$site = 'Private Function AdvanceContinuation(ByRef factor As Double) As Boolean'
$continuation = Edit-Once $continuation $site @'
Private Function AdvanceContinuation(ByRef factor As Double) As Boolean
    If Not mTestEnvelopeStarted Or mTestEnvelopeWidth > 0# Then
        mTestEnvelopeStarted = True
        If TestTryConditionedEnvelopeWindow(factor) Then AdvanceContinuation = True: Exit Function
        mTestEnvelopeWidth = 0#
    End If
'@
$Codes['CCoupledFieldContinuation'] = $continuation + "`n" +
    (Get-Content -LiteralPath (Join-Path $PSScriptRoot 'TestConditionedEnvelopeWindow.txt') -Raw -Encoding UTF8)
