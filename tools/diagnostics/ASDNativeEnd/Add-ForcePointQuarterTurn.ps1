# ДЛЯ ТЕСТОВ. Сравнивает два плана одинакового размера на поворотно-симметричной области.
param([Parameter(Mandatory)][string]$Source)

$site = '    If Not MomentsAgree(region, 1) Then GeometryError "Силовые точки не сохраняют площадь и моменты бетонной области."'
if ($Source.Split([string[]]@($site), [StringSplitOptions]::None).Length -ne 2) {
    throw 'Не найдена единственная точка проверки подготовленной силовой квадратуры.'
}
$probe = @'
    ' ДЛЯ ТЕСТОВ. Поворот точек на 90 градусов перед штатными проверками геометрии.
    Dim testX As Double, testY As Double, testCenterX As Double, testCenterY As Double
    Dim testPoint As Long, testChannel As Long
    testCenterX = geometry.minX + geometry.width / 2#
    testCenterY = geometry.minY + geometry.height / 2#
    testChannel = FreeFile
    Open ThisWorkbook.Path & "\TestForcePointQuarterTurn.csv" For Output As #testChannel
    For testPoint = 1 To mCount
        testX = mPoints(1, testPoint): testY = mPoints(2, testPoint)
        mPoints(1, testPoint) = testCenterX - (testY - testCenterY)
        mPoints(2, testPoint) = testCenterY + (testX - testCenterX)
        Write #testChannel, testPoint, testX, testY, mPoints(1, testPoint), mPoints(2, testPoint), mPoints(3, testPoint)
    Next testPoint
    Close #testChannel
'@
$Source.Replace($site, $probe + "`n" + $site)
