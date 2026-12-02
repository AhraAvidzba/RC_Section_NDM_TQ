"""ДЛЯ ТЕСТОВ: готовит две частные сборки для парного опыта с физическим началом координат корректора."""
import argparse
from pathlib import Path


ROOT = Path(__file__).resolve().parents[2]
SOURCE = ROOT / 'src/Solver/CCoupledNewtonSolver.cls'
SCRATCH = Path('D:/CodexScratch/RC_Section_NDM_TQ')

# Запись фиксированной длины: только диагностические копии. В пользовательское ядро не импортируется.
TRACE = """
' -------------------- ДЛЯ ТЕСТОВ --------------------
' Записывает факт смены фазы и величины, измеренные в фактическом VBA-корректоре.
Private Sub TestTraceCompressionPhase(ByVal phase As Long, ByVal point As Long, ByVal side As Long, _
        ByVal target As Double, ByVal solved As Boolean, ByVal iterations As Long, ByVal norm As Double, _
        ByVal revision As Long, ByVal loadFactor As Double, ByVal residualDifference As Double)
    Dim channel As Integer, item As Variant, value As Double
    channel = FreeFile: Open "TRACE_PATH" For Binary Access Write As #channel
    Seek #channel, LOF(channel) + 1
    For Each item In Array(phase, point, side, target, Abs(CLng(solved)), iterations, norm, revision, loadFactor, residualDifference)
        value = CDbl(item): Put #channel, , value
    Next item
    Close #channel
End Sub
"""

RECENTER = """
' -------------------- ДЛЯ ТЕСТОВ --------------------
' Переносит поле и множитель в начало новой системы координат. Сверяет все уравнения на той же принятой истории.
Private Function TestRecenterCompression(ByRef coordinates() As Double, ByRef zero() As Double, _
        ByVal point As Long, ByVal side As Long, ByVal target As Double) As Boolean
    Dim revision As Long, context As Long, degree As Long, field() As Double, factor As Double, unused() As Double
    Dim residualBefore() As Double, residualAfter() As Double, difference As Double, oldAccepted() As Double
    revision = mAcceptedRevision: context = EquationContext: oldAccepted = mAccepted
    If Not ReadEquationSystem(coordinates, False, residualBefore, unused, False) Then Exit Function
    ReadEquationField coordinates, field, factor
    For degree = 1 To mDegreeCount: mHybridSeed(degree) = field(degree): Next degree
    mHybridSeed(mDegreeCount + 1) = factor
    ActivateHybridContext
    Set mScalarControl = CreateASDCompressionConstraint(point, side, target)
    If mScalarControl Is Nothing Then Exit Function
    If Not ReadEquationSystem(zero, False, residualAfter, unused, False) Then Exit Function
    For degree = 1 To UBound(residualBefore): difference = GeomMax(difference, Abs(residualAfter(degree) - residualBefore(degree))): Next degree
    For degree = 1 To mDegreeCount
        If oldAccepted(degree) <> mAccepted(degree) Then Err.Raise 5, "TestRecenterCompression", "Изменилось принятое поле."
    Next degree
    If revision <> mAcceptedRevision Or MatchesEquationContext(context, revision) Or difference <> 0# Then _
        Err.Raise 5, "TestRecenterCompression", "Нарушена идентичность уравнений, истории или контекста."
    TestTraceCompressionPhase 0, point, side, target, True, 0, 0#, revision, factor, difference
    TestRecenterCompression = True
End Function
"""


def TestMakeSolver(folder, recenter):
    """Сохраняет обе штатные фазы и бюджеты. Опыт изменяет только старт второй фазы."""
    original = SOURCE.read_text(encoding='utf-8')
    start = original.index('Friend Function TryASDCompressionDriveStep(')
    end = original.index('\nEnd Function', start) + len('\nEnd Function')
    method = original[start:end]
    insert = '        If phase = 2 Or solved Or maxIterations < 20'
    assert method.count(insert) == 1
    method = method.replace(insert, '''        TestTraceCompressionPhase phase, point, side, targetStrain, solved, corrector.steps, _
            corrector.BestResidual, mAcceptedRevision, initialLambda, 0#
''' + insert)
    if recenter:
        insert = '    Next phase'
        assert method.count(insert) == 1
        method = method.replace(insert, '''        If corrector.HasBestPoint Then
            If remainingCalls < 3 Then Exit For
            If Not TestRecenterCompression(solution, zero, point, side, targetStrain) Then GoTo Unsuccessful
            remainingCalls = remainingCalls - 2: mHybridEvaluations = mHybridEvaluations + 2
        End If
''' + insert)
    name = 'Recenter' if recenter else 'Control'
    trace = TRACE.replace('TRACE_PATH', str(folder / (name + '.bin')))
    result = original[:start] + method + '\n' + trace + (RECENTER if recenter else '') + original[end:]
    (folder / (name + '.cls')).write_text(result, encoding='utf-8')


def TestMain():
    """Эксперимент использует новую папку диска D и никогда не меняет рабочий класс или книгу."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('folder', type=Path)
    folder = parser.parse_args().folder.resolve()
    if not folder.is_relative_to(SCRATCH.resolve()):
        raise ValueError('Укажите новую папку диагностики проекта на диске D.')
    folder.mkdir()
    for recenter in (False, True):
        TestMakeSolver(folder, recenter)
    print(folder)


if __name__ == '__main__':
    TestMain()
