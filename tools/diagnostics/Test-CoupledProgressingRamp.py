"""Проверяет продолжение начального участка ASD при наличии принятых шагов."""
import argparse
from pathlib import Path
import subprocess
import sys


ROOT=Path(__file__).resolve().parents[2]
SOURCE=ROOT/'src/Solver/CCoupledDeformationContinuation.cls'
RUN=ROOT/'tools/diagnostics/Run-CoupledCapacityRegression.py'
BASE=Path('D:/CodexScratch/RC_Section_NDM_TQ')


def build(source):
    block='    For attempt = 1 To mProbeBudget\n        hybridRecovery = False'
    assert source.count(block)==1
    source=source.replace(block,'''    Dim rampAcceptedIndex As Long, rampAcceptedAttempt As Long
    rampAcceptedIndex = current.historyIndex
    For attempt = 1 To mProbeBudget
        If current.historyIndex > rampAcceptedIndex Then
            rampAcceptedIndex = current.historyIndex
            rampAcceptedAttempt = attempt - 1
        End If
        hybridRecovery = False''')
    stop='''            StopSearch "Достигнут лимит начального участка деформационного продолжения до обнаружения спада нагрузки."
            Exit Sub'''
    assert source.count(stop)==1
    return source.replace(stop,'''            ' Принимаемые состояния ASD проверяются обычным контролем продвижения.
            ' После окончания проб без принятия остаётся исходный останов начального участка.
            If Not mSolver.HasPrincipalBoundaries Or attempt - rampAcceptedAttempt >= 8 Then
                StopSearch "Начальный участок деформационного продолжения исчерпал пробы без принятого состояния."
                Exit Sub
            End If''')


if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--case',nargs='+',required=True)
    parser.add_argument('--order',type=int,required=True)
    args=parser.parse_args()
    folder=BASE/'ProgressingRamp_20261201'
    folder.mkdir(exist_ok=True)
    candidate=folder/f'Continuation-{args.order}-{"-".join(args.case)}.cls'
    candidate.write_text(build(SOURCE.read_text('utf-8-sig')),encoding='utf-8-sig',newline='\r\n')
    book=BASE/'CriteriaWorkbook_20261201/RC_Section_NDM_Criteria.xlsm'
    raise SystemExit(subprocess.call([sys.executable,'-B',str(RUN),'--workbook',str(book),
        '--order',str(args.order),'--deformation-controller',str(candidate),'--case',*args.case]))
