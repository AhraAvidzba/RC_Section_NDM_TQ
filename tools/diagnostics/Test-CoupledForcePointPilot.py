"""ДЛЯ ТЕСТОВ. Сравнивает полные холодные поиски My с выбором управляющей точки из двух наборов."""
import argparse
import json
from pathlib import Path
from runpy import run_path
import subprocess
import sys


ROOT = Path(__file__).resolve().parents[2]
TOOLS = ROOT/'tools/diagnostics'


def main():
    """Меняет только способ выбора управляющей координаты в изолированной копии книги и проверяет полную историю."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--folder',type=Path,required=True)
    parser.add_argument('--workbook',type=Path,required=True)
    parser.add_argument('--force-only',action='store_true')
    args = parser.parse_args()
    work = args.folder.resolve()
    work.mkdir(parents=True,exist_ok=False)
    local = run_path(str(TOOLS/'Test-CoupledShearCorrector.py'))
    api = local['REGRESSION']
    solver = ROOT/'src/Solver/CCoupledNewtonSolver.cls'
    if args.force_only:
        # Меняется только выбор управляющей координаты. Фактический материальный критерий учитывает весь набор.
        original = solver.read_text('utf-8')
        marker = '        If Not response.TrySelectASDCompressionPoint(candidate, measure, bound) Then Exit Function'
        assert original.count(marker)==1
        code = original.replace(marker,marker+"""
        Dim i As Long, x As Double, y As Double, area As Double, actual As Double
        candidate = 0: measure = 0#
        For i = 1 To mSection.ConcretePointCount
            mSection.Point i, x, y, area
            If area > 0# Then
                If Not response.TryReadAcceptedASDCompression(i, actual) Then Exit Function
                If candidate = 0 Or actual > measure Then candidate = i: measure = actual
            End If
        Next i
        If candidate = 0 Then Exit Function""")
        solver = work/solver.name
        solver.write_text(code,encoding='utf-8')
    local['MEMORY']()
    book = api['prepare'](work,args.workbook.resolve(strict=True),newton_solver=solver)
    catalog = json.loads(api['CATALOG'].read_bytes())
    local['MEMORY']()
    result = api['run_case'](work,book,'PathMy',catalog['cases']['PathMy'],catalog['relative_capacity_tolerance'])
    subprocess.run([sys.executable,'-B',str(TOOLS/'Test-CoupledColdCompressionCertificate.py'),
                    '--run',str(work),'--audit-case','PathMy'],check=True)
    audited = json.loads((work/'HistoryAudit-PathMy/Proof.json').read_bytes())
    proof = dict(force_only=args.force_only,source_sha256=api['digest'](args.workbook),solver_sha256=api['digest'](solver),
                 tested_workbook_sha256=api['digest'](book),result=result,audit=audited)
    (work/'Results.json').write_text(json.dumps(proof,indent=2,ensure_ascii=False)+'\n',encoding='utf-8')
    print(result['status'],result['comment'],result['seconds'],audited['states'],flush=True)


if __name__ == '__main__':
    main()
