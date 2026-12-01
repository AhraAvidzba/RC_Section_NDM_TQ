"""ДЛЯ ТЕСТОВ: сравнивает два варианта деформационной меры для силового прогноза и уточнения двумя полушагами."""
from datetime import datetime
import json
from pathlib import Path
from runpy import run_path
from uuid import uuid4
from zipfile import ZipFile

import numpy as np


ROOT = Path(__file__).resolve().parents[2]
BASE = Path('D:/CodexScratch/RC_Section_NDM_TQ')


def TestMain():
    """Сохраняет каждую фазу; две последовательные равновесные точки не объявляются полным пределом сечения."""
    work = BASE/'NativeSpatialArc'/(datetime.now().strftime('%Y%m%d-%H%M%S-')+'ForceGuidedControl-'+uuid4().hex[:8])
    work.mkdir()
    print(work, flush=True)
    patches = work/'Patches'
    patches.mkdir()
    for name in ('CConcreteCapacityHistoryTest.cls', 'modTestConcreteCapacityPaths.bas'):
        (patches/name).write_bytes((ROOT/'tests'/name).read_bytes())
    for name in ('CCoupledASDFlow.cls', 'CCoupledConcreteBackbone.cls'):
        (patches/name).write_bytes((ROOT/'src/Materials'/name).read_bytes())
    api = run_path(str(ROOT/'tools/diagnostics/Run-CoupledCapacityRegression.py'))
    api['prepare'].__globals__['MODULES'] += ('CCoupledASDFlow.cls', 'CCoupledConcreteBackbone.cls')
    book = api['prepare'](work, BASE/'CriteriaWorkbook_20261201/RC_Section_NDM_Criteria.xlsm',
        deformation_controller=ROOT/'src/Solver/CCoupledDeformationContinuation.cls',
        newton_solver=ROOT/'src/Solver/CCoupledNewtonSolver.cls', test_modules_dir=patches)
    proof = {}
    for label in ('OldProjection', 'GuideProjection'):
        folder = work/label
        folder.mkdir()
        with ZipFile(ROOT/'tests/fixtures/CoupledFixedForceMx_20261202.zip') as fixture:
            for name in ('Input.bin', 'Limits.bin', 'SpatialArc.bin', 'FrozenLoad.bin', 'FrozenTolerance.bin', 'SourceHistory.npy'):
                (folder/name).write_bytes(fixture.read(name))
        (folder/'ForceControlGuide.flag').touch()
        if label == 'OldProjection':
            (folder/'UseOldProjection.flag').touch()
        api['run_ps'](work/'tools/build_workbook/Run-Audit03Watchdog.ps1', ['-SourceWorkbook', book,
            '-ReportPath', label+'/Probe.txt', '-Macro', 'modTestConcreteCapacityPaths.TestRunConcreteCapacityPath',
            '-MacroArgument1', folder, '-TimeoutSeconds', '170'], work, folder/'Runner.log')
        assert json.loads((folder/'Probe.txt.ProcessClosure.json').read_bytes())['Passed']
        records, fields = [], []
        for phase in range(3):
            path = folder/f'ForceControl{phase}.bin'
            if not path.is_file():
                break
            data = np.fromfile(path, dtype='<f8')
            record = dict(phase=phase, solved=bool(data[0]), lambda_value=data[1], elapsed_seconds=data[2],
                          material=data[3], steel=data[4], point=data[5], kind=data[6], iterations=data[7])
            records.append(record)
            if record['solved']:
                assert len(data) == 74
                fields.append(np.r_[data[14:], data[1]])
        completed = len(records) == 3 and all(r['solved'] and r['lambda_value'] > 0. and r['material'] <= 1. for r in records)
        proof[label] = dict(records=records, two_half_steps_completed=completed, physical_limit_certified=False)
        if completed:
            proof[label]['lambda_change_from_guide_fraction'] = records[2]['lambda_value']/records[0]['lambda_value']-1.
        if fields:
            np.save(folder/'Fields.npy', np.array(fields))
        (work/'Proof.json').write_text(json.dumps(proof, ensure_ascii=False, indent=2)+'\n', encoding='utf-8')
        print(label, proof[label], flush=True)


if __name__ == '__main__':
    TestMain()
