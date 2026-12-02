"""ДЛЯ ТЕСТОВ. Проверяет собственное продолжение VBA к нулевому My при пяти неизменных усилиях."""
import argparse
import json
from pathlib import Path
from runpy import run_path
import struct
from zipfile import ZipFile

import numpy as np


ROOT = Path(__file__).resolve().parents[2]
TOOLS = ROOT/'tools/diagnostics'
ARCHIVE = ROOT/'docs/reports/Coupled6DPhysicalRestart_2026-12-02.zip'


def main():
    """Готовит подписанные шаги разгрузки и повторяет принятые состояния книги нативным материалом ASD."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--folder',type=Path,required=True)
    parser.add_argument('--workbook',type=Path)
    parser.add_argument('--replay',action='store_true')
    args = parser.parse_args()
    work = args.folder.resolve()
    work.mkdir(parents=True,exist_ok=args.replay)
    local = run_path(str(TOOLS/'Test-CoupledShearCorrector.py'))
    api = local['REGRESSION']
    assert api['digest'](ARCHIVE)==json.loads(ARCHIVE.with_suffix('.json').read_bytes())['archive_sha256']
    with ZipFile(ARCHIVE) as archive:
        for name in archive.namelist():
            if name.startswith('Frozen/'):
                archive.extract(name,work)
    cap = run_path(str(TOOLS/'Test-CoupledASDStrainControl.py'))
    reader = run_path(str(TOOLS/'Test-CoupledVBARawCompression.py'))
    folder = work/'Frozen'
    fields = np.load(folder/'FrozenFields.npy')
    trace = np.load(folder/'FrozenTrace.npy')
    packet = struct.pack('<iii4d',60,len(fields),0,0.,trace[-2,1],trace[-1,1],0.)+fields.astype('<f8').tobytes()
    if not args.replay:
        local['MEMORY']()
        book = api['prepare'](work,args.workbook.resolve(strict=True))
    compiler = json.loads((work/'docs/regression/CodeUpdate.json').read_bytes())
    assert compiler['Compiled']
    for label,step in [('Coarse',1.2),('Fine',.6)]:
        case = work/label
        case.mkdir(exist_ok=args.replay)
        values = {n:(folder/'Warm80'/n).read_bytes() for n in ('Input.bin','Limits.bin')}
        values.update({'SpatialArc.bin':packet,'FrozenSeries.flag':b'', 'FrozenLoad.bin':struct.pack('<d',trace[-1,1]-step),
                       'FrozenTolerance.bin':struct.pack('<2d',.0001,.001)})
        if not args.replay:
            for name,data in values.items():
                (case/name).write_bytes(data)
            local['MEMORY']()
            api['run_ps'](work/'tools/build_workbook/Run-Audit03Watchdog.ps1',[
                '-SourceWorkbook',book,'-ReportPath',label+'/Probe.txt','-Macro','modTestConcreteCapacityPaths.TestRunConcreteCapacityPath',
                '-MacroArgument1',case,'-TimeoutSeconds','215'],work,case/'Runner.log')
        assert all((case/n).read_bytes()==v for n,v in values.items())
        assert json.loads((case/'Probe.txt.ProcessClosure.json').read_bytes())['Passed']
        assert 'SOURCE_SHA256: '+compiler['WorkbookSHA256'] in (case/'Probe.txt').read_text('utf-8-sig').splitlines()
        model = cap['TestFrozenASDReference'](folder/'Fixture')
        reader['TestApplyInputPath'](model,case)
        model.fields, model.trace = fields,trace
        model.TestReset(0)
        ctx = cap['TestCreateNativeContext'](model,0,case)
        try:
            coordinates = np.zeros((3,model.nc,2))
            projection = run_path(str(TOOLS/'Test-CoupledMyCurvatureControl.py'))['TestProjection'](model)
            limits = (.018,.025,.001)
            for field,(fraction,factor) in zip(fields,trace,strict=True):
                _,coordinates = local['SHEAR']['TestRecord'](ctx,model,field,factor,fraction*model.offset,model.direction,limits,projection,coordinates)
            accepted = []
            for mark in sorted(case.glob('Step*/Accepted.flag')):
                raw = np.fromfile(mark.parent/'FrozenLoadResult.bin','<f8')
                assert raw.shape==(74,) and raw[0]==1. and 0.<=raw[1]<factor
                factor = raw[1]
                row,coordinates = local['SHEAR']['TestRecord'](ctx,model,raw[14:],factor,model.offset,model.direction,limits,projection,coordinates)
                assert np.max(abs(raw[8:14]-row['resultant_N_Nmm'])/model.force_scales)<1.e-6
                accepted.append(dict(step=mark.parent.name,seconds=raw[2],**row))
            proof = dict(book_sha256=compiler['WorkbookSHA256'],increment=-step,prefix=len(fields),accepted=accepted,
                         series=(case/'SeriesStatus.txt').read_text('utf-16').splitlines(),zero_confirmed=bool(accepted and factor==0.),
                         physical_limit_confirmed=False)
            if args.replay:
                assert json.loads((case/'Results.json').read_bytes())==proof
            else:
                (case/'Results.json').write_text(json.dumps(proof,indent=2,ensure_ascii=False)+'\n',encoding='utf-8')
            print(label,len(accepted),factor,proof['series'],flush=True)
        finally:
            ctx.CloseTest()


if __name__ == '__main__':
    main()
