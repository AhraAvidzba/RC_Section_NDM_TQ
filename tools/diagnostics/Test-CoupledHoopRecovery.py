"""Проверка принятой ветви после восстановления нагрузки выше первого максимума."""
import argparse
import json
from pathlib import Path
from runpy import run_path
import shutil
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo


fixture = run_path(str(Path(__file__).with_name('Test-CoupledHoopMaterial.py')))
driver = fixture['driver']
workspace = driver['scratch'] / 'HoopRecovery_20261201'
component = 'CCoupledDeformationContinuation'


def build():
    parent = fixture['lab']
    book = fixture['book']
    sha = driver['sha']
    original = fixture['base'] / 'src' / (component + '.cls')
    assert sha(original) == '73B51733022FF3E89568000D459D3867433AF8927D8BE393A2C473BC7FE2BDA5'
    assert sha(parent/book) == json.loads((parent/'docs/regression/CodeUpdate.json').read_text('utf-8-sig'))['WorkbookSHA256']
    source = original.read_text('utf-8-sig')
    gate = '                If lambda > mVerifiedPeak.Lambda + mVerifiedPeakAccuracy Then mProbeDetails = "Поздний подъём превысил подтверждённый максимум. " & mProbeDetails: Exit Do'
    follow = '''                If Not recoveredAbovePeak And lambda > mVerifiedPeak.Lambda + mVerifiedPeakAccuracy Then
                    recoveredAbovePeak = True
                    mPeakVerificationDetails = mPeakVerificationDetails & " | Повторный рост выше первого максимума при lambda=" & CStr(lambda)
                End If'''
    declaration = '    Dim materialPacing As Boolean, interpolated As Boolean, steelUse As Double, steelIncrement As Double, proposed As Double'
    assert source.count(gate) == source.count(declaration) == 1
    assert 'If mBestLambda > mVerifiedPeak.Lambda + mVerifiedPeakAccuracy Then Exit Function' in source
    source = source.replace(gate, follow).replace(declaration, declaration + '\n    Dim recoveredAbovePeak As Boolean')
    build_controller(workspace, parent, source)


def build_controller(workspace, parent, source, class_name=component):
    book = fixture['book']
    sha = driver['sha']
    assert sha(parent/book) == json.loads((parent/'docs/regression/CodeUpdate.json').read_text('utf-8-sig'))['WorkbookSHA256']
    workspace.mkdir()
    for sub in ('src', 'tests', 'Temp', 'docs/regression', 'workbook/output'):
        (workspace/sub).mkdir(parents=True)
    shutil.copyfile(Path(__file__).with_name('Guard-IsolatedOffice.ps1'), workspace / 'Guard-IsolatedOffice.ps1')
    for rel in (book, Path('workbook/output/RC_Section_NDM.xlsm')):
        shutil.copyfile(parent/rel,workspace/rel)
    shutil.copytree(parent/'tools', workspace/'tools')
    target = (workspace/'tests'/(class_name + '.bas') if class_name.startswith('modTest')
              else workspace/'src'/(class_name + '.cls'))
    target.write_text(source, encoding='utf-8-sig', newline='\r\n')
    script = (parent/'Compile.ps1').read_text('utf-8-sig')
    import re
    script,count = re.subn(r"-ModuleNames @\('[^']+'\)",f"-ModuleNames @('{class_name}')",script)
    assert count == 1
    compiler = workspace/'Compile.ps1'
    compiler.write_text(script, encoding='utf-8-sig')
    driver['write'](workspace/'Preparation.json', {'inputs': {p.relative_to(workspace).as_posix(): sha(p)
                         for p in (target, compiler, workspace/'Guard-IsolatedOffice.ps1')}})
    driver['write'](workspace/'ParentCodeUpdate.json', {'WorkbookSHA256': sha(parent/book)})
    driver['run'](workspace, 'compile')


def record():
    reports = driver['repo']/'docs/reports'
    sha = driver['sha']
    native = json.loads((reports/'Coupled6DHoopRecoveryD8S37.5_2026-12-01.json').read_bytes())
    before = json.loads((reports/'Coupled6DHoopMaterialD8S37.5_2026-12-01.json').read_bytes())
    for key in ('hoop_diameter_mm','spacing_mm','source_forces_N_Nmm','concrete_limit'):
        assert before[key] == native[key]
    original = fixture['case_path'](8,37.5,1)
    repeat = fixture['case_path'](8,37.5,1,workspace)
    def inputs(case):
        return {p.name:sha(p) for p in (case/'Cold/Input').iterdir()}
    assert inputs(repeat) == inputs(original)
    assert not native['capacity']['has_ultimate'] and native['states'][-1]['concrete_use'] < 1
    files = [workspace/'src'/(component+'.cls'),workspace/'Preparation.json',workspace/'ParentCodeUpdate.json',
             workspace/'docs/regression/CodeUpdate.json',workspace/'CompileVariableOrderClosure.json']
    references = {}
    for name in ('Reference','ReferenceRecovered','ReferenceConcrete'):
        path, packet = workspace/(name+'.json'),workspace/(name+'Fields.npz')
        data = json.loads(path.read_bytes())
        assert data['fields_sha256'] == sha(packet)
        input_case = original if name=='Reference' else repeat
        history = json.loads((input_case/'NativeEvidence.json').read_bytes())['runs']['Cold']['longest_accepted']
        assert data['initial_history_sha256'] == history['sha256']
        states = [r for r in data['trials'] if r.get('accepted')]
        assert len(states)==data['accepted_count']
        assert all(r['local'] and max(r['equilibrium_MPa'])<=1.e-6 for r in states)
        if data.get('end')=='material':
            assert states[-1]['endpoint'] and abs(states[-1]['concrete_use']-1)<1.e-7
        references[name] = dict(start=history['count'],accepted=len(states),termination=data.get('end','budget'),
                                last=states[-1] if states else None,
                                maximum_accepted_lambda=max((r['lambda_value'] for r in states),default=None))
        files.extend((path,packet))
    template = run_path(str(Path(__file__).with_name('Stage-CoupledColdMaterialDemo.py')))['LAB']
    demo = template.with_name(template.name+'MaterialComment')
    trial = demo/'Hoop8Step37p5Q0p5/Trial01'
    reopened = json.loads((trial/'Reopened.json').read_text('utf-8-sig'))
    book = trial/'RC_Section_NDM_NMTQ_Demo.xlsm'
    source = json.loads((reports/'Coupled6DHoopMaterialD8S37.5Q0.5_2026-12-01.json').read_bytes())
    row = reopened['Summary'][-1]
    assert reopened['ReadOnly'] and sha(book)==reopened['SavedSHA']
    assert row[6]=='OK' and 'Предел деформации бетона при сжатии.' in row[2]
    assert abs(row[17]-source['capacity']['lambda_capacity'])<1.e-8 and reopened['SpatialRows']>0
    ready = demo/'Ready/RC_Section_NDM_ConcreteLimit_Q50_Demo.xlsm'
    if not ready.exists():
        shutil.copyfile(book,ready)
    assert sha(ready)==reopened['SavedSHA']
    out = reports/'Coupled6DHoopRecoveryControl_2026-12-01.json'
    with ZipFile(out.with_suffix('.zip'),'w') as archive:
        for path in files:
            archive.writestr(ZipInfo(path.relative_to(workspace).as_posix()),path.read_bytes(),compress_type=ZIP_DEFLATED)
        for path in (trial/'Reopened.json',trial/'InputsReadBack.json',trial/'RC_Section_NDM_execution_report.txt'):
            archive.writestr(ZipInfo('Workbook/'+path.name),path.read_bytes(),compress_type=ZIP_DEFLATED)
    driver['write'](out,dict(equal_inputs=inputs(original),cold_before=len(before['states']),cold_after=len(native['states']),
                             last_native_lambda=native['states'][-1]['lambda_value'],references=references,
                             ready_workbook=str(ready),ready_sha256=sha(ready),button_seconds=reopened['ButtonSeconds'],
                             reopened_capacity=row[17],reopened_comment=row[2],
                             archive_sha256=sha(out.with_suffix('.zip'))))


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('action', choices=('build-run', 'run', 'verify','record'))
    args = parser.parse_args()
    if args.action == 'build-run':
        build()
    if args.action == 'record':
        record()
    elif args.action == 'verify':
        fixture['material_history'](8, 37.5, 1, workspace, 'Coupled6DHoopRecovery')
    else:
        fixture['execute'](8, 37.5, 1, workspace)
