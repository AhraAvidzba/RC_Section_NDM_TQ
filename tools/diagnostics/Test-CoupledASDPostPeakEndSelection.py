"""ДЛЯ ТЕСТОВ. Воспроизводит выбор материального окончания из зафиксированного архива без Excel."""

import argparse
import hashlib
import io
import json
from pathlib import Path, PurePosixPath
from runpy import run_path
import zipfile

import numpy as np


ROOT=Path(__file__).resolve().parents[2]
CASES=(('ASDQxColdAutonomousSquareIsotropic20261215',60),
       ('ASDQxColdAutonomousSquare20261214',69),
       ('ASDQxColdSquareNative52Accuracy20261214',53),
       ('ASDQxColdAutonomousSquareInitialHalf20261214',74))


def test_extract(archive, prefix, destination):
    """Извлекает выбранную зависимость с сохранением дерева внутри нового каталога результата."""
    for member in archive.namelist():
        if not member.startswith(prefix) or member.endswith('/'):
            continue
        relative=PurePosixPath(member.removeprefix(prefix))
        if relative.is_absolute() or '..' in relative.parts or any(':' in part for part in relative.parts):
            raise ValueError(f'Недопустимый путь зависимости {member}.')
        target=destination.joinpath(*relative.parts)
        target.resolve().relative_to(destination.resolve())
        target.parent.mkdir(parents=True,exist_ok=True)
        target.write_bytes(archive.read(member))


def test_selection(archive_path, out):
    """Повторяет все равновесия и отличает опровергнутое раннее окончание от неизменённых положительных контролей."""
    if Path.cwd().resolve()!=ROOT:
        raise ValueError('Запускайте контроль из корня репозитория.')
    out.mkdir(parents=True,exist_ok=False)
    records=[]
    with zipfile.ZipFile(archive_path) as archive:
        manifest=json.loads(archive.read('SHA256.json'))
        for name,digest in manifest.items():
            if hashlib.sha256(archive.read(name)).hexdigest()!=digest:
                raise ValueError(f'Не совпадает SHA-256 контрольного файла {name}.')
        test_extract(archive,'Scripts/',out/'Scripts')
        test_extract(archive,'Dependencies/ActualInputs/',out/'ActualInputs')
        test_extract(archive,'Dependencies/Fixture/',out/'Fixture')
        builder=run_path(str(out/'Scripts/verifyWorksheetMask.py'))['build_model']
        for name,expected in CASES:
            member=f'Native/{name}/FrozenInputs/'
            original=json.loads(archive.read(member+'Proof.json'))['proof']
            with np.load(io.BytesIO(archive.read(member+'Branch.npz'))) as data:
                fields,trace=data['fields'],data['trace']
            target=out/name
            model,coordinate_error,operator_error,accuracy,api=builder(
                out,out/'ActualInputs',fields,trace,target,out/'Fixture')
            proof=api['verify_sequence'](model,fields,trace,accuracy,original['prefix'],
                target/'OpenSees',componentwise_terminal=True)
            if proof['verified_states']!=len(fields) or proof['terminal']['index']!=expected:
                raise AssertionError(f'Не подтверждено окончание {name}.')
            if proof['peak']['lambda']!=proof['maximum_verified_history']['lambda']:
                raise AssertionError(f'Потерян поздний максимум {name}.')
            if expected==60:
                rejected=proof['superseded_terminal_candidates']
                if original['terminal']['index']!=58 or len(rejected)!=1 or rejected[0]['index']!=58 or rejected[0]['later_index']!=59:
                    raise AssertionError('Не воспроизведён реальный отказ ранней численной границы.')
                if proof['peak']['lambda']<=original['peak']['lambda']+original['terminal']['sensitivity']['required_lambda_accuracy']:
                    raise AssertionError('Отрицательный контроль не превышает прежнюю оценку точности.')
            elif proof['peak']!=original['peak'] or proof['terminal']!=original['terminal'] or proof['superseded_terminal_candidates']:
                raise AssertionError(f'Изменился положительный контроль {name}.')
            record=dict(case=name,previous=original,reviewed=proof,passed=True,
                coordinate_difference_mm=coordinate_error,operator_difference=operator_error)
            (target/'Selection.json').write_text(json.dumps(record,indent=2,allow_nan=False,default=np.generic.item)+'\n','utf-8')
            brief=dict(case=name,verified=len(fields),terminal=proof['terminal']['index'],
                factor=float(proof['peak']['lambda']),superseded=len(proof['superseded_terminal_candidates']),passed=True)
            records.append(brief)
            print(json.dumps(brief),flush=True)
    report=dict(passed=True,cases=records,archive_sha256=hashlib.sha256(archive_path.read_bytes()).hexdigest(),
        verifier_sha256=hashlib.sha256((ROOT/'tools/diagnostics/Test-CoupledASDPostPeakHistory.py').read_bytes()).hexdigest(),
        scope='Independent replay of four archived histories. No production capacity or full-path-matrix acceptance is implied.')
    (out/'Summary.json').write_text(json.dumps(report,indent=2)+'\n','utf-8')


if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--archive',type=Path,default=ROOT/'tests/fixtures/CoupledASD100ColdAutomaticSquare_20261214.zip')
    parser.add_argument('--out',type=Path,required=True)
    args=parser.parse_args()
    test_selection(args.archive,args.out)
