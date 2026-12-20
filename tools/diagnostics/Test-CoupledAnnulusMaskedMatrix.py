"""Проверяет поля и результаты серии смешанных путей кольца и формирует регрессионный архив."""

import argparse
from io import BytesIO
import json
from math import isclose
from pathlib import Path
from runpy import run_path
from struct import unpack
from tempfile import TemporaryDirectory
from zipfile import ZIP_DEFLATED, ZipFile


HERE = Path(__file__).resolve().parent
REPLAY = run_path(str(HERE / 'Test-CoupledAnnulusMaterialReplay.py'))
READER = run_path(str(HERE / 'Test-CoupledAnnulusQy.py'))
FILES = ('NativeRun.json', 'RC_Section_NDM_execution_report.txt', 'TestAcceptedBranch.bin')
DIAGNOSTICS = ('TestFieldSteps.tsv', 'TestFieldCorrection.tsv', 'TestStockCounters.tsv',
               'TestProjectedProbe.tsv', 'TestWindowPhase.csv', 'TestColdWindowHandoff.csv', 'TestNativeStrength.bin')


def verify_strength_snapshot(data, strength):
    """Сверяет значения, записанные непосредственно из диапазона Results."""
    with BytesIO(data) as stream:
        columns, = unpack('<i', stream.read(4))
        assert columns == len(strength) == 55
        for expected in strength:
            kind = stream.read(1)
            if expected is None:
                assert kind == b'\x00'
            elif isinstance(expected, bool):
                assert kind == b'\x03' and bool(unpack('<h', stream.read(2))[0]) == expected
            elif isinstance(expected, str):
                assert kind == b'\x02'
                length, = unpack('<i', stream.read(4))
                assert 0 <= length <= 32767
                assert stream.read(2 * length).decode('utf-16-le') == expected
            else:
                assert kind == b'\x01' and unpack('<d', stream.read(8))[0] == expected
        assert not stream.read(1)


def verify(archive):
    """Проверяет все запланированные случаи, включая принятые состояния при таймауте."""
    plan = json.loads(archive.read('Inputs.json'))
    results = json.loads(archive.read('Latest.json'))
    assert plan['source_sha256'] == READER['SOURCE_SHA'] and plan['points'] == 100
    expected = [(mode, mask) for mask in plan['masks'] for mode in plan['modes']]
    assert [(row['mode'], row['mask']) for row in results] == expected
    proof = REPLAY['replay_branches'](archive, cold_start=True, masked=True)
    stats = {}
    for row in results:
        mode, mask = row['mode'], row['mask']
        label = f'{mode}-{mask:02d}-1'
        if label not in proof:
            raise ValueError(f'Отсутствуют проверяемые состояния {label}: {row["status"]}.')
        states = proof[label]
        run = json.loads(archive.read(f'{label}/NativeRun.json'))
        assert run['WorksheetPath']['Mask'] == mask
        snapshot = f'{label}/TestNativeStrength.bin'
        if snapshot in archive.namelist():
            verify_strength_snapshot(archive.read(snapshot), run['Strength'])
        assert len(states) == row['fields'] and max(state['factor'] for state in states) == row['reached']
        if row['status'] == 'OK':
            assert row['criterion'] in ('material', 'drop')
            if row['criterion'] == 'material':
                assert .99 <= max(states[-1]['material'].values()) <= 1.
            else:
                assert mode == 'peak' and states[-1]['factor'] < row['reached']
        else:
            assert row['status'] in ('TimeOut', 'NumFail')
        stats[(mode, mask)] = dict(fields=len(states), reached=row['reached'], status=row['status'],
                                  criterion=row.get('criterion'), seconds=row.get('seconds'),
                                  last_material=states[-1]['material'],
                                  maximum_equilibrium_ratio=max(state['ratio'] for state in states))
    assert set(proof) == {f'{mode}-{mask:02d}-1' for mode, mask in expected}
    pairs = []
    for mask in plan['masks']:
        if ('full', mask) not in stats or ('peak', mask) not in stats:
            continue
        full = READER['read_states'](archive.read(f'full-{mask:02d}-1/TestAcceptedBranch.bin'))
        peak = READER['read_states'](archive.read(f'peak-{mask:02d}-1/TestAcceptedBranch.bin'))
        prefix = next((index for index, (a, b) in enumerate(zip(full, peak)) if a != b), min(len(full), len(peak)))
        high, early = stats[('full', mask)], stats[('peak', mask)]
        if early['status'] == high['status'] == 'OK' and early['criterion'] == high['criterion'] == 'material':
            assert isclose(early['reached'], high['reached'], rel_tol=1.e-12)
        pairs.append(dict(mask=mask, full=high, fast=early, common_fields=prefix))
    return proof, pairs


def pack(folder, target):
    """Создаёт архив только после независимой проверки всех запланированных полей."""
    results = json.loads((folder / 'Latest.json').read_bytes())
    with TemporaryDirectory() as workspace:
        temporary = Path(workspace) / 'fields.zip'
        with ZipFile(temporary, 'w', ZIP_DEFLATED) as archive:
            for name in ('Inputs.json', 'Latest.json'):
                archive.write(folder / name, name)
            for row in results:
                label = f'{row["mode"]}-{row["mask"]:02d}-1'
                case = folder / label / 'Cases' / label
                for name in FILES + tuple(name for name in DIAGNOSTICS if (case / name).is_file()):
                    archive.write(case / name, f'{label}/{name}')
        with ZipFile(temporary) as archive:
            proof, pairs = verify(archive)
            with ZipFile(target, 'x', ZIP_DEFLATED) as final:
                for member in archive.namelist():
                    final.writestr(member, archive.read(member))
                final.writestr('OpenSeesReplay.json', json.dumps(proof, indent=2, allow_nan=False))
                final.writestr('Paired.json', json.dumps(pairs, indent=2, allow_nan=False))
    return pairs


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('archive', type=Path)
    parser.add_argument('--run', type=Path, help='Собрать новый архив из завершённой серии Excel.')
    args = parser.parse_args()
    if args.run:
        pairs = pack(args.run, args.archive)
    else:
        with ZipFile(args.archive) as archive:
            proof, pairs = verify(archive)
            assert proof == json.loads(archive.read('OpenSeesReplay.json'))
            assert pairs == json.loads(archive.read('Paired.json'))
    for row in pairs:
        full, fast = row['full'], row['fast']
        print(f'{row["mask"]:02d}: полный {full["status"]} λ={full["reached"]:.9g}, '
              f'быстрый {fast["status"]} λ={fast["reached"]:.9g}, общих полей {row["common_fields"]}')


if __name__ == '__main__':
    main()
