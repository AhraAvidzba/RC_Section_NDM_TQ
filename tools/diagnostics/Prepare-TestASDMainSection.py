"""ДЛЯ ТЕСТОВ: создаёт один холодный случай300×500 по проверенному профилю квадратуры; рабочую книгу и VBA не меняет."""
from argparse import ArgumentParser
from hashlib import sha256
from pathlib import Path
import json
import math
import shutil
import struct
import sys


def TestJson(path):
    """Читает контрольную запись с допустимымUTF8BOM отPowerShell."""
    return json.loads(path.read_text('utf-8-sig'))


def TestWriteJson(path, value):
    """Сохраняет воспроизводимую запись без преобразования Unicode."""
    path.write_text(json.dumps(value, ensure_ascii=False, sort_keys=True, indent=2) + '\n', encoding='utf-8')


def TestPrepare(args):
    """Проверяет исходники и профиль до записи, затем создаёт только новый изолированный каталог наD."""
    base = Path('D:/CodexScratch/RC_Section_NDM_TQ')
    profile = TestJson(Path(args.profile))
    assert profile['schema'] == 'NDM.TestMainSectionResolution.1'
    assert profile['whole_goal_completed'] is False and profile['not_production_default']
    if args.case not in profile['cases']:
        raise ValueError('Неизвестный контрольный случай: ' + args.case)
    entry = profile['cases'][args.case]
    template = Path(profile['template_root'])
    book = template / 'docs/regression/Diagnostic.xlsm'
    assert sha256(book.read_bytes()).hexdigest().upper() == profile['template_book_sha256']
    source = Path(entry['input_source_directory'])
    for name, digest in entry['input_sha256'].items():
        assert sha256((source / 'Input' / name).read_bytes()).hexdigest().upper() == digest, name
    root = base / args.output
    assert root.resolve().is_relative_to(base.resolve()) and root.resolve() != base.resolve()
    if root.exists():
        raise ValueError('Каталог уже существует; автоматический повтор запрещён: ' + str(root))
    count, *tail = struct.unpack('<i6di', (source / 'Input/CapacityLoad.bin').read_bytes())
    assert count == 6
    original_load, original_path = list(tail[:-1]), int(tail[-1])
    load = list(args.loads) if args.loads is not None else original_load.copy()
    path = original_path if args.path is None else args.path
    if not all(math.isfinite(value) for value in load) or not any(load):
        raise ValueError('Для контрольного случая нужны шесть конечных усилий и хотя бы одно ненулевое.')
    if path < 7 and load[path - 1] == 0:
        raise ValueError('Выбранная масштабируемая компонента должна быть ненулевой.')
    if not math.isfinite(args.scale) or args.scale <= 0 or (args.scale != 1 and path != 7):
        raise ValueError('Положительное перенормирование разрешено только для явного путиAll6.')
    scale = args.scale
    load = [value * scale for value in load]
    if not all(math.isfinite(value) for value in load):
        raise ValueError('Перенормирование дало неконечное усилие.')
    points = args.points_per_span or entry['points_per_span']
    assert points in [5, 10, 15] and profile['boundary_points'] == 342
    if args.maximum_seconds == 210 and not args.exception_reason.strip():
        raise ValueError('Исключение210с требует причины до запуска.')
    settings_count, *settings = struct.unpack('<i4d', (source / 'Input/CapacitySettings.bin').read_bytes())
    assert settings_count == 4
    settings[:3] = [value / scale for value in settings[:3]]
    assert all(math.isfinite(value) and value > 0 for value in settings)
    unchanged_case = (args.loads is None and path == original_path and points == entry['points_per_span'])
    folder = entry['case_folder']
    case = root / folder
    for directory in ['docs/regression', 'Temp']:
        (root / directory).mkdir(parents=True, exist_ok=True)
    shutil.copytree(template / 'tools', root / 'tools')
    shutil.copyfile(Path(__file__).with_name('Guard-IsolatedOffice.ps1'), root / 'Guard-IsolatedOffice.ps1')
    shutil.copyfile(book, root / 'docs/regression/Diagnostic.xlsm')
    shutil.copytree(source / 'Input', case / 'Input')
    (case / 'Native').mkdir()
    (case / 'Input/CapacityLoad.bin').write_bytes(struct.pack('<i6di', 6, *load, path))
    (case / 'Input/CapacitySettings.bin').write_bytes(struct.pack('<i4d', 4, *settings))
    (case / 'Input/DiagnosticQuadrature.bin').write_bytes(struct.pack('<iii', 2, points, 1))
    if unchanged_case and scale == 1:
        for item in (source / 'Input').iterdir():
            if item.is_file() and item.name != 'DiagnosticQuadrature.bin':
                assert item.read_bytes() == (case / 'Input' / item.name).read_bytes(), item.name
    data = TestJson(source / 'Case.json')
    data.update(label='Profiled_' + args.case, load=load, path=path, initial_lambda=settings[0],
                expected_concrete_points=points * points + 342, expected_total_points=points * points + 362,
                profiled_test_case=unchanged_case, changed_inputs_need_new_capacity_evidence=not unchanged_case)
    TestWriteJson(case / 'Case.json', data)
    contract = TestJson(source / 'QuadratureContract.json')
    contract.update(concrete_integration_points=points * points, concrete_material_points=points * points + 342,
                    points_per_spline_span=points, outer_watchdog_seconds=args.maximum_seconds)
    TestWriteJson(case / 'QuadratureContract.json', contract)
    proof = TestJson(template / 'SourceProof.json')
    for output in [root / 'SourceProof.json', case / 'SourceProof.json']:
        TestWriteJson(output, proof)
    baseline = dict(no_confirmed_capacity_for_changed_case=True)
    if unchanged_case:
        baseline = dict(lambda_capacity=entry['lambda_capacity'] / scale,
                        seconds=entry['mixed_elapsed_seconds'], source=entry['input_source_directory'],
                        only_physical_All6_scale_changed=scale != 1)
    row = dict(folder=folder, label=data['label'], path=path, maximum_seconds=args.maximum_seconds,
               exception_reason=args.exception_reason, baseline=baseline,
               inputs={p.name: sha256(p.read_bytes()).hexdigest().upper()
                       for p in (case / 'Input').iterdir() if p.is_file()})
    plan = dict(cases=[row], source_book_sha256=profile['template_book_sha256'],
                test_profile_path=str(Path(args.profile).resolve()),
                test_profile_SHA256=sha256(Path(args.profile).read_bytes()).hexdigest().upper(),
                same_60_DOF_and_all342_boundary_points=True, force_points=points * points,
                no_working_VBA_change=True, no_approved_capacity_for_changed_inputs=not unchanged_case,
                full_product_acceptance=False, whole_goal_completed=False)
    TestWriteJson(root / 'Plan.json', plan)
    print(json.dumps(dict(root=str(root), case=folder, points=points * points,
                          boundary_points=342, whole_goal_completed=False)))


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.stderr.reconfigure(encoding='utf-8')
    parser = ArgumentParser(description=__doc__)
    parser.add_argument('--profile', default=str(Path(__file__).with_name('CoupledMainSectionTestProfile.json')))
    parser.add_argument('--case', required=True)
    parser.add_argument('--output', required=True)
    parser.add_argument('--path', type=int, choices=range(1, 8))
    parser.add_argument('--loads', type=float, nargs=6)
    parser.add_argument('--scale', type=float, default=1.)
    parser.add_argument('--points-per-span', type=int, choices=[5, 10, 15])
    parser.add_argument('--maximum-seconds', type=int, choices=[180, 210], default=180)
    parser.add_argument('--exception-reason', default='')
    TestPrepare(parser.parse_args())
