"""ДЛЯ ТЕСТОВ. Воспроизводит материальное событие ASD и контрольные графики по архивам без Excel."""

from hashlib import sha256
from io import BytesIO
import json
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
from zipfile import ZipFile


FIXTURES = Path('tests/fixtures')
CHART = run_path(str(Path(__file__).with_name('Test-CoupledPathPairing.py')))['chart_points']


def load_evidence(root, name):
    """Распаковывает закреплённые поля, операторы и программы сверки после проверки содержимого."""
    with ZipFile(FIXTURES / name) as archive:
        manifest = json.loads(archive.read('SHA256.json'))
        assert set(archive.namelist()) == set(manifest) | {'SHA256.json'}
        for path, digest in manifest.items():
            file = (root / path).resolve()
            assert file.is_relative_to(root) and not file.exists()
            data = archive.read(path)
            assert sha256(data).hexdigest() == digest, path
            file.parent.mkdir(parents=True, exist_ok=True)
            file.write_bytes(data)


def check_chart(case, report):
    """Сверяет значения обеих осей с XML графика и результат повторного чтения шести усилий."""
    package = BytesIO()
    with ZipFile(package, 'w') as archive:
        for chart in (case / 'xl/charts').glob('chart*.xml'):
            archive.write(chart, chart.relative_to(case).as_posix())
    label, points = CHART(package)
    assert label == 'Нагружение' and points == list(map(tuple, report['curve']))
    raw = json.loads((case / 'InputToResults.json').read_text(encoding='utf-8-sig'))
    assert raw['source'].lower() == report['source']
    assert raw['geometryFixture'] == report['shape'] and raw['mask'] == report['mask']
    assert raw['actualForcePointCount'] == 100 and raw['compressionLimit'] == .0035
    assert raw['steelLimits'] == [.025] * 4
    assert raw['batch'][0][3] == report['data']['status'] == 'OK'
    assert raw['strength'][2][38:44] == report['efforts']
    assert max(y for _, y in points) == report['data']['factor']
    assert 0. < report['data']['seconds'] <= (240 if raw['full'] else 120)


def replay(root):
    """Сверяет поля с нативным откликом и проверяет допустимый интервал поправки на том же префиксе."""
    checks = root / 'Checks'
    source = json.loads((checks / 'ASDFractionsource20261218.json').read_bytes())
    for folder, shape, mode, mask in (
        ('ASDMaterialEventSource20261218/Cases', 'PointedSection', 'full', 45),
        ('Pointed45FractionFastSource20261218', 'PointedSection', 'peak', 45),
        ('Circle59FractionSource20261218', 'Circle', 'full', 59),
        ('Circle59FractionSource20261218', 'Circle', 'peak', 59),
        ('Hollow63FractionSource20261218', 'HollowRectangle', 'full', 63),
    ):
        check_chart(root / folder / f'{mode}-{mask}-1', source[shape + '_' + mode])
    assert source['Circle_full']['curve'] == source['Circle_peak']['curve']
    full, fast = source['PointedSection_full'], source['PointedSection_peak']
    assert full['post_target_retry'] and not fast['post_target_retry']
    assert full['data']['criterion']['reason'] == 'material'
    assert fast['data']['criterion']['certified_drop_percent'] >= 5.
    original = json.loads((checks / 'ASDPostTargetReview20261218.json').read_bytes())
    assert fast['curve'] == original['pointed_reference']['curve'][:len(fast['curve'])]
    assert full['curve'][:-1] == original['pointed_probe']['curve'][:-1]
    audit = run_path(str(checks / 'Replay-HollowMask21RecordedBranch20261218.py'))['audit']
    hollow = json.loads((checks / 'ASDFractionhollow20261218.json').read_bytes())
    for folder, shape, mask, result in (
        ('Pointed45FractionNatural20261218/Cases', 'PointedSection', 45, full),
        ('Hollow63FractionNatural20261218', 'HollowRectangle', 63, source['HollowRectangle_full']),
        ('Hollow63FractionTrial20261218', 'HollowRectangle', 63, hollow['Trial']['result']),
    ):
        case = root / folder / f'full-{mask}-1'
        reference = root / 'Singles' / shape / 'full/Tplus'
        rows = audit(case, reference, mask, shape)
        for row, (_, y) in zip(rows, result['curve'], strict=True):
            assert abs(row['factor'] - y) < 1.e-10
            assert row['fraction'] == (row['factor'] if row['index'] <= result['design_point'] else 1.)
        assert abs(rows[-1]['compression'] - result['data']['criterion']['utilization']) < 1.e-7
        print(shape, mask, len(rows), result['maximum'], rows[-1]['compression'])
    first = root / 'Pointed45FractionTrial20261218/Cases/full-45-1/TestAcceptedBranch.bin'
    for relative in ('Pointed45FractionNatural20261218/Cases/full-45-1', 'Pointed45FractionFast20261218/peak-45-1'):
        assert first.read_bytes() == (root / relative / first.name).read_bytes()
    probe = run_path(str(checks / 'Test-ASDMaterialSwitch20261218.py'))['run'](root)
    expected = json.loads((checks / 'ASDMaterialSwitch20261218.json').read_bytes())
    assert probe['switch']['point'] == expected['switch']['point'] == 40
    for sample, prior in zip(probe['samples'], expected['samples'], strict=True):
        assert sample['valid'] == prior['valid']
        assert abs(sample['estimate'] - prior['estimate']) < 1.e-5
    assert sum(sample['valid'] for sample in probe['samples']) == 17


if __name__ == '__main__':
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as directory:
        root = Path(directory).resolve()
        load_evidence(root, 'CoupledStandardPostTargetRetry20261218.zip')
        load_evidence(root, 'CoupledStandardMaterialEvent20261218.zip')
        replay(root)
