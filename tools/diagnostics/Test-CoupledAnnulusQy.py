"""ДЛЯ ТЕСТОВ. Сверяет два холодных расчёта кольца при масштабировании Qy."""

from ast import literal_eval
from csv import DictReader
from hashlib import sha256
import json
from math import isclose, isfinite
from pathlib import Path
import re
from struct import Struct, unpack_from
from zipfile import ZipFile


FIXTURES = Path(__file__).resolve().parents[2] / 'tests' / 'fixtures'
ARCHIVE = FIXTURES / 'CoupledAnnulusQyCold20261220.zip'
REPLAY_ARCHIVE = FIXTURES / 'CoupledAnnulusQyFieldReplay20261220.zip'
SECANT_ARCHIVE = FIXTURES / 'CoupledAnnulusQySecant20261220.zip'
CUT_WIDTH_ARCHIVE = FIXTURES / 'CoupledAnnulusQyCutWidth20261220.zip'
EARLY_SECANT_ARCHIVE = FIXTURES / 'CoupledAnnulusQyEarlySecant20261220.zip'
FEASIBILITY_ARCHIVE = FIXTURES / 'CoupledAnnulusQyFeasibility20261220.zip'
ENDPOINT_ARCHIVE = FIXTURES / 'CoupledAnnulusQyEndpointDiagnostics20261220.zip'
TANGENT_ARCHIVE = FIXTURES / 'CoupledAnnulusQyTangentContinuation20261220.zip'
RESERVE_ARCHIVE = FIXTURES / 'CoupledAnnulusQyTangentReserve20261220.zip'
NATIVE_TANGENT_ARCHIVE = FIXTURES / 'CoupledAnnulusQyNativeAnchorTangent20261220.zip'
COLD_TANGENT_RESERVE_ARCHIVE = FIXTURES / 'CoupledAnnulusQyColdAnchorReserve20261220.zip'
COLD_REBOUND_ARCHIVE = FIXTURES / 'CoupledAnnulusQyColdReboundSecant20261220.zip'
COLD_LATE_MATERIAL_ARCHIVE = FIXTURES / 'CoupledAnnulusQyColdLateMaterial20261220.zip'
PHASE_WINDOW_ARCHIVE = FIXTURES / 'CoupledAnnulusQyPhaseWindow20261220.zip'
NATIVE_WINDOW_SEED_ARCHIVE = FIXTURES / 'CoupledAnnulusQyNativeWindowSeed20261220.zip'
NATIVE_WARM_WINDOW_ARCHIVE = FIXTURES / 'CoupledAnnulusQyNativeWarmWindow20261220.zip'
COLD_WINDOW_CERTIFICATE_ARCHIVE = FIXTURES / 'CoupledAnnulusQyColdWindowCertificate20261220.zip'
HIGHER_BRANCH_ARCHIVE = FIXTURES / 'CoupledAnnulusQyHigherBranch20261220.zip'
SOURCE_SHA = 'B8ADD0B448F91965F5FF1FEF819B62F8F44577D0B0AB5E9B39EED6E04BBCFC43'
NUMBER = r'([-+]?\d+(?:\.\d*)?(?:[Ee][-+]?\d+)?)'


def read_states(data, *, require_design=True):
    count, width = unpack_from('<2i', data)
    assert count > 0 and width > 0
    rows = list(Struct(f'<{width + 2}d').iter_unpack(data[8:]))
    assert len(rows) == count and all(isfinite(value) for row in rows for value in row)
    if require_design:
        assert any(row[:2] == (1., 1.) for row in rows)
    return rows


def read_case(archive, reference, mode, budget):
    case = f'{mode}-32-1'
    passport = json.loads(archive.read(f'{case}/NativeRun.json'))
    report = archive.read(f'{case}/RC_Section_NDM_execution_report.txt').decode('utf-16')
    states = read_states(archive.read(f'{case}/TestAcceptedBranch.bin'))
    result = passport['Strength']
    assert passport['ReadOnly'] and passport['CurrentSolverSources'] and passport['CurrentColdPhaseCore']
    assert passport['SourceSHA256'] == SOURCE_SHA and passport['SearchSeconds'] == budget
    assert passport['CoreWindowContinuation'] and passport['LoadMinimaxProjectionCheck'] == 'OK'
    assert passport['WorksheetPath'] == {
        'Mask': 32, 'Flags': [0, 0, 0, 0, 0, 1], 'Loads': reference['loadsAtPoint'],
        'DropPercent': 5 if mode == 'peak' else None,
    }
    assert 'фактически силовых точек 100' in report
    assert 'Бетонных элементов: 404.' in passport['Formation']
    assert 'Стержней арматуры: 16.' in passport['Formation']
    elements = [f'C{i}' for i in range(1, 405)] + [f'R{i}' for i in range(1, 17)]
    assert passport['StrengthFieldElements'] == elements
    assert result[29] == 'OK' and result[35] == 'λ*Qy'
    status = result[51]
    assert status in ('OK', 'TimeOut', 'NumFail') and f'Итоговый статус: {status}' in report
    duration = re.search(fr'Расчётное время связанного сочетания: {NUMBER} с из {NUMBER} с', report)
    assert duration and float(duration[2]) == budget
    seconds = float(duration[1])
    assert 0 < seconds <= budget + 1 and (status != 'OK' or seconds < budget)

    peak = max(row[1] for row in states if row[0] == 1.)
    loads = reference['loadsAtPoint']
    if status == 'OK':
        assert passport['CapacityFieldElements'] == elements
        assert isclose(result[37], peak, rel_tol=1.e-12)
        assert all(isclose(solved, expected, abs_tol=1.e-8, rel_tol=1.e-12)
                   for solved, expected in zip(result[38:44], [*loads[:5], loads[5] * peak], strict=True))
    else:
        assert passport['CapacityFieldElements'] == []
        assert all(value is None for value in [*result[37:44], result[50]])
    return states, peak, status, seconds, report


def verify_replay(recorded, full, reference):
    """Сверяет опыт с полями исходного поиска и проверяет допустимость дробных проб."""
    digest = sha256(recorded).hexdigest().upper()
    history = None
    with ZipFile(REPLAY_ARCHIVE) as archive:
        for variant, anchor, expected in (
            ('Intermediate', 76, (135.646430719044, 121.423960502221)),
            ('Forward', 84, (168.255642636431, 167.633396523295)),
        ):
            passport = json.loads(archive.read(f'{variant}/NativeRun.json'))
            assert passport['ReadOnly'] and passport['CurrentSolverSources'] and passport['CurrentColdPhaseCore']
            assert passport['WorksheetPath'] == {
                'Mask': 32, 'Flags': [0, 0, 0, 0, 0, 1], 'Loads': reference['loadsAtPoint'], 'DropPercent': None,
            }
            assert passport['SourceSHA256'] == SOURCE_SHA
            assert passport['ReplayInputSHA256'] == digest and passport['ReplayWorksheetStepAfter'] == anchor
            fields = archive.read(f'{variant}/TestRecordedWorksheetFields.tsv')
            phases = archive.read(f'{variant}/TestRecordedWorksheetPhases.tsv')
            rows = list(DictReader(fields.decode('ascii').splitlines(), delimiter='\t'))
            assert len(rows) == len(full)
            for index, (row, field) in enumerate(zip(rows, full, strict=True), 1):
                assert int(row['index']) == index and isclose(float(row['factor']), field[1], rel_tol=1.e-12)
                assert all(isfinite(float(row[k])) for k in ('N', 'Mx', 'My', 'T', 'Qx', 'Qy', 'distance'))
                assert all(0 <= float(row[k]) <= 1 for k in ('equilibrium', 'material', 'steel'))
            if history is not None:
                assert fields == history
            history = fields
            assert int(rows[-1]['kind']) == 2 and isclose(float(rows[-1]['material']), .192382041810139, rel_tol=1.e-12)
            assert float(rows[-1]['steel']) < .07
            candidates = list(DictReader(phases.decode('ascii').splitlines(), delimiter='\t'))
            for divisions, row, factor in zip((2, 4), candidates, expected, strict=True):
                assert int(row['divisions']) == divisions and row['solved'] == '1'
                assert isclose(float(row['factor']), factor, rel_tol=1.e-12)
                assert 0 < float(row['distance']) <= 2 * float(row['width'])
                assert all(0 <= float(row[k]) <= 1 for k in ('equilibrium', 'material'))
                assert factor > full[anchor - 1][1]
                if anchor < len(full):
                    assert factor < full[anchor][1]
            print(f'Повтор от поля {anchor}: λ = {expected[0]:.6f} и {expected[1]:.6f}.')


def verify_phase_comparison(archive, recorded, forward_fields, name, anchor, chord):
    passport = json.loads(archive.read(f'{name}/NativeRun.json'))
    assert passport['ReadOnly'] and passport['SourceSHA256'] == SOURCE_SHA
    assert passport['ReplayInputSHA256'] == sha256(recorded).hexdigest().upper()
    assert passport['ReplayWorksheetStepAfter'] == anchor and passport['CompareWorksheetPhaseDirections']
    assert archive.read(f'{name}/TestRecordedWorksheetFields.tsv') == forward_fields
    probes = archive.read(f'{name}/TestRecordedWorksheetPhases.tsv').decode('ascii').splitlines()
    rows = list(DictReader(probes, delimiter='\t'))
    keys = [(int(row['divisions']), row['method'], int(row['rectangular'])) for row in rows]
    assert keys == [(width, method, rectangular) for width in (2, 4)
                    for method in ('Last', 'Chord', 'Tangent') for rectangular in (0, 1)]
    for (width, method, rectangular), row in zip(keys, rows, strict=True):
        assert isclose(float(row['width']), chord / width, rel_tol=1.e-12)
        assert row['predicted'] == '1' and .99 <= float(row['alignment']) <= 1. + 1.e-12
        accepted = method != 'Tangent' or rectangular
        assert int(row['solved']) == int(accepted)
        if accepted:
            assert 0 < float(row['distance']) <= 2 * float(row['width'])
            assert 0 <= float(row['equilibrium']) <= 1 and 0 <= float(row['material']) <= 1
            assert float(row['factor']) > 166.9684
        if method == 'Last':
            assert int(row['calls']) == 1 and isclose(float(row['guess']), float(row['factor']), rel_tol=1.e-12)
    print(f'Поле {anchor}: секущий прогноз прошёл за одну пробу, касательный — с прямоугольной поправкой.')


def verify_cold_secant(archive, recorded, full):
    passport = json.loads(archive.read('Cold/NativeRun.json'))
    assert passport['ReadOnly'] and passport['SourceSHA256'] == SOURCE_SHA
    assert passport['CurrentColdPhaseCore'] and passport['CheckExpandedSecant'] and passport['SearchSeconds'] == 240
    result = passport['Strength']
    report = archive.read('Cold/RC_Section_NDM_execution_report.txt').decode('utf-16')
    assert result[29] == 'OK' and result[51] == 'TimeOut' and 'предел деформаций не достигнут' in report
    assert all(value is None for value in [*result[37:44], result[50]])
    assert archive.read('Cold/TestAcceptedBranch.bin') == recorded
    rows = [line.split('\t') for line in archive.read('Cold/TestExpandedSecant.tsv').decode('ascii').splitlines()]
    for row, index, width in zip(rows, (79, 83), (.000314592803532559, .000108860948266282), strict=True):
        assert int(row[0]) == index and row[6] == '0'
        assert isclose(float(row[1]), full[index - 1][1], rel_tol=1.e-12)
        assert float(row[2]) > float(row[1]) and 0 < float(row[3]) <= width / 8
        assert isclose(float(row[4]), width, rel_tol=1.e-12) and .95 <= float(row[5]) <= 1.
    print('Холодный повтор отклонил 2 расширенные секущие пробы и воспроизвёл прежние 84 поля.')


def verify_cut_width(archive, recorded, full):
    passport = json.loads(archive.read('Cold/NativeRun.json'))
    assert passport['ReadOnly'] and passport['SourceSHA256'] == SOURCE_SHA
    assert passport['CurrentColdPhaseCore'] and passport['CheckExpandedSecant'] and passport['UseRejectedSecantWidth']
    assert passport['SearchSeconds'] == 240
    result = passport['Strength']
    assert result[29] == 'OK' and result[51] == 'TimeOut'
    assert all(value is None for value in [*result[37:44], result[50]])
    revised = archive.read('Cold/TestAcceptedBranch.bin')
    assert revised[:-8 * len(full[-1])] == recorded[:-8 * len(full[-1])]
    states = read_states(revised)
    assert states[-1][1] == max(row[1] for row in states) > full[-1][1]
    trials = archive.read('Cold/TestExpandedSecant.tsv').decode('ascii').splitlines()
    first, last = [line.split('\t') for line in trials]
    assert int(first[0]) == 79 and first[6] == '0'
    assert int(last[0]) == 83 and last[6] == '1'
    assert isclose(float(last[1]), states[-2][1], rel_tol=1.e-12)
    assert isclose(float(last[2]), states[-1][1], rel_tol=1.e-12)
    assert isclose(float(last[4]), .0000544304741331412, rel_tol=1.e-12)
    print(f'Холодный повтор на исходном делении: первые 83 поля совпали, последнее λ = {states[-1][1]:.9f}.')


def verify_early_secant(archive, previous):
    passport = json.loads(archive.read('Cold/NativeRun.json'))
    assert passport['ReadOnly'] and passport['SourceSHA256'] == SOURCE_SHA
    assert passport['CurrentColdPhaseCore'] and passport['CheckExpandedSecant'] and passport['CheckSecantBeforeCorrection']
    assert passport['SearchSeconds'] == 240
    result = passport['Strength']
    assert result[29] == 'OK' and result[51] == 'TimeOut'
    assert all(value is None for value in [*result[37:44], result[50]])
    raw = archive.read('Cold/TestAcceptedBranch.bin')
    fields = read_states(raw)
    assert len(fields) == 86 and raw[8:len(previous)] == previous[8:]
    assert isclose(fields[-1][1], 168.485055423047, rel_tol=1.e-12)
    probe_lines = archive.read('Cold/TestExpandedSecant.tsv').decode('ascii').splitlines()
    approved, = [line.split('\t') for line in probe_lines if line.endswith('\t1')]
    assert int(approved[0]) == 83 and isclose(float(approved[2]), fields[83][1], rel_tol=1.e-12)
    for row in archive.read('Cold/TestFieldSteps.tsv').decode('ascii').splitlines():
        parts = row.split('\t')
        if parts[:2] == ['83', '84']:
            elapsed = float(parts[6]) - float(parts[5])
            break
    else:
        raise AssertionError('Нет времени подтверждённого перехода.')
    assert 0 < elapsed < 1
    print(f'Ранняя секущая: прежние 84 поля и два новых, λ = {fields[-1][1]:.9f}. Переход 83→84 за {elapsed:.2f} с.')
    for mode, anchor, count, peak in (
        ('Reused', 85, 7, 168.5091970566336),
        ('Native', 84, 6, 168.8885565650935),
    ):
        external = json.loads(archive.read(f'External/{mode}.json'))
        assert external['status'] == 'time_limit' and external['start_history'] == anchor
        assert isclose(external['start_lambda'], fields[anchor - 1][1], rel_tol=1.e-12)
        assert len(external['accepted']) == count
        for state in external['accepted']:
            assert state['solved'] and state['balanced_phase']
            assert 0 <= max(state['force_error'], state['weak']) <= state['tolerance']
            assert 0 < state['lam'] and 0 <= state['use'] < .20
        assert isclose(max(state['lam'] for state in external['accepted']), peak, rel_tol=1.e-12)
        assert external['maximum_admissible_lambda'] == peak
        print(f'OpenSees от поля {anchor}: {count} новых равновесий, максимум λ = {peak:.9f}.')


def verify_feasibility(archive):
    cases = (
        ('Audit', 1., 4, 169.64741272380317),
        ('Vector', 1., 10, 170.3932044661107),
        ('Forces', 1., 26, 177.44152589992925),
        ('Reserve90', .90, 92, 178.62592667533326),
        ('Reserve97', .97, 107, 199.44669715054826),
        ('Timed97', .97, 308, 205.16633126886066),
    )
    histories = {}
    for name, preferred, count, peak in cases:
        data = json.loads(archive.read(f'{name}.json'))
        assert data['start_history'] == 84 and data['feasible_corrector']
        assert len(data['accepted']) == count and isclose(data['maximum_admissible_lambda'], peak, rel_tol=1.e-12)
        assert data.get('preferred_residual', 1.) == preferred
        assert data['criterion_checks'] >= (count if data['vectorized_criteria'] else 0)
        assert data.get('criterion_witness_error', 0.) < 1.e-10
        for state in data['accepted']:
            assert 0 < state['lam'] and 0 <= state['use'] <= 1.
            assert 0 <= max(state['weak'], state['force_error']) <= preferred * state['tolerance']
            assert abs(state['phase_error']) <= 1.e-4 * state['step']
        histories[name] = data
    assert histories['Audit']['timings']['criteria'] > 50.
    assert histories['Vector']['timings']['criteria'] < .5
    assert histories['Forces']['resultant_constraints']
    timed = histories['Timed97']
    reserve = histories['Reserve97']['accepted']
    assert timed['accepted'][:len(reserve)] == reserve
    assert timed['status'] == 'small_step_without_local_equilibrium' and timed['seconds'] < timed['requested_seconds']
    assert max(row['lam'] for row in timed['accepted']) > timed['accepted'][-1]['lam']
    assert max(row['use'] for row in timed['accepted']) < .30
    print('OpenSees на той же опоре: 308 равновесий с запасом по невязке, максимум λ = 205.166331.')
    return timed


def verify_endpoint(archive, reference):
    assert archive.testzip() is None
    expected_counts = dict(Control=0, Adaptive=0, ZeroTrial=0, Damped=0, FullTolerance=5,
                           Chord12=0, Scaled=0, ScaledChord12=0)
    endpoint = reference['accepted'][-1]
    reports = {}
    for name, count in expected_counts.items():
        report = json.loads(archive.read(f'{name}.json'))
        assert report['start_history'] == reference['start_history'] + len(reference['accepted'])
        assert report['start_lambda'] == endpoint['lam']
        assert report['status'] == 'small_step_without_local_equilibrium'
        assert report['maximum_admissible_lambda'] == reference['maximum_admissible_lambda']
        assert len(report['accepted']) == count
        assert archive.read(f'{name}.npy').startswith(b'\x93NUMPY')
        reports[name] = report
    dry = reports['ZeroTrial']['zero_increment']
    assert abs(dry['weak'] - endpoint['weak']) < 1.e-9
    assert abs(dry['force_error'] - endpoint['force_error']) < 1.e-9
    assert reports['Control']['rejected_tail'] == reports['Adaptive']['rejected_tail']
    assert reports['Damped']['rejected_tail'] == reports['Scaled']['rejected_tail']
    native_chord = reports['Chord12']['rejected_tail']
    scaled_chord = reports['ScaledChord12']['rejected_tail']
    assert native_chord[1:] == scaled_chord[1:]
    assert 1. < scaled_chord[0]['residual_ratio'] < native_chord[0]['residual_ratio']
    for row in reports['FullTolerance']['accepted']:
        assert 0. < max(row['weak'], row['force_error']) <= row['tolerance']
        assert abs(row['phase_error']) <= 1.e-4 * row['step']
        assert 0. <= row['use'] < .30 and row['lam'] < endpoint['lam']
    print('Продолжение от поля 392: пять дополнительных равновесий в штатном допуске, максимум прежний.')


def verify_tangent_continuation(archive, reference):
    centered = json.loads(archive.read('LoadCentered.json'))
    assert len(centered['accepted']) == 1 and centered['preferred_residual'] == .97
    assert centered['maximum_admissible_lambda'] == reference['maximum_admissible_lambda']

    tangent = json.loads(archive.read('TangentVerified392.json'))
    chained = json.loads(archive.read('TangentVerified494.json'))
    assert tangent['start_history'] == reference['start_history'] + len(reference['accepted'])
    assert tangent['start_lambda'] == reference['accepted'][-1]['lam']
    assert chained['start_history'] == tangent['start_history'] + len(tangent['accepted'])
    assert chained['start_lambda'] == tangent['accepted'][-1]['lam']
    assert len(tangent['accepted']) == 102 and len(chained['accepted']) == 2
    assert archive.read('TangentMode392Full.npy') == archive.read('TangentVerified392.npy')

    for case in (tangent, chained):
        assert case['status'] == 'small_step_without_local_equilibrium'
        assert case['preferred_residual'] == 1. and case['tangent_nullities'] == [1]
        assert case['criterion_witness_error'] < 1.e-10
        assert isclose(case['maximum_admissible_lambda'], 206.43525922812913, rel_tol=1.e-12)
        for state in case['accepted']:
            assert 0 < max(state['weak'], state['force_error']) <= state['tolerance']
            assert abs(state['phase_error']) <= 1.e-4 * state['step']
            assert 0 <= state['use'] < .30 and state['forward_projection'] > 0.
    peak = max(row['lam'] for row in tangent['accepted'])
    assert peak == tangent['maximum_admissible_lambda'] > tangent['start_lambda'] > 0.
    assert tangent['accepted'][-1]['lam'] < peak
    replay = json.loads(archive.read('ReplayedTangent.json'))
    assert replay['count'] == replay['forward_steps'] == 104
    assert 0 < replay['maximum_ratio'] <= 1. and replay['maximum_residual_change'] < 1.e-9
    assert replay['minimum_preceding_step_cosine'] > 0.
    print(f'Прогноз по касательной: 104 повторно проверенных равновесия, максимум λ = {peak:.9f}.')


def verify_tangent_reserve(archive, reference):
    results = {}
    cases = (
        ('Hybrid84', 95, 10, 191.85325948737665),
        ('Hybrid392', 39, 10, 207.2790476066698),
        ('Hybrid496', 0, 0, 206.43525922812913),
        ('LateTangent84', 438, 2, 207.1596258510668),
        ('LateTangent392', 32, 1, 205.16633126886066),
        ('LateTangent496', 0, 0, 206.43525922812913),
        ('ForwardTangent84', 364, 1, 206.76672526992644),
        ('ForwardTangent392', 19, 0, 205.16633126886066),
        ('ForwardTangent496', 0, 0, 206.43525922812913),
    )
    for name, count, recoveries, peak in cases:
        case = json.loads(archive.read(f'{name}.json'))
        assert case['status'] == 'small_step_without_local_equilibrium'
        assert len(case['accepted']) == count and case['tangent_recoveries'] == recoveries
        assert isclose(case['maximum_admissible_lambda'], peak, rel_tol=1.e-12)
        for state in case['accepted']:
            assert 0 < max(state['weak'], state['force_error']) <= case['preferred_residual'] * state['tolerance']
            assert abs(state['phase_error']) <= 1.e-4 * state['step']
            assert 0 <= state['use'] < .30 and state['forward_projection'] > 0.
        results[name] = case

    late = results['LateTangent84']['accepted']
    for previous, repeated in zip(reference['accepted'], late[:len(reference['accepted'])], strict=True):
        assert not repeated['tangent_recovery']
        assert isclose(previous['lam'], repeated['lam'], rel_tol=1.e-12)
    assert late[len(reference['accepted'])]['tangent_recovery']
    replay = json.loads(archive.read('ReplayedLateTangent84.json'))
    assert replay['count'] == replay['forward_steps'] == len(late)
    assert replay['maximum_ratio'] <= .97 and replay['maximum_residual_change'] < 1.e-9
    assert replay['minimum_preceding_step_cosine'] > 0. and replay['prefix_error'] < 1.e-14

    bordered = json.loads(archive.read('BorderedTangents.json'))
    assert [row['anchor'] for row in bordered] == [84, 392, 494, 496]
    for row in bordered:
        exact, lookahead, larger_lookahead = row['bordered_tests']
        assert (exact['fraction'], lookahead['fraction'], larger_lookahead['fraction']) == (0., .01, .1)
        assert abs(exact['difference_from_full_slope']) < 1.e-8
        assert exact['cosine_to_exact_full'] > 1. - 1.e-12
    assert abs(bordered[1]['bordered_tests'][1]['difference_from_full_slope']) > 6.
    print('Поздний резерв: 438 равновесий, два перехода на касательную и максимум λ = 207.159626.')


def verify_native_anchor_tangent(archive, original, external):
    history = None
    for anchor, widths in ((84, (8.24392870703015e-5, 4.12196435351508e-5)),
                           (86, (2.89429280750748e-5, 1.44714640375374e-5))):
        prefix = f'Anchor{anchor}'
        passport = json.loads(archive.read(f'{prefix}/NativeRun.json'))
        assert passport['ReadOnly'] and passport['SourceSHA256'] == SOURCE_SHA
        assert passport['CurrentSolverSources'] and passport['CompareWorksheetAnchorTangent']
        assert passport['ReplayWorksheetStepAfter'] == anchor
        assert passport['ReplayInputSHA256'] == sha256(original).hexdigest().upper()
        fields = archive.read(f'{prefix}/TestRecordedWorksheetFields.tsv')
        if history is not None:
            assert history == fields
        history = fields
        phases = archive.read(f'{prefix}/TestRecordedWorksheetPhases.tsv').decode('ascii').splitlines()
        rows = list(DictReader(phases, delimiter='\t'))
        expected = [(division, method, rectangular) for division in (2, 4)
                    for method in ('Last', 'Chord', 'Tangent', 'AnchorTangent') for rectangular in (0, 1)]
        for row, (division, method, rectangular) in zip(rows, expected, strict=True):
            assert (int(row['divisions']), row['method'], int(row['rectangular'])) == (division, method, rectangular)
            assert row['predicted'] == '1' and isclose(float(row['width']), widths[division // 2 - 1], rel_tol=1.e-12)
            solved = rectangular or (anchor == 86 and division == 4 and method in ('Last', 'Chord'))
            assert int(row['solved']) == int(solved)
            if solved:
                assert 0. < float(row['distance']) <= 2. * float(row['width'])
                assert 0. <= float(row['equilibrium']) <= 1. and 0. <= float(row['material']) <= 1.
        for start in (0, 8):
            forward, anchored = rows[start + 5], rows[start + 7]
            assert float(anchored['factor']) > float(forward['factor'])
        if anchor == 86:
            assert int(rows[1]['calls']) == 160 and int(rows[7]['calls']) == 9
            assert int(rows[9]['calls']) == 1 and int(rows[15]['calls']) == 8
    print('VBA: прогнозы в принятом поле и со смещением сверены на полях 84 и 86.')

    passport = json.loads(archive.read('ExternalReplay/NativeRun.json'))
    recorded = archive.read('ExternalReplay/TestReplayInput.bin')
    states = read_states(recorded)
    assert passport['ReadOnly'] and passport['SourceSHA256'] == SOURCE_SHA
    assert passport['ReplayInputSHA256'] == sha256(recorded).hexdigest().upper()
    assert passport['ReplayWorksheetStepAfter'] == 0 and passport['LoadMinimaxProjectionCheck'] == 'OK'
    assert passport['SearchSeconds'] == 240 and passport['WorksheetPath']['Mask'] == 32
    assert states[:84] == read_states(original)[:84]
    for saved, field in zip(external['accepted'], states[84:], strict=True):
        assert field[:2] == (1., saved['lam'])

    fields = archive.read('ExternalReplay/TestRecordedWorksheetFields.tsv').decode('ascii').splitlines()
    assert fields[:85] == history.decode('ascii').splitlines()[:85]
    rows = list(DictReader(fields, delimiter='\t'))
    assert len(rows) == len(states) == 522
    for index, (row, field) in enumerate(zip(rows, states, strict=True), 1):
        assert int(row['index']) == index and isclose(float(row['factor']), field[1], rel_tol=1.e-12)
        assert all(isfinite(float(row[k])) for k in ('N', 'Mx', 'My', 'T', 'Qx', 'Qy', 'distance'))
        assert all(0 <= float(row[k]) <= 1. for k in ('equilibrium', 'material', 'steel'))
    peak = max(rows, key=lambda row: float(row['factor']))
    assert int(peak['index']) == 463
    assert isclose(float(peak['factor']), 207.1596258510668, rel_tol=1.e-12)
    assert max(float(row['equilibrium']) for row in rows[84:]) < .97
    assert isclose(float(rows[-1]['material']), .294601017014673, rel_tol=1.e-9)
    print('VBA воспроизвёл 438 внешних полей в исходном допуске, максимум λ = 207.159626.')


def verify_cold_tangent_reserve(archive, original, reference):
    passport = json.loads(archive.read('Cold/NativeRun.json'))
    assert passport['ReadOnly'] and passport['SourceSHA256'] == SOURCE_SHA
    assert passport['CurrentSolverSources'] and passport['CheckAnchorTangentAfterSecant']
    assert passport['CheckSecantBeforeCorrection'] and passport['SearchSeconds'] == 240
    assert passport['WorksheetPath'] == {
        'Mask': 32, 'Flags': [0, 0, 0, 0, 0, 1], 'Loads': reference['loadsAtPoint'], 'DropPercent': None,
    }
    strength = passport['Strength']
    assert strength[29] == 'OK' and strength[51] == 'TimeOut'
    assert all(value is None for value in [*strength[37:44], strength[50]])
    assert 'предел деформаций не достигнут' in strength[34]
    saved = archive.read('Cold/TestAcceptedBranch.bin')
    states = read_states(saved)
    control = read_states(original)
    assert len(states) == 85 and len(control) == 86
    assert states[:79] == control[:79] and states[79] != control[79]
    assert isclose(max(row[1] for row in states), 175.729122765068, rel_tol=1.e-12)
    assert max(row[1] for row in states) > max(row[1] for row in control)
    probes = [line.split('\t') for line in archive.read('Cold/TestAnchorTangentReserve.tsv').decode('ascii').splitlines()]
    for row, index, calls in zip(probes, (79, 83), (9, 6), strict=True):
        assert int(row[0]) == index and row[5] == '0' and int(row[6]) == calls and row[7] == '1'
        assert 0. < float(row[9]) <= 2. * float(row[2])
        assert isclose(float(row[1]), states[index - 1][1], rel_tol=1.e-12)
        assert isclose(float(row[8]), states[index][1], rel_tol=1.e-12)
    print('Холодный прогноз с резервом: тот же префикс 79 полей, максимум λ = 175.729123.')

    replay = json.loads(archive.read('Anchor49/NativeRun.json'))
    assert replay['ReadOnly'] and replay['SourceSHA256'] == SOURCE_SHA
    assert replay['ReplayInputSHA256'] == sha256(saved).hexdigest().upper()
    assert replay['ReplayWorksheetStepAfter'] == 49 and replay['CompareWorksheetAnchorTangent']
    fields = archive.read('Anchor49/TestRecordedWorksheetFields.tsv').decode('ascii').splitlines()
    for row, field in zip(DictReader(fields, delimiter='\t'), states, strict=True):
        assert isclose(float(row['factor']), field[1], rel_tol=1.e-12)
        assert 0. <= float(row['equilibrium']) <= 1. and 0. <= float(row['material']) <= 1.
    phases = archive.read('Anchor49/TestRecordedWorksheetPhases.tsv').decode('ascii').splitlines()
    rows = {(int(row['divisions']), row['method'], int(row['rectangular'])): row
            for row in DictReader(phases, delimiter='\t')}
    assert len(rows) == 16
    assert rows[2, 'AnchorTangent', 1]['solved'] == '0'
    assert float(rows[2, 'AnchorTangent', 1]['alignment']) < .8
    assert rows[2, 'Tangent', 1]['solved'] == '1' and float(rows[2, 'Tangent', 1]['alignment']) > .95
    short = rows[4, 'Last', 0]
    assert short['solved'] == '1' and int(short['calls']) == 40
    assert isclose(float(short['factor']), 87.1601917126937, rel_tol=1.e-12)
    assert 0. <= float(short['equilibrium']) <= 1.
    print('VBA повторил все 85 полей. От поля 49 короткая квадратная проба дала λ = 87.160192.')


def verify_cold_rebound(archive, original, reference):
    passport = json.loads(archive.read('Cold/NativeRun.json'))
    assert passport['ReadOnly'] and passport['SourceSHA256'] == SOURCE_SHA
    assert passport['CheckReboundSecant'] and passport['CheckAnchorTangentAfterSecant']
    assert passport['SearchSeconds'] == 240
    assert passport['WorksheetPath'] == {
        'Mask': 32, 'Flags': [0, 0, 0, 0, 0, 1], 'Loads': reference['loadsAtPoint'], 'DropPercent': None,
    }
    strength = passport['Strength']
    assert strength[29] == 'OK' and strength[51] == 'TimeOut'
    assert all(value is None for value in [*strength[37:44], strength[50]])
    saved = archive.read('Cold/TestAcceptedBranch.bin')
    states = read_states(saved)
    control = read_states(original)
    assert len(states) == 92 and states[:49] == control[:49] and states[49] != control[49]
    peak = max(row[1] for row in states)
    assert isclose(peak, 201.41670696353353, rel_tol=1.e-12) and peak == states[-1][1]
    probe, = archive.read('Cold/TestReboundSecant.tsv').decode('ascii').splitlines()
    step = probe.split('\t')
    assert int(step[0]) == 49 and int(step[4]) == 40 and step[5] == '1'
    assert isclose(float(step[6]), states[49][1], rel_tol=1.e-12)
    assert isclose(float(step[7]), float(step[2]), rel_tol=1.e-7)

    replay = json.loads(archive.read('Intermediate/NativeRun.json'))
    assert replay['ReadOnly'] and replay['SourceSHA256'] == SOURCE_SHA
    assert replay['ReplayInputSHA256'] == sha256(saved).hexdigest().upper()
    assert replay['ReplayWorksheetStepAfter'] == 49
    fields = archive.read('Intermediate/TestRecordedWorksheetFields.tsv').decode('ascii').splitlines()
    rows = list(DictReader(fields, delimiter='\t'))
    for row, field in zip(rows, states, strict=True):
        assert isclose(float(row['factor']), field[1], rel_tol=1.e-12)
        assert 0. <= float(row['equilibrium']) <= 1. and 0. <= float(row['material']) <= 1.
    assert isclose(float(rows[-1]['material']), .255839195816231, rel_tol=1.e-9)
    phases = archive.read('Intermediate/TestRecordedWorksheetPhases.tsv').decode('ascii').splitlines()
    half, quarter = DictReader(phases, delimiter='\t')
    assert half['divisions'] == '2' and quarter['divisions'] == '4'
    assert states[48][1] < float(quarter['factor']) < float(half['factor']) < states[49][1]
    for row in (half, quarter):
        assert row['solved'] == '1' and 0. < float(row['distance']) <= 2. * float(row['width'])
        assert 0. <= float(row['equilibrium']) <= 1. and 0. <= float(row['material']) <= 1.
    print('Холодный резерв после разворота: λ = 201.416707, проверены 92 поля и две промежуточные точки.')

    all6 = json.loads(archive.read('All6/NativeRun.json'))
    assert all6['ReadOnly'] and all6['SourceSHA256'] == SOURCE_SHA and all6['CheckReboundSecant']
    assert all6['WorksheetPath'] == {
        'Mask': 63, 'Flags': [1, 1, 1, 1, 1, 1], 'Loads': reference['loadsAtPoint'], 'DropPercent': None,
    }
    all6_strength = all6['Strength']
    assert all6_strength[29] == all6_strength[51] == 'OK'
    assert all6_strength[37:44] == reference['strength'][2][37:44]
    assert all6['CapacityFieldElements'] == [f'C{i}' for i in range(1, 405)] + [f'R{i}' for i in range(1, 17)]
    report = archive.read('All6/RC_Section_NDM_execution_report.txt').decode('utf-16')
    assert 'Материальное ограничение достигнуто' in report and 'физический предел 0.0035' in report
    print(f'Контроль All6: сохранены предельные усилия при λ = {all6_strength[37]:.6f}.')


def verify_late_material_order(archive, control_archive, reference):
    passport = json.loads(archive.read('Cold/NativeRun.json'))
    assert passport['ReadOnly'] and passport['SourceSHA256'] == SOURCE_SHA
    assert passport['DeferNearbyMaterialOnRebound'] and passport['CheckReboundSecant']
    assert passport['SearchSeconds'] == 240
    assert passport['WorksheetPath'] == {
        'Mask': 32, 'Flags': [0, 0, 0, 0, 0, 1], 'Loads': reference['loadsAtPoint'], 'DropPercent': None,
    }
    strength = passport['Strength']
    assert strength[29] == 'OK' and strength[51] == 'TimeOut'
    assert all(value is None for value in [*strength[37:44], strength[50]])

    saved = archive.read('Cold/TestAcceptedBranch.bin')
    states = read_states(saved)
    control = read_states(control_archive.read('Cold/TestAcceptedBranch.bin'))
    assert len(control) == 92 and len(states) == 97 and states[:92] == control
    peak = max(row[1] for row in states)
    assert peak == states[94][1] and isclose(peak, 204.7980335640757, rel_tol=1.e-12)
    defer, = archive.read('Cold/TestNearbyMaterialOrder.tsv').decode('ascii').splitlines()
    step, event, factor, use, _ = defer.split('\t')
    assert int(step) == 51 and event == 'deferred'
    assert isclose(float(factor), states[50][1], rel_tol=1.e-12) and 0. < float(use) < .20

    timings = []
    for evidence in (control_archive, archive):
        steps = [line.split('\t') for line in evidence.read('Cold/TestFieldSteps.tsv').decode('ascii').splitlines()]
        trial, = [row for row in steps if row[:2] == ['51', '52']]
        timings.append(float(trial[6]) - float(trial[5]))
    assert timings == [41., 11.03125]

    replay = json.loads(archive.read('MaterialReplay/NativeRun.json'))
    assert replay['ReadOnly'] and replay['SourceSHA256'] == SOURCE_SHA
    assert replay['ReplayInputSHA256'] == sha256(saved).hexdigest().upper()
    assert replay['ReplayWorksheetStepAfter'] == 97 and replay['ExportWorksheetMaterialReplay']
    fields = archive.read('MaterialReplay/TestRecordedWorksheetFields.tsv').decode('ascii').splitlines()
    rows = list(DictReader(fields, delimiter='\t'))
    for row, field in zip(rows, states, strict=True):
        assert isclose(float(row['factor']), field[1], rel_tol=1.e-12)
        assert all(isfinite(float(row[k])) for k in ('N', 'Mx', 'My', 'T', 'Qx', 'Qy'))
        assert all(0. <= float(row[k]) <= 1. for k in ('equilibrium', 'material', 'steel'))
    assert isclose(float(rows[-1]['material']), .26796874155046, rel_tol=1.e-9)
    phases = archive.read('MaterialReplay/TestRecordedWorksheetPhases.tsv').decode('ascii').splitlines()
    half, quarter = DictReader(phases, delimiter='\t')
    assert half['divisions'] == '2' and quarter['divisions'] == '4'
    assert half['solved'] == quarter['solved'] == '0'
    print('Перестановка фаз: прежние 92 поля, переход 51→52 за 11.03 с, максимум λ = 204.798034.')

    for label, count, tail in (('Secant', 91, 201.23205561379055), ('Tangent', 70, 203.0121357030125)):
        external = json.loads(archive.read(f'External/{label}.json'))
        assert external['start_history'] == 97 and isclose(external['start_lambda'], states[-1][1], rel_tol=1.e-12)
        assert external['status'] == 'small_step_without_local_equilibrium'
        assert len(external['accepted']) == count
        assert isclose(external['accepted'][-1]['lam'], tail, rel_tol=1.e-12)
        assert external['maximum_admissible_lambda'] == peak
        for field in external['accepted']:
            assert 0. < max(field['weak'], field['force_error']) <= field['tolerance']
            assert abs(field['phase_error']) <= 1.e-4 * field['step']
            assert field['forward_projection'] > 0. and 0. <= field['use'] < .28
    print('Независимое продолжение от поля 97: два направления дали спад без достижения материального предела.')


def verify_phase_window(archive, cold_archive):
    """Сверяет общую опору, фиксированные допуски и повторный расчёт принятых полей."""
    cold = read_states(cold_archive.read('Cold/TestAcceptedBranch.bin'))
    replay = json.loads(archive.read('ReplayPhaseControls.json'))
    reports = {}
    for name in archive.namelist():
        if not name.startswith('Trials/') or not name.endswith('.json'):
            continue
        label = Path(name).stem
        result = json.loads(archive.read(name))
        reports[label] = result
        fields = archive.read(f'Trials/{label}.npy')
        assert fields[:8] == b'\x93NUMPY\x01\x00'
        header_end = 10 + unpack_from('<H', fields, 8)[0]
        header = literal_eval(fields[10:header_end].decode('ascii').strip())
        count, physical = header['shape']
        assert header['descr'] == '<f8' and not header['fortran_order']
        assert count == len(result['accepted']) + 1 and physical > 0
        assert len(fields) == header_end + 8 * count * physical
        assert all(isfinite(x) for (x,) in Struct('<d').iter_unpack(fields[header_end:]))
        if result['start_history'] == len(cold):
            anchor = unpack_from(f'<{physical}d', fields, header_end)
            assert all(isclose(a, b, rel_tol=1.e-9, abs_tol=1.e-14)
                       for a, b in zip(anchor, cold[-1][2:2+physical], strict=True))
            assert result['start_lambda'] == cold[-1][1]

        assert result['resultant_constraints'] and result['vectorized_criteria']
        assert result['status'] in {'time_limit', 'small_step_without_local_equilibrium'}
        lower = result.get('minimum_phase_fraction', 1.)
        for field in result['accepted']:
            step = field['step']
            assert max(field['weak'], field['force_error']) <= result['preferred_residual'] * field['tolerance']
            assert field['phase_error'] <= 1.e-4 * step and field['movement'] <= 2.5 * step
            assert field['use'] == max(field['material'].values()) < .99
            if lower < 1.:
                assert (lower - 1.e-4) * step <= field['phase_projection'] <= 1.0001 * step
                assert field['forward_projection'] > 0.
            if result['strain_family']:
                coordinate = field['strain_coordinate']
                assert coordinate['family'] == result['strain_family']
                assert coordinate['alignment'] > 0. and coordinate['rate'] > 0.
            if 'residual_history' in field:
                assert len(field['residual_history']) == field['corrections'] + 1
                assert isclose(field['residual_history'][-1],
                               max(field['weak'], field['force_error']) / field['tolerance'], rel_tol=1.e-12)
        if label in replay:
            check = replay[label]
            assert check['count'] == count - 1 and 0. < check['maximum_ratio'] <= 1.
            assert check['minimum_preceding_step_cosine'] > 0.
            assert check['maximum_residual_change'] < 1.e-9 and check['maximum_material_difference'] < 1.e-8
            assert check['maximum_phase_difference'] < 1.e-8

    peak = max(row[1] for row in cold)
    control = reports['ExactSecant97']
    averaged = reports['ConcreteAverageHalf97']
    assert averaged['maximum_admissible_lambda'] == control['maximum_admissible_lambda'] == peak
    assert .95 * peak < averaged['accepted'][-1]['lam'] < control['accepted'][-1]['lam']
    assert reports['AverageFifth97']['accepted'][-1]['lam'] > min(f['lam'] for f in reports['AverageFifth97']['accepted'])
    assert reports['UndampedHalf97']['maximum_admissible_lambda'] > peak
    wide = reports['HalfUndampedLong97']
    assert wide['minimum_phase_fraction'] == .5 and not wide['damp_correction']
    assert wide['maximum_admissible_lambda'] == max(field['lam'] for field in wide['accepted'])
    assert isclose(wide['maximum_admissible_lambda'], 208.7458375193755, rel_tol=1.e-12)
    repeat = reports['UndampedHalf97']['accepted']
    assert [field['lam'] for field in repeat] == [field['lam'] for field in wide['accepted'][:len(repeat)]]
    rises = 0
    for field in wide['accepted']:
        residuals = field['residual_history']
        rises += any(rhs > lhs for lhs, rhs in zip(residuals, residuals[1:]))
    assert rises == 99 and replay['HalfUndampedLong97']['count'] == len(wide['accepted'])
    print(f'Интервал фазы: повторно проверены {len(wide["accepted"])} полей, максимум λ = 208.745838.')


def verify_native_window_seed(archive, cold_archive, all6_archive):
    """Сравнивает допуск двух прогнозов в одинаковом окне на одной принятой истории VBA."""
    initial = archive.read('TestReplayInput.bin')
    states = read_states(initial)
    cold = read_states(cold_archive.read('Cold/TestAcceptedBranch.bin'))
    assert len(states) == 100 and states[:97] == cold
    expected_cases = {(anchor, size, mode)
                      for anchor in range(97, 101) for size in range(3) for mode in ('0', '1')}
    trials = {}
    results = {}
    for label in ('Before', 'After'):
        passport = json.loads(archive.read(f'{label}/NativeRun.json'))
        assert passport['ReadOnly'] and passport['SourceSHA256'] == SOURCE_SHA
        assert passport['ReplayInputSHA256'] == sha256(initial).hexdigest().upper()
        assert passport['CompareWindowResidualRise'] and passport['ReplayWorksheetStepAfter'] == 100
        assert passport['WorksheetPath']['Mask'] == 32 and passport['WorksheetPath']['DropPercent'] is None
        assert passport['LoadMinimaxProjectionCheck'] == passport['WindowMinimaxBasisCheck'] == 'OK'
        history = DictReader(archive.read(f'{label}/TestRecordedWorksheetFields.tsv').decode('ascii').splitlines(),
                             delimiter='\t')
        measured = list(history)
        assert len(measured) == len(states)
        for field, state in zip(measured, states, strict=True):
            assert isclose(float(field['factor']), state[1], rel_tol=1.e-12)
            assert 0. <= float(field['equilibrium']) <= 1. and 0. <= float(field['material']) <= 1.
            assert all(isfinite(float(field[k])) for k in ('N', 'Mx', 'My', 'T', 'Qx', 'Qy'))
        rows = list(DictReader(archive.read(f'{label}/TestRecordedWorksheetPhases.tsv').decode('cp1251').splitlines(),
                               delimiter='\t'))
        assert len(rows) == len(expected_cases)
        cases = {}
        for anchor in range(97, 101):
            local = [row for row in rows if int(row['anchor']) == anchor]
            widths = sorted({float(row['upper']) for row in local})
            assert len(widths) == 3 and isclose(widths[2], 4. * widths[0], rel_tol=1.e-12)
            for row in local:
                upper = float(row['upper'])
                assert isclose(float(row['lower']), .5 * upper, rel_tol=1.e-12)
                cases[anchor, widths.index(upper), row['rise']] = row
        assert cases.keys() == expected_cases
        trials[label] = cases
        results[label] = rows

    before, after = results['Before'], results['After']
    assert all(row['calls'] == row['solved'] == '0' and 'аффинный прогноз' in row['detail'] for row in before)
    for key, row in trials['After'].items():
        assert row['lower'] == trials['Before'][key]['lower'] and row['upper'] == trials['Before'][key]['upper']
        assert int(row['calls']) > 0 and 'секущий прогноз после геометрического отсева' in row['detail']
        if row['solved'] == '1':
            forward = float(row['forward'])
            assert float(row['lower']) * (1. - 1.e-9) <= forward <= float(row['upper']) * (1. + 1.e-9)
            assert forward >= .5 * float(row['moved']) * (1. - 1.e-9)
            assert 0. < float(row['factor']) and 0. <= float(row['equilibrium']) <= 1.
            assert 0. <= float(row['material']) <= 1.
    ordinary = [row for row in after if row['rise'] == '0']
    experimental = [row for row in after if row['rise'] == '1']
    assert sum(int(row['solved']) for row in ordinary) == 7
    assert sum(int(row['solved']) for row in experimental) == 4
    assert sum(int(row['trials']) for row in experimental) == 6
    assert sum(int(row['recoveries']) for row in experimental) == 3
    print('VBA: второй прогноз допущен во всех 12 окнах, штатная поправка приняла 7 равновесий.')

    cold_passport = json.loads(archive.read('Cold/NativeRun.json'))
    assert cold_passport['ReadOnly'] and cold_passport['SourceSHA256'] == SOURCE_SHA
    assert cold_passport['SearchSeconds'] == 240 and cold_passport['DeferNearbyMaterialOnRebound']
    assert cold_passport['Strength'][51] == 'TimeOut'
    assert all(value is None for value in [*cold_passport['Strength'][37:44], cold_passport['Strength'][50]])
    repeated = read_states(archive.read('Cold/TestAcceptedBranch.bin'))
    assert len(repeated) == 96 and repeated == cold[:96]
    assert max(row[1] for row in repeated) == max(row[1] for row in cold)
    counters = r'^96\s+[^\n]*?matrix_calls=([0-9]+);[^\n]*?residual_calls=([0-9]+);'
    for evidence in (cold_archive, archive):
        counts = re.search(counters, evidence.read('Cold/TestStockCounters.tsv').decode('ascii'), re.MULTILINE)
        assert counts and counts.groups() == ('1171', '3402')

    all6 = json.loads(archive.read('All6/NativeRun.json'))
    reference = json.loads(all6_archive.read('All6/NativeRun.json'))
    assert all6['ReadOnly'] and all6['SourceSHA256'] == SOURCE_SHA
    assert all6['WorksheetPath'] == reference['WorksheetPath'] and all6['Strength'][51] == 'OK'
    assert all6['Strength'][37:44] == reference['Strength'][37:44]
    assert all6['CapacityFieldElements'] == reference['CapacityFieldElements']
    assert archive.read('All6/TestAcceptedBranch.bin') == all6_archive.read('All6/TestAcceptedBranch.bin')
    print('Холодный контроль: 96 общих полей Qy совпали, All6 подтвердил прежний материальный предел.')


def verify_recorded_window(archive, cold_archive):
    """Сопоставляет продолжения с одного принятого поля и пересчёт сил и деформаций."""
    prefix_payload = cold_archive.read('Cold/TestAcceptedBranch.bin')
    prefix = read_states(prefix_payload)
    replay = json.loads(archive.read('OpenSeesReplay.json'))
    branches = {}
    for label, span, budget in (('Stock', None, 105.), ('Window', 1.5, 105.), ('Wide', 2., 105.), ('Tail', None, 70.)):
        base = f'{label}/'
        passport = json.loads(archive.read(base + 'NativeRun.json'))
        assert passport['ReadOnly'] and passport['SourceSHA256'] == SOURCE_SHA
        source = archive.read('Wide/TestFollowedWorksheetBranch.bin') if label == 'Tail' else prefix_payload
        assert archive.read(base + 'TestReplayInput.bin') == source
        assert passport['ReplayInputSHA256'] == sha256(source).hexdigest().upper()
        assert passport['FollowRecordedWorksheet'] and passport['SearchSeconds'] == budget
        assert passport['FollowWorksheetWindowReserve'] == (span is not None)
        if 'RecordedReserveSpan' in passport and span is not None:
            assert float(passport['RecordedReserveSpan']) == span
        rows = read_states(archive.read(base + 'TestFollowedWorksheetBranch.bin'))
        branches[label] = rows
        initial = read_states(source)
        assert rows[:len(initial)] == initial
        summary, = DictReader(archive.read(base + 'TestFollowedWorksheetSummary.tsv').decode('cp1251').splitlines(),
                              delimiter='\t')
        assert int(summary['fields']) == len(rows) and summary['confirmed'] == '0'
        assert summary['status'] == ('6' if label == 'Tail' else '11')
        assert isclose(float(summary['last']), rows[-1][1], rel_tol=1.e-12)
        assert isclose(float(summary['peak']), max(row[1] for row in rows), rel_tol=1.e-12)
        for i, (row, proof) in enumerate(zip(rows, replay[label], strict=True), 1):
            assert i == proof['index'] and proof['factor'] == row[1]
            assert 0. <= proof['ratio'] <= 1. and max(proof['material'].values()) <= 1.
            assert proof['ratio'] == max(proof['weak_ratio'], proof['force_ratio'])
        if span is not None:
            data = archive.read(base + 'TestRecordedWindowReserve.tsv').decode('ascii').splitlines()
            accepted = []
            for record in data:
                index, factor, width, solved, calls, found, forward = record.split('\t')
                index, calls, width = int(index), int(calls), float(width)
                assert len(prefix) <= index <= len(rows) and 0 <= calls <= 13 and width > 0.
                assert isclose(float(factor), rows[index-1][1], rel_tol=1.e-12)
                if solved == '1':
                    assert width * (1.-1.e-9) <= float(forward) <= span * width * (1.+1.e-9)
                    assert isclose(float(found), rows[index][1], rel_tol=1.e-12)
                    accepted.append(index)
            if label == 'Window':
                assert not accepted
            else:
                assert accepted and accepted[0] == len(prefix)

    assert branches['Stock'] == branches['Window'] and len(branches['Stock']) == 106
    wide_first = branches['Wide'][len(prefix)]
    assert wide_first[1] > branches['Stock'][len(prefix)][1]
    assert len(branches['Wide']) == 130 and isclose(branches['Wide'][-1][1], 3.51612224863626, rel_tol=1.e-12)
    assert len(branches['Tail']) == 138 and branches['Tail'][-1][:2] == (1., 0.)
    assert max(max(proof['material'].values()) for proof in replay['Tail'][len(prefix):]) < .27
    print('Продолжение от поля 97: широкое окно прошло плато, повтор от поля 130 дошёл до λ = 0.')


def verify_late_peak_certificate(archive, warm_archive, cold_archive):
    """Проверяет спад с учётом неопределённости равновесий на сохранённой траектории."""
    wide_payload = warm_archive.read('Wide/TestFollowedWorksheetBranch.bin')
    wide = read_states(wide_payload)
    certificate = 'Certificate/'
    passport = json.loads(archive.read(certificate + 'NativeRun.json'))
    assert passport['ReadOnly'] and passport['SourceSHA256'] == SOURCE_SHA
    assert passport['FollowRecordedWorksheet'] and passport['WorksheetPath']['Mask'] == 32
    assert passport['WorksheetPath']['DropPercent'] == 5.
    assert passport['ReplayInputSHA256'] == sha256(wide_payload).hexdigest().upper()
    assert archive.read(certificate + 'TestReplayInput.bin') == wide_payload
    assert archive.read(certificate + 'TestFollowedWorksheetBranch.bin') == wide_payload
    summary, = DictReader(archive.read(certificate + 'TestFollowedWorksheetSummary.tsv').decode('cp1251').splitlines(),
                          delimiter='\t')
    assert int(summary['fields']) == len(wide) and summary['confirmed'] == summary['by_drop'] == '1'
    drop = re.search(fr'После пика {NUMBER} достигнуто {NUMBER}\. '
                     fr'Неопределённости равновесий {NUMBER} и {NUMBER}', summary['certificate'])
    assert drop
    top, right, error_top, error_right = map(float, drop.groups())
    assert isclose(top, max(row[1] for row in wide), rel_tol=1.e-12)
    assert isclose(right, wide[-1][1], rel_tol=1.e-12)
    assert float(summary['verified_lambda']) == top and float(summary['peak_error']) == error_top
    assert 0. < error_top < top and 0. < error_right
    assert right + error_right <= .95 * (top - error_top)

    reference = read_states(cold_archive.read('Cold/TestAcceptedBranch.bin'))
    for label, earlier in (('ColdLate', False), ('ColdEarly', True)):
        cold = json.loads(archive.read(f'{label}/NativeRun.json'))
        assert cold['ReadOnly'] and cold['SourceSHA256'] == SOURCE_SHA
        assert cold['ColdWorksheetWindowReserve'] and cold.get('ColdWindowAtFirstRefusal', False) == earlier
        assert cold['ColdWorksheetReserveSpan'] == '2' and cold['SearchSeconds'] == 240
        assert cold['Strength'][51] == 'TimeOut'
        accepted = read_states(archive.read(f'{label}/TestAcceptedBranch.bin'))
        assert len(accepted) == 96 and accepted == reference[:len(accepted)]
        assert f'{label}/TestRecordedWindowReserve.tsv' not in archive.namelist()

    tangent = json.loads(archive.read('Independent/NativeWarmBranchDirectionalTangents.json'))
    sample, = [row for row in tangent if row['field'] == 95]
    assert isclose(sample['factor'], top, rel_tol=1.e-12)
    assert sample['outgoing_slope'] < 0. and sample['outgoing_nearby']['slope'] > 0.
    print(f'Поздняя вершина λ = {top:.6f}: спад проверен с опорами {top-error_top:.6f} и {right+error_right:.6f}.')

    extension = json.loads(archive.read('Independent/Anchor95Window.json'))
    assert extension['start_history'] == 95 and len(extension['accepted']) == 55
    higher = json.loads(archive.read('Higher/NativeRun.json'))
    extended_payload = archive.read('Higher/TestReplayInput.bin')
    extended = read_states(extended_payload)
    assert extended[:95] == reference[:95] and len(extended) == 150
    assert higher['ReadOnly'] and higher['SourceSHA256'] == SOURCE_SHA
    assert higher['ReplayInputSHA256'] == sha256(extended_payload).hexdigest().upper()
    native = DictReader(archive.read('Higher/TestRecordedWorksheetFields.tsv').decode('ascii').splitlines(),
                        delimiter='\t')
    for i, (row, field) in enumerate(zip(native, extended, strict=True), 1):
        assert int(row['index']) == i and isclose(float(row['factor']), field[1], rel_tol=1.e-12)
        assert 0. <= float(row['equilibrium']) <= 1. and 0. <= float(row['material']) <= 1.
        if i > 95:
            assert field[1] == extension['accepted'][i-96]['lam']
    assert top < extended[95][1] < extended[-1][1] == extension['maximum_admissible_lambda']
    print(f'VBA: воспроизведено 55 равновесий на ветви выше поздней вершины, до λ = {extended[-1][1]:.6f}.')


def verify_higher_branch(archive, certificate_archive, cold_archive):
    """Проверяет новое продолжение VBA и опору спада слева от плохо обусловленного максимума."""
    anchor = certificate_archive.read('Higher/TestReplayInput.bin')
    stock_payload = archive.read('Stock/TestFollowedWorksheetBranch.bin')
    replay = json.loads(archive.read('OpenSeesReplay.json'))
    branches = {}
    for label, seed, budget in (('Stock', anchor, 105.), ('Window', anchor, 105.),
                                ('Certificate', stock_payload, 90.), ('Tail', stock_payload, 80.)):
        passport = json.loads(archive.read(f'{label}/NativeRun.json'))
        assert passport['ReadOnly'] and passport['SourceSHA256'] == SOURCE_SHA
        assert passport['FollowRecordedWorksheet'] and passport['SearchSeconds'] == budget
        assert passport['FollowWorksheetWindowReserve'] == (label == 'Window')
        assert passport['WorksheetPath']['Mask'] == 32
        assert passport['WorksheetPath']['DropPercent'] == (5. if label == 'Certificate' else None)
        assert archive.read(f'{label}/TestReplayInput.bin') == seed
        assert passport['ReplayInputSHA256'] == sha256(seed).hexdigest().upper()
        prefix = read_states(seed)
        rows = read_states(archive.read(f'{label}/TestFollowedWorksheetBranch.bin'))
        assert rows[:len(prefix)] == prefix
        summary, = DictReader(archive.read(f'{label}/TestFollowedWorksheetSummary.tsv').decode('cp1251').splitlines(),
                              delimiter='\t')
        assert int(summary['fields']) == len(rows)
        assert isclose(float(summary['last']), rows[-1][1], rel_tol=1.e-12)
        assert isclose(float(summary['peak']), max(row[1] for row in rows), rel_tol=1.e-12)
        for i, (row, proof) in enumerate(zip(rows, replay[label], strict=True), 1):
            assert i == proof['index'] and proof['factor'] == row[1]
            assert 0. <= proof['ratio'] <= 1. and max(proof['material'].values()) < .3
            assert proof['ratio'] == max(proof['weak_ratio'], proof['force_ratio'])
        if label == 'Certificate':
            drop = re.search(fr'После пика {NUMBER} достигнуто {NUMBER}\. '
                             fr'Неопределённости равновесий {NUMBER} и {NUMBER}\. '
                             fr'Опорное равновесие (\d+), lambda {NUMBER}, неопределённость {NUMBER}',
                             summary['certificate'])
            assert drop and summary['confirmed'] == summary['by_drop'] == '1'
            top, right, peak_error, right_error, index, left, left_error = map(float, drop.groups())
            assert isclose(left, rows[int(index)-1][1], rel_tol=1.e-12)
            assert isclose(top, float(summary['verified_lambda']), rel_tol=1.e-12)
            assert isclose(right, rows[-1][1], rel_tol=1.e-12)
            assert 0. < .95 * (top - peak_error) < right + right_error <= .95 * (left - left_error)
        else:
            assert summary['confirmed'] == '0'
            assert summary['status'] == ('6' if label == 'Tail' else '11')
        branches[label] = rows

    assert branches['Certificate'] == branches['Stock'] and len(branches['Stock']) == 178
    assert len(branches['Window']) == 163 and max(row[1] for row in branches['Window']) == read_states(anchor)[-1][1]
    tail = branches['Tail'][len(branches['Stock'])-1:]
    assert len(tail) == 12 and tail[-1][:2] == (1., 0.)
    assert all(0. <= following[1] < current[1] for current, following in zip(tail, tail[1:]))
    tangent = json.loads(archive.read('Independent/OutgoingTangent.json'))
    assert tangent['start_history'] == 150 and tangent['tangent_recoveries'] > 0 and len(tangent['accepted']) == 157
    assert abs(tangent['maximum_admissible_lambda'] - top) / top < .0001
    assert max(step['use'] for step in tangent['accepted']) < .3
    for label in ('ExactControl', 'ResidualReserve', 'LongChord'):
        control = json.loads(archive.read(f'Independent/{label}.json'))
        assert control['start_history'] == 150 and not control['accepted']

    profile = json.loads(archive.read('ColdProfile/NativeRun.json'))
    assert profile['ReadOnly'] and profile['SourceSHA256'] == SOURCE_SHA and profile['Strength'][51] == 'TimeOut'
    recorded = read_states(archive.read('ColdProfile/TestAcceptedBranch.bin'))
    assert len(recorded) == 96 and recorded == read_states(cold_archive.read('Cold/TestAcceptedBranch.bin'))[:len(recorded)]
    samples = archive.read('ColdProfile/TestTangentReuse.tsv').decode('ascii').splitlines()
    field, reads, hits, extra, load, reactions, both, seconds, _ = map(float, samples[-1].split('\t'))
    assert (field, reads, hits, extra) == (96., 1158., 193., 3.) and load == reactions == both == 0.
    assert 0. < seconds < 1.
    print(f'Новая ветвь VBA до λ = {top:.6f}: спад подтверждён левой опорой {left-left_error:.6f}, '
          f'сжатие бетона осталось ниже 30 %.')


def main():
    with ZipFile(FIXTURES / 'CircleOpening20261219.zip') as source, ZipFile(ARCHIVE) as archive:
        reference = json.loads(source.read('AnnulusAll6Verified/full-63-1/InputToResults.json'))
        assert reference['geometryFixture'] == 'Annulus' and reference['actualForcePointCount'] == 100
        assert reference['offset'] == [15., -20.] and reference['hoopSpacing'] == 37.5
        assert reference['compressionLimit'] == .0035 and reference['steelLimits'] == [.025] * 4
        fast, peak, status, seconds, report = read_case(archive, reference, 'peak', 120)
        assert status == 'OK' and 'подтверждённый спадом lambda на 5%' in report
        drop = re.search(fr'После пика {NUMBER} достигнуто {NUMBER}\. '
                         fr'Неопределённости равновесий {NUMBER} и {NUMBER}', report)
        assert drop
        recorded_peak, right, left_radius, right_radius = map(float, drop.groups())
        assert isclose(recorded_peak, peak, rel_tol=1.e-12) and isclose(right, fast[-1][1], rel_tol=1.e-12)
        assert 0 < right + right_radius <= .95 * (peak - left_radius)

        full, full_peak, full_status, full_seconds, full_report = read_case(archive, reference, 'full', 240)
        assert full_status == 'TimeOut' and 'предел деформаций не достигнут' in full_report
        assert full[:len(fast)] == fast and len(full) > len(fast)
        assert isclose(peak, 121.897044842849, rel_tol=1.e-12)
        assert isclose(full_peak, 166.96841036354348, rel_tol=1.e-12)
        assert peak < .85 * full_peak and full[-1][1] == full_peak
        print(f'Кольцо λ*Qy. Быстрый: {status}, λ = {peak:.9f}, {len(fast)} полей, {seconds:.2f} с.')
        print(f'Полный: {full_status}, максимум λ = {full_peak:.9f}, {len(full)} полей, {full_seconds:.2f} с.')
        recorded = archive.read('full-32-1/TestAcceptedBranch.bin')
        verify_replay(recorded, full, reference)
        with ZipFile(SECANT_ARCHIVE) as secant, ZipFile(REPLAY_ARCHIVE) as replay:
            fields = replay.read('Forward/TestRecordedWorksheetFields.tsv')
            verify_phase_comparison(secant, recorded, fields, 'Comparison', 84, .000110732330352788)
            verify_phase_comparison(secant, recorded, fields, 'Comparison83', 83, .000110789104321943)
            verify_cold_secant(secant, recorded, full)
        with ZipFile(CUT_WIDTH_ARCHIVE) as cut_width:
            verify_cut_width(cut_width, recorded, full)
            with ZipFile(EARLY_SECANT_ARCHIVE) as early:
                verify_early_secant(early, cut_width.read('Cold/TestAcceptedBranch.bin'))
                early_record = early.read('Cold/TestAcceptedBranch.bin')
        with ZipFile(FEASIBILITY_ARCHIVE) as feasibility:
            reference = verify_feasibility(feasibility)
        with ZipFile(ENDPOINT_ARCHIVE) as endpoint:
            verify_endpoint(endpoint, reference)
        with ZipFile(TANGENT_ARCHIVE) as tangent:
            verify_tangent_continuation(tangent, reference)
        with ZipFile(RESERVE_ARCHIVE) as reserve, ZipFile(NATIVE_TANGENT_ARCHIVE) as native:
            verify_tangent_reserve(reserve, reference)
            verify_native_anchor_tangent(native, early_record, json.loads(reserve.read('LateTangent84.json')))
        with ZipFile(COLD_TANGENT_RESERVE_ARCHIVE) as cold_tangent:
            geometry_reference = json.loads(source.read('AnnulusAll6Verified/full-63-1/InputToResults.json'))
            verify_cold_tangent_reserve(cold_tangent, early_record, geometry_reference)
            with ZipFile(COLD_REBOUND_ARCHIVE) as rebound, ZipFile(COLD_LATE_MATERIAL_ARCHIVE) as late:
                verify_cold_rebound(rebound, cold_tangent.read('Cold/TestAcceptedBranch.bin'), geometry_reference)
                verify_late_material_order(late, rebound, geometry_reference)
                with ZipFile(PHASE_WINDOW_ARCHIVE) as window:
                    verify_phase_window(window, late)
                with ZipFile(NATIVE_WINDOW_SEED_ARCHIVE) as native_seed:
                    verify_native_window_seed(native_seed, late, rebound)
                with ZipFile(NATIVE_WARM_WINDOW_ARCHIVE) as warm_window:
                    verify_recorded_window(warm_window, late)
                    with ZipFile(COLD_WINDOW_CERTIFICATE_ARCHIVE) as certificate:
                        verify_late_peak_certificate(certificate, warm_window, late)
                        with ZipFile(HIGHER_BRANCH_ARCHIVE) as higher:
                            verify_higher_branch(higher, certificate, late)


if __name__ == '__main__':
    main()
