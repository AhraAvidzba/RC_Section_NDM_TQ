"""ДЛЯ ТЕСТОВ. Сравнивает равновесия и фазовые поправки после общего префикса ASD."""

import argparse
import json
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

import numpy as np
from scipy.optimize import least_squares, linprog


TOOLS = Path(__file__).parent
PROBES = run_path(str(TOOLS / 'Test-CoupledASDCircleDipSubsteps.py'))
PHASE, GUIDE, NATIVE, CASE = (PROBES[key] for key in ('PHASE', 'GUIDE', 'NATIVE', 'CASE'))
CURRENT = Path('tests/fixtures/CoupledStandardColdMaterialAdvance20261219.zip')
EARLIER = Path('tests/fixtures/CoupledStandardCircle49PeakOriginal_20261218.zip')
EVIDENCE = Path('tests/fixtures/CoupledStandardCircleBranchJunction20261219.zip')
LABEL = 'Circle49ColdWideAdvance20261219'
SHARED = 41
REPLAY_RESIDUAL = .01


def metrics(engine, model, coordinates):
    """Восстанавливает измерения шага в тензорной метрике от принятой истории."""
    row = engine['A']['inspect'](model, coordinates)
    error, floor = PROBES['estimate'](model, coordinates)
    row.update(uncertainty=error, floor=floor,
               phase=float(model.b.axis @ coordinates[:model.n]), preceding=float(model.b.last_length))
    return row


def recorded(engine, case, reference, states, indices):
    """Сверяет первые несовпавшие равновесия с полной принятой историей каждой ветви."""
    result = []
    for index in indices:
        _, *inputs = engine['A']['PAIR']['load_states'](case, reference, index - 1)
        model = engine['T']['model'](inputs)
        state = states[index - 1]
        row = metrics(engine, model, model.coordinates(state[2:], state[1]))
        assert max(*row['equilibrium'].values(), row['concrete'], row['longitudinal'], row['hoop']) <= 1.
        row['index'] = index
        result.append(row)
    return result


def common_phase(engine, inputs, earlier, current):
    """Проверяет равновесия при одинаковой истории и назначенном фазовом продвижении."""
    model = engine['T']['model'](inputs)
    base, secant, basis = PHASE['phase_coordinates'](model, inputs[-1])
    branches = [model.coordinates(state[2:], state[1]) for state in (earlier, current)]
    sizes = [float(model.b.axis @ (point - base)[:model.n]) for point in branches]
    assert 0. < sizes[0] < sizes[1]
    widths = [.5 * sizes[0], sizes[0], np.sqrt(sizes[0] * sizes[1]), sizes[1]]
    rows = []
    for width in widths:
        forecast = base + width * secant
        starts = [('секущая', PHASE['projected_seed'](model, forecast, basis, width))]
        for label, point, size in zip(('прежнее поле', 'нынешнее поле'), branches, sizes):
            chord = base + (width / size) * (point - base)
            starts.append((label, np.linalg.lstsq(basis, chord - forecast, rcond=None)[0]))
        for label, start in starts:
            row, field = PHASE['correct'](model, engine['A'], forecast, basis, width, start, 48)
            row.update(metrics(engine, model, field), seed=label, width=float(width))
            assert abs(row['phase'] - float(model.b.axis @ base[:model.n]) - width) < 1.e-10
            rows.append(row)
    return rows


def refine_common_phase(engine, inputs, probes):
    """Проверяет различия полей при стократном уточнении допуска силовой невязки."""
    model = engine['T']['model'](inputs)
    base, _, basis = PHASE['phase_coordinates'](model, inputs[-1])
    result = []
    for seed in probes:
        if not seed['accepted']:
            continue
        initial = model.coordinates(seed['field'], seed['factor'])

        def residual(delta):
            return model.evaluate(initial + basis @ delta)[4]

        def jacobian(delta):
            return model.mechanical_jacobian(initial + basis @ delta) @ basis

        def stop(intermediate_result):
            point = initial + basis @ intermediate_result.x
            probe = engine['A']['inspect'](model, point)
            if max(probe['equilibrium'].values()) <= REPLAY_RESIDUAL:
                raise StopIteration()

        solved = least_squares(residual, np.zeros(basis.shape[1]), jac=jacobian, method='trf',
                               x_scale='jac', max_nfev=100, callback=stop)
        point = initial + basis @ solved.x
        row = metrics(engine, model, point)
        assert abs(row['phase'] - float(model.b.axis @ base[:model.n]) - seed['width']) < 1.e-10
        use = max(row['concrete'], row['longitudinal'], row['hoop'])
        distance = float(np.linalg.norm((point - initial)[:model.n]))
        accepted = (max(row['equilibrium'].values()) <= REPLAY_RESIDUAL and use <= 1.
                    and row['length'] <= 2. * seed['width'] and row['cosine'] >= .5 and row['factor'] > 0.)
        row.update(seed=seed['seed'], width=seed['width'], distance=distance,
                   accepted=accepted, evaluations=solved.nfev)
        result.append(row)
    return result


def separate_equations(engine, inputs, refined):
    """Разделяет локальную несовместимость силовых строк и сложность поправки поля."""
    model = engine['T']['model'](inputs)
    _, _, basis = PHASE['phase_coordinates'](model, inputs[-1])
    weak = model.s.physical
    result = []
    for seed in refined[-3:]:
        initial = model.coordinates(seed['field'], seed['factor'])
        r = model.evaluate(initial)[4]
        matrix = model.mechanical_jacobian(initial) @ basis
        cap = engine['A']['OPS']['tolerance'](model.evaluate(initial)[2], model.s) / model.b.tol
        u, s, vt = np.linalg.svd(matrix, full_matrices=False)
        rank = int(np.count_nonzero(s > s[0] * np.finfo(float).eps * max(matrix.shape)))
        projection = r - u[:, :rank] @ (u[:, :rank].T @ r)
        linear_step = -basis @ (vt[:rank].T @ ((u[:, :rank].T @ r) / s[:rank]))
        linear_length = float(np.linalg.norm(linear_step[:model.n]) / seed['width'])

        def residual(delta):
            return model.evaluate(initial + basis @ delta)[4][:weak]

        def jacobian(delta):
            return model.mechanical_jacobian(initial + basis @ delta)[:weak] @ basis

        solved = least_squares(residual, np.zeros(basis.shape[1]), jac=jacobian, method='trf',
                               x_scale='jac', max_nfev=100)
        state = initial + basis @ solved.x
        row = metrics(engine, model, state)
        assert abs(row['phase'] - seed['phase']) < 1.e-10
        row.update(seed=seed['seed'], width=seed['width'], evaluations=solved.nfev, rank=rank,
                   remaining_l2=float(np.linalg.norm(projection) / cap),
                   lower_linf=float(np.linalg.norm(projection) / (np.sqrt(len(r)) * cap)),
                   linear_length=linear_length, singular_ratio=float(s[rank - 1] / s[0]),
                   initial_equilibrium=seed['equilibrium'])
        result.append(row)
    return result


def minimax_replay(engine, inputs, refined):
    """Проверяет локальную поправку, ориентированную на наибольшую невязку всех уравнений."""
    model = engine['T']['model'](inputs)
    _, _, basis = PHASE['phase_coordinates'](model, inputs[-1])
    columns = basis.shape[1]
    result = []
    for seed in refined[-3:]:
        initial = model.coordinates(seed['field'], seed['factor'])
        best = initial.copy()
        error = max(seed['equilibrium'].values())
        radius = .05 * seed['width']
        accepted = 0
        for _ in range(12):
            state = model.evaluate(best)
            cap = engine['A']['OPS']['tolerance'](state[2], model.s) / model.b.tol
            r = state[4] / cap
            matrix = (model.mechanical_jacobian(best) @ basis) / cap
            field_rows = basis[:model.n]
            limits = np.full(2 * model.n, radius / np.sqrt(model.n))
            linear = linprog(np.r_[np.zeros(columns), 1.],
                             A_ub=np.vstack((np.c_[matrix, -np.ones(len(r))],
                                            np.c_[-matrix, -np.ones(len(r))],
                                            np.c_[field_rows, np.zeros(model.n)],
                                            np.c_[-field_rows, np.zeros(model.n)])),
                             b_ub=np.r_[-r, r, limits], bounds=[(None, None)] * columns + [(0., None)],
                             method='highs-ds')
            if not linear.success:
                break
            direction = basis @ linear.x[:columns]
            for part in (1., .5, .25, .125):
                trial = best + part * direction
                row = engine['A']['inspect'](model, trial)
                use = max(row['concrete'], row['longitudinal'], row['hoop'])
                value = max(row['equilibrium'].values())
                if (value < error and use <= 1. and row['length'] <= 2. * seed['width']
                        and row['cosine'] >= .5 and row['factor'] > 0.):
                    best, error = trial, value
                    accepted += 1
                    break
            else:
                radius *= .5
        row = dict(metrics(engine, model, best), seed=seed['seed'], width=seed['width'], improvements=accepted,
                   initial_error=max(seed['equilibrium'].values()))
        assert abs(float(model.b.axis @ best[:model.n]) - seed['phase']) < 1.e-10
        result.append(row)
    return result


def small_steps(engine, inputs, initial_width, count=8):
    """Продолжает общую историю короткими шагами с новым откликом материала на каждом поле."""
    rows = []
    width = initial_width
    for _ in range(count):
        model = engine['T']['model'](inputs)
        base, secant, basis = PHASE['phase_coordinates'](model, inputs[-1])
        row, state = PHASE['advance_phase'](model, engine['A'], base, secant, basis, width)
        if row is None:
            break
        row.update(metrics(engine, model, state), index=len(inputs[-1]) + 1)
        width = min(1., (row['phase'] - float(model.b.axis @ base[:model.n])) / row['length'])
        rows.append(row)
        inputs = engine['A']['commit'](inputs, row)
    return rows


def verify_metrics(saved, result):
    keys = ('factor', 'concrete', 'longitudinal', 'hoop', 'length', 'phase', 'cosine')
    np.testing.assert_allclose([saved[key] for key in keys], [result[key] for key in keys], rtol=2.e-8, atol=1.e-9)
    np.testing.assert_allclose([saved['equilibrium'][key] for key in ('weak', 'force')],
                               [result['equilibrium'][key] for key in ('weak', 'force')], rtol=2.e-7, atol=1.e-8)


def verify_saved(root, engine, earlier, current, reference, old_fields, new_fields):
    """Повторяет сохранённые силовые невязки на той же предыстории через OpenSeesPy."""
    NATIVE['load_runs'](root, EVIDENCE)
    data = GUIDE['read'](root / 'BranchJunction.json')
    assert data['prefix'] == SHARED
    for label, case, states in (('earlier', earlier, old_fields), ('current', current, new_fields)):
        measured = recorded(engine, case, reference, states, range(SHARED + 1, SHARED + 5))
        for saved, result in zip(data[label], measured, strict=True):
            verify_metrics(saved, result)
    _, *inputs = engine['A']['PAIR']['load_states'](current, reference, SHARED)
    model = engine['T']['model'](inputs)
    base, _, _ = PHASE['phase_coordinates'](model, inputs[-1])
    for label in ('common', 'refined', 'weak_only', 'minimax'):
        for row in data[label]:
            actual = metrics(engine, model, model.coordinates(row['field'], row['factor']))
            verify_metrics(row, actual)
            assert abs(actual['phase'] - float(model.b.axis @ base[:model.n]) - row['width']) < 1.e-10
    for row in data['short']:
        model = engine['T']['model'](inputs)
        actual = metrics(engine, model, model.coordinates(row['field'], row['factor']))
        verify_metrics(row, actual)
        assert row['accepted'] and max(actual['equilibrium'].values()) <= 1.
        inputs = engine['A']['commit'](inputs, row)
    assert data['earlier'][1]['cosine'] < .05 < .5 < data['current'][1]['cosine']
    assert not any(row['accepted'] for row in data['refined'])
    print('Проверены сохранённые поля, фаза и силовые невязки двух ветвей.')


def main(output=None, source=None):
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = GUIDE['SENS']['load'](root)
        NATIVE['load_runs'](root, CURRENT)
        current = root / LABEL / CASE
        earlier = root / 'Earlier'
        earlier.mkdir()
        with ZipFile(EARLIER) as archive:
            for name in ('InputToResults.json', 'GeometryReadback.json', 'TestAcceptedBranch.bin'):
                (earlier / name).write_bytes(archive.read(name))
        reference = root / 'Singles/Circle/full/Tplus'
        load = GUIDE['SENS']['DATA']['ORDER']['fields']
        old_fields, new_fields = load(earlier), load(current)
        np.testing.assert_array_equal(old_fields[:SHARED], new_fields[:SHARED])
        assert old_fields[SHARED, 1] != new_fields[SHARED, 1]
        if output is None:
            verify_saved(root, engine, earlier, current, reference, old_fields, new_fields)
            return
        if source is not None:
            data = GUIDE['read'](source)
            assert data['prefix'] == SHARED
            _, *inputs = engine['A']['PAIR']['load_states'](current, reference, SHARED)
            data['weak_only'] = separate_equations(engine, inputs, data['refined'])
            data['minimax'] = minimax_replay(engine, inputs, data['refined'])
            for row in data['weak_only']:
                print(f'{row["seed"]}: нижняя оценка {row["lower_linf"]:.6f}, '
                      f'длина линейной поправки в долях фазы {row["linear_length"]:.2f}, '
                      f'невязки после поправки только слабых уравнений {row["equilibrium"]}', flush=True)
            for row in data['minimax']:
                print(f'{row["seed"]}: максимальная невязка {row["initial_error"]:.5f} → '
                      f'{max(row["equilibrium"].values()):.5f}, принятых поправок {row["improvements"]}', flush=True)
            write(output, data)
            return
        old = recorded(engine, earlier, reference, old_fields, range(SHARED + 1, SHARED + 5))
        new = recorded(engine, current, reference, new_fields, range(SHARED + 1, SHARED + 5))
        _, *inputs = engine['A']['PAIR']['load_states'](current, reference, SHARED)
        probes = common_phase(engine, inputs, old_fields[SHARED], new_fields[SHARED])
        refined = refine_common_phase(engine, inputs, probes)
        path = small_steps(engine, inputs, probes[0]['width'])
        for label, rows in (('Прежняя ветвь', old), ('Нынешняя ветвь', new),
                            ('Общие плоскости', probes), ('Уточнённые общие плоскости', refined),
                            ('Последовательные малые шаги', path)):
            print(label)
            for row in rows:
                print(f'  {row.get("index", row.get("seed"))}: λ={row["factor"]:.6f}, '
                      f'длина={row["length"]:.4f}, cos={row["cosine"]:.4f}, '
                      f'бетон={row["concrete"]:.5f}, равновесие={max(row["equilibrium"].values()):.5f}, '
                      f'принято={row.get("accepted", True)}')
        write(output, dict(prefix=SHARED, earlier=old, current=new, common=probes, refined=refined, short=path))


def write(output, data):
    with output.open('x', encoding='utf-8') as stream:
        json.dump(data, stream, ensure_ascii=False, indent=2, allow_nan=False)
        stream.write('\n')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--out', type=Path, help='Новый JSON журнала проб. Без пути повторно проверяется архив.')
    parser.add_argument('--source', type=Path, help='Добавить проверку слабых уравнений к готовому журналу.')
    args = parser.parse_args()
    if args.source is not None and args.out is None:
        parser.error('Для дополнительной проверки укажите --out.')
    main(args.out, args.source)
