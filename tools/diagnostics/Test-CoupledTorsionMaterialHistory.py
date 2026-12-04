"""Контроль чистого кручения. Сверяет возвращённый момент и отдельно материал, завершивший ветвь."""
import argparse
import json
from pathlib import Path
from runpy import run_path
import struct

import numpy as np


HERE = Path(__file__).resolve().parent
REPLAY = run_path(str(HERE / 'Test-CoupledArchivedDirections.py'))


def verify(folder, case, operators, destination, inspect_endpoint=False):
    """Повторяет поле Excel с нулевой историей материалов на фактической квадратуре контрольного прямоугольника."""
    data = json.loads((folder / 'Results.json').read_bytes())
    source = folder / case
    inputs = (source / 'Input.bin').read_bytes()
    loads = np.array(struct.unpack_from('<6d', inputs))
    expected = 1.e7 if case == 'T_positive' else -1.e7
    if not np.array_equal(loads, [0., 0., 0., expected, 0., 0.]) or struct.unpack_from('<ii5d', inputs, 48) != (72, 10, 8., 37.5, 0., 0., 0.):
        raise ValueError('Ожидалось чистое центральное кручение на прямоугольнике с хомутом Ø8 через 37,5 мм.')
    if (source / 'Limits.bin').exists() or len(inputs) != 96:
        raise ValueError('Изменились ограничения материала или бюджет контрольного опыта.')
    owner = json.loads((source / 'Probe.txt.Ownership.json').read_bytes())
    if owner['SourceSHA256'].lower() != data['tested_sha256'] or not json.loads((source / 'Probe.txt.ProcessClosure.json').read_bytes())['Passed']:
        raise ValueError('Не подтверждены проверенная книга и закрытие её процесса Excel.')
    result = struct.unpack('<33d', (source / 'Result.bin').read_bytes())
    fields = REPLAY['TestReadMatrix'](source / 'History.bin', 60)
    trace = REPLAY['TestReadMatrix'](source / 'LoadTrace.bin', 2)
    if len(fields) != len(trace) or not np.all(trace[:, 0] == 1.) or not result[0]:
        raise ValueError('Нужна полная подтверждённая траектория чистого кручения.')
    area, length = result[6:8]
    header = [60, 184, 164, area, length, 0., 1.e-4, 1.e-3]
    if abs(area - 150000.) > 1.e-7 or length <= 0.:
        raise ValueError('Проверьте площадь контрольного прямоугольника и масштаб уравнений.')
    records, compression = REPLAY['TestNative'](destination, fields, trace, np.zeros(6), loads, header, None,
                                               operator_file=operators, force_points=100, boundary_points=64)
    peak = int(np.argmax(trace[:, 1]))
    returned = peak if result[2] else len(trace) - 1
    terminal = records[-1]
    if (result[1] != trace[returned, 1] or result[25] != trace[-1, 1] or result[23] != 2 or
            not .99 <= compression <= 1. or abs(compression - result[20]) > 1.e-8):
        raise ValueError('Пик и конечное сжатие не согласуются с полями и материальной историей.')
    if result[2] and not (0 < peak < len(trace)-1 and trace[peak-1, 1] < trace[peak, 1] > trace[peak+1, 1]):
        raise ValueError('Возвращённая внутренняя вершина требует двух равновесных плеч.')
    if not result[2]:
        if result[4] != 1. or result[3] != 2.:
            raise ValueError('В возвращённом результате отсутствует материальный критерий сжатия.')
        if peak != returned and not inspect_endpoint:
            raise ValueError('Возвращённая материальная точка ниже ранее выдержанной нагрузки. Для измерения расхождения используйте --inspect-endpoint.')
    for row in records:
        if max(row['errors_MPa']) > row['bound_MPa'] or max(row['bar_use'], row['hoop_use']) > 1.:
            raise ValueError('На принятой истории нарушено равновесие или предел стали.')
    verified = records[returned]
    scales = np.array([area, area * length, area * length, area * length, area, area])
    if (np.max(abs((np.array(verified['computed_resultants']) - result[14:20]) / scales)) > verified['bound_MPa'] or
            not np.allclose(loads * result[1], result[26:32], rtol=1.e-12, atol=1.e-10)):
        raise ValueError('Выведенные усилия расходятся с проверенным состоянием или выбранным путём.')
    return dict(case=case, book=data['tested_sha256'], states=len(fields), returned_state=returned+1,
                returned_kNm=result[1]*expected/1.e6, terminal_kNm=result[25]*expected/1.e6,
                internal_peak=bool(result[2]), highest_accepted_kNm=trace[peak, 1]*expected/1.e6, highest_state=peak+1,
                returned_is_highest=bool(peak == returned), concrete_use=compression, steel_use=terminal['bar_use'],
                hoop_use=terminal['hoop_use'], max_equilibrium_ratio=max(max(r['errors_MPa'])/r['bound_MPa'] for r in records))


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--run', type=Path, required=True, help='Каталог с Results.json и полями проверяемого случая.')
    parser.add_argument('--case', choices=['T_positive','T_negative'], required=True)
    parser.add_argument('--operators', required=True, type=Path, help='Фактические операторы этой геометрии, материалов арматуры и квадратуры.')
    parser.add_argument('--out', required=True, type=Path)
    parser.add_argument('--inspect-endpoint', action='store_true', help='Измерить превышение прежней равновесной точки над возвращённой материальной точкой. Обе нагрузки сохраняются в отчёте.')
    args = parser.parse_args()
    args.out.mkdir(parents=True, exist_ok=False)
    proof = verify(args.run, args.case, args.operators, args.out, args.inspect_endpoint)
    report = json.dumps(proof, indent=2, allow_nan=False)
    (args.out / 'Proof.json').write_text(report + '\n', encoding='utf-8')
    print(report)
