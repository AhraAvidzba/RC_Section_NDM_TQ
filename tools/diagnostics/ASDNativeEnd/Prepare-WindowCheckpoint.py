"""ДЛЯ ТЕСТОВ. Готовит принятую историю и последнее состояние оконного регулятора."""

import argparse
import csv
import hashlib
import json
import math
from io import StringIO
from pathlib import Path
from struct import pack, unpack_from
from tempfile import mkdtemp
from zipfile import ZipFile


CAMPAIGN = 'Hollow34StepEconomy20261219/FrozenFirst'
ARCHIVE = Path('tests/fixtures/CoupledStandardRecentWidthRegression20261220.zip')


def prepare_checkpoint(archive_path, run, field_count=None):
    """Читает проверяемую историю VBA и восстанавливает параметры после её последней записи."""
    root = f'{CAMPAIGN}/{run}'
    case = f'{root}/Cases/full-34-1'
    with ZipFile(archive_path) as archive:
        digests = json.loads(archive.read('SHA256.json'))

        def read(name):
            data = archive.read(name)
            if hashlib.sha256(data).hexdigest() != digests[name]:
                raise ValueError(f'Некорректная контрольная сумма {name}')
            return data

        meta = json.loads(read(f'{case}/NativeRun.json'))
        if not ((meta['CoreWindowContinuation'] or meta.get('ColdYieldEntrance')) and meta['TraceWindowTrials']):
            raise ValueError('Нужна запись штатных оконных проб.')
        history = read(f'{case}/TestAcceptedBranch.bin')
        phases = list(csv.reader(StringIO(read(f'{case}/TestWindowPhase.csv').decode())))
        trials = list(csv.reader(StringIO(read(f'{case}/TestNativeWindowTrials.csv').decode())))
        count, degrees = unpack_from('<2i', history)
        first = int(phases[0][0])
        if meta.get('ResumeAcceptedWindow'):
            resume = read(f'{root}/docs/regression/CondensedPrefix.bin')
            supplied = read(f'{root}/docs/regression/WindowCheckpoint.bin')
            prior_count, prior_degrees = unpack_from('<2i', resume)
            first, earlier = unpack_from('<2i', supplied)
            if prior_degrees != degrees or first + earlier != prior_count or int(phases[0][0]) != prior_count:
                raise ValueError('Начало записанных проб не совпало с восстановленным окном.')
            if resume[8:] != history[8:len(resume)]:
                raise ValueError('Принятые поля изменились после восстановления.')
    if len(history) != 8 + count * (degrees + 2) * 8 or count <= first:
        raise ValueError('Размер принятой истории некорректен.')
    if field_count is not None:
        # Восстановление обрывается на принятом оконном поле, включая его запись о поправке.
        if not first < field_count <= count or (meta.get('ResumeAcceptedWindow') and field_count <= prior_count):
            raise ValueError('Контрольное поле лежит вне нового участка оконной истории.')
        count = field_count
        history = pack('<2i', count, degrees) + history[8:8 + count * (degrees + 2) * 8]
        phases = [row for row in phases if int(row[0]) < count]
    if [int(row[0]) for row in phases] != list(range(count - len(phases), count)):
        raise ValueError('Последнее равновесие должно завершать непрерывную последовательность оконных шагов.')
    final = [float(value) for value in phases[-1]]
    accepted, = ([float(value) for value in row] for row in trials
                 if int(row[0]) == count - 1 and int(row[8]) == 1)
    if final[1] != accepted[3] or final[5] != accepted[9]:
        raise ValueError('Принятая фаза не совпала с журналом проб.')
    ordinary = int(final[1] == 1.)
    turned = int(final[12] == 0. and final[9] < math.sqrt(.5) * final[8])
    direction = max(int(final[12]), turned)
    width = 1.3 * (final[4] if ordinary else final[9])
    calls = int(accepted[6]) if not ordinary else 0
    norm = accepted[7] if not ordinary else -1.
    checkpoint = pack('<2id3idi', first, count - first, width, direction, turned, calls, norm, ordinary)
    return history, checkpoint


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('run', help='Имя прогона в точном архиве.')
    parser.add_argument('--archive', type=Path, default=ARCHIVE)
    parser.add_argument('--output', type=Path)
    parser.add_argument('--field-count', type=int, help='Число полей до выбранного принятого оконного шага.')
    args = parser.parse_args()
    history, checkpoint = prepare_checkpoint(args.archive, args.run, args.field_count)
    if args.output is None:
        count, _ = unpack_from('<2i', history)
        output = Path(mkdtemp(prefix=f'RC_ASD_Phase{count}_'))
    else:
        output = args.output
        output.mkdir()
    (output / 'CondensedPrefix.bin').write_bytes(history)
    (output / 'WindowCheckpoint.bin').write_bytes(checkpoint)
    print(output.resolve())


if __name__ == '__main__':
    main()
