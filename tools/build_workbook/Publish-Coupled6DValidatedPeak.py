"""Переносит проверенные исходники, данные сборки, книгу и её нативный дамп в рабочую ветку."""

import argparse
import hashlib
import json
import os
from pathlib import Path
import subprocess
import tempfile


ROOT = Path(__file__).resolve().parents[2]
LAB = Path('D:/CodexScratch/RC_Section_NDM_TQ/Gate1947ASDPublicIntegration_20261201')
REVIEWED = LAB.with_name('Rev1947ASDPublicComments_20261201')
REPORT = ROOT / 'docs/reports/Coupled6DPublicComments_2026-12-01.json'
BACKUP = LAB / 'WorkspaceBeforePublication'
RECEIPT = ROOT / 'docs/reports/Coupled6DWorkingWorkbook_2026-12-01.json'
BOOK = 'workbook/output/RC_Section_NDM.xlsm'
DUMP = 'workbook/output/VBA_All_Code.txt'
BUILD = {'tools/build_workbook/SettingsCatalog.ps1', 'tools/build_workbook/WorkbookLayout.json'}


def sha(path):
    """Возвращает точный отпечаток файла, различая отсутствие и нулевую длину."""
    return hashlib.sha256(path.read_bytes()).hexdigest().upper() if path.exists() else None


def atomic_write(path, data, *, require_new=False):
    """Помещает данные на тот же том и устанавливает файл единым переименованием Windows."""
    path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(dir=path.parent, prefix='.ndm-publish-', delete=False) as out:
        temporary = Path(out.name)
        try:
            out.write(data)
            out.flush()
            os.fsync(out.fileno())
        except BaseException:
            out.close()
            temporary.unlink(missing_ok=True)
            raise
    try:
        if require_new:
            temporary.rename(path)
        else:
            temporary.replace(path)
    finally:
        temporary.unlink(missing_ok=True)


def publish(apply, report):
    """Сверяет весь пакет и резервные копии до первого изменения рабочего файла."""
    report = report.resolve(strict=True)
    proof = json.loads(report.read_bytes())
    manifest = proof['transfer_manifest']
    branch = subprocess.check_output(['git', 'branch', '--show-current'], cwd=ROOT, text=True).strip()
    if branch != 'codex/coupled-6d' or os.name != 'nt':
        raise RuntimeError('Публикация рассчитана на рабочую ветку codex/coupled-6d в Windows.')
    allowed = {Path(p).as_posix() for p in proof['destinations'].values()} | BUILD | {BOOK, DUMP}
    if set(manifest) != allowed or any(not v.startswith('src/') for v in allowed - BUILD - {BOOK, DUMP}):
        raise ValueError('Карта переноса расходится с перечнем исходных компонентов.')
    if not (proof['all_273_saved_component_sources_equal'] and proof['existing_cells_and_formulas_equal']
            and proof['existing_validations_equal'] and proof['data_schema']['layout_matches']
            and proof['dump_identical_to_all_273_saved_component_sources']):
        raise ValueError('Книга и исходники ожидают сверки.')
    if not (proof['ordinary_run']['summary_and_forces_equal_1946'] and proof['ordinary_run']['read_only_reopen']
            and proof['ordinary_run']['rows'] == 208 and proof['ordinary_run']['closed']['Absent']):
        raise ValueError('Не подтверждены расчёт штатной кнопкой и чтение сохранённого результата.')
    if proof['saved_workbook_sha'] != manifest[BOOK]['staged_sha'] or proof['dump_sha'] != manifest[DUMP]['staged_sha']:
        raise ValueError('Книга и её фактический дамп расходятся с проверенным комплектом.')
    if (ROOT / BOOK).with_name('~$RC_Section_NDM.xlsm').exists():
        raise RuntimeError('Рабочая книга открыта для редактирования.')
    for key, entry in manifest.items():
        if Path(key).is_absolute() or '..' in Path(key).parts:
            raise ValueError(f'Некорректный конечный путь: {key}')
        src = Path(entry['source']).resolve(strict=True)
        if not any(src.is_relative_to(allowed_root.resolve()) for allowed_root in (LAB, REVIEWED)) or sha(src) != entry['staged_sha']:
            raise ValueError(f'Изменился подготовленный файл: {key}')
        dest, backup = ROOT / key, BACKUP / key
        old, new = entry['original_sha'], entry['staged_sha']
        if sha(dest) not in (old, new) or (sha(dest) == new and new != old and old is not None and sha(backup) != old):
            raise RuntimeError(f'Рабочий файл изменился после подготовки: {key}')
        if apply and old is not None:
            if not backup.exists():
                atomic_write(backup, dest.read_bytes(), require_new=True)
            if sha(backup) != old:
                raise RuntimeError(f'Не совпадает исходная резервная копия: {key}')
    if not apply:
        print(f'Проверена карта из {len(manifest)} файлов.')
        return

    # При возобновлении уже установленные и сверенные файлы оставляем на месте.
    # Книгу переносим последней, после исходников, каталога и соответствующего дампа.
    changed = []
    try:
        for key in sorted(manifest, key=lambda k: (k == BOOK, k)):
            entry = manifest[key]
            dest, old, new = ROOT / key, entry['original_sha'], entry['staged_sha']
            current = sha(dest)
            if current == new:
                continue
            if current != old:
                raise RuntimeError(f'Во время публикации изменился файл: {key}')
            atomic_write(dest, Path(entry['source']).read_bytes(), require_new=old is None)
            changed.append(key)
            if sha(dest) != new:
                raise IOError(f'Контроль записи не пройден: {key}')
        receipt = dict(branch=branch, working_files={k:sha(ROOT / k) for k in sorted(manifest)},
                       original_workbook_SHA256=manifest[BOOK]['original_sha'],
                       workbook_SHA256=sha(ROOT / BOOK), dump_SHA256=sha(ROOT / DUMP),
                       source_verification=report.relative_to(ROOT).as_posix(), original_files=str(BACKUP),
                       full_product_acceptance=False)
        if any(receipt['working_files'][k] != v['staged_sha'] for k, v in manifest.items()):
            raise RuntimeError('Один из конечных файлов не прошёл независимое чтение.')
        atomic_write(RECEIPT, (json.dumps(receipt, ensure_ascii=False, indent=2)+'\n').encode('utf-8'))
    except BaseException:
        for key in reversed(changed):
            dest, entry = ROOT / key, manifest[key]
            if sha(dest) != entry['staged_sha']:
                raise RuntimeError(f'Появилось внешнее изменение, исходник сохранён в {BACKUP / key}.')
            if entry['original_sha'] is None:
                dest.unlink()
            else:
                atomic_write(dest, (BACKUP / key).read_bytes())
        raise
    print(f'Проверено {len(manifest)} файлов, установлено {len(changed)}. SHA-256 книги {receipt["workbook_SHA256"]}.')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--apply', action='store_true')
    parser.add_argument('--report', type=Path, default=REPORT)
    args = parser.parse_args()
    publish(args.apply, args.report)
