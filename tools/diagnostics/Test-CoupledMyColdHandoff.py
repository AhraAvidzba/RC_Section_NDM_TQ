"""ДЛЯ ТЕСТОВ. Смешанный My от нулевой нагрузки в Excel с независимым продолжением принятой истории."""
import argparse
import json
import os
from pathlib import Path
from runpy import run_path
import subprocess
import sys
from time import monotonic


TOOLS = Path(__file__).resolve().parent
EXCEL = run_path(str(TOOLS/'Run-CoupledCapacityRegression.py'))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--workbook', required=True, type=Path)
    parser.add_argument('--out', required=True, type=Path)
    parser.add_argument('--lambda-percent', default=3., type=float)
    args = parser.parse_args()
    if not 0. < args.lambda_percent < 100.:
        parser.error('Относительный допуск нагрузки должен лежать между 0 и 100%.')
    work = args.out.resolve()
    source = args.workbook.resolve(strict=True)
    work.mkdir(parents=True, exist_ok=False)
    book = EXCEL['prepare'](work, source)
    catalog = json.loads(EXCEL['CATALOG'].read_bytes())
    case = dict(catalog['cases']['PathMy'], lambda_percent=args.lambda_percent)
    start = monotonic()
    record = EXCEL['run_case'](work, book, 'Cold', case, catalog['relative_capacity_tolerance'])
    result = dict(source_sha256=EXCEL['digest'](source), compiled_sha256=EXCEL['digest'](book),
                  case=case, excel=record, continuation_checked=False)
    report = work/'Comparison.json'

    def save():
        report.write_text(json.dumps(result, ensure_ascii=False, indent=2, allow_nan=False), encoding='utf-8')

    save()
    if record['has_ultimate']:
        return int(bool(record['failures']))
    if record['status'] != 'NumFail' or not record['terminal_equilibrium_recorded']:
        raise RuntimeError('Для исследовательского продолжения нужна завершённая история равновесий Excel.')
    time_left = 240. - (monotonic()-start)
    if time_left <= 0.:
        raise TimeoutError('На исследовательское продолжение не осталось времени.')
    # Два возможных размера определяются действующим пределом и 1%-ной локализацией деформации.
    initial = .25 * .01 * case['limits'][2]
    script = TOOLS/'Test-CoupledMyMinimaxCompression.py'
    cmd = [sys.executable, '-B', str(script), '--reference', str(work)]
    env = dict(os.environ, OPENBLAS_NUM_THREADS='1', OMP_NUM_THREADS='1')
    subprocess.run([*cmd, '--out', str(work/'Continuation'), '--prefix-mode', 'cold', '--step', str(initial),
                    '--max-step', str(8.*initial), '--seconds', str(time_left), '--try-larger-start',
                    '--lambda-percent', str(args.lambda_percent)], check=True, env=env, timeout=time_left)
    result['seconds_to_solution'] = monotonic()-start
    subprocess.run([*cmd, '--out', str(work/'Audit'), '--audit', str(work/'Continuation')], check=True, env=env)
    audit = json.loads((work/'Audit/Audit.json').read_bytes())
    previous_max = audit['peak_lambda']
    estimate = audit['terminal_sensitivity']['combined_lambda_estimate']
    checked = (audit['extension'] > 0 and .99 <= audit['terminal_compression'] <= 1.
               and audit['terminal_sensitivity']['local_accuracy_passed']
               and audit['terminal_lambda'] + estimate >= previous_max)
    result.update(continuation_checked=checked, research_peak_lambda=previous_max,
                  research_peak_My_kNm=previous_max*case['loads'][2]/1.e6, audit=audit)
    save()
    print(record['status'], result['research_peak_My_kNm'], result['seconds_to_solution'], checked, flush=True)
    return int(not checked)


if __name__ == '__main__':
    raise SystemExit(main())
