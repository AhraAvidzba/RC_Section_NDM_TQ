"""ДЛЯ ТЕСТОВ. Сравнение Config на одном и том же скомпилированном экземпляре VBA в отдельных книгах."""

import argparse
from hashlib import sha256
import json
from pathlib import Path
from runpy import run_path
from shutil import copyfile
from tempfile import TemporaryDirectory


HERE = Path(__file__).resolve().parent
MATRIX_FILE = HERE.parent / 'Run-CoupledWorksheetForcePointMatrix.py'
MATRIX = run_path(str(MATRIX_FILE))
KEY = 'Capacity.CoupledRelativeTolerancePercent'


def driver(percent):
    """Сохраняет обычный сценарий с двумя дополнениями для записи и обратного чтения процента."""
    source = MATRIX['DRIVER'].read_text(encoding='utf-8-sig')
    start = " $config.Range($addresses['Capacity.ToleranceLambda']).Value2=0.1"
    end = " $proof['planarCompressionLimit']=$savedConfig.Range('I148').Value2"
    assert source.count(start) == source.count(end) == 1
    source = source.replace(start, f"{start}\n $config.Range($addresses['{KEY}']).Value2=[double]{percent}")
    return source.replace(end, end + f"""
 $proof['capacityPercent']=$savedConfig.Range($savedAddresses['{KEY}']).Value2
 if ($proof.capacityPercent -ne {percent}) {{throw 'При открытии изменился допуск нагрузки.'}}""")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('folder', type=Path, help='Корневая папка ранее проверенной холодной сборки')
    parser.add_argument('percent', type=int, choices=(2, 3, 5))
    args = parser.parse_args()
    base = args.folder.resolve(strict=True)
    source = base / 'docs/regression/Test.xlsm'
    build = json.loads((source.parent / 'CodeUpdate.json').read_bytes().decode('utf-8-sig'))
    assert build['Compiled'] and not build['ProductionChanged'] and not (source.parent/'Prefix.bin').exists()
    assert sha256(source.read_bytes()).hexdigest() == build['WorkbookSHA256'].lower()
    out = base / f'Tolerance{args.percent}'
    with TemporaryDirectory(dir=base / 'Temp') as work:
        script = Path(work) / MATRIX['DRIVER'].name
        script.write_text(driver(args.percent), encoding='utf-8-sig')
        # Штатный стенд выбирает сценарий из собственной папки.
        runner = run_path(str(copyfile(MATRIX_FILE, Path(work) / MATRIX_FILE.name)))['run_matrix']
        result = runner(argparse.Namespace(workbook=source, out=out, points=100, geometry='PointedSection',
                                           max_lambda=1024, mode='full', masks=[59], workers=1))
        assert sha256(source.read_bytes()).hexdigest() == build['WorkbookSHA256'].lower()
        assert (out/script.name).read_bytes() == script.read_bytes()
        raise SystemExit(result)


if __name__ == '__main__':
    main()
