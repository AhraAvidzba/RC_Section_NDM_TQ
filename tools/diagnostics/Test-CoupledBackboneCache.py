"""Побитово сверяет кэшированную диаграмму VBA с указанной исходной реализацией."""
import argparse
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
import hashlib
import json
from pathlib import Path
from runpy import run_path
import struct
from uuid import uuid4

import numpy as np


ROOT = Path(__file__).resolve().parents[2]
RUNNER = ROOT/'tools/diagnostics/Run-CoupledCapacityRegression.py'
MODULE = 'modTestCoupledBackboneLookup.bas'


def input_packet(curves_file):
    """Готовит узлы, численные границы, хвосты и запросы в изменяемом порядке."""
    tables = [
        (np.array([[0., 0., 0.], [.001, 3., 4.]]), .01),
        (np.array([[0., 0., 0.], [.001, 3., 4.], [.002, 3., 5.],
                   [.003, 1., 5.], [.004, .1, 5.]]), .01),
    ]
    if curves_file:
        raw = [line.split(';') for line in curves_file.read_text().splitlines()]
        for kind in ('C', 'T'):
            table = np.array([p[1:] for p in raw if p[0] == kind], float)
            floor = table[0, 2]
            table[0, 1:] = 0.  # Подготовленная ветвь обязана начинаться нулём до применения нижнего уровня.
            tables.append((table, floor))
    packet = bytearray(struct.pack('<i', len(tables)))
    rng = np.random.default_rng(20261201)
    total = 0
    for table, floor in tables:
        tolerance = np.diff(table[:, 0]).min()*1.e-6
        edges = table[:, 0]+tolerance
        queries = np.r_[
            (edges[:, None]+tolerance*np.array([-1.01, -1., -.01, 0., .01, 1., 1.01])).ravel(),
            (table[:, 0, None]+tolerance*np.array([-1., 0., 1.])).ravel(),
            rng.uniform(-.001, 2*table[-1, 0], 800), table[:, 0], table[::-1, 0], [-100., 0., 100.],
        ]
        rng.shuffle(queries)
        packet += struct.pack('<id', len(table), floor)+table.astype('<f8').tobytes()
        packet += struct.pack('<i', len(queries))+queries.astype('<f8').tobytes()
        total += len(queries)
    return packet, total


def run_lookup(parent, label, workbook, backbone, packet):
    """Компилирует собственную копию и проверяет завершение её Excel-процесса."""
    runner = run_path(str(RUNNER))
    work = parent/label
    work.mkdir()
    patch = work/'Patches'
    patch.mkdir()
    (patch/MODULE).write_bytes((ROOT/'tests'/MODULE).read_bytes())
    (patch/'CCoupledConcreteBackbone.cls').write_bytes(backbone.read_bytes())
    runner['prepare'].__globals__['MODULES'] = (MODULE, 'CCoupledConcreteBackbone.cls')
    book = runner['prepare'](work, workbook, test_modules_dir=patch)
    folder = work/'Lookup'
    folder.mkdir()
    (folder/'CurveCases.bin').write_bytes(packet)
    runner['run_ps'](work/'tools/build_workbook/Run-Audit03Watchdog.ps1', [
        '-SourceWorkbook', book, '-ReportPath', 'Lookup/Probe.txt',
        '-Macro', 'modTestCoupledBackboneLookup.TestRunCoupledBackboneLookup',
        '-MacroArgument1', folder, '-TimeoutSeconds', '80',
    ], work, folder/'Runner.log')
    assert json.loads((folder/'Probe.txt.ProcessClosure.json').read_bytes())['Passed']
    assert 'TOTAL_COUPLED_BACKBONE: passed=1; failed=0' in (folder/'Probe.txt').read_text('utf-8-sig')
    return (folder/'Results.bin').read_bytes()


def main():
    """Сохраняет входы и SHA, проверяя каждое значение без округления и допуска."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--workbook', type=Path, required=True)
    parser.add_argument('--baseline-class', type=Path, required=True)
    parser.add_argument('--curves', type=Path)
    parser.add_argument('--scratch', type=Path, default=Path('D:/CodexScratch/RC_Section_NDM_TQ/NativeSpatialArc'))
    args = parser.parse_args()
    parent = args.scratch/(datetime.now().strftime('%Y%m%d-%H%M%S-')+'BackboneCache-'+uuid4().hex[:8])
    parent.mkdir(parents=True)
    print(parent, flush=True)
    packet, requests = input_packet(args.curves)
    candidate = ROOT/'src/Materials/CCoupledConcreteBackbone.cls'
    with ThreadPoolExecutor(max_workers=2) as pool:
        baseline = pool.submit(run_lookup, parent, 'Baseline', args.workbook, args.baseline_class, packet)
        actual = run_lookup(parent, 'Candidate', args.workbook, candidate, packet)
        expected = baseline.result()
    assert len(actual) == len(expected) == requests*6*8
    assert actual == expected, 'Изменились ординаты или производные диаграммы.'
    proof = dict(exact=True, requests=requests, each_values=6,
                 input_sha256=hashlib.sha256(packet).hexdigest(),
                 result_sha256=hashlib.sha256(actual).hexdigest(),
                 baseline_class_sha256=hashlib.sha256(args.baseline_class.read_bytes()).hexdigest(),
                 candidate_class_sha256=hashlib.sha256(candidate.read_bytes()).hexdigest())
    (parent/'Proof.json').write_text(json.dumps(proof, indent=2)+'\n', encoding='utf-8')
    print(proof, flush=True)


if __name__ == '__main__':
    main()
