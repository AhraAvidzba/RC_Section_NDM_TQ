"""Сверяет весь локальный отклик ASD, включая отказы замыкания, с исходной реализацией."""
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
MODULE = 'modTestASDFlowParity.bas'


def input_packet(curves_file, captures):
    """Сохраняет трудные реальные входы и добавляет нулевую историю разных знаков и направлений."""
    packet = bytearray()
    raw = [line.split(';') for line in curves_file.read_text().splitlines()]
    for kind in ('T', 'C'):
        table = np.array([p[1:] for p in raw if p[0] == kind], float)
        floor = table[0, 2]
        table[0, 1:] = 0.
        packet += struct.pack('<id', len(table), floor)+table.astype('<f8').tobytes()
    with np.load(captures) as archive:
        actual = archive['unique_inputs']
    synthetic = []
    for component in range(6):
        for value in np.r_[-np.geomspace(1.e-8, .03, 10), np.geomspace(1.e-8, .03, 10)]:
            row = np.zeros(20)
            row[component] = value
            synthetic.append(row)
    rng = np.random.default_rng(20261202)
    mixed = np.zeros((60, 20))
    mixed[:, :6] = rng.normal(0., .003, (60, 6))
    inputs = np.vstack((actual, synthetic, mixed, np.zeros((1, 20))))
    packet += struct.pack('<i', len(inputs))+inputs.astype('<f8').tobytes()
    return packet, len(inputs)


def run_points(parent, label, workbook, flow_file, cap, packet):
    """Импортирует указанный класс с заданным неизменяемым локальным бюджетом в отдельный Excel."""
    runner = run_path(str(ROOT/'tools/diagnostics/Run-CoupledCapacityRegression.py'))
    work = parent/label
    work.mkdir()
    patch = work/'Patches'
    patch.mkdir()
    (patch/MODULE).write_bytes((ROOT/'tests'/MODULE).read_bytes())
    source = flow_file.read_bytes()
    constant = b'Private Const CLOSURE_ITERATIONS As Long = 1024'
    assert source.count(constant) == 1
    source = source.replace(constant, f'Private Const CLOSURE_ITERATIONS As Long = {cap}'.encode())
    (patch/'CCoupledASDFlow.cls').write_bytes(source)
    (patch/'CCoupledConcreteBackbone.cls').write_bytes((ROOT/'src/Materials/CCoupledConcreteBackbone.cls').read_bytes())
    runner['prepare'].__globals__['MODULES'] = (MODULE, 'CCoupledASDFlow.cls', 'CCoupledConcreteBackbone.cls')
    book = runner['prepare'](work, workbook, test_modules_dir=patch)
    folder = work/'Points'
    folder.mkdir()
    (folder/'Input.bin').write_bytes(packet)
    runner['run_ps'](work/'tools/build_workbook/Run-Audit03Watchdog.ps1', [
        '-SourceWorkbook', book, '-ReportPath', 'Points/Probe.txt', '-Macro', 'modTestASDFlowParity.TestRunASDFlowParity',
        '-MacroArgument1', folder, '-TimeoutSeconds', '120',
    ], work, folder/'Runner.log')
    assert json.loads((folder/'Probe.txt.ProcessClosure.json').read_bytes())['Passed']
    assert 'TOTAL_ASD_FLOW_PARITY: passed=1; failed=0' in (folder/'Probe.txt').read_text('utf-8-sig')
    return (folder/'Result.bin').read_bytes()


def main():
    """Проверяет все биты обоих алгоритмов при каждом указанном локальном бюджете."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--workbook', type=Path, required=True)
    parser.add_argument('--baseline-flow', type=Path, required=True)
    parser.add_argument('--curves', type=Path, required=True)
    parser.add_argument('--captures', type=Path, required=True)
    parser.add_argument('--caps', type=int, nargs='+', default=[1024, 4096])
    parser.add_argument('--scratch', type=Path, default=Path('D:/CodexScratch/RC_Section_NDM_TQ/NativeSpatialArc'))
    args = parser.parse_args()
    parent = args.scratch/(datetime.now().strftime('%Y%m%d-%H%M%S-')+'FlowParity-'+uuid4().hex[:8])
    parent.mkdir(parents=True)
    print(parent, flush=True)
    packet, points = input_packet(args.curves, args.captures)
    candidate = ROOT/'src/Materials/CCoupledASDFlow.cls'
    proof = dict(points=points, modes=['Closed', 'Native'], each_values=23,
                 input_sha256=hashlib.sha256(packet).hexdigest(),
                 baseline_flow_sha256=hashlib.sha256(args.baseline_flow.read_bytes()).hexdigest(),
                 candidate_flow_sha256=hashlib.sha256(candidate.read_bytes()).hexdigest(), caps={})
    for cap in args.caps:
        work = parent/str(cap)
        work.mkdir()
        with ThreadPoolExecutor(max_workers=2) as pool:
            baseline = pool.submit(run_points, work, 'Baseline', args.workbook, args.baseline_flow, cap, packet)
            actual = run_points(work, 'Candidate', args.workbook, candidate, cap, packet)
            expected = baseline.result()
        assert len(actual) == len(expected) == points*2*23*8
        assert actual == expected, f'Изменился локальный отклик ASD при бюджете {cap}.'
        values = np.frombuffer(actual, '<f8').reshape(points, 2, 23)
        assert np.isfinite(values).all(), 'Локальный отклик содержит неконечные значения.'
        assert (values[:, 1, 0] == 1.).all(), 'Однократное обновление отказало на конечных тестовых входах.'
        proof['caps'][str(cap)] = dict(exact=True, closed=int(values[:, 0, 0].sum()),
                                      rejected=int((1-values[:, 0, 0]).sum()),
                                      result_sha256=hashlib.sha256(actual).hexdigest())
        (parent/'Progress.json').write_text(json.dumps(proof, indent=2)+'\n', encoding='utf-8')
        print(cap, proof['caps'][str(cap)], flush=True)
    (parent/'Proof.json').write_text(json.dumps(proof, indent=2)+'\n', encoding='utf-8')


if __name__ == '__main__':
    main()
