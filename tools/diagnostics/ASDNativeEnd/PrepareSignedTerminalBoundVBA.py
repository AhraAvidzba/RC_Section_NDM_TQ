"""Для тестов. Готовит двоичные задачи для сверки диагностического VBA с SciPy."""

import argparse
from hashlib import sha256
import json
from pathlib import Path
from runpy import run_path
from struct import pack
import sys
from zipfile import ZipFile

import numpy as np


DIAGNOSTICS = Path(__file__).resolve().parents[1]
FIXTURES = DIAGNOSTICS.parents[1] / 'tests/fixtures'
sys.path.insert(0, str(DIAGNOSTICS))
from coupled_signed_terminal_bound import signed_terminal_bound


NATIVE_TERMS = run_path(str(DIAGNOSTICS / 'Test-CoupledSignedTerminalBound.py'))['native_terms']


def point_audit(archive, directory, native_subdir='VBA'):
    """Выбирает запись с оценкой именно того равновесия, которое указано в протоколе VBA."""
    location = f'{directory}/{native_subdir}' if native_subdir else directory
    proof = list(map(float, archive.read(f'{location}/TestRecordedMaterialProof.tsv').split()))
    terms, = [item for item in NATIVE_TERMS(archive, directory, native_subdir) if abs(item['factor']-proof[1]) <= 1.e-10
              and abs(abs(item['weights']) @ np.maximum(abs(item['residual']), item['floor'])-proof[6]) <= 1.e-8]
    return terms, int(proof[0]), proof[2]


def build(inputs, metadata):
    """Подбирает проверенные точки, сохраняет их границы и добавляет точные контрольные задачи."""
    sources = []
    blocks = []

    def add(name, terms, material_width, relative=None):
        factor, floor = terms['factor'], terms['floor']
        proof = signed_terminal_bound(floor, terms['residual'], terms['weights'], terms['actual'], terms['projection'], material_width)
        bounds = {side['sign']: side['bound'] for side in proof['bounds']}
        resolution = signed_terminal_bound(floor, np.zeros_like(terms['residual']), terms['weights'],
                                           np.zeros_like(terms['actual']), terms['projection'], 0.)
        ideal, reflected = (side['bound'] for side in resolution['bounds'])
        np.testing.assert_allclose(ideal, reflected, rtol=0., atol=1.e-9)
        if relative is not None:
            np.testing.assert_allclose(max(bounds.values())/factor, relative, rtol=0., atol=2.e-8)
        weak, total = len(terms['projection']), len(terms['weights'])
        prefix = pack('<2i4d', weak, total, floor, material_width, -bounds[-1.], bounds[1.])
        arrays = np.r_[terms['residual'], terms['weights'], terms['actual'], np.ravel(terms['projection'], order='F')]
        blocks.append(prefix + arrays.astype('<f8').tobytes())
        sources.append(dict(name=name, factor=factor, lower=-bounds[-1.], upper=bounds[1.], material_width=material_width,
                            resolution_floor=ideal))

    with ZipFile(FIXTURES/'CoupledASDCircle36NativeShortPlane20261226.zip') as archive:
        terms, _, _ = point_audit(archive, 'TerminalBound')
        evidence = json.loads(archive.read('TerminalBound/Summary.json'))
        add('Native114', terms, evidence['phase_scale']*(1.-evidence['use']), evidence['native_own_box']['relative'])
    with ZipFile(FIXTURES/'CoupledASDCircle36EarlyTerminalContinuation20261226.zip') as archive:
        for label in ('Wide', 'Half'):
            terms, index, use = point_audit(archive, label)
            add(f'{label}{index}', terms, 750.*(1.-use))
    with ZipFile(FIXTURES/'CoupledASDCircle36TerminalDerivative20261224.zip') as archive:
        terms, index, use = point_audit(archive, 'VBA/point-audit', native_subdir='')
        add(f'Late{index}', terms, 750.*(1.-use))
    with ZipFile(FIXTURES/'CoupledASDCircle36SignedTerminal20261226.zip') as archive:
        records = json.loads(archive.read('NativeCompact/Summary.json'))
        for label, saved in records.items():
            terms = {item['factor']: item for item in NATIVE_TERMS(archive, f'NativeCompact/{label}')}
            for index, record in enumerate(saved):
                add(f'{label}{index+1}', terms[record['factor']], record['material_width'], record['relative'])

    add('SignedCenter', dict(factor=1., floor=1., residual=np.array([.2, 0.]), weights=np.array([2., 3.]),
                             actual=np.array([.2, 0., 0., 0., 0., 0.]),
                             projection=np.array([[1., 0., 0., 0., 0., 0.]])), .1)
    add('ExactKinematics', dict(factor=1., floor=1., residual=np.array([.2, -.3, .01]), weights=np.array([0., .4, 3.]),
                                 actual=np.array([.4, 0., 0., 0., 0., 0.]),
                                 projection=np.array([[2., 0., 0., 0., 0., 0.]])), .1)
    data = pack('<i', len(blocks)) + b''.join(blocks)
    with inputs.open('xb') as stream:
        stream.write(data)
    with metadata.open('x', encoding='utf-8') as stream:
        json.dump(dict(cases=sources, binary_sha256=sha256(data).hexdigest()), stream, indent=2, allow_nan=False)
    print(len(blocks), flush=True)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('inputs', type=Path)
    parser.add_argument('metadata', type=Path)
    args = parser.parse_args()
    build(args.inputs, args.metadata)
