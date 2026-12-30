"""Для испытаний. Проверяет отклик при том же поле до и после записи материала ASD."""

import argparse
from hashlib import sha256
import json
import os
from pathlib import Path
from runpy import run_path
from zipfile import ZIP_DEFLATED, ZipFile

import numpy as np


HERE = Path(__file__).resolve().parent
SUBSTEPS = run_path(str(HERE/'Test-CoupledAnnulusConstitutiveSubsteps.py'))
CONTINUATION = SUBSTEPS['CONTINUATION']
FIXTURES = SUBSTEPS['FIXTURES']
EQUILIBRIUM = SUBSTEPS['AUDIT']['equilibrium']
NORM = SUBSTEPS['norm']
CASES = {
    'Direct': ('CoupledASDAnnulus44CommonPrefix88_2026-12-30.zip', 'GeometricQueue/Accepted/direct.bin', (88,89)),
    'Frozen': ('CoupledASDAnnulus44CommonPrefix88_2026-12-30.zip', 'GeometricQueue/Accepted/frozen_probes.bin', (89,90,91)),
    'Far': ('CoupledASDAnnulus44CommonPrefix88_2026-12-30.zip',
            'FixedPlanesWithFrozenPredictor/Accepted/terminal/one_frozen_correction.bin', (89,)),
    'Steel': ('CoupledASDAnnulus44NativeSteelEnd20261229.zip',
              'Annulus44NativeSteelCone135Final20261229/TestFollowedWorksheetBranch.bin', (89,90,91)),
}


def components(law, stress_delta, tolerance, residual_delta):
    """Восстанавливает разность невязок из локальных изменений напряжений."""
    weak = np.einsum('spci,spc->spi', law.weights, stress_delta, optimize=True) / tolerance
    forces = np.einsum('npc,pc->pn', law.section.integrate, stress_delta[1], optimize=True)
    forces /= tolerance*law.section.scale
    np.testing.assert_allclose(weak.sum(axis=(0,1)), residual_delta[:-6], rtol=0., atol=1.e-7)
    np.testing.assert_allclose(forces.sum(axis=0), residual_delta[-6:], rtol=0., atol=1.e-7)
    count = law.section.nc
    governing = int(np.argmax(abs(residual_delta[:-6])))
    by_point = weak[:,:,governing].sum(axis=0)
    leader = int(np.argmax(abs(by_point)))
    return dict(concrete_stress_mpa=NORM(stress_delta[:,:count]), net_bar_stress_mpa=NORM(stress_delta[:,count:]),
                weak_row=governing+1, weak_concrete=float(by_point[:count].sum()), weak_net_bars=float(by_point[count:].sum()),
                leading_point=leader+1, leading_point_by_station=weak[:,leader,governing].tolist(),
                force_concrete=forces[:count].sum(axis=0).tolist(), force_net_bars=forces[count:].sum(axis=0).tolist())


def principal_stresses(stress):
    """Вычисляет главные значения номинального тензора бетона на каждой станции."""
    xx, yy, zz, xy, xz, yz = np.moveaxis(stress,-1,0)
    tensor = np.stack((xx,xy,xz,xy,yy,yz,xz,yz,zz),axis=-1).reshape(*xx.shape,3,3)
    return np.linalg.eigvalsh(tensor)


def spectrum_change(before, after):
    positive = (before > 0.) & (after < 0.)
    negative = (before < 0.) & (after > 0.)
    changed = np.any(positive | negative,axis=-1)
    return dict(positive_to_negative=int(positive.sum()),negative_to_positive=int(negative.sum()),
                changed_station_points=int(changed.sum()))


def audit(witness, model, history, row):
    section, material, limit, offset, direction = model
    law = witness['Equilibrium'](section,material,limit,direction,numerical_tangent=False)
    try:
        for accepted in history:
            law.commit(law.coordinates(accepted[2:]))
        field = law.coordinates(row[2:])
        target = row[0]*offset + row[1]*direction
        reactions = row[2+section.physical:]
        incoming = field-law.coordinates(history[-1,2:])
        load_increment = row[1]-history[-1,1]
        assert row[0] == history[-1,0] == 1.

        def evaluate(at_field, factor):
            at_target = target + (factor-row[1])*direction
            residual, tolerance = EQUILIBRIUM(law,at_field,at_target,reactions)
            fit = SUBSTEPS['fit_load_and_reactions'](witness,law,direction,residual,tolerance,at_target,factor)
            return dict(weak=NORM(residual[:-6])/tolerance, force=NORM(residual[-6:])/tolerance,
                        fit=fit, force_signed=(residual[-6:]/tolerance).tolist()), residual, tolerance

        initial, before, tolerance = evaluate(field, row[1])
        assert max(initial['weak'],initial['force']) <= 1.
        stress = law.material.sigma.copy()
        law.commit(field)
        after, zero, _ = evaluate(field, row[1])
        delta = (zero-before)/tolerance
        postcommit_stress = law.material.sigma.copy()
        decomposition = components(law,postcommit_stress-stress,tolerance,delta)
        zero_spectrum = principal_stresses(postcommit_stress[:,:section.nc])
        forward = {}
        for fraction in (1.e-5,1.e-3,.002,.003,.005,.01,.05,.125,.25):
            result, shifted, _ = evaluate(field+fraction*incoming, row[1]+fraction*load_increment)
            stress_delta = law.material.sigma-postcommit_stress
            spectrum = principal_stresses(law.material.sigma[:,:section.nc])
            # В разности невязок при движении есть также линейный член и изменение нагрузки.
            result.update(spectrum=spectrum_change(zero_spectrum,spectrum),
                          concrete_stress_change_mpa=NORM(stress_delta[:,:section.nc]),
                          weak_change=NORM((shifted-zero)[:-6])/tolerance,
                          force_change=NORM((shifted-zero)[-6:])/tolerance)
            forward[str(fraction)] = result
        reevaluated, repeated, _ = evaluate(field,row[1])
        np.testing.assert_allclose(repeated,zero,rtol=0.,atol=1.e-12)
        assert reevaluated == after
        return dict(index=len(history)+1, factor=float(row[1]), initial=initial, after=after, forward=forward,
                    tolerance_mpa=tolerance, weak_change=NORM(delta[:-6]), force_change=NORM(delta[-6:]),
                    decomposition=decomposition, movement=law.norm(incoming))
    finally:
        witness['OPS'].wipe()


def run(output):
    witness = CONTINUATION['OPERATORS']['test_operators']()
    witness['OPS'].logFile(os.devnull,'-noEcho')
    grid, material, limit, section = CONTINUATION['read_isolated_operators'](witness)
    with ZipFile(CONTINUATION['REFERENCE']) as archive:
        reference = json.loads(archive.read('AnnulusAll6Verified/full-63-1/InputToResults.json'))
    offset,direction = CONTINUATION['load_path'](reference,grid[1],mask=44)
    model = section,material,limit,offset,direction
    rows, inputs = {},{}
    for label, (filename,member,_) in CASES.items():
        with ZipFile(FIXTURES/filename) as archive:
            raw = archive.read(member)
        rows[label] = np.asarray(CONTINUATION['REPLAY']['read_states'](raw,require_design=False))
        inputs[label] = dict(archive=filename,member=member,sha256=sha256(raw).hexdigest())
        np.testing.assert_array_equal(rows[label][:88],rows['Direct'][:88])
    results = {}
    for label, (_,_,selected) in CASES.items():
        for index in selected:
            result = audit(witness,model,rows[label][:index-1],rows[label][index-1])
            results[f'{label}/{index}'] = result
            after = result['after']
            print(label,index,result['factor'],max(result['initial']['weak'],result['initial']['force']),
                  after['weak'],after['force'],after['fit']['ratio'],
                  [round(value['fit']['ratio'],5) for value in result['forward'].values()],flush=True)
    with ZipFile(output,'x',ZIP_DEFLATED,compresslevel=8) as archive:
        archive.writestr('Verification.json',json.dumps(dict(inputs=inputs,results=results),indent=2,
                         allow_nan=False,default=lambda value:value.item()))
    with ZipFile(output) as archive:
        assert archive.testzip() is None
    print(sha256(output.read_bytes()).hexdigest(),flush=True)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('output',type=Path)
    run(parser.parse_args().output)
