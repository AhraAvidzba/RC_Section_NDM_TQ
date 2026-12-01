"""ДЛЯ ТЕСТОВ. Сверяет доказательства холодного поиска при шести усилиях и обновляет журнал проекта."""

from datetime import datetime, timezone
import hashlib
import json
from pathlib import Path


ROOT = Path(__file__).resolve().parents[2]
REPORTS = ROOT / 'docs/reports'
BASE = Path('D:/CodexScratch/RC_Section_NDM_TQ')
EVIDENCE = REPORTS / 'evidence/Coupled6DQuadrature_2026-11-28/SpatialPeakColdAndScalarVerification'


def TestData(path):
    return json.loads(path.read_bytes())


def TestDigest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest().upper()


def TestRecord():
    sources = {key: REPORTS / ('Coupled6D' + name + '_2026-12-01.json') for key, name in (
        ('cold', 'SpatialPeakCold'), ('fields', 'SpatialPeakColdFields'), ('sparse', 'SpatialPeakColdIndependent'),
        ('dense_final', 'ColdPeakEndpointBoundary'), ('dense_all_attempt', 'ColdPeakBoundary'),
        ('local_dense', 'NativeSpatialBoundaryVerified'), ('regression', 'SpatialPeakControlCases'))}
    proof = {key: TestData(path) for key, path in sources.items()}
    archive = EVIDENCE / 'Files.json'
    archive_check = EVIDENCE / 'Verification.json'
    assert TestDigest(archive) == '379308823137BCFDADB895BF5ABBBD7697D6A700E5E5268DA359915BBCBB4071'
    assert TestDigest(archive_check) == '178A9B5A0D450E12BEF6DDC577D166108E4CF20233445A30AB389AD9D79E671D'
    assert TestData(archive)['all_direct_and_inherited_payload_SHA256_and_ZIP_CRC_verified']
    assert proof['cold']['code'] == proof['regression']['workbook_sha256']
    case = proof['cold']['cases']['NMTQFirstPeak']['capacity']
    peak = proof['fields']['summary'][1]['peak']
    assert case['has_ultimate'] and case['lambda_capacity'] == peak['lambda_value'] and case['solver_seconds'] < 120.
    sparse = proof['sparse']
    assert sparse['reported_prefix_equal'] and sparse['reported_peak_field_equal'] and sparse['reported_trace_equal']
    assert len(sparse['states']) == 10 and sparse['design_point']['lambda_value'] == 1.
    assert min(p['conservative_drop'] for p in sparse['summaries']) >= .05
    assert proof['dense_final']['verified'] and proof['local_dense']['verified']
    assert all(r['boundary_points'] == 342 and r['exit_code'] == 0 for r in proof['dense_final']['results'])
    assert not proof['dense_all_attempt']['verified']
    user_run = BASE / 'UserDemo1941_NMTQ_20261201/Trial05/Reopened.json'
    user = TestData(user_run)
    assert user['SpatialRows'] == 208 and user['MaxAbsWarp'] > 0. and user['ButtonSeconds'] < 120.
    closures = {}
    for label, folder in (('cold', 'Gate1941ASDSpatialPeakCold_20261201'), ('scalar', 'Gate1940ASDShoulderSubdivision_20261201'),
                          ('strict_scalar', 'Replay1942ASDResolvedShoulders_20261201'),
                          ('qxqy_current', 'Check1941ASDSpatialPeakControlCases_20261201'),
                          ('qxqy_parent', 'Check1932ASDSpatialPeakControlCases_20261201')):
        path = BASE / folder / 'ProcessClosure.json'
        data = TestData(path)
        assert data['Stage'] == 'TERMINAL' and data['AllOwnExcelAbsent']
        closures[label] = dict(path=str(path), sha256=TestDigest(path), completed=[r['Case'] for r in data['Completed']])
    active = [dict(phase=phase, root=str(BASE / folder), watch='read stage and process closure before running new cases') for phase, folder in (
        ('spatial_peak_neighborhood', 'Gate1943ASDPeakNeighborhood_20261201'),
        ('first_peak_mechanism_selection', 'Gate1944ASDPeakDispatch_20261201'),
        ('user_book_result_comment_and_CAD', 'UserDemo1941_NMTQ_20261201'))]
    record = dict(report='docs/reports/Coupled6DColdNMTQFirstPeak_2026-12-01.md',
                  compiled_workbook_SHA256=proof['cold']['code'], case='300x500_all_six_ASD_FirstPeak225',
                  peak_lambda=case['lambda_capacity'], coarse_lambda=proof['fields']['summary'][0]['peak']['lambda_value'],
                  modeled_material_rupture_confirmed=False, full_capacity_confirmed=False,
                  six_integrals_N_Nmm=sparse['integrated_VBA_six_resultants'], conservative_drop=peak['conservative_drop'],
                  strict_states=len(sparse['states']), dense342_endpoints=len(proof['dense_final']['results']),
                  design_lambda=sparse['design_point']['lambda_value'], solver_s=case['solver_seconds'],
                  macro_s=case['macro_seconds'], normal_entry_s=user['ButtonSeconds'],
                  user_reopen_proof=dict(path=str(user_run), sha256=TestDigest(user_run)),
                  isolated_shear_regression_in_this_build=True, public_workbook_promoted=False,
                  references={p.relative_to(ROOT).as_posix():TestDigest(p) for p in [*sources.values(),archive,archive_check]},
                  closures=closures)
    stamp = datetime.now(timezone.utc).isoformat()
    for name in ('Coupled6DCurrentCheckpoint_2026-11-28.json', 'Coupled6DQuadrature_2026-11-28.json', 'Coupled6DResumeState_2026-11-24.json'):
        path = REPORTS / name
        state = TestData(path)
        state.update(checkpoint_utc=stamp, NMTQ_cold_first_peak_Dec01=record, active_jobs=active,
                     goal_status='active', host_goal_status_last_observed='active', whole_goal_completed=False,
                     current_goal_turn_classification='progress', previous_goal_turn_classification='progress',
                     current_goal_turn_evidence='First cold Excel All6 peak 3.512579852 confirmed by two turn neighborhoods and a conservative 5.29366% decline. Ten native constitutive replays, four endpoints on 342 boundary points and the normal button macro agree. Pure-shear regression in this build requires restored continuation selector.',
                     next_actions=['Keep the working Qx/Qy scalar confirmation and the mixed spatial continuation under the same wall and material constraints. Confirm interval overlap inside the controller and recheck isolated shear plus All6 in the resulting workbook.',
                                   'Verify the short first-peak comment and the saved actual 3D AutoCAD fields in the user-facing test book. Preserve the active project, public workbook data, inputs and existing procedures on promotion.',
                                   'Continue full material completion, ASD then CDP, arbitrary section/reinforcement, LoadPath and experiments. Verify remaining regressions and accepted source/build/workbook/dump.'],
                     production_kernel_live=dict(phase='COLD_ALL6_FIRST_PEAK_CERTIFIED_WITH_SHEAR_REGRESSION',
                                                 current_verified_cases_terminal=True, all_workers_terminal=False,
                                                 no_production_adoption=True))
        temporary = path.with_suffix('.writing.json')
        with temporary.open('w', encoding='utf-8', newline='\n') as out:
            json.dump(state, out, ensure_ascii=False, indent=2, sort_keys=True)
            out.write('\n')
        assert TestData(temporary)['NMTQ_cold_first_peak_Dec01'] == record
        temporary.replace(path)
    print('Recorded cold peak, two isolated shear regressions, five terminal runs and three ongoing tasks.')


if __name__ == '__main__':
    TestRecord()
