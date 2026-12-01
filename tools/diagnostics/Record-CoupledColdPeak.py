"""ДЛЯ ТЕСТОВ. Сверяет доказательства холодного поиска при шести усилиях и обновляет журнал проекта."""

from datetime import datetime, timezone
import hashlib
import json
from pathlib import Path


ROOT = Path(__file__).resolve().parents[2]
REPORTS = ROOT / 'docs/reports'
BASE = Path('D:/CodexScratch/RC_Section_NDM_TQ')
EVIDENCE = REPORTS / 'evidence/Coupled6DQuadrature_2026-11-28/SpatialPeakColdAndScalarVerification'
MERGED_EVIDENCE = EVIDENCE.parent / 'ValidatedPeakAndDispatch'


def TestData(path):
    return json.loads(path.read_bytes())


def TestDigest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest().upper()


def TestRecord():
    sources = {key: REPORTS / ('Coupled6D' + name + '_2026-12-01.json') for key, name in (
        ('cold', 'SpatialPeakCold'), ('fields', 'SpatialPeakColdFields'), ('sparse', 'SpatialPeakColdIndependent'),
        ('dense_final', 'ColdPeakEndpointBoundary'), ('dense_all_attempt', 'ColdPeakBoundary'),
        ('local_dense', 'NativeSpatialBoundaryVerified'), ('regression', 'SpatialPeakControlCases'),
        ('all_material_steps', 'ColdPeakCompleteMaterialHistory'), ('dispatch', 'PeakDispatch'),
        ('shear_sparse', 'PeakDispatchSparse'), ('mixed100', 'PeakDispatchMixed100'),
        ('native_numbers', 'NativeNumberChecks'), ('user_and_cad', 'UserDemo1941NMTQ'),
        ('merged_user_and_cad', 'UserDemo1946NMTQ'), ('near_shear', 'NearPureShear'),
        ('full_tail', 'FullBranchFromColdTail'), ('restart', 'FullBranchDenseRestart'),
        ('measures', 'DenseASDMeasures26'), ('directions', 'BaseDirections1946'))}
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
    entire = proof['all_material_steps']
    assert entire['verified'] and sum(v['checked_location_steps'] for v in entire['histories'].values()) == 59535
    assert all(v['max_compression_use'] < 1. for v in entire['histories'].values())
    assert all(v['numeric_equal'] and v['reported_history_and_fields_bit_equal'] for v in proof['dispatch']['cases'].values())
    assert all(v['conservative_drop'] >= .05 and v['residual_within_scalar_refinement'] for v in proof['shear_sparse'].values())
    numbers = proof['native_numbers']
    assert numbers['confirmed'] and numbers['corrected']['verified'] and numbers['polygon_checks'] == 52
    assert TestDigest(ROOT / numbers['archive']) == numbers['archive_SHA256']
    public_test = ROOT / 'docs/regression/Coupled6D/UserDemo_NMTQ_20261201/RC_Section_NDM_NMTQ_Demo.xlsm'
    assert TestDigest(public_test) == proof['user_and_cad']['saved_workbook_sha256']
    user_run = BASE / 'UserDemo1941_NMTQ_20261201/Trial05/Reopened.json'
    user = TestData(user_run)
    assert user['SpatialRows'] == 208 and user['MaxAbsWarp'] > 0. and user['ButtonSeconds'] < 120.
    merged_archive = MERGED_EVIDENCE / 'Files.json'
    merged_check = MERGED_EVIDENCE / 'Verification.json'
    merged_run = TestData(merged_check)
    assert TestDigest(merged_archive) == merged_run['manifest_sha256'] == '3551D7B625183D0C1656A535EAC833020B32E011E0243B385766CAF7FC5367E0'
    assert TestDigest(merged_check) == 'A20F65DC8C07941AA2A8487ECAE8CE2108E3BF88221BA784B654D227C35CBDAD'
    assert merged_run['payload_verification']['all_direct_and_inherited_sizes_SHA256_and_CRC32_match']
    merged_cases = merged_run['validated_cases']
    merged_user = proof['merged_user_and_cad']
    demo = ROOT / 'docs/regression/Coupled6D/UserDemo_NMTQ_1946_20261201'
    assert merged_user['source_workbook_sha'] == merged_cases['demo_compiled_SHA256']
    assert TestDigest(demo / public_test.name) == merged_user['saved_workbook_sha256'] == merged_cases['demo_saved_SHA256']
    assert merged_user['field_rows'] == 208 and abs(merged_user['actual_lambda'] - peak['lambda_value']) < 1.e-10
    assert len(merged_user['cad']) == 3
    for drawing in merged_user['cad']:
        assert drawing['Saved'] and drawing['Solids'] == 104
        assert TestDigest(demo / 'CAD' / Path(drawing['Drawing']).name) == drawing['dwg_sha256']
        if drawing['Quantity'] == 'Warping':
            assert drawing['all_104_signed_heights_match'] and drawing['max_height_error_mm'] < 1.e-12
    near = proof['near_shear']
    assert near['restored_before_scalar'] and near['independent']['residual_within_scalar_refinement']
    assert TestDigest(ROOT / near['raw_archive']) == near['raw_SHA256']
    tail = proof['full_tail']
    assert tail['new_dense_location_checks_accepted'] == 1701 * tail['new_committed']
    assert not tail['full_workbook_cold_run'] and not tail['material_confirmed']
    restart, measures, directions = proof['restart'], proof['measures'], proof['directions']
    assert restart['native_end_verified'] and not restart['standard_workbook_full_run']
    assert measures['certified'] and measures['num_values'] == 88452
    assert directions['all_reference_statuses_and_limits_match'] and directions['all_primary_inputs_selected_histories_and_operators_byte_equal']
    regression_index = MERGED_EVIDENCE.parent / 'BaseDirections1946/Verification.json'
    assert TestDigest(regression_index) == 'C9F51C7E317CB0F1504217F83E9154B7A522280E2389D56E724869ACFA3120A8'
    closures = {}
    for label, folder in (('cold', 'Gate1941ASDSpatialPeakCold_20261201'), ('scalar', 'Gate1940ASDShoulderSubdivision_20261201'),
                          ('strict_scalar', 'Replay1942ASDResolvedShoulders_20261201'),
                          ('spatial_neighborhood', 'Gate1943ASDPeakNeighborhood_20261201'),
                          ('mechanism_selection', 'Gate1944ASDPeakDispatch_20261201'),
                          ('merged_numerics', 'Gate1946ASDValidatedPeak_20261201'),
                          ('qxqy_current', 'Check1941ASDSpatialPeakControlCases_20261201'),
                          ('qxqy_parent', 'Check1932ASDSpatialPeakControlCases_20261201')):
        path = BASE / folder / 'ProcessClosure.json'
        data = TestData(path)
        assert data['Stage'] == 'TERMINAL' and data['AllOwnExcelAbsent']
        closures[label] = dict(path=str(path), sha256=TestDigest(path), completed=[r['Case'] for r in data['Completed']])
    user_closure = BASE / 'UserDemo1946_NMTQ_20261201/Trial01/Closure.json'
    assert TestData(user_closure)['absent']
    closures['normal_entry_1946'] = dict(path=str(user_closure), sha256=TestDigest(user_closure))
    active = [dict(phase='working_components_and_Settings_in_public_workbook_copy',
                   root=str(BASE / 'Gate1947ASDPublicIntegration_20261201'))]
    record = dict(report='docs/reports/Coupled6DColdNMTQFirstPeak_2026-12-01.md',
                  compiled_workbook_SHA256=proof['cold']['code'], case='300x500_all_six_ASD_FirstPeak225',
                  peak_lambda=case['lambda_capacity'], coarse_lambda=proof['fields']['summary'][0]['peak']['lambda_value'],
                  modeled_material_rupture_confirmed=False, full_capacity_confirmed=False,
                  six_integrals_N_Nmm=sparse['integrated_VBA_six_resultants'], conservative_drop=peak['conservative_drop'],
                  strict_states=len(sparse['states']), dense342_endpoints=len(proof['dense_final']['results']),
                  design_lambda=sparse['design_point']['lambda_value'], solver_s=case['solver_seconds'],
                  macro_s=case['macro_seconds'], normal_entry_s=user['ButtonSeconds'],
                  user_reopen_proof=dict(path=str(user_run), sha256=TestDigest(user_run)),
                  isolated_shear_regression_in_1941=True, recovered_in_1944=True, public_workbook_promoted=False,
                  recovered_Qx=proof['shear_sparse']['Qx225FirstPeak']['lambda_value'],
                  recovered_Qy=proof['shear_sparse']['QyFirstPeak225']['lambda_value'],
                  dense_checked_material_location_steps=59535, downloadable_demo_sha256=TestDigest(public_test),
                  verified_combined_report='docs/reports/Coupled6DValidatedPeak_2026-12-01.md',
                  merged_cases=merged_cases['cases'], merged_compiled_SHA256=merged_user['source_workbook_sha'],
                  merged_saved_demo_sha256=merged_user['saved_workbook_sha256'],
                  merged_normal_entry_s=merged_user['native_button_seconds'], merged_demo=(demo / public_test.name).relative_to(ROOT).as_posix(),
                  near_pure_Qx=dict(fixed_Mx_Nmm=near['fixed_Mx_Nmm'], relative_change=near['relative_peak_change'],
                                    same_path=near['path'], lambda_value=near['perturbed']['lambda_capacity']),
                  postpeak_independent=dict(accepted_new=tail['new_committed'], last_lambda=tail['last_certified']['lambda_value'],
                                            restart_accepted=restart['accepted_new'], after_restart=restart['last_certified']['lambda_value'],
                                            material_limit_confirmed=restart['material_limit_confirmed'], cold_workbook_run=tail['full_workbook_cold_run']),
                  additional_regressions={k:dict(factor=v['lambda_value'], status=v['status'], solver_seconds=v['solver_seconds'],
                                                 previous_seconds=v['previous_solver_seconds']) for k,v in directions['cases'].items()},
                  references={p.relative_to(ROOT).as_posix():TestDigest(p) for p in [*sources.values(),archive,archive_check,merged_archive,merged_check,regression_index]},
                  closures=closures)
    stamp = datetime.now(timezone.utc).isoformat()
    for name in ('Coupled6DCurrentCheckpoint_2026-11-28.json', 'Coupled6DQuadrature_2026-11-28.json', 'Coupled6DResumeState_2026-11-24.json'):
        path = REPORTS / name
        state = TestData(path)
        state.update(checkpoint_utc=stamp, NMTQ_cold_first_peak_Dec01=record, active_jobs=active,
                     goal_status='active', host_goal_status_last_observed='active', whole_goal_completed=False,
                     current_goal_turn_classification='progress', previous_goal_turn_classification='progress',
                     current_goal_turn_evidence='One saved VBA build passed Qx/Qy/All6 first-peak and full NMT. Its normal Excel entry, saved fields and three native DWGs were independently inspected. Combined full material capacity and the All6 100-point first peak remain open.',
                     next_actions=['Diagnose why the last strict postpeak solutions leave the local deformation path. Test zero-increment material consistency and the outgoing tangent under the same accepted history.',
                                   'Transfer the tested working components, finite-number errors and result comments with their dependencies to the normal working workbook. Verify source, retained user data and a fresh rebuild.',
                                   'Continue full material completion, ASD then CDP, arbitrary section/reinforcement, LoadPath and experiments. Verify remaining regressions and accepted source/build/workbook/dump.'],
                     production_kernel_live=dict(phase='QX_QY_AND_ALL6_PEAKS_CONFIRMED_IN_ONE_CANDIDATE',
                                                 current_verified_cases_terminal=True, all_workers_terminal=False,
                                                 no_production_adoption=True))
        temporary = path.with_suffix('.writing.json')
        with temporary.open('w', encoding='utf-8', newline='\n') as out:
            json.dump(state, out, ensure_ascii=False, indent=2, sort_keys=True)
            out.write('\n')
        assert TestData(temporary)['NMTQ_cold_first_peak_Dec01'] == record
        temporary.replace(path)
    print('Recorded peak and recovered shear, dense material trajectories and tested 3D export.', len(closures), 'closed runs.')


if __name__ == '__main__':
    TestRecord()
