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


def TestRecord(pause_at_checkpoint=False):
    sources = {key: REPORTS / ('Coupled6D' + name + '_2026-12-01.json') for key, name in (
        ('cold', 'SpatialPeakCold'), ('fields', 'SpatialPeakColdFields'), ('sparse', 'SpatialPeakColdIndependent'),
        ('dense_final', 'ColdPeakEndpointBoundary'), ('dense_all_attempt', 'ColdPeakBoundary'),
        ('local_dense', 'NativeSpatialBoundaryVerified'), ('regression', 'SpatialPeakControlCases'),
        ('all_material_steps', 'ColdPeakCompleteMaterialHistory'), ('dispatch', 'PeakDispatch'),
        ('shear_sparse', 'PeakDispatchSparse'), ('mixed100', 'PeakDispatchMixed100'),
        ('native_numbers', 'NativeNumberChecks'), ('user_and_cad', 'UserDemo1941NMTQ'),
        ('merged_user_and_cad', 'UserDemo1946NMTQ'), ('near_shear', 'NearPureShear'),
        ('full_tail', 'FullBranchFromColdTail'), ('restart', 'FullBranchDenseRestart'),
        ('measures', 'DenseASDMeasures26'), ('directions', 'BaseDirections1946'),
        ('zero_increment', 'ZeroIncrementLocality'), ('fixed_guide', 'FixedHistoryLocalGuide'),
        ('trial_36', 'ResidualHomotopy35'), ('to_55', 'FullBranchGuided36'), ('material_83', 'PositiveBranchMaterial83'),
        ('automatic_postpeak', 'AutonomousAfterColdPeak17'), ('native_material', 'NativeMaterialBracket83'),
        ('native_correction', 'H83NativeStrictCorrection'), ('frozen_step', 'H28Projection'),
        ('pseudo_arc', 'H28PseudoArc'), ('arc_tangent', 'H28ArcMaterialTangent'), ('arc_boundary', 'H28ArcBoundary'),
        ('native_arc', 'H28NativePseudoArc_R01'), ('step_division', 'H28StepResolution'),
        ('projected_native', 'H30NativeReplay'), ('projected_panel','H30Predictors'), ('projected_cold','ColdFrozenProjection'),
        ('cold29_tangent','Cold29TangentSeed'), ('native_neighbor','NativeTangentNeighbor'),
        ('tangent_path_29','Cold29TangentSeedTangentPath'),('tangent_path_30','H30PredictorsTangentPath'),
        ('partial_cold','ColdPartialProjection'),('midpoint_cold','ColdMidpointSecant'),
        ('h40_tensor','Cold40Predictors'),('h40_steel','Cold40SteelControl'),('steel_native','NativeSteelControl'),
        ('steel_auto','ColdAutomaticSteel'),('steel_reduced_error','ColdReducedSteel'),('steel_physical_row','ColdReducedSteelPhysicalRow'),
        ('steel_full06','Cold50SteelControlPath06'),('steel_reduced03','Cold50SteelControlReducedPath03'),
        ('steel_reduced06','Cold50SteelControlReducedPath06'),('steel_brackets','NativeSteelPathBrackets'),
        ('cold_mode','ColdSoftMode'),('native_mode','NativeModeStep'),('cold_interpolation','ColdSteelInterpolation'),
        ('mixed32','Cold32MixedArc'),('mode32','Cold32TensorModeStep'),('split32','Cold32TensorModeResolutionStep'),
        ('split46','Cold46SteelResolutionStepReduced'),('tensor46','Cold46TensorModeResolutionStep'),
        ('path46','Cold46SteelStepReducedPath06Interpolated'),('path66','Cold66SteelStepReducedPath03InterpolatedProximity'),
        ('pacing','ColdMaterialPacing'),('path52','Cold52SteelStepReducedPath03InterpolatedProximity'),
        ('native_proximity','NativeSteelProximity86'),('native_half','NativeSteelHalf52'),('extended_half','ColdExtendedHalfStep'),
        ('warm_complete','CompleteNativeTail52'),('early_midpoint','ColdEarlyMidpoint'),('cold_hoop','ColdEarlySteelPacing'),
        ('sparse_derivative','ColdSparseSpectralTangent'),('early_steel_only','Cold24SteelStepReducedPath03InterpolatedProximityEarly'),
        ('material_demo','FullMaterialDemo'),('hoop_books','HoopMaterialWorkbooks'),('strong_shear','HoopMaterialD8S37.5'),
        ('concrete_first','HoopMaterialD8S37.5Q0.1'),('concrete_cad','ConcreteFirstCAD'),
        ('light_low','HoopMaterialD8S150Q0.1'),('light_mid','HoopMaterialD8S150Q0.5'),
        ('strong_mid','HoopMaterialD8S37.5Q0.5'),('heavy_full','HoopMaterialD12S50'),
        ('recovered_full','HoopRecoveryD8S37.5'),('recovery_controls','HoopRecoveryControl'),
        ('paced_recovery','RecoveryPacingD8S37.5'),('product_recovery','PrincipalProductD8S37.5'),
        ('pacing_control','RecoveryPacingControl'),('endpoint_parity','ConcreteEndpointParity'),
        ('direction_suite','ConcreteRegression'))}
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
    trial, path55 = proof['trial_36'], proof['to_55']
    assert trial['strict'] and trial['local'] and trial['native_end_verified'] and trial['artificial_states_committed'] == 0
    assert not trial['physical_trial_committed'] and trial['working_history_length'] == 35
    assert path55['native_end_verified'] and path55['artificial_commits'] == 0 and not path55['material_limit_confirmed']
    assert path55['summary']['accepted_including_anchor'] == 20 and path55['summary']['physical_history_count'] == 55
    assert len(path55['summary']['equilibrium_replay']['verified_trials']) == 20 and not path55['summary']['exceeded_cold_peak']
    assert all(TestDigest(REPORTS / entry['archive']) == entry['archive_sha256'] for entry in (trial, path55))
    material = proof['material_83']
    bounds = material['summary']
    lower, upper = [bounds[k] for k in ('material_admissible', 'material_exceeded')]
    assert material['material_limit_confirmed'] and material['native_end_verified'] and material['artificial_commits'] == 0
    assert lower['history_length'] == upper['history_length'] == bounds['physical_history_count'] == 83
    assert lower['steel_grade'] == upper['steel_grade'] == 'A240' and lower['steel_strain'] < lower['limit'] == upper['limit'] < upper['steel_strain']
    assert lower['steel_use'] >= .99 and bounds['bracket_load_difference'] < bounds['permitted_load_difference']
    assert not bounds['global_peak_exceeded'] and material['archive_sha256'] == TestDigest(sources['material_83'].with_suffix('.npz'))
    automatic = proof['automatic_postpeak']
    assert automatic['starting_fields'] == 17 and automatic['material_limit_confirmed'] and automatic['native_end_verified']
    assert automatic['artificial_commits'] == 0 and automatic['postcompletion_reference_comparison']['reference_opened_only_after_native_run_and_process_closure']
    assert automatic['archive_sha256'] == TestDigest(sources['automatic_postpeak'].with_suffix('.npz'))
    automatic_manifest = MERGED_EVIDENCE.parent / 'AutonomousAfterColdPeak17/Files.json'
    assert TestData(automatic_manifest)['zip']['sha256'] == TestDigest(automatic_manifest.with_name('Proof.zip'))
    native = proof['native_material']
    assert native['observer_only_edit'] and native['history_length'] == 83 and not native['cold_search']
    assert native['independent_report_sha256'] == TestDigest(sources['material_83'])
    assert native['certified_both_sides']['Witness'] and native['closures']['AllOwnExcelAbsent']
    assert native['raw_archive_sha256'] == TestDigest(ROOT / native['raw_archive'])
    for role, reference in (('Admissible', lower), ('Exceeded', upper)):
        observed = native['cases'][role + 'Witness']
        assert observed['verified'] and observed['native_lambda'] == reference['lambda_value']
        assert abs(observed['tensile_strain'] - reference['steel_strain']) < 1.e-12
    correction = proof['native_correction']
    assert correction['status'] == 'STRICT_NATIVE_BRACKET' and correction['physical_history_83_fields_and_83_factors_equal']
    assert correction['intermediate_material_commits'] == 0 and correction['seed_field_and_factor_from_own_upper_verified']
    assert not correction['cold_search'] and correction['unchanged_projection'] and correction['localization']['within_configured_span']
    own_low, own_high = correction['original_strict_lower'], correction['own_refined_upper']
    assert own_low['strict'] and own_high['strict'] and own_low['governing_steel_point'] == own_high['governing_steel_point']
    assert own_low['governing_tensile_strain'] < lower['limit'] < own_high['governing_tensile_strain']
    assert TestDigest(ROOT / correction['packet']) == correction['packet_sha256']
    native_guided_manifest = MERGED_EVIDENCE.parent / 'NativeGuidedH17H23Independent/Files.json'
    native_guided = TestData(native_guided_manifest)
    assert native_guided['zip']['sha256'] == TestDigest(native_guided_manifest.with_name('Proof.zip'))
    warm = native_guided['audit']['H17']
    fixed_step, arc, tangent, boundary = (proof[k] for k in ('frozen_step','pseudo_arc','arc_tangent','arc_boundary'))
    assert warm['terminal']['stop'] == 'time_limit_exception' and warm['resulting_accepted'] == fixed_step['history_length']
    assert warm['final_physical_lambda'] == fixed_step['source_lambda'] and fixed_step['status'] == 'unresolved'
    for guide in (arc,tangent):
        assert guide['physical_history_count'] == 28 and guide['number_of_trial_commits'] == 0
        assert guide['measured_negative_segments'] > 0 and guide['source_sha256'] == TestDigest(sources['frozen_step'])
        assert guide['physical_checks'][-1]['strict_equilibrium'] and guide['physical_checks'][-1]['local']
    assert abs(arc['physical_checks'][-1]['lambda_value'] - tangent['physical_checks'][-1]['lambda_value']) < 1.e-10
    assert boundary['concrete_locations'] == 1701 and boundary['dense_material_verified'] and boundary['trial_commits'] == 0
    for key, name in (('low','pseudo_arc'),('high','arc_tangent')):
        assert boundary['alternatives'][key]['fields_sha256'] == TestDigest(sources[name].with_suffix('.npz'))
    native_arc = proof['native_arc']
    assert native_arc['verified'] and native_arc['single_trial'] and not native_arc['external_solution_input']
    assert native_arc['history_length'] == 28 and native_arc['extra_accepted_fields'] == 0
    assert native_arc['archive_sha256'] == TestDigest(REPORTS / native_arc['archive'])
    assert max(native_arc['errors_MPa'].values()) < 1.e-6 and native_arc['closure']['Passed']
    assert abs(native_arc['lambda_value'] - tangent['physical_checks'][-1]['lambda_value']) < 1.e-8
    subdivision = proof['step_division']
    assert subdivision['status'] == 'two_step_endpoint_reached' and subdivision['worker_exit'] == 0
    assert subdivision['history_count'] == 28 and subdivision['extra_commits'] == 1 and subdivision['projection_fixed_for_both_segments']
    assert all(t['strict'] and t['locally_oriented'] and t['admissible'] for t in subdivision['attempts'])
    assert sorted(t['target_fraction'] for t in subdivision['attempts'] if t['history'] == 28) == [.25,.5,.75,1.]
    assert subdivision['attempts'][-1]['history'] == 29 and subdivision['comparison']['lambda_relative_difference'] < .02
    cold_full_manifest = MERGED_EVIDENCE.parent / 'NativeGuidedColdR02/Files.json'
    cold_full = TestData(cold_full_manifest)
    assert cold_full['zip']['sha256'] == TestDigest(cold_full_manifest.with_name('Proof.zip'))
    assert cold_full['from_zero'] and cold_full['cold_full'] and not cold_full['first_peak_option']
    assert cold_full['accepted'] == 30 and cold_full['cold_prefix_same_as_warm'] + cold_full['cold_subsequent_fields_vs_warm'] == 30
    assert cold_full['stop'] == 'time_limit_after_peak' and cold_full['status'] == 'NumFail' and not cold_full['material_limit_confirmed']
    assert cold_full['cross_check_force_gauge_projection_weak_max_MPa'] < 1.e-6
    assert abs(cold_full['peak_lower_bound'] - case['lambda_capacity']) < 1.e-8
    native_h30_trial = REPORTS / 'Coupled6DH30NativeArcTrial_2026-12-01.zip'
    assert TestDigest(native_h30_trial) == '9FB294391DB2D3E3AFFAAED322A365DF30C60B7E76E4E66E0AE2902BFE88A22A'
    projected=proof['projected_native']
    assert projected['verified'] and projected['physical_commits_during_probe']==0 and projected['inputs_equal_to_R03']
    assert projected['dense_locations']==1701 and max(projected['material_max_abs_error_Xt_Xc'])<1.e-10
    assert projected['panel_sha256']==TestDigest(sources['projected_panel'])
    projected_cold=proof['projected_cold']
    assert projected_cold['from_zero'] and projected_cold['status']=='NumFail' and not projected_cold['material_event']
    for key in ('projected_native','projected_cold'):
        assert proof[key]['raw_sha256']==TestDigest(sources[key].with_suffix('.zip'))
    for key in ('projected_panel','cold29_tangent'):
        data=proof[key]
        assert data['fields_sha256'].upper()==TestDigest(sources[key].with_suffix('.npz'))
        assert data['predictor_commits']==0 and data['subdivision_commits']==1 and data['subdivision']['positive_local_end']
    neighbor=proof['native_neighbor']
    assert neighbor['verified'] and neighbor['history_sha256']==projected_cold['last_history_sha256']
    assert max(neighbor['normalized_errors_MPa'])<1.e-6 and abs(neighbor['native_lambda']-neighbor['external_lambda'])<1.e-7
    assert neighbor['archive_sha256']==TestDigest(sources['native_neighbor'].with_suffix('.zip'))
    assert neighbor['local_trial_commits']==0 and neighbor['cold']['independent_postpeak']
    assert len(neighbor['cold']['independent_postpeak'])==neighbor['cold']['accepted']-17
    partial=proof['partial_cold']
    assert partial['archive_sha256']==TestDigest(sources['partial_cold'].with_suffix('.zip'))
    assert len(partial['independent_postpeak'])==partial['accepted']-17 and partial['accepted_partial_steps']
    midpoint=proof['midpoint_cold']
    assert midpoint['archive_sha256']==TestDigest(sources['midpoint_cold'].with_suffix('.zip'))
    assert len(midpoint['independent_postpeak'])==midpoint['accepted']-17
    for role,points in (('NMTFull',25),('NMTQFirstPeak',225)):
        control=midpoint['control_cases'][role]
        assert control['matched_history_rows']>0 and control['points']==points
    assert midpoint['frozen_probe']['history']==40 and midpoint['frozen_probe']['trial_commits']==0
    for key in ('h40_tensor','h40_steel'):
        assert proof[key]['fields_sha256'].upper()==TestDigest(sources[key].with_suffix('.npz'))
        assert proof[key]['subdivision_commits']==1 and proof[key]['history']==40
    steel_native=proof['steel_native']
    assert steel_native['archive_sha256']==TestDigest(sources['steel_native'].with_suffix('.zip'))
    assert len(steel_native['runs'])==2 and all(r['strict_local'] and r['dense_concrete_locations']==1701 and
                                             max(r['independent_errors_MPa'])<1.e-6 for r in steel_native['runs'])
    comparison = {}
    for key in ('steel_auto','steel_reduced_error','steel_physical_row'):
        run = proof[key]
        assert run['archive_sha256']==TestDigest(sources[key].with_suffix('.zip'))
        assert len(run['independent_postpeak'])==run['accepted']-17
        comparison[key] = dict(accepted=run['accepted'],last_lambda=run['last_lambda'],
                               seconds=run['timing']['SolveCapacity_s'],steel_steps=len(run['steel_control_states']),
                               steel_use=run['independent_postpeak'][-1]['steel_use'], outcome=run['result_comment'])
    assert 'Subscript out of range' in proof['steel_reduced_error']['solver_stop_detail']
    assert comparison['steel_physical_row']['steel_steps']>0
    steel_paths = proof['steel_brackets']
    assert steel_paths['archive_sha256']==TestDigest(sources['steel_brackets'].with_suffix('.zip'))
    assert steel_paths['cold_fields']==50 and steel_paths['independent_tail']
    for key in ('steel_full06','steel_reduced03','steel_reduced06'):
        item = proof[key]
        assert item['fields_sha256'].upper()==TestDigest(sources[key].with_suffix('.npz')) and item['history']==50
    assert proof['steel_full06']['trajectory']['stop']=='no_local_equilibrium_in_probes'
    for percent in ('3','6'):
        item = steel_paths['paths'][percent]
        assert proof['steel_reduced0'+percent]['trajectory']['stop']=='solved_material_crossing'
        assert item['resolved_within_load_tolerance'] and item['maximum_replayed_residual_MPa']<1.e-6
        endpoints = item['endpoints']
        assert endpoints['Lower']['steel_use']<1<endpoints['Upper']['steel_use']
        for end in endpoints.values():
            assert end['steel_point']==5 and end['station']==-1 and end['maximum_residual_MPa']<=1.e-6
            assert end['concrete_use']<1 and abs(end['independent_lambda_difference'])<item['permitted_interval']
    steel_comparison = dict(cold_runs=comparison, started_after_native_fields=steel_paths['cold_fields'],
                            verified_material_crossings=steel_paths['paths'])
    mode,mode_step,interpolation=(proof[k] for k in ('cold_mode','native_mode','cold_interpolation'))
    for key in ('cold_mode','native_mode','cold_interpolation','pacing','native_proximity','native_half','extended_half'):
        assert proof[key]['archive_sha256']==TestDigest(sources[key].with_suffix('.zip'))
    for key in ('mixed32','mode32','split32','split46','tensor46','path46','path66','path52'):
        assert proof[key]['fields_sha256'].upper()==TestDigest(sources[key].with_suffix('.npz'))
    assert mode_step['direct_mode_success'] and mode_step['strict_oriented_solution']
    assert max(mode_step['independent_errors_MPa'])<1.e-6 and abs(mode_step['lambda_difference_vs_external'])<1.e-7
    transitions=mode['transition_after_32']
    assert 33 in mode['mode_corrected_states'] and mode['same_lambda_prefix']>=33
    assert abs(transitions['R10']['lambda_value']-transitions['R11']['lambda_value'])<1.e-7
    assert transitions['R11']['logged_corrector_function_calls']<transitions['R10']['logged_corrector_function_calls']
    assert all(proof[k]['subdivision']['updated_end_local'] for k in ('split32','split46','tensor46'))
    assert len(proof['mixed32']['trials'])==28 and not any(t['usable'] for t in proof['mixed32']['trials'])
    cold_predictors={}
    for key,run in (('mode',mode),('steel_interpolation',interpolation),('material_pacing',proof['pacing']),
                    ('extended_half',proof['extended_half'])):
        assert len(run['independent_postpeak'])==run['accepted']-17
        cold_predictors[key]=dict(accepted=run['accepted'],last_lambda=run['last_lambda'],steel_use=run['independent_postpeak'][-1]['steel_use'],
                                  seconds=run['timing']['SolveCapacity_s'],outcome=run['result_comment'],
                                  lower_bound=run['capacity']['lower_bound'],has_ultimate=bool(run['capacity']['has_ultimate']))
    for role,points in (('NMTFull',25),('NMTQFirstPeak',225)):
        assert interpolation['control_cases'][role]['points']==points and interpolation['control_cases'][role]['matched_history_rows']>0
    steel_comparison.update(cold_predictors=cold_predictors,frozen_32=transitions,
                            frozen_46_steel_subdivision=proof['split46']['subdivision'],
                            configured_regressions=interpolation['control_cases'])
    p46,p66=proof['path46']['trajectory'],proof['path66']['trajectory']
    assert p46['stop']=='solved_material_crossing' and p46['commits']>0
    close=p66['proximity']
    assert p66['stop']=='solved_admissible_material_proximity' and .99<=close['strain_use']<=1.
    assert close['estimated_remaining_lambda']<close['permitted_lambda_change'] and close['adjoint_backward']<1.e-9
    assert 45 in interpolation['interpolated_steel_states'] and interpolation['accepted']==proof['path66']['history']
    steel_comparison.update(independent_material_after_46=p46['bracket'],independent_material_after_66=close)
    paced,tail52=proof['pacing'],proof['path52']['trajectory']
    assert paced['same_lambda_prefix']==45 and paced['paced_states'] and paced['accepted']==proof['path52']['history']
    assert tail52['stop']=='solved_admissible_material_proximity' and tail52['commits']==len(tail52['accepted'])
    probes=proof['native_half']['trials']
    assert not probes['32']['solved'] and probes['80']['solved'] and 32<probes['80']['calls']<=80
    assert abs(probes['80']['lambda_value']-probes['80']['reference_lambda'])<1.e-7 and probes['80']['maximum_residual_MPa']<=1.e-6
    proximity=proof['native_proximity']['paths']['3']
    endpoint=proximity['endpoints']['Proximity']
    assert proximity['one_sided_criterion_verified'] and endpoint['maximum_residual_MPa']<=1.e-6
    assert .99<=endpoint['steel_use']<=1 and abs(endpoint['independent_lambda_difference'])<1.e-7
    assert proximity['estimated_remaining_lambda']+proximity['native_lambda_uncertainty']<proximity['permitted_lambda_change']
    steel_comparison.update(native_material_proximity_after_hybrid_history=proximity,
                            frozen_half_step_after_52=probes,independent_material_after_52=tail52['proximity'],
                            matched_cold_continuation=proof['extended_half']['independent_continuation_after_52'],
                            configured_controls_extended_half=proof['extended_half']['control_cases'])
    for key in ('warm_complete','early_midpoint','cold_hoop','sparse_derivative'):
        assert proof[key]['archive_sha256'].upper()==TestDigest(sources[key].with_suffix('.zip'))
    assert proof['early_steel_only']['fields_sha256'].upper()==TestDigest(sources['early_steel_only'].with_suffix('.npz'))
    full=proof['sparse_derivative']
    repeated=proof['cold_hoop']
    assert full['identical_inputs']==repeated['identical_inputs'] and full['cold_repetition']['compared_states']==72
    for result in (full,repeated):
        assert result['capacity']['has_ultimate'] and result['timing']['SolveCapacity_s']<240
        assert .99<=result['material_completion']['terminal_steel_use']<=1
        assert result['material_completion']['remaining_lambda_estimate']<result['material_completion']['permitted_lambda_change']
    steel_comparison.update(warm_replayed_native_states=proof['warm_complete']['total_native_states'],
                            cold_full_accepted=full['accepted'],cold_full_peak=full['capacity']['peak_lambda'],
                            cold_full_terminal=full['material_completion'],cold_full_repeat=full['cold_repetition'],
                            cold_full_seconds=[r['timing']['SolveCapacity_s'] for r in (repeated,full)],
                            cold_full_controls=full['control_cases'])
    assert TestDigest(sources['material_demo'].with_suffix('.zip'))==proof['material_demo']['evidence_sha256']
    for key in ('hoop_books','strong_shear','concrete_first','concrete_cad','light_low','light_mid',
                'strong_mid','heavy_full','recovered_full','recovery_controls','paced_recovery',
                'product_recovery','pacing_control'):
        assert TestDigest(sources[key].with_suffix('.zip'))==proof[key]['archive_sha256']
    concrete=proof['concrete_first']['states'][-1]['exact_material_control']
    normal=proof['hoop_books']['cases']['Hoop8Step37p5Q0p1Corrected']
    assert 'Предел деформации бетона при сжатии.' in normal['comment']
    assert proof['concrete_cad']['workbook_sha256']==normal['saved_sha']
    assert all(d['reopened_solids']==104 and d['max_height_error_mm']<1.e-5 for d in proof['concrete_cad']['drawings'])
    assert abs(concrete['relative_lambda_difference'])<.002 and max(concrete['normalized_errors_MPa'])<1.e-6
    assert not proof['strong_shear']['capacity']['has_ultimate']
    matched=proof['strong_mid']['states'][-1]
    recovery=proof['recovery_controls']
    assert proof['strong_mid']['source_forces_N_Nmm']==proof['light_mid']['source_forces_N_Nmm']
    assert proof['concrete_first']['source_forces_N_Nmm']==proof['light_low']['source_forces_N_Nmm']
    assert .99<=matched['concrete_use']<=1 and max(matched['longitudinal_use'],matched['hoop_use'])<1
    assert abs(matched['exact_material_control']['relative_lambda_difference'])<.01
    assert max(matched['exact_material_control']['normalized_errors_MPa'])<1.e-6
    assert TestDigest(Path(recovery['ready_workbook']))==recovery['ready_sha256']
    assert not proof['recovered_full']['capacity']['has_ultimate']
    assert recovery['cold_after']>recovery['cold_before'] and recovery['last_native_lambda']>4
    experiment=proof['pacing_control']
    product=experiment['cold_runs']['product']
    assert product['states']==len(proof['product_recovery']['states'])
    assert product['source_sha256']==TestDigest(sources['product_recovery'])
    assert all(v['max_error_MPa']<1.e-8 and v['components']>0 for v in experiment['material_checks'].values())
    steel_comparison['latest_full_shear_test']={k:product[k] for k in ('states','max_lambda','has_ultimate','status','seconds')}
    parity=proof['endpoint_parity']
    assert TestDigest(sources['endpoint_parity'].with_suffix('.zip'))==parity['archive_sha256']
    assert not parity['cold_search'] and parity['load_difference_fraction']<.001
    witness=parity['native_checks']['MaterialRoot2ModalStep2Witness']
    assert witness['field_parity'] and max(witness['normalized_errors_MPa'])<1.e-6
    suite=proof['direction_suite']
    assert TestDigest(sources['direction_suite'].with_suffix('.zip'))==suite['archive_sha256']
    for ref,expected in suite['reports'].items():
        assert TestDigest(REPORTS/ref)==expected
    assert suite['cases']['N']['peak']>5 and not suite['cases']['N']['failures']
    steel_comparison['full_shear_independent_concrete_endpoint']=dict(lambda_value=witness['native_lambda'],
        material_use=witness['native_material_use'],cold_search=False,step_difference_fraction=parity['load_difference_fraction'])
    steel_comparison['concrete_regression']={k:dict(factor=v['lambda'],passed=not v['failures']) for k,v in suite['cases'].items()}
    steel_comparison.update(cold_full_ordinary_workbook=proof['material_demo']['button_seconds'],
                            concrete_governed=normal,concrete_limit_independent=concrete,
                            stronger_hoop_original_load_unconfirmed=proof['recovered_full']['capacity'],
                            matched_shear_concrete=matched['exact_material_control'],later_rise_check=recovery)
    for key in ('tangent_path_29','tangent_path_30'):
        assert proof[key]['fields_sha256'].upper()==TestDigest(sources[key].with_suffix('.npz'))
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
    receipt = REPORTS / 'Coupled6DWorkingWorkbook_2026-12-01.json'
    rebuild = REPORTS / 'Coupled6DWorkingRebuild_2026-12-01.json'
    official = TestData(receipt) if receipt.is_file() else None
    rebuilt = TestData(rebuild) if rebuild.is_file() else None
    active = []
    if official:
        transfer = TestData(ROOT / official['source_verification'])
        staged = {name: entry['staged_sha'] for name, entry in transfer['transfer_manifest'].items()}
        assert staged == official['working_files']
        changed_since_publication = {name: TestDigest(ROOT / name) for name, value in staged.items() if TestDigest(ROOT / name) != value}
        assert all(name.startswith('tools/build_workbook/') for name in changed_since_publication)
        assert transfer['equivalence']['all_273_executable_lines_identical']
        assert transfer['dump_sha'] == official['dump_SHA256'] and transfer['saved_workbook_sha'] == official['workbook_SHA256']
        button_path = REPORTS / 'Coupled6DPublicCommentsButton_2026-12-01.json'
        button = TestData(button_path)
        assert button['final_book'] == official['workbook_SHA256'] and button['spatial_rows'] == 208
        assert button['read_only_reopen'] and button['equivalent_1947_summary'] and button['field_samples_equal_except_timestamps']
        if rebuilt:
            assert rebuilt['passed'] and rebuilt['published_sha256'] == official['workbook_SHA256']
            assert all(rebuilt['build_files_SHA256'].get(k) == v for k,v in changed_since_publication.items())
            rebuilt_native = TestData(REPORTS / 'Coupled6DWorkingRebuildNative_2026-12-01.json')
            rebuilt_button = rebuilt_native['ordinary_run']
            assert rebuilt_native['status'] == 'PASS' and rebuilt_button['copied_from_sha256'] == rebuilt['rebuilt_sha256']
            assert rebuilt_button['closure']['Absent'] and rebuilt_button['all_summary_cells_equal'] and rebuilt_button['read_only_reopen']
            assert rebuilt_button['fields_rows_equal'] == 208 and rebuilt_button['equilibrium_values_and_units_equal'] == 48
            assert rebuilt_button['lambda_peak'] == transfer['ordinary_run']['reserve']
        else:
            active.append(dict(phase='fresh_workbook_build_from_working_sources',
                               root='docs/regression/Coupled6D/WorkingRebuild_20261201'))
    else:
        active.append(dict(phase='working_components_and_Settings_in_public_workbook_copy',
                           root=str(BASE / 'Gate1947ASDPublicIntegration_20261201')))
    record = dict(report='docs/reports/Coupled6DColdNMTQFirstPeak_2026-12-01.md',
                  compiled_workbook_SHA256=proof['cold']['code'], case='300x500_all_six_ASD_FirstPeak225',
                  peak_lambda=case['lambda_capacity'], coarse_lambda=proof['fields']['summary'][0]['peak']['lambda_value'],
                  modeled_material_rupture_confirmed=False, full_capacity_confirmed=False,
                  six_integrals_N_Nmm=sparse['integrated_VBA_six_resultants'], conservative_drop=peak['conservative_drop'],
                  strict_states=len(sparse['states']), dense342_endpoints=len(proof['dense_final']['results']),
                  design_lambda=sparse['design_point']['lambda_value'], solver_s=case['solver_seconds'],
                  macro_s=case['macro_seconds'], normal_entry_s=user['ButtonSeconds'],
                  user_reopen_proof=dict(path=str(user_run), sha256=TestDigest(user_run)),
                  isolated_shear_regression_in_1941=True, recovered_in_1944=True, public_workbook_promoted=bool(official),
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
                                            trial_36_factor=trial['final_lambda'], final_count=path55['summary']['physical_history_count'],
                                            final_lambda=path55['summary']['final_lambda'], later_growth=path55['summary']['rebound_fraction'],
                                            artificial_states_committed=path55['artificial_commits'],
                                            material_limit_confirmed=material['material_limit_confirmed'], cold_workbook_run=tail['full_workbook_cold_run'],
                                            final_material_history_count=bounds['physical_history_count'], controlling_steel_grade=lower['steel_grade'],
                                            admissible_strain=lower['steel_strain'], exceeded_strain=upper['steel_strain'], strain_limit=lower['limit'],
                                            admissible_factor=lower['lambda_value'], exceeded_factor=upper['lambda_value'],
                                            native_VBA_on_frozen_83_fields=dict(both_external_witnesses_in_equilibrium=True,
                                                material_point=native['cases']['AdmissibleWitness']['global_steel_point'],
                                                lower_from_ordinary_secant=native['cases']['AdmissibleSecant']['verified'],
                                                upper_from_ordinary_secant=native['cases']['ExceededSecant']['native_solved'],
                                                lower_and_upper_from_own_fields=True,
                                                lower_lambda=own_low['lambda_value'], upper_lambda=own_high['lambda_value'],
                                                lower_tensile_strain=own_low['governing_tensile_strain'],
                                                upper_tensile_strain=own_high['governing_tensile_strain'],
                                                bracket_relative_percent=correction['localization']['relative_percent'],
                                                cold_search=native['cold_search']),
                                            automatic_from_17_fields=dict(accepted_after_start=automatic['summary']['own_committed_fields'],
                                                solver_s=automatic['elapsed_solver_s'], full_experiment_s=automatic['closure']['wall_s'],
                                                automatically_reached_same_material=True, material_limit_confirmed=automatic['material_limit_confirmed'])),
                  additional_regressions={k:dict(factor=v['lambda_value'], status=v['status'], solver_seconds=v['solver_seconds'],
                                                 previous_seconds=v['previous_solver_seconds']) for k,v in directions['cases'].items()},
                  native_guided_postpeak=dict(starting_fields=warm['prefix'], accepted_fields=warm['resulting_accepted'],
                      last_lambda=warm['final_physical_lambda'], native_stop=warm['terminal']['stop'], cold_search=False,
                      independent_next_point=dict(factor=tangent['physical_checks'][-1]['lambda_value'],
                          observations=tangent['physical_equation_evaluations'], alternative_observations=arc['physical_equation_evaluations'],
                          dense_material_locations=boundary['concrete_locations'], physically_committed=False,
                          own_VBA_lambda=native_arc['lambda_value'], field_subdivision_relative_lambda_difference=subdivision['comparison']['lambda_relative_difference']),
                      full_run_from_zero=dict(accepted=cold_full['accepted'], max_lambda=cold_full['peak_lower_bound'], last_lambda=cold_full['last_lambda'],
                          solve_seconds=cold_full['solver_seconds'], macro_seconds=cold_full['macro_seconds'], status=cold_full['status'],
                          termination=cold_full['stop'], material_limit_confirmed=cold_full['material_limit_confirmed']),
                      projected_continuation=dict(frozen_H30_native_lambda=projected['native_lambda'],cold_R04_accepted=projected_cold['accepted'],
                          cold_R04_last_lambda=projected_cold['last_lambda'],cold_R04_stop=projected_cold['stop'],cold_R04_material_event=projected_cold['material_event'],
                          independent_H29_lambda=proof['cold29_tangent']['subdivision']['original_lambda'],
                          verified_native_H29_lambda=neighbor['native_lambda'],cold_R05_accepted=neighbor['cold']['accepted'],
                          cold_R05_last_lambda=neighbor['cold']['last_lambda'],cold_R05_outcome=neighbor['cold']['first_line'],
                          cold_R06_accepted=partial['accepted'],cold_R06_last_lambda=partial['last_lambda'],
                          cold_R06_partial_steps=len(partial['accepted_partial_steps']),cold_R06_outcome=partial['result_comment'],
                          cold_R07_accepted=midpoint['accepted'],cold_R07_last_lambda=midpoint['last_lambda'],
                          cold_R07_steel_use=midpoint['independent_postpeak'][-1]['steel_use'],cold_R07_outcome=midpoint['result_comment'],
                          h40_steel_control_split_lambda=proof['h40_steel']['subdivision']['updated_end']['lambda_value'],
                          h40_native_steel_control_split_lambda=steel_native['runs'][-1]['lambda_value'],
                          steel_continuation=steel_comparison)),
                  references={p.relative_to(ROOT).as_posix():TestDigest(p) for p in [*sources.values(),archive,archive_check,merged_archive,merged_check,regression_index,automatic_manifest,native_guided_manifest,cold_full_manifest,native_h30_trial]},
                  closures=closures)
    if official:
        record['published_workbook'] = dict(workbook_SHA256=official['workbook_SHA256'], dump_SHA256=official['dump_SHA256'],
                                           normal_entry_s=button['seconds'], previous_revision_normal_entry_s=transfer['ordinary_run']['button_seconds'],
                                           normal_entry_lambda=transfer['ordinary_run']['reserve'],
                                           verified_working_files_at_publication=len(staged), build_changes_since_release=changed_since_publication,
                                           verified_build_from_working_files=bool(rebuilt), full_product_acceptance=False)
        if rebuilt:
            record['published_workbook']['fresh_build'] = dict(workbook_SHA256=rebuilt['rebuilt_sha256'],
                working_modules=rebuilt['working_module_count'], elapsed_build_s=rebuilt['build_seconds'],
                normal_entry_s=rebuilt_button['button_s'], normal_entry_lambda=rebuilt_button['lambda_peak'],
                spatial_rows=rebuilt_button['fields_rows_equal'], equilibrium_values_and_units=rebuilt_button['equilibrium_values_and_units_equal'])
        for path in (receipt, ROOT / official['source_verification'], button_path, rebuild,
                     REPORTS / 'Coupled6DWorkingRebuildNative_2026-12-01.json',
                     REPORTS / 'Coupled6DBaseDirectionsAndPublicationArchives_2026-12-01.json',
                     MERGED_EVIDENCE.parent / 'WorkingRebuild1947/Files.json',
                     MERGED_EVIDENCE.parent / 'PositiveBranchMaterial83/Files.json',
                     MERGED_EVIDENCE.parent / 'FrozenHistoryResidualGuide/Files.json'):
            if path.is_file():
                record['references'][path.relative_to(ROOT).as_posix()] = TestDigest(path)
    stamp = datetime.now(timezone.utc).isoformat()
    for name in ('Coupled6DCurrentCheckpoint_2026-11-28.json', 'Coupled6DQuadrature_2026-11-28.json', 'Coupled6DResumeState_2026-11-24.json'):
        path = REPORTS / name
        state = TestData(path)
        state.update(checkpoint_utc=stamp, NMTQ_cold_first_peak_Dec01=record, active_jobs=active,
                     goal_status='paused' if pause_at_checkpoint else 'active', host_goal_status_last_observed='active', whole_goal_completed=False,
                     current_goal_turn_classification='progress', previous_goal_turn_classification='progress',
                     current_goal_turn_evidence=f"Checked the full-shear concrete endpoint in Excel from two accepted histories. Independent material-controlled continuation reached lambda {witness['native_lambda']:.6f}. The portable full-search regression checked {len(suite['cases'])} load cases. Cold axial compression now has a confirmed peak followed by the concrete strain limit. Unresolved directions remain failing regressions.",
                     next_actions=([] if rebuilt else ['Verify a native fresh build and its working VBA, settings and layout.']) +
                                  ['Resolve the remaining red cases from Coupled6DConcreteRegression_2026-12-01.json, including later peaks in My and compression with shear. Use the independent high-shear endpoint as a cross-check for cold VBA. Keep six-force equilibrium, material checks and accepted-history evidence. Do not promote until regressions pass.',
                                   'Continue full material completion, ASD then CDP, arbitrary section/reinforcement, LoadPath and experiments. Verify remaining regressions and accepted source/build/workbook/dump.'],
                     production_kernel_live=dict(phase='VERIFIED_WORKING_SOURCE_BOOK_AND_DUMP' if official else 'QX_QY_AND_ALL6_PEAKS_CONFIRMED_IN_ONE_CANDIDATE',
                                                 current_verified_cases_terminal=True, all_workers_terminal=False,
                                                 no_production_adoption=not bool(official)))
        temporary = path.with_suffix('.writing.json')
        with temporary.open('w', encoding='utf-8', newline='\n') as out:
            json.dump(state, out, ensure_ascii=False, indent=2, sort_keys=True)
            out.write('\n')
        assert TestData(temporary)['NMTQ_cold_first_peak_Dec01'] == record
        temporary.replace(path)
    print('Recorded peak and recovered shear, dense material trajectories and tested 3D export.', len(closures), 'closed runs.')


if __name__ == '__main__':
    import argparse
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--pause-at-checkpoint',action='store_true')
    TestRecord(parser.parse_args().pause_at_checkpoint)
