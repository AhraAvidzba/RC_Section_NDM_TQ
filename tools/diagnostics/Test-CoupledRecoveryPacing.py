"""Контроль шага по определяющему материалу на повторно возрастающей ветви полного поиска."""
import argparse
from pathlib import Path
from runpy import run_path


here = Path(__file__).resolve().parent
recovery = run_path(str(here/'Test-CoupledHoopRecovery.py'))
fixture = recovery['fixture']
driver = fixture['driver']
parent = recovery['workspace']
lab = driver['scratch']/'HoopRecoveryPacing_20261201'


def build():
    original = parent/'src/CCoupledDeformationContinuation.cls'
    assert driver['sha'](original)=='543089E6B926339F5EC4B6781587CDF4C0315CD1DC749BADDFF5186F971623BD'
    source = original.read_text('utf-8-sig')
    def replace(before, after):
        nonlocal source
        assert source.count(before)==1, before
        source=source.replace(before,after)
    replace('    Dim recoveredAbovePeak As Boolean','''    Dim recoveredAbovePeak As Boolean, higherDecline As Boolean
    Dim materialIncrement As Double, materialStep As Double''')
    old='''        If controlled And steelHalf Then ds = 0.5 * ds'''
    replace(old,'''        If recoveredAbovePeak And Not haveHigh And materialIncrement > 0# Then
            materialStep = PostpeakMaterialStep(tensorSpacing, previousUse, materialIncrement)
            If materialStep > 0# Then ds = GeomMin(ds, materialStep)
        End If
'''+old)
    anchor='''                If Not recoveredAbovePeak And lambda > mVerifiedPeak.Lambda + mVerifiedPeakAccuracy Then'''
    replace(anchor,'''                If recoveredAbovePeak And fb > mVerifiedPeak.Lambda + mVerifiedPeakAccuracy And lambda < fb Then higherDecline = True
'''+anchor)
    anchor='''                previousUse = use: previousPoint = critical: previousKind = kind: previousStation = station'''
    replace(anchor,'''                If nearLimit And recoveredAbovePeak And Not higherDecline And lambda >= mBestLambda And lambda >= fb Then
                    If mDesignHistoryIndex > 0 Or Abs(lambda - 1#) > estimate Then
                        mMaterialLow = lambda: mMaterialHigh = lambda: mMaterialPoint = critical: mMaterialKind = kind
                        mMaterialEventPoint = critical: mMaterialEventKind = kind: mMaterialProximityReached = True
                        Set mLimitFields = fields: Set mLimitTrace = trace.CopyPrefix(fields.Count)
                        mLimitResultants = force
                        mMaterialEventDetails = CoupledPhysicalLimitText(mSolver.GuidedMaterialLabel(critical, mMaterialEventKind) & ", точка " & critical & ", станция " & station & ", использование " & use & ", оценка lambda " & estimate, mMaterialEventKind)
                        mMeta.SetResult rsSuccess, rcCheckPassed, rkCapacity, mMaterialEventDetails, details() & " | " & mMaterialProximityDetails
                        FollowVerifiedSpatialTail = True
                        Exit Function
                    End If
                End If
                materialIncrement = 0#
                If (kind = cplConcreteCompression Or kind = cplConcreteTension) And critical > 0 And critical = previousPoint And kind = previousKind And station = previousStation Then materialIncrement = use - previousUse
'''+anchor)
    recovery['build_controller'](lab,parent,source)


if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('action',choices=('build-run','run','verify'))
    args=parser.parse_args()
    if args.action=='build-run':
        build()
    if args.action=='verify':
        fixture['material_history'](8,37.5,1,lab,'Coupled6DRecoveryPacing')
    else:
        fixture['execute'](8,37.5,1,lab)
