"""ДЛЯ ТЕСТОВ. Штатный плоский маршрут и независимое продолжение чистой Qx после остановки ASD."""

import argparse
from hashlib import sha256
import json
import os
from pathlib import Path
from runpy import run_path
from uuid import uuid4
import struct
import subprocess
import sys
from zipfile import ZipFile, ZIP_DEFLATED, Path as Entry

import numpy as np
from scipy.optimize import root


HERE = Path(__file__).resolve().parent
SINGLE = run_path(str(HERE/'Test-CoupledRecipeSingles.py'))
MATRIX = SINGLE['MATRIX']
READ = SINGLE['READ']
RECIPES = MATRIX['MATRIX']['GEOMETRIES']


def test_planar(raw, shape, *, cracked=False):
    """Сверяет выбор метода и шесть компонент с абсолютными допусками из сохранённой Config."""
    assert raw['geometryFixture']==shape and raw['offset']==[0.,0.]
    assert raw['recipe']==('Rectangles' if shape in ('Rectangle','CompositeRectangles') else shape)
    assert raw['tolerances']==[.0001]*3
    if cracked:
        MATRIX['MATRIX']['check_limits'](raw,MATRIX['STANDARD'])
        assert raw['planarTension']=='Ignore'
    result = {}
    rows = zip(raw['inputs'],raw['batch'],raw['strength'][2:],strict=True)
    for i,(request,batch,row) in enumerate(rows):
        axis = i//2
        key = ('N','Mx','My')[axis]
        name = key+('plus','minus')[i%2]
        assert request[0]==batch[0]==row[0]==name and request[4]=='PR1'
        assert batch[5]==batch[6]==row[29]==row[51]=='OK'
        assert row[35]=='λ*'+key and row[36] in ('LoadMultiplier','UltimateStrain')
        assert row[37]>0. and row[50]==row[37]
        if cracked:
            assert row[34] in ('SteelStrainLimit','ConcreteStrainLimit')
            usage = [-(row[44] or 0.)/raw['planarCompressionLimit'],
                     -(row[46] or 0.)/raw['steelLimits'][0], (row[47] or 0.)/raw['steelLimits'][1]]
            assert abs(max(usage)-1.)<1.e-7
            assert abs((usage[0] if row[34]=='ConcreteStrainLimit' else max(usage[1:]))-1.)<1.e-7
        else:
            assert row[34] in ('ConcreteTensionStrainLimit','ConcreteStrainLimit')
        values = [request[j] for j in (1,2,3,6,7,8)]
        assert all((request[j+9] or 0)==int(j==axis) for j in range(6))
        assert values[axis]==SINGLE['COMPONENTS'][key][1]*(-1)**i and np.count_nonzero(values)==1
        errors = abs(np.asarray(row[38:44])-np.asarray(values)*row[37])
        assert max(errors[:3]/raw['tolerances'])<=1. and max(errors[3:])==0. and errors[axis]<1.e-8
        result[name] = dict(method=row[36],reason=row[34],ultimate=row[38+axis],
                            maximum_residual_ratio=float(max(errors[:3]/raw['tolerances'])))
    assert len(result)==6
    return result


def test_geometry(rows):
    """Исключает только идентификаторы запуска, которые Excel формирует из времени старта."""
    assert rows[0][0]=='RunID'
    return [[v for header,v in zip(rows[0],row,strict=True) if header!='RunID'] for row in rows]


def test_pack(archive, regular, full, contract):
    """Хранит протоколы и числа. Проверяет тождество геометрии, диаграмм и операторов контрольной книги."""
    with ZipFile(archive,'x',ZIP_DEFLATED,compresslevel=9) as output:
        for geometry in RECIPES:
            path = regular/(geometry+'Check')/'InputToResults.json'
            test_planar(READ(path),geometry)
            output.write(path,'Planar/'+geometry+'.json')
        for file in ('docs/regression/CodeUpdate.json','Contract.txt'):
            output.write(contract/file,Path(file).name)
        reference = full/'Tplus'
        for filename in ('TestHollowEquations.bin','TestHollowMaterial.bin','TestHollowGrid100.bin','InputToResults.json'):
            output.write(reference/filename,filename)
        for component in ('N','Mx','My','T'):
            for sign in SINGLE['SIGNS']:
                case = full/(component+sign)
                for filename in ('TestHollowEquations.bin','TestHollowMaterial.bin'):
                    assert (case/filename).read_bytes()==(reference/filename).read_bytes()
        for sign in SINGLE['SIGNS']:
            case = full/('Qx'+sign)
            assert test_geometry(READ(case/'GeometryReadback.json'))==test_geometry(READ(reference/'GeometryReadback.json'))
            for filename in ('InputToResults.json','RC_Section_NDM_execution_report.txt','TestAcceptedBranch.bin'):
                if (case/filename).is_file():
                    output.write(case/filename,case.name+'/'+filename)


def test_replay(folder, *, zero_return=False):
    """Повторяет состояния до остановки. Для каждой точки проверяет исходную нагрузку и слабые уравнения."""
    a = run_path(str(HERE/'Test-CoupledCompositeMyQx.py'))['test_operators']()
    grid = a['DATA']['read_grid'](folder/'TestHollowGrid100.bin')
    sec = a['REBALANCE']['Operator'](folder/'TestHollowEquations.bin',grid)
    args,limit = a['DATA']['read_material'](folder/'TestHollowMaterial.bin')
    direction = np.array([0.,0.,0.,0.,12000.,0.])
    law = a['Equilibrium'](sec,args,limit,direction,False)
    a['OPS'].logFile(os.devnull,'-noEcho')
    witness = a['CompressionWitness'](a['OPS'],sec,args,limit)
    data = (folder/'Qxplus'/'TestAcceptedBranch.bin').read_bytes()
    count = 66 if zero_return else 55
    assert struct.unpack_from('<2i',data)==(count,sec.n)
    states = np.frombuffer(data,'<f8',offset=8).reshape(count,sec.n+2)
    assert states[11,1]==1.
    if zero_return:
        MATRIX['check_material'](folder,MATRIX['STANDARD'])
        assert limit==.0035 and np.argmax(states[:,1])==54 and states[-1,1]==0.
        assert np.all(np.diff(states[54:,1])<0.)
        np.testing.assert_array_equal(states[:12,0],states[:12,1])
        np.testing.assert_array_equal(states[12:,0],np.ones(count-12))
    else:
        assert limit==.001 and max(states[:,1])==states[-1,1]
        np.testing.assert_array_equal(states[:,0],np.minimum(1.,states[:,1]))
    records = []
    for state in states:
        factor,field = state[1],state[2:]
        target = factor*direction
        stress = law.material.response(sec.b@field,accept=True)
        weak = (sec.g@field-sec.l@target+np.einsum('pcd,pc->d',sec.w,stress[1])
                +np.einsum('pcd,pc->d',sec.v,(stress[2]-stress[0])/(2*a['HALF_STATION'])))
        force = np.einsum('npc,pc->n',sec.integrate,stress[1])
        ratio = max(max(abs(weak*sec.row_scale)),max(abs((force-target)/sec.scale)))/a['tolerance'](target,sec)
        trial = witness.evaluate(field)
        measure = witness.verify_leader(trial)
        witness.commit(trial)
        steel = law.material.steel_criteria()
        assert np.isfinite(weak).all() and np.isfinite(force).all() and 0.<=ratio<=1.
        assert max(measure,*steel.values())<.99
        records.append(dict(factor=factor,concrete=measure,**steel,ratio=ratio))
    assert abs(records[-1]['concrete']-law.material.criteria()['concrete'])<1.e-9
    return law,witness,states,direction,records


def test_return(folder):
    """Проверяет равновесие на спаде до нуля. Предел по материалу остаётся открытым."""
    case = READ(folder/'Qxplus'/'InputToResults.json')
    MATRIX['MATRIX']['check_limits'](case,MATRIX['STANDARD'])
    assert case['full'] and case['mask']==16 and case['geometryFixture']=='Rectangle'
    assert case['loads']==case['loadsAtPoint']==[0.,0.,0.,0.,12.,0.] and case['offset']==[0.,0.]
    row = case['strength'][2]
    assert row[29]=='OK' and row[51]=='NumFail' and 'λ = 0' in row[34]
    assert row[37:44]==[None]*7 and row[50] is None
    _,_,_,_,history = test_replay(folder,zero_return=True)
    return dict(status=row[51],comment=row[34],maximum=max(history,key=lambda r:r['factor']),
                last=history[-1],max_ratio=max(r['ratio'] for r in history),accepted=history)


def test_follow(law,witness,states,direction):
    """Проверяет существование малых шагов на исходной истории. Допуски VBA не меняет."""
    base = law.coordinates(states[-1,2:])
    delta = base-law.coordinates(states[-2,2:])
    factor = states[-1,1]
    change = factor-states[-2,1]
    scale = law.evaluate(base,direction*factor,verify=True)['tolerance']
    first = law.norm(delta)
    records = []
    for i in range(12):
        length = law.norm(delta)
        phase = law.metric@delta/length
        for part in ((1./32.,) if i==0 else (1.,.5,.125)):
            def equations(z):
                projected = (phase@(z[:-1]-base)/length-part)*1.e3
                return np.r_[law.evaluate(z[:-1],direction*factor*z[-1])/scale,projected]

            start = np.r_[base+part*delta,1.+part*change/factor]
            solved = root(equations,start,method='hybr',options=dict(maxfev=420,xtol=1.e-10,factor=.5))
            y = solved.x[:-1]
            load = factor*solved.x[-1]
            check = law.evaluate(y,direction*load,verify=True)
            trial = witness.evaluate(law.basis@y)
            measure = witness.verify_leader(trial)
            ratio = max(check['weak'],check['force_error'])/check['tolerance']
            steel = law.material.steel_criteria()
            if (ratio<=1.e-4 and abs(solved.fun[-1])<=1.e-4 and max(steel.values())<1.
                    and 0.<law.norm(y-base)<3.*length):
                break
        else:
            break
        assert max(abs(law.gauge@(law.basis@y)))*30000.<=check['tolerance']
        assert load>0. and measure<.99
        records.append(dict(factor=load,concrete=measure,**steel,ratio=ratio,step=law.norm(y-base)/first))
        law.material.response(law.strain@y,accept=True)
        witness.commit(trial)
        delta,base,change,factor = y-base,y,load-factor,load
    assert records
    return records


def test_evidence(folder):
    """Проверяет отсутствие выданного предела и разделение результатов двух попыток."""
    build = READ(folder/'CodeUpdate.json')
    assert build['Compiled'] and not build['ProductionChanged']
    assert set(build['Modules'])=={'CCoupledSectionAnalysis','modTestCapacityTimeLimit'}
    assert (folder/'Contract.txt').read_text('utf-8-sig')=='TOTAL CAPACITY TIME CONTRACT: passed=1; failed=0'
    planar = {g:test_planar(READ(folder/'Planar'/(g+'.json')),g) for g in RECIPES}
    ref = READ(folder/'InputToResults.json')
    stops = {}
    for sign,value in SINGLE['SIGNS'].items():
        case = folder/('Qx'+sign)
        raw = READ(case/'InputToResults.json')
        for k in ('geometryFixture','recipe','source','forcePointTarget','actualForcePointCount','compressionLimit',
                  'integrationMode','offset','hoopSpacing','full','maxLambda','searchSeconds','dropPercent'):
            assert raw[k]==ref[k]
        assert test_geometry(raw['contours'])==test_geometry(ref['contours'])
        assert raw['mask']==16 and raw['loadsAtPoint']==raw['loads']==[0.,0.,0.,0.,12.*value,0.]
        assert raw['geometryFixture']=='Rectangle' and raw['offset']==[0.,0.] and raw['full']
        assert raw['actualForcePointCount']==100 and raw['compressionLimit']==.001 and raw['searchSeconds']==240
        row = raw['strength'][2]
        assert raw['directStatus']==row[29]=='OK' and row[51]=='TimeOut'
        assert row[37:44]==[None]*7 and row[50] is None
        stops[sign] = row[34]
    law,witness,states,direction,history = test_replay(folder)
    extra = test_follow(law,witness,states,direction)
    return dict(planar=planar,stops=stops,accepted=history,independent=extra)


if __name__=='__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('archive',type=Path)
    parser.add_argument('--pack',type=Path,nargs=3,metavar=('PLANAR','FULL','CONTRACT'))
    parser.add_argument('--output',type=Path)
    parser.add_argument('--child',action='store_true',help=argparse.SUPPRESS)
    parser.add_argument('--zero-return',action='store_true')
    args = parser.parse_args()
    if not __debug__:
        parser.error('Для проверок требуется Python без отключения assert.')
    if args.child:
        with ZipFile(args.archive) as source:
            verify = test_return if args.zero_return else test_evidence
            print(json.dumps(verify(Entry(source)),ensure_ascii=False,allow_nan=False))
        raise SystemExit()
    if args.pack:
        tmp = args.archive.with_name(args.archive.name+'.'+uuid4().hex+'.tmp')
        try:
            test_pack(tmp,*args.pack)
            tmp.replace(args.archive)
        finally:
            tmp.unlink(missing_ok=True)
    proc = subprocess.run([sys.executable,'-B','-X','utf8',__file__,str(args.archive),'--child']+
                          (['--zero-return'] if args.zero_return else []),capture_output=True)
    if proc.returncode:
        raise RuntimeError(proc.stderr[-1200:].decode('utf-8','replace'))
    data = json.loads(proc.stdout)
    data['archive_sha256'] = sha256(args.archive.read_bytes()).hexdigest()
    if args.output:
        MATRIX['MATRIX']['write_json'](args.output,data)
    if args.zero_return:
        print(data['status'],len(data['accepted']),data['maximum'],data['last'])
    else:
        print(len(data['planar']),len(data['accepted']),len(data['independent']),data['independent'][-1])
