"""ДЛЯ ТЕСТОВ. Сверка продольной деформации Results и эквивалентного сжатия ASD."""

import argparse
import os
from pathlib import Path
from runpy import run_path
from zipfile import Path as ZipPath, ZipFile

import numpy as np


HERE = Path(__file__).parent
QA = run_path(str(HERE/'Test-CoupledRecipeMatrix.py'))
DENSE = run_path(str(HERE/'Test-CoupledDenseASDMeasures.py'))['DenseASDMeasures']
OPS = QA['SHIFT']['READ']['ops']


def recover(grid, saved):
    """Восстанавливает все три станции в центрах ячеек по каждому принятому полю до пика."""
    nc,_,_,points,_,history = grid
    cells = np.asarray(saved['cells'])
    basis = QA['QA']['basis']
    source = basis(saved['key'],points[:nc],3)
    target = basis(saved['key'],cells,3)
    values = history[:,:,:nc].transpose(2,0,1,3).reshape(nc,-1)
    coefficients,_,rank,_ = np.linalg.lstsq(source,values,rcond=None)
    assert rank==16
    residual = float(np.max(abs(source@coefficients-values)))
    assert residual<1.e-12
    fields = (target@coefficients).reshape(len(cells),len(history),3,6).transpose(1,2,0,3)
    np.testing.assert_allclose(min(0.,fields[-1,1,:,2].min()),saved['axial'][0] or 0.,atol=1.e-12,rtol=0.)
    return cells,fields,residual


def native(tag, material, history):
    """Проверяет меру отдельной точки с нулевой исходной историей в OpenSees."""
    OPS.nDMaterial('ASDConcrete3D',tag,*material,'-tangent')
    for step,(xx,yy,zz,xy,xz,yz) in enumerate(history,1):
        OPS.NDTest('SetStrain',tag,xx,yy,zz,xy,yz,xz)
        if step==len(history):
            value = OPS.NDTest('GetResponse',tag,'equivalentTotalStrain')[1]
        OPS.NDTest('CommitState',tag)
    return dict(axial=float(zz),equivalent=float(value))


def inspect(folder):
    """Сравнивает центр с максимальным сжатием по εzz и лидеров эквивалентного критерия."""
    grid,_,saved = QA['SHIFT']['read_case'](folder)
    material,limit = QA['SHIFT']['READ']['read_material'](folder/QA['FILES'][1])
    assert saved['geometry']=='Rectangle' and saved['mask']==25 and saved['mode']=='full'
    criterion = saved['criterion']
    assert criterion['limit_kind']==2 and criterion['strain_limit']==limit==.0035
    assert len(saved['curve'])==len(grid[-1]) and saved['curve'][-1]==saved['peak']
    cells,fields,error = recover(grid,saved)
    OPS.wipe()
    OPS.model('basic','-ndm',3,'-ndf',3)
    OPS.logFile(os.devnull,'-noEcho')
    side,point = criterion['station'],criterion['point']-1
    control = native(1,material,grid[-1][:,side+1,point])
    assert abs(control['equivalent']-criterion['strain'])<1.e-12
    control.update(xy=grid[3][point,:2].tolist(),station=side,weight=float(grid[3][point,2]))
    tables = {}
    for branch in 'TC':
        columns = []
        for key in 'esd':
            start = material.index('-'+branch+key)+1
            stop = next((i for i in range(start,len(material)) if isinstance(material[i],str)),len(material))
            columns.append(material[start:stop])
        tables[branch] = np.column_stack(columns)
    contract = dict(integration_mode='native_single_update_working',concrete_E_MPa=material[0],
                    poisson=material[1],uniaxial_tables=tables)
    adjusted = {k+s:OPS.NDTest('GetResponse',1,k+s) for k in 'TC' for s in 'esq'}
    dense = DENSE(None,contract,adjusted,points=3*len(cells))
    for field in fields:
        dense.commit(dense.evaluate_strain(field.reshape(-1,6)))
    measures = dense.measures[:,1].reshape(3,len(cells))
    leaders = []
    for station in range(3):
        i = int(measures[station].argmax())
        reading = native(2+station,material,fields[:,station,i])
        assert abs(reading['equivalent']-measures[station,i])/limit<1.e-9
        reading.update(station=station-1,xy=cells[i].tolist(),usage=reading['equivalent']/limit)
        leaders.append(reading)
    j = int(fields[-1,1,:,2].argmin())
    reported = native(5,material,fields[:,1,j])
    assert abs(reported['equivalent']-measures[1,j])/limit<1.e-9
    reported.update(xy=cells[j].tolist(),station=0)
    assert measures.max()<=control['equivalent']+1.e-12
    OPS.wipe()
    return dict(steps=len(fields),cells=len(cells),stations=3,limit=limit,fit_error=error,
                control=control,reported=reported,cell_leaders=leaders)


if __name__=='__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('archive',type=Path)
    parser.add_argument('report',type=Path)
    args = parser.parse_args()
    if not __debug__:
        parser.error('Для проверок требуется Python без отключения assert.')
    with ZipFile(args.archive) as source:
        result = inspect(ZipPath(source)/'full-25')
    QA['MATRIX']['write_json'](args.report,result)
