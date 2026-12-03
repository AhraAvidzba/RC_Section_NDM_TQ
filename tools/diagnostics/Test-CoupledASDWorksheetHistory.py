"""Сравнивает принятые состояния одного пути Qx от листа Excel и программно собранного контрольного сечения."""
import argparse
import json
from pathlib import Path
from runpy import run_path
import struct
from zipfile import ZipFile

import numpy as np
from scipy.optimize import linear_sum_assignment
from scipy.spatial.distance import cdist


HERE = Path(__file__).resolve().parent
COLD = run_path(str(HERE/"Test-CoupledASDMxTColdTurn.py"))
ENGINE = COLD["REPLAY"]
MATRIX = ENGINE["API"]["REPLAY"]["read_matrix"]


def points(route):
    data = (route/"Points.bin").read_bytes()
    concrete, total = struct.unpack_from("<ii", data)
    if not 0 < concrete < total or len(data) != 8 + 24*total:
        raise ValueError(f"Некорректная запись квадратуры {route}.")
    xyw = np.frombuffer(data, dtype="<f8", offset=8).reshape(total, 3)
    operators = (route/"Operators.bin").read_bytes()
    columns, rows = struct.unpack_from("<ii", operators)
    if rows != 9*total:
        raise ValueError(f"Ожидалось девять компонент на точку, получено {rows} строк.")
    blocks = np.frombuffer(operators, dtype="<f8", offset=8).reshape(total, 9, columns)
    if not np.isfinite(xyw).all() or not np.isfinite(blocks).all():
        raise ValueError("Координаты или операторы содержат нечисловое значение.")
    return concrete, xyw, blocks


def compare_geometry(first, second):
    nc, a, op = points(first)
    other_nc, b, other_op = points(second)
    if nc != other_nc or op.shape != other_op.shape:
        raise ValueError("Число бетонных точек и размеры операторов различаются.")
    # Сопоставляем бетон и сталь раздельно, в одинаковых координатах различаем вес точки.
    mapping = []
    for start, end in ((0, nc), (nc, len(a))):
        scale = np.maximum(1., np.abs(a[start:end]).max(axis=0))
        rows, indices = linear_sum_assignment(cdist(a[start:end]/scale, b[start:end]/scale))
        if not np.array_equal(rows, np.arange(end-start)):
            raise ValueError("Сопоставление пропустило материальную точку.")
        mapping.extend(indices+start)
    errors = abs(a-b[mapping]).max(axis=0)
    return dict(concrete_points=nc, total_points=len(a), changed_order=sum(int(i!=j) for i,j in enumerate(mapping)),
                max_dx_mm=float(errors[0]), max_dy_mm=float(errors[1]), max_darea_mm2=float(errors[2]),
                max_operator_difference=float(abs(op-other_op[mapping]).max()))


def trajectories(first, second):
    af, at, bf, bt = [MATRIX(folder/name, columns, fields) for folder in (first,second)
                      for name,columns,fields in (("History.bin",60,True),("LoadTrace.bin",2,False))]
    if len(af) != len(at) or len(bf) != len(bt):
        raise ValueError("Принятых полей и записей нагрузок разное количество.")
    length = min(len(at),len(bt))
    result = []
    for i in range(length):
        scale = max(float(np.linalg.norm(af[i])), float(np.linalg.norm(bf[i])), np.finfo(float).tiny)
        result.append(dict(state=i+1, fixture_lambda=float(at[i,1]), worksheet_lambda=float(bt[i,1]),
                           delta_lambda=float(abs(at[i,1]-bt[i,1])),
                           field_relative=float(np.linalg.norm(af[i]-bf[i])/scale),
                           delta_preload=float(abs(at[i,0]-bt[i,0]))))
    return dict(fixture_states=len(af),worksheet_states=len(bf),rows=result)


def run(first, second, output):
    output.mkdir(exist_ok=False)
    ref = output/"Reference"
    for archive_name, prefix in (("CoupledASDMxTPostPeakExcel_20261203.zip","Fixture/"),
                                 ("CoupledASDSpatialTurnPaths_20261203.zip","full-16/Original/")):
        with ZipFile(COLD["FIXTURES"]/archive_name) as archive:
            COLD["extract"](archive,ref,prefix)
    case = ref/"full-16/Original"
    saved = [np.fromfile(path/"Parameters.bin",dtype="<f8") for path in (first,second)]
    if any(v.shape != (24,) or not np.isfinite(v).all() for v in saved):
        raise ValueError("Ожидалось 12 параметров и две шестикомпонентные части нагрузки.")
    names = ("initial_lambda","maximum_lambda","absolute_lambda_tolerance","newton_iterations","relative_lambda_tolerance",
             "Gt","Gc","reference_length","yield_ratio","peak_compression_strain","poisson","elastic_modulus",
             *(p+n for p in ("offset_","direction_") for n in ("N","Mx","My","T","Qx","Qy")))
    result = dict(parameters={n:[float(a),float(b)] for n,a,b in zip(names,*saved,strict=True)},
                  geometry=compare_geometry(first,second), histories=trajectories(first,second))
    for path in (first,second):
        if not (path/"Switch/History.bin").exists():
            break
    else:
        result["switch"] = trajectories(first/"Switch",second/"Switch")
    for key,source in (("fixture",first),("worksheet",second)):
        audit = output/key
        audit.mkdir()
        model, _, _ = ENGINE["API"]["model_from_case"](case,ref/"Fixture")
        trace = MATRIX(source/"LoadTrace.bin",2,False)
        fields = MATRIX(source/"History.bin",60,True)
        proof = ENGINE["verify_sequence"](model,fields,trace,float(saved[0 if key=="fixture" else 1][4]),0,audit)
        returned = MATRIX(source/"Returned.bin",2,False)
        result[key] = dict(verified_states=proof["verified_states"],maximum=proof["peak"],terminal=proof["terminal"],
                           residual_ratio=proof["maximum_residual_ratio"],returned_matches=np.array_equal(returned,trace))
        (audit/"Proof.json").write_text(json.dumps(proof,indent=2,allow_nan=False)+"\n","utf-8")
    return result


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--fixture",required=True,type=Path)
    parser.add_argument("--worksheet",required=True,type=Path)
    parser.add_argument("--out",required=True,type=Path)
    args = parser.parse_args()
    result = run(args.fixture.resolve(strict=True),args.worksheet.resolve(strict=True),args.out.resolve())
    (args.out/"Comparison.json").write_text(json.dumps(result,indent=2,allow_nan=False)+"\n","utf-8")
    print(json.dumps({k:v for k,v in result.items() if k not in ("histories","switch")},indent=2))
