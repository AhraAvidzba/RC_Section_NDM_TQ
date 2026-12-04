"""Проверяет два фактических поля Excel по сторонам знаковой границы ASD."""
import argparse
import json
import struct
from pathlib import Path
from runpy import run_path

import numpy as np


HERE = Path(__file__).resolve().parent
REPLAY = run_path(str(HERE / "Test-CoupledASDPostPeakHistory.py"))


def principal_stress(model, field, station, point, rank):
    """Читает главное эффективное напряжение упругого прогноза от принятого материала."""
    strains, effective, _ = model.state
    increment = model.op[station, point] @ field - strains[station, point]
    trial = effective[station, point] + model.kernel.D @ increment
    tensor = np.empty((3, 3))
    for component, (row, column) in zip(trial, model.kernel.components, strict=True):
        tensor[row, column] = tensor[column, row] = component
    return float(np.linalg.eigvalsh(tensor)[rank])


def verify(case, fixture, prefix_folder, transition, output):
    """Воспроизводит принятие в хронологическом порядке с отдельным контролем усилий OpenSees."""
    closure = json.loads((transition / "Probe.txt.ProcessClosure.json").read_bytes())
    owner = json.loads((transition / "Probe.txt.Ownership.json").read_bytes())
    if not closure["Passed"] or not owner["VerifiedNewOwner"]:
        raise ValueError("Отсутствует подтверждение завершения контрольного процесса Excel.")
    for name in ("Input.bin", "Limits.bin", "LambdaAccuracy.bin", "ReferenceSteel.bin"):
        if (case / name).read_bytes() != (transition / name).read_bytes():
            raise ValueError(f"Контрольный вход {name} отличается от исходной задачи.")

    model, _, _ = REPLAY["API"]["model_from_case"](case, fixture)
    read = REPLAY["API"]["REPLAY"]["read_matrix"]
    prefix_fields = read(prefix_folder / "History.bin", 60, True)
    prefix_trace = read(prefix_folder / "LoadTrace.bin", 2, False)
    fields = read(transition / "History.bin", 60, True)
    trace = read(transition / "LoadTrace.bin", 2, False)
    if len(fields) != 2 or len(trace) != 2 or np.any(trace[:, 0] != 1.) or np.any(trace[:, 1] <= 0.):
        raise ValueError("Требуются два сохранённых состояния при полной постоянной нагрузке.")
    location = (transition / "Selection.txt").read_text("utf-16").splitlines()[0].split("|")
    point, side, principal = map(int, location[:3])
    initial_stress = float(location[3])
    if not 1 <= point <= model.nc or not -1 <= side <= 1 or not 1 <= principal <= 3:
        raise ValueError("В Excel выбрана неверная бетонная точка или компонента спектра.")

    model.fields, model.trace = prefix_fields, prefix_trace
    model.TestReset(len(prefix_fields))
    spectrum = side + 1, point - 1, principal - 1
    initial = principal_stress(model, prefix_fields[-1], *spectrum)
    if abs(initial - initial_stress) > 1.e-9:
        raise ValueError("Выбранная точка Excel отличается от восстановленной материальной границы.")
    observed = []
    for field in fields:
        observed.append(principal_stress(model, field, *spectrum))
        model.TestResponse(field, True)
    if min(abs(stress) for stress in observed) <= 1.e-7 or observed[0] * observed[1] >= 0.:
        raise ValueError("Две пробы должны различимо находиться по разные стороны знаковой границы.")
    if observed[0] * initial <= 0.:
        raise ValueError("Первое поле должно находиться на входящей стороне.")

    relative_accuracy, = struct.unpack("<d", (case / "LambdaAccuracy.bin").read_bytes())
    proof = REPLAY["verify_sequence"](model, np.vstack((prefix_fields, fields)), np.vstack((prefix_trace, trace)),
                                     relative_accuracy, len(prefix_fields), output)
    return dict(point=point, station=side, principal=principal, initial_MPa=initial, incoming_MPa=observed[0],
                outgoing_MPa=observed[1], lambda_before=trace[0, 1], lambda_after=trace[1, 1], history=proof)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    for name in ("case", "fixture", "prefix", "transition", "out"):
        parser.add_argument("--" + name, type=Path, required=True)
    args = parser.parse_args()
    args.out.mkdir(exist_ok=False)
    result = verify(args.case, args.fixture, args.prefix, args.transition, args.out)
    text = json.dumps(result, indent=2, allow_nan=False)
    (args.out / "Proof.json").write_text(text + "\n", encoding="utf-8")
    print(text)
