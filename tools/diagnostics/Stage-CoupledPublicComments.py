"""Уточняет шапки пространственных методов без изменения исполняемого проекта Gate1947."""
import argparse
import json
from pathlib import Path
import re
from runpy import run_path
import shutil
from zipfile import ZipFile


LIB=run_path(str(Path(__file__).with_name("Stage-CoupledPublicIntegration.py")))
ROOT,BASE,ORIGINAL,BOOK,sha,write,WORK=[LIB[k] for k in ("ROOT","BASE","LAB","BOOK","sha","write","WORK")]
LAB=BASE/"Rev1947ASDPublicComments_20261201"
DEST=Path("workbook/output/RC_Section_NDM.xlsm")
DUMP=Path("workbook/output/VBA_All_Code.txt")
FILES=["CCoupledDeformationContinuation","CCoupledNewtonSolver"]
REPORT=ROOT/"docs/reports/Coupled6DPublicComments_2026-12-01.json"


def executable(code):
    return [s for s in code.replace("\r\n","\n").splitlines() if s.strip() and not s.lstrip().startswith("'")]


def edited():
    m=json.loads((ORIGINAL/"DeliveryManifest.json").read_bytes())
    assert m["saved_workbook_sha"]==sha(ORIGINAL/DEST)=="756478DA29A01AC3CB04D0AEBD4629988035090DA6C8461438E4F40663231805"
    texts={}
    headers={
        "UsesCombinedSpatialLoads": ["Выбирает пространственную секущую для совместного действия продольных усилий и кручения или поперечного сдвига.",
                                     "Учитывает как постоянную, так и масштабируемую часть выбранного пути нагрузки."],
        "VerifySpatialFirstPeak": ["Повторяет ветвь от общей принятой истории с двумя размерами шага.",
                                   "Сопоставляет окрестности вершин и проверяет спад с учётом погрешности множителя нагрузки."],
        "SpatialPeakPass": ["Прослеживает отдельную историю материала с заданным шагом до различимого первого пика и подтверждённого спада.",
                            "Для оценки высоты пика сохраняет поля и множители двух соседних равновесий."],
        "PeakArcLengths": ["Суммирует среднеквадратичные расстояния между принятыми полями от общего исходного состояния до правого соседа вершины."],
        "SamePeakPrefix": ["Сверяет все предшествующие поля, доли постоянной нагрузки и множители обоих проходов до их разделения."],
        "PeakSegmentField": ["Линейно интерполирует поле между соседними узлами для геометрического сопоставления двух проходов."],
        "SameSpatialPeakNeighborhood": ["Проверяет, что соседние равновесия двух проходов ограничивают одну и ту же вершину.",
                                         "Сопоставляет длины участков и расхождение интерполированных полей на общей части ветви."],
        "ReadSpatialMaterialUtilization": ["На трёх продольных станциях находит наибольшие отношения деформаций к активным ограничениям.",
                                           "Возвращает точку и вид определяющего ограничения и отдельно наибольшее использование стали."],
        "SpatialPeakStrictState": ["Подтверждает локальное равновесие пространственной пробы с допуском 0.000001 МПа по уравнениям и шести усилиям.",
                                   "Проверяет условие управления, кинематические связи и допустимость материалов на трёх станциях."],
    }
    found=set()
    for k in FILES:
        path=Path(m["destinations"][k])
        before=(ORIGINAL/path).read_text("utf-8-sig")
        after=before
        for name,lines in headers.items():
            declaration=re.search(r"(?m)^(?:Friend|Private) (?:Sub|Function) "+name+r"\b",after)
            if not declaration:
                continue
            start=declaration.start()
            comment=re.search(r"(?m)(?:^'[^\n]*\n)+\Z",after[:start])
            if comment:
                start=comment.start()
            after=after[:start]+''.join("' "+s+"\n" for s in lines)+after[declaration.start():]
            found.add(name)
        assert executable(after)==executable(before),k
        after.encode("cp1251")
        texts[k]=(path,after)
    assert found==set(headers)
    return texts,m


def stage(preserve_editor_case=False):
    texts,manifest=edited()
    target_lab=LAB/"ExactEditorCase" if preserve_editor_case else LAB
    target_lab.mkdir(exist_ok=False)
    for sub in ("tests","Temp","Before","Native","docs/regression/Audit03","workbook/output"):
        (target_lab/sub).mkdir(parents=True)
    for path in (BOOK,DEST,"Before/RC_Section_NDM.xlsm"):
        shutil.copyfile(ORIGINAL/DEST,target_lab/path)
    for path,code in texts.values():
        target=target_lab/path
        if preserve_editor_case:
            code=re.sub(r'"(?:""|[^"\n])*"|\'[^\n]*|\bradius\b',
                        lambda m:"Radius" if m[0].lower()=="radius" else m[0],code,flags=re.I)
        target.parent.mkdir(parents=True,exist_ok=True)
        target.write_text(code,encoding="utf-8-sig",newline="\r\n")
    shutil.copyfile(Path(__file__).with_name('Guard-IsolatedOffice.ps1'), target_lab/"Guard-IsolatedOffice.ps1")
    shutil.copytree(ORIGINAL/"tools",target_lab/"tools",ignore=shutil.ignore_patterns("__pycache__"))
    src=(ORIGINAL/"Compile-TestASDAutoRuntime.ps1").read_text("utf-8-sig")
    compiler,n=re.subn(r"-ModuleNames @\([^\n]*?\)","-ModuleNames @('CCoupledDeformationContinuation','CCoupledNewtonSolver')",src)
    assert n==1
    (target_lab/"Compile-TestASDAutoRuntime.ps1").write_text(compiler,encoding="utf-8-sig",newline="\r\n")
    write(target_lab/"ParentCodeUpdate.json",{"WorkbookSHA256":sha(ORIGINAL/DEST)})
    write(target_lab/"Preparation.json",dict(inputs={str(p.relative_to(target_lab)):sha(p) for p in (target_lab/"src").rglob("*") if p.is_file()}))


def verify():
    texts,manifest=edited()
    compiler=LAB/"ExactEditorCase"
    proof=json.loads((compiler/"docs/regression/CodeUpdate.json").read_bytes())
    assert proof["Compiled"] and sha(compiler/BOOK)==proof["WorkbookSHA256"]
    assert json.loads((compiler/"CompileVariableOrderClosure.json").read_bytes())["State"]=="Absent"
    api,body,read=run_path(str(WORK/"Inspect-TestResolutionVBA.py"))["TestHelpers"](ROOT)
    def mods(path):
        with ZipFile(path) as book:
            return read(api["TestContainer"](book.read("xl/vbaProject.bin")))[1]
    original,compiled=mods(ORIGINAL/DEST),mods(compiler/BOOK)
    assert original.keys()==compiled.keys() and len(compiled)==273
    for k in compiled:
        assert executable(compiled[k])==executable(original[k]),k
        if k not in texts:
            assert compiled[k]==original[k],k
        else:
            assert body(compiled[k],k)[0].casefold()==body(texts[k][1],k)[0].casefold(),k
    with ZipFile(compiler/BOOK) as z,ZipFile(LAB/DEST,"w") as new:
        for item in z.infolist():
            raw=z.read(item)
            if item.filename=="xl/workbook.xml":
                raw=re.sub(rb'(<definedName name=")(Print_Area|_FilterDatabase)(")',rb'\1_xlnm.\2\3',raw)
            new.writestr(item,raw)
    check=run_path(str(Path(__file__).with_name("Test-CoupledSettingsParity.py")))["TestReadBook"]
    assert check(LAB/DEST)==check(ORIGINAL/DEST)
    assert mods(LAB/DEST)==compiled
    write(LAB/"Equivalence.json",dict(parent_sha=sha(ORIGINAL/DEST),sha=sha(LAB/DEST),
        all_273_executable_lines_identical=True,other_271_entire_component_sources_identical=True,
        all_sheet_values_formulas_defined_names_links_and_input_validations_identical=True,closed_after_compile=True))


def delivery():
    _,manifest=edited()
    equivalent=json.loads((LAB/"Equivalence.json").read_bytes())
    evidence=LAB/"docs/regression/Audit03/VBA_All_Code.txt"
    LIB["dump_proof"](LAB/DEST,evidence)
    shutil.copyfile(evidence,LAB/DUMP)
    for path in [Path(manifest["destinations"][k]) for k in FILES]+[DEST,DUMP]:
        record=manifest["transfer_manifest"][path.as_posix()]
        record.update(source=str(LAB/path),staged_sha=sha(LAB/path))
    for rel,item in manifest["transfer_manifest"].items():
        assert sha(Path(item["source"]))==item["staged_sha"]
        current=ROOT/rel
        assert (sha(current) if current.exists() else None)==item["original_sha"],rel
    assert len(manifest["transfer_manifest"])==49
    dropdown_file=LAB/"Native/DropdownsTrial02.json"
    dropdown=json.loads(dropdown_file.read_bytes())
    assert dropdown["SourceSHA256"]==sha(LAB/DEST) and dropdown["Passed"] and dropdown["BookUnchanged"] and dropdown["OwnerAbsent"]
    for row,choices in zip(dropdown["Rows"],(["Yes","No"],["User","Auto"])):
        assert row["Restored"] and [entry["ReadBack"] for entry in row["MenuSelections"]]==choices
        assert all(entry["PopupClass"]=="EXCEL:" and entry["Validation"] for entry in row["MenuSelections"])
        assert [entry["Accepted"] for entry in row["Api"]]==[True,True,False,False,False]
    manifest.update(equivalence=equivalent,saved_workbook_sha=sha(LAB/DEST),dump_sha=sha(LAB/DUMP),
        output_file=str(LAB/DEST),dump_file=str(LAB/DUMP),origin_evidence_1947=str(ORIGINAL/"DeliveryManifest.json"),
        native_dropdowns_and_button_run_on_1947=True,actual_dump_273_component_bodies_equal=True,
        final_native_dropdowns=dict(checked_directly=True,restored=True,excel_closed=True,source=str(dropdown_file),sha=sha(dropdown_file)))
    write(LAB/"DeliveryManifest.json",manifest)
    write(REPORT,manifest)


def demo(finish=False):
    root=BASE/"UserDemo1947_NMTQ_20261201"
    original=root/"Trial01"
    fresh=root/"Trial02"
    final_sha=sha(LAB/DEST)
    if not finish:
        fresh.mkdir(exist_ok=False)
        plan=json.loads((original/"Input.json").read_bytes())
        plan.update(source_sha256=final_sha,working_source=str(LAB/DEST),working_source_sha=final_sha)
        write(fresh/"Input.json",plan)
        shutil.copyfile(LAB/DEST,fresh/"RC_Section_NDM_NMTQ_Demo.xlsm")
        return
    result=json.loads((fresh/"Reopened.json").read_bytes())
    base=json.loads((original/"Reopened.json").read_bytes())
    assert result["ReadOnly"] and result["SourceSHA"]==final_sha
    assert all(result[k]==base[k] for k in ("Summary","SpatialRows","MaxAbsWarp","SelectedState","SelectedQuantity","CADButtons","Protection"))
    assert [r[1:] for r in result["Sample"]]==[r[1:] for r in base["Sample"]]
    assert json.loads((fresh/"Closure.json").read_bytes())["Absent"]
    compact=dict(final_book=final_sha,actual_macro=json.loads((fresh/"Click.json").read_bytes()),
        seconds=result["ButtonSeconds"],result=result["Summary"][-1],spatial_rows=result["SpatialRows"],max_abs_warp=result["MaxAbsWarp"],
        equivalent_1947_summary=True,field_samples_equal_except_timestamps=True,read_only_reopen=True,
        closure=json.loads((fresh/"Closure.json").read_bytes()),folder=str(fresh))
    write(ROOT/"docs/reports/Coupled6DPublicCommentsButton_2026-12-01.json",compact)


if __name__=="__main__":
    arg=argparse.ArgumentParser(description=__doc__)
    arg.add_argument("phase",choices=["inspect","stage","case-stage","verify","delivery","demo-stage","demo-finish"])
    args=arg.parse_args()
    if args.phase=="inspect":
        print([str(path) for path,_ in edited()[0].values()])
    else:
        {"stage":stage,"case-stage":lambda:stage(True),"verify":verify,"delivery":delivery,
         "demo-stage":demo,"demo-finish":lambda:demo(True)}[args.phase]()
