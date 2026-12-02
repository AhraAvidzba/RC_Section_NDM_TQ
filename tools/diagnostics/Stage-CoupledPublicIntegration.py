"""Собирает проверяемую копию публичной книги из её собственных листов и квалифицированных рабочих VBA-компонентов."""
import argparse
import hashlib
import json
from pathlib import Path
import re
from runpy import run_path
import shutil
from zipfile import ZipFile


ROOT=Path(__file__).resolve().parents[2]
BASE=Path("D:/CodexScratch/RC_Section_NDM_TQ")
LAB=BASE/"Gate1947ASDPublicIntegration_20261201"
PUBLIC=ROOT/"workbook/output/RC_Section_NDM.xlsm"
BOOK=Path("docs/regression/Diagnostic.xlsm")
HIST=BASE/"Gate1930ASDNativeSafeMerge_20261130"
PEAK=BASE/"Gate1932ASDPeakLinearization_20261130"
SPATIAL=BASE/"Gate1941ASDSpatialPeakCold_20261201"
FINITE=BASE/"Check1945ASDFiniteInputs_20261201"
CHECKED=BASE/"Gate1946ASDValidatedPeak_20261201"
WORK=ROOT/"tmp/material-consistency"
TOOLS=Path(__file__).resolve().parent
REPORT=ROOT/"docs/reports/Coupled6DPublicIntegration_2026-12-01.json"


def sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest().upper()


def write(path,data):
    path.write_text(json.dumps(data,ensure_ascii=False,indent=2)+"\n",encoding="utf-8-sig")


def sources():
    api,body,read=run_path(str(WORK/"Inspect-TestResolutionVBA.py"))["TestHelpers"](ROOT)
    canonical=run_path(str(WORK/"Inspect-TestASDSourceMerge.py"))["TestCanonicalVBANumbers"]
    def normalized(text,name):
        return canonical(body(text,name)[0])
    def mods(path):
        with ZipFile(path) as z:
            return read(api["TestContainer"](z.read("xl/vbaProject.bin")))[1]
    pin=json.loads((ROOT/"docs/reports/Coupled6DSettingsParity_2026-12-01.json").read_bytes())["workbooks"]["public"]["sha256"]
    assert sha(PUBLIC)==pin.upper()
    assert sha(CHECKED/BOOK)=="EC378595C04E49A3EA57F2516BE9FA8C07B5FE461D06C7458F0B226FEFC616DF"
    assert sha(FINITE/BOOK)=="5B529CCE61C56D44F7FCD5C2792CC8B910A576B7E41B387CDFA49DBEF4DF35DD"
    before,verified=mods(PUBLIC),mods(CHECKED/BOOK)
    mapped=json.loads((HIST/"SourceMergeCandidate.json").read_bytes())["components"]
    workfiles={p.stem:p for p in (ROOT/"src").rglob("*") if p.suffix in (".bas",".cls")}
    paths={k:ROOT/v["destination"] for k,v in mapped.items()}
    for k,data in mapped.items():
        if data["current_source_SHA256"]:
            assert sha(paths[k])==data["current_source_SHA256"],("changed working file",k)
        else:
            assert not paths[k].exists(),("unmerged local component",k)
    selected={}
    origins={}
    for key in mapped:
        selected[key]=HIST/"src"/paths[key].name
        origins[key]="1930"
    for directory in (PEAK,SPATIAL,CHECKED):
        for path in (directory/"src").rglob("*"):
            if path.suffix not in (".bas",".cls"):
                continue
            k=path.stem
            if k not in paths:
                paths[k]=workfiles[k]
            selected[k]=path
            origins[k]=directory.name
    missing=verified.keys()-before.keys()
    excluded=sorted(k for k in missing if k.endswith("Test") or k.startswith("modTest"))
    assert len(excluded)==9 and len(missing)==22 and not before.keys()-verified.keys()
    relevant=set(mapped)|{k for k in missing if k not in excluded}|{"CStrengthResult"}
    for k in sorted(relevant-selected.keys()):
        selected[k]=workfiles[k]
        paths[k]=workfiles[k]
        origins[k]="working"
    assert set(selected)==relevant,(set(selected)-relevant,relevant-set(selected))
    texts={k:p.read_text("utf-8-sig") for k,p in selected.items()}
    for k,text in texts.items():
        assert normalized(text,k)==normalized(verified[k],k),("diff vs verified",k)
    finite=run_path(str(TOOLS/"Prepare-CoupledFiniteInputs.py"))
    for k in finite["NAMES"]:
        if k not in texts:
            paths[k]=workfiles[k]
            texts[k]=workfiles[k].read_text("utf-8-sig")
            origins[k]="working"
    finite["TestChange"](texts)
    for k in finite["NAMES"]:
        expected,=(FINITE/"src").glob(k+".*")
        # Сравнение исполняемых строк сохраняет исходные комментарии рабочего файла.
        def executable(t):
            return normalized(re.sub(r"(?m)^[ \t]*'[^\n]*\n","",t),k)
        assert executable(texts[k])==executable(expected.read_text("utf-8-sig")),("finite method merge",k)
        origins[k]+="+1945"
    # Регистрацию лабораторных приёмников оставляем в частных книгах. Остаточные
    # диагностические методы в рабочих классах остаются доступными существующим тестам.
    continuation="CCoupledDeformationContinuation"
    t=texts[continuation]
    index=t.index("Private Function TestNeighborhoodPath(")
    comment=t.rfind("\n' ",0,index)
    assert "TestSpatialPeakNeighborhoods" in t[index:] and t[comment+1:index].startswith("'")
    assert not re.search(r"(?im)^(?:Private|Public|Friend) (?:Sub|Function) (?!Test)",t[index:])
    texts[continuation]=t[:comment].rstrip()+"\n"
    profile='    details = details & " | " & mSolver.TestPerformanceDetails\n'
    assert texts[continuation].count(profile)==1
    texts[continuation]=texts[continuation].replace(profile,"")
    solver="CCoupledNewtonSolver"
    old="TestSpatialMaterialUtilization"
    assert texts[solver].count(old)==2
    texts[solver]=texts[solver].replace(old,"ReadSpatialMaterialUtilization")
    for k,t in texts.items():
        assert not any(re.search(r"\b"+block+r"\b",t,re.I) for block in excluded),(k,"lab-only module dependency")
    delta={k:str(v.relative_to(ROOT)) for k,v in paths.items()}
    for k in before.keys()&verified.keys()-texts.keys():
        if k.startswith("modTest") or k.endswith("Test"):
            continue
        assert before[k].casefold()==verified[k].casefold() or normalized(before[k],k)==normalized(verified[k],k),k
    return texts,delta,dict(source_sha=sha(PUBLIC),checked_sha=sha(CHECKED/BOOK),finite_sha=sha(FINITE/BOOK),
        original_components=len(before),checked_components=len(verified),new_working_components=sorted(missing-set(excluded)),
        excluded_lab_modules=excluded,origins=origins,destinations=delta),mods,normalized


def stage():
    texts,paths,proof,_,_=sources()
    LAB.mkdir(exist_ok=False)
    for sub in ("tests","Temp","Before","Native","docs/regression","workbook/output"):
        (LAB/sub).mkdir(parents=True)
    for name in (BOOK,"Before/RC_Section_NDM.xlsm","workbook/output/RC_Section_NDM.xlsm"):
        shutil.copyfile(PUBLIC,LAB/name)
    for name,t in texts.items():
        target=LAB/paths[name]
        target.parent.mkdir(parents=True,exist_ok=True)
        target.write_text(t,encoding="utf-8-sig",newline="\r\n")
    shutil.copyfile(Path(__file__).with_name('Guard-IsolatedOffice.ps1'), LAB/"Guard-IsolatedOffice.ps1")
    shutil.copytree(CHECKED/"tools",LAB/"tools",ignore=shutil.ignore_patterns("__pycache__"))
    compiler=(CHECKED/"Compile-TestASDAutoRuntime.ps1").read_text("utf-8-sig")
    names="-ModuleNames @("+",".join("'"+k+"'" for k in sorted(texts))+")"
    compiler,n=re.subn(r"-ModuleNames @\([^\n]*?\)",names,compiler)
    assert n==1
    (LAB/"Compile-TestASDAutoRuntime.ps1").write_text(compiler,encoding="utf-8-sig",newline="\r\n")
    write(LAB/"ParentCodeUpdate.json",{"WorkbookSHA256":sha(PUBLIC)})
    write(LAB/"Preparation.json",dict(inventory=proof,inputs={str(p.relative_to(LAB)):sha(p) for p in (LAB/"src").rglob("*") if p.is_file()}))


def verify():
    texts,_,details,mods,norm=sources()
    before,actual=mods(PUBLIC),mods(LAB/BOOK)
    assert set(actual)==set(before)|set(texts)
    for k in actual:
        if k in texts:
            assert norm(actual[k],k)==norm(texts[k],k),("imported",k)
        elif actual[k]!=before[k]:
            assert actual[k].lower()==before[k].lower(),("protected",k)
            literals=r'"(?:""|[^"\r\n])*"'
            assert re.findall(literals,actual[k])==re.findall(literals,before[k]),k
    proof=json.loads((LAB/"docs/regression/CodeUpdate.json").read_bytes())
    assert proof["Compiled"] and json.loads((LAB/"CompileVariableOrderClosure.json").read_bytes())["State"]=="Absent"
    details.update(compiled_source_sha=proof["WorkbookSHA256"],actual_components=len(actual),staged_components=len(texts))
    write(REPORT,details)


def package():
    import ctypes
    settings=run_path(str(TOOLS/"Test-CoupledSettingsParity.py"))
    source=LAB/"workbook/output/RC_Section_NDM.xlsm"
    closure=json.loads((LAB/"SettingsMigrationClosure.json").read_bytes())
    assert closure["Saved"]
    # The driver may still see COM proxies while its own PowerShell is exiting.
    # Opening the saved workbook for repair is permitted only after its owner exited.
    kernel=ctypes.windll.kernel32
    kernel.OpenProcess.restype=ctypes.c_void_p
    handle=kernel.OpenProcess(0x101000,False,closure["PID"])
    if handle:
        handle=ctypes.c_void_p(handle)
        try:
            assert kernel.WaitForSingleObject(handle,0)==0,("migration process is still running",closure["PID"])
        finally:
            kernel.CloseHandle(handle)
    with ZipFile(source) as book:
        raw=book.read("xl/workbook.xml")
        restored,n=re.subn(rb'(<definedName name=")(Print_Area|_FilterDatabase)(")',rb'\1_xlnm.\2\3',raw)
        if n:
            assert sha(source)==closure["SHA256"]
            repaired=LAB/"Temp/RestoredNames.xlsm"
            with ZipFile(repaired,"x") as new:
                for entry in book.infolist():
                    new.writestr(entry,restored if entry.filename=="xl/workbook.xml" else book.read(entry))
    if n:
        repaired.replace(source)
    orig=settings["TestReadBook"](PUBLIC)
    target=settings["TestReadBook"](source)
    donor=settings["TestReadBook"](PEAK/BOOK)
    assert list(orig[0])==list(target[0])==list(donor[0])
    assert target[0]==donor[0] and target[2]==donor[2] and target[3]==donor[3]
    for k,v in orig[0].items():
        assert not settings["TestDifferences"](v,target[0][k]),k
    expected=dict(orig[1])
    expected["","rngSystemSettings"]="Config!$A$3:$E$162"
    expected["2","_xlnm.Print_Area"]="Справка!$A$1:$F$1925"
    assert expected==target[1],set(expected.items())^set(target[1].items())
    with ZipFile(source) as book,ZipFile(LAB/BOOK) as code:
        assert not any("externallinks/" in k.lower() for k in book.namelist())
        before_code,after_code=code.read("xl/vbaProject.bin"),book.read("xl/vbaProject.bin")
    api,_,read=run_path(str(WORK/"Inspect-TestResolutionVBA.py"))["TestHelpers"](ROOT)
    original_modules=read(api["TestContainer"](before_code))[1]
    saved_modules=read(api["TestContainer"](after_code))[1]
    assert saved_modules==original_modules and len(saved_modules)==273
    schema=settings["TestSchema"](target,LAB/"tools/build_workbook")
    assert len(schema["worksheet_defaults"])==len(schema["catalog_defaults"])==len(schema["help_targets"])==6
    assert all(v["direct_list"] and v["catalog_matches"] for v in schema["validation"].values())
    result=json.loads(REPORT.read_bytes())
    result.update(saved_workbook_sha=sha(source),data_schema=schema,source_sheet_counts={k:len(v) for k,v in orig[0].items()},
          additional_sheet_cells={k:len(target[0][k])-len(v) for k,v in orig[0].items()},
          existing_cells_and_formulas_equal=True,existing_validations_equal=True,existing_names_equal_except_settings_and_new_help_print_area=True,
          no_external_links=True,migration_owner_confirmed_absent=True,owner_pid=closure["PID"],all_273_saved_component_sources_equal=True)
    build_paths=["tools/build_workbook/"+k for k in ("SettingsCatalog.ps1","WorkbookLayout.json")]
    manifest={}
    for rel in [*result["destinations"].values(),*build_paths,"workbook/output/RC_Section_NDM.xlsm"]:
        rel=Path(rel)
        original=ROOT/rel
        staged=LAB/rel
        manifest[rel.as_posix()]=dict(original_sha=sha(original) if original.exists() else None,
                                       staged_sha=sha(staged),source=str(staged))
    result["transfer_manifest"]=manifest
    write(REPORT,result)


def delivery_stage():
    info=json.loads(REPORT.read_bytes())
    source=LAB/"workbook/output/RC_Section_NDM.xlsm"
    assert sha(source)==info["saved_workbook_sha"]
    dump=Path("workbook/output/VBA_All_Code.txt")
    shutil.copyfile(ROOT/dump,LAB/"Before"/dump.name)
    (LAB/"docs/regression/Audit03").mkdir(exist_ok=True)
    demo=BASE/"UserDemo1947_NMTQ_20261201"/"Trial01"
    demo.mkdir(parents=True,exist_ok=False)
    original_plan=BASE/"UserDemo1946_NMTQ_20261201/Trial01/Input.json"
    plan=json.loads(original_plan.read_bytes())
    assert not plan["prepared"]
    plan.update(source_sha256=sha(source),working_source=str(source),working_source_sha=sha(source))
    write(demo/"Input.json",plan)
    shutil.copyfile(source,demo/"RC_Section_NDM_NMTQ_Demo.xlsm")
    driver=(WORK/"TestUserNMTQ1941.ps1").read_text("utf-8-sig")
    assert driver.count("UserDemo(1941|1946)_NMTQ")==1
    (demo.parent/"Run.ps1").write_text(driver.replace("UserDemo(1941|1946)_NMTQ","UserDemo1947_NMTQ"),encoding="utf-8-sig",newline="\r\n")


def dump_proof(source,dump):
    api,_,read=run_path(str(WORK/"Inspect-TestResolutionVBA.py"))["TestHelpers"](ROOT)
    with ZipFile(source) as book:
        modules=read(api["TestContainer"](book.read("xl/vbaProject.bin")))[1]
    text=dump.read_text("utf-8-sig")
    header=r"(?m)^={100}\nCOMPONENT: ([^\n]+)\nTYPE: (\d+)\nLINES: (\d+)\n={100}\n"
    records=list(re.finditer(header,text))
    assert len(records)==len(modules)==273 and {k[1] for k in records}==set(modules)
    for i,rec in enumerate(records):
        body=text[rec.end():records[i+1].start() if i+1<len(records) else None].strip()
        stored=re.sub(r"(?m)^Attribute [^\n]*\n?","",modules[rec[1]].replace("\r\n","\n")).strip()
        assert body==stored,rec[1]


def complete():
    info=json.loads(REPORT.read_bytes())
    source=LAB/"workbook/output/RC_Section_NDM.xlsm"
    assert sha(source)==info["saved_workbook_sha"]
    dump=Path("workbook/output/VBA_All_Code.txt")
    evidence=LAB/"docs/regression/Audit03/VBA_All_Code.txt"
    dump_proof(source,evidence)
    shutil.copyfile(evidence,LAB/dump)
    info["transfer_manifest"][dump.as_posix()]=dict(original_sha=sha(ROOT/dump),staged_sha=sha(LAB/dump),source=str(LAB/dump))
    ui=LAB/"Native/DropdownsTrial07.json"
    selectors=json.loads(ui.read_bytes())
    assert selectors["Passed"] and selectors["OwnerAbsent"] and selectors["BookUnchanged"] and selectors["SourceSHA256"]==sha(source)
    for row,expected in zip(selectors["Rows"],(["Yes","No"],["User","Auto"])):
        assert row["Restored"] and [v["ReadBack"] for v in row["MenuSelections"]]==expected
        assert all(v["Validation"] and v["PopupClass"]=="EXCEL:" for v in row["MenuSelections"])
        assert [v["Accepted"] for v in row["Api"]]==[True,True,False,False,False]
    for path in (LAB/"Before/RC_Section_NDM.xlsm",LAB/"Before/VBA_All_Code.txt"):
        assert sha(path)==sha(ROOT/"workbook/output"/path.name)
    demo=BASE/"UserDemo1947_NMTQ_20261201/Trial01"
    reference=BASE/"UserDemo1946_NMTQ_20261201/Trial01"
    case=json.loads((demo/"Reopened.json").read_bytes())
    previous=json.loads((reference/"Reopened.json").read_bytes())
    assert case["SourceSHA"]==sha(source) and case["ReadOnly"] and case["Summary"]==previous["Summary"]
    assert all(case[k]==previous[k] for k in ("SpatialRows","MaxAbsWarp","SelectedState","SelectedQuantity","CADButtons","Protection"))
    assert [v[1:] for v in case["Sample"]]==[v[1:] for v in previous["Sample"]]
    proof_files=[ui,*sorted(ui.parent.glob("DropdownsTrial07_*.png"))]
    assert len(proof_files)==5
    for name in ("Owner.json","Click.json","Reopened.json","Closure.json","Geometry.txt","RC_Section_NDM_execution_report.txt"):
        proof_files.append(demo/name)
    with ZipFile(ROOT/"docs/regression/Coupled6D/PublicIntegration1947Native_20261201.zip","w") as archive:
        for path in proof_files:
            archive.write(path,path.name)
    closure=json.loads((demo/"Closure.json").read_bytes())
    assert closure["Absent"]
    info.update(dump_identical_to_all_273_saved_component_sources=True,dump_sha=sha(LAB/dump),
        backups={p.name:str(p) for p in (LAB/"Before/RC_Section_NDM.xlsm",LAB/"Before/VBA_All_Code.txt")},
        dropdowns=dict(rows=selectors["Rows"],owner_absent=True,visually_checked_popup_items=[["Yes","No"],["User","Auto"]]),
        ordinary_run=dict(button_seconds=case["ButtonSeconds"],reserve=case["Summary"][-1][17],
            summary_and_forces_equal_1946=True,reported_comment=case["Summary"][-1][2],rows=case["SpatialRows"],
            field_samples_equal_except_timestamps=True,read_only_reopen=True,closed=closure,output=str(demo/"RC_Section_NDM_NMTQ_Demo.xlsm")),
        source_compile_elapsed_files_s=(LAB/"CompileVariableOrderClosure.json").stat().st_mtime-(LAB/"CompileVariableOrder.log").stat().st_ctime,
        output_file=str(source),dump_file=str(LAB/dump))
    write(REPORT,info)
    write(LAB/"DeliveryManifest.json",info)


if __name__=="__main__":
    arg=argparse.ArgumentParser(description=__doc__)
    arg.add_argument("phase",choices=["inspect","stage","verify","package","delivery-stage","complete"])
    args=arg.parse_args()
    if args.phase=="inspect":
        t,p,meta,_,_=sources()
        print(len(t),meta["new_working_components"])
    else:
        {"stage":stage,"verify":verify,"package":package,"delivery-stage":delivery_stage,"complete":complete}[args.phase]()
