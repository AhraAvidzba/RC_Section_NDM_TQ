"""Package the two publication manifests, UI, exported sources and the full ordinary-run field table."""
from collections import Counter
import hashlib
import json
from pathlib import Path
import shutil
import struct
import sys
import zlib
from zipfile import ZipFile, ZIP_DEFLATED
from runpy import run_path
from xml.etree import ElementTree as ET

REPO=Path.cwd()
BASE=Path("D:/CodexScratch/RC_Section_NDM_TQ")
GROUP="Coupled6DQuadrature_2026-11-28"
E=REPO/"docs/reports/evidence"/GROUP
DEST=BASE/"WorkspaceData_20261127_CDrive/Evidence"/GROUP/"PublicIntegration1947"
ORIG=BASE/"Gate1947ASDPublicIntegration_20261201"
REV=BASE/"Rev1947ASDPublicComments_20261201"
DEMO=BASE/"UserDemo1947_NMTQ_20261201"
OLD=BASE/"UserDemo1946_NMTQ_20261201"
BOOK="workbook/output/RC_Section_NDM.xlsm";DUMP="workbook/output/VBA_All_Code.txt"
PARENT={"ValidatedPeakAndDispatch":"3551D7B625183D0C1656A535EAC833020B32E011E0243B385766CAF7FC5367E0",
        "BaseDirections1946":"59BF4D42E3DEEE4399E6FC4915D0B78C2247A210BD860FD0B5BB35ADA0F6B895"}
def read(p):return json.loads(p.read_bytes())
def sha(b):return hashlib.sha256(b).hexdigest().upper()
def dig(p):
    with p.open("rb") as f:return hashlib.file_digest(f,"sha256").hexdigest().upper()
def save(p,v):
    with p.open("x",encoding="utf-8",newline="\n") as f:json.dump(v,f,indent=2,ensure_ascii=False);f.write("\n")
def label(p):
    if p.is_relative_to(BASE):return "scratch/"+p.relative_to(BASE).as_posix()
    assert p.is_relative_to(REPO);return "workspace/"+p.relative_to(REPO).as_posix()
def current(rel):
    tag,path=rel.split("/",1);assert tag in ("scratch","workspace")
    return (BASE if tag=="scratch" else REPO)/path
def parent_ok():
    assert DEST.resolve()==(E/DEST.name).resolve()==DEST
    for name,pin in PARENT.items():assert dig(E/name/"Files.json")==pin
def inputs():
    o,r=(read(root/"DeliveryManifest.json") for root in (ORIG,REV))
    assert o["saved_workbook_sha"]=="756478DA29A01AC3CB04D0AEBD4629988035090DA6C8461438E4F40663231805"
    assert o["dump_sha"]=="8887D81124CE6914097EB36434F21C97309FC760FA3E0289E19B107099C6B13A"
    assert dig(REV/"DeliveryManifest.json")=="394AFC6E8481A496E4C4087D4BB16CC1CA611E66CA365A2FD19DA1442C9B1A4D"
    assert r["equivalence"]["parent_sha"]==o["saved_workbook_sha"] and r["equivalence"]["sha"]==r["saved_workbook_sha"]
    assert r["equivalence"]["all_273_executable_lines_identical"] and r["equivalence"]["other_271_entire_component_sources_identical"]
    assert r["actual_dump_273_component_bodies_equal"] and o["dump_identical_to_all_273_saved_component_sources"]
    assert r["equivalence"]["all_sheet_values_formulas_defined_names_links_and_input_validations_identical"]
    sources={};external={}
    def add(p,where=None):assert p.is_file();sources[p]=where
    for root,manifest in ((ORIG,o),(REV,r)):
        assert len(manifest["transfer_manifest"])==49
        for rel,item in manifest["transfer_manifest"].items():
            f=Path(item["source"]);assert dig(f)==item["staged_sha"]
            if rel not in (BOOK,DUMP):add(f)
        for f in ("Compile-TestASDAutoRuntime.ps1","Guard-IsolatedOffice.ps1","Preparation.json","ParentCodeUpdate.json","Run.ndjson",
                  "CompileVariableOrder.log","CompileVariableOrderClosure.json","docs/regression/CodeUpdate.json"):
            add(root/f)
        assert read(root/"CompileVariableOrderClosure.json")["State"]=="Absent"
        assert dig(root/BOOK)==manifest["saved_workbook_sha"] and dig(root/DUMP)==manifest["dump_sha"]
    for f in ("Compile-TestASDAutoRuntime.ps1","Guard-IsolatedOffice.ps1","Preparation.json","ParentCodeUpdate.json","Run.ndjson",
              "CompileVariableOrder.log","CompileVariableOrderClosure.json","docs/regression/CodeUpdate.json"):
        add(REV/"ExactEditorCase"/f)
    assert read(REV/"ExactEditorCase/CompileVariableOrderClosure.json")["State"]=="Absent"
    for p in (REV/"ExactEditorCase/src").rglob("*"):
        if p.is_file():add(p)
    add(REPO/"docs/regression/Coupled6D/PublicIntegration1947Native_20261201.zip")
    dump_proof=run_path(str(REPO/"tools/diagnostics/Stage-CoupledPublicIntegration.py"))["dump_proof"]
    for gate in (ORIG,REV):dump_proof(gate/BOOK,gate/DUMP)
    assert read(ORIG/"Native/DumpClosure.json")["Absent"]
    add(ORIG/"Native/DumpClosure.json")
    add(ORIG/BOOK)
    for rel,item in r["transfer_manifest"].items():assert dig(REPO/rel)==item["staged_sha"],rel
    for rel,k in ((BOOK,"saved_workbook_sha"),(DUMP,"dump_sha")):
        external[rel]={"sha256":r[k],"bytes":(REV/rel).stat().st_size,"staged":label(REV/rel),"repository":rel}
    add(ORIG/"SettingsMigrationClosure.json");assert o["migration_owner_confirmed_absent"]
    add(ORIG/"DeliveryManifest.json","Gate1947/DeliveryManifest.json")
    add(REV/"DeliveryManifest.json","Rev1947/DeliveryManifest.json")
    add(REV/"Equivalence.json","Rev1947/Equivalence.json")
    add(DEMO/"Run.ps1")
    trial=DEMO/"Trial01"; reopened=read(trial/"Reopened.json")
    assert reopened["SourceSHA"]==o["saved_workbook_sha"] and reopened["SpatialRows"]==208 and reopened["ReadOnly"]
    book=trial/"RC_Section_NDM_NMTQ_Demo.xlsm";assert dig(book)==reopened["SavedSHA"]
    assert read(trial/"Closure.json")["Absent"] and read(trial/"Click.json")["OnAction"]=="RunSectionCalculation"
    for p in trial.iterdir():
        if p.is_file() and p.suffix.lower()!=".xlsm":add(p,"OrdinaryRun/"+p.name)
    ui=ORIG/"Native/DropdownsTrial07.json";form=read(ui)
    assert form["Passed"] and form["OwnerAbsent"] and form["BookUnchanged"] and form["SourceSHA256"]==o["saved_workbook_sha"]
    add(ui,"UI/"+ui.name)
    for row,expected in zip(form["Rows"],(["Yes","No"],["User","Auto"]),strict=True):
        assert row["Restored"] and [x["ReadBack"] for x in row["MenuSelections"]]==expected
        assert [x["Accepted"] for x in row["Api"]]==[True,True,False,False,False]
        for x in row["MenuSelections"]:
            assert x["Validation"] and x["PopupClass"]=="EXCEL:"
            p=ui.parent/f"DropdownsTrial07_{row['Row']}_{x['ReadBack']}.png"
            assert p.read_bytes()[:8]==b"\x89PNG\r\n\x1a\n";add(p,"UI/"+p.name)
    revtests=sorted((REV/"Native").glob("DropdownsTrial*.json"))
    passed=[];failed=[];rev_png=0
    for revui in revtests:
        rv=read(revui)
        assert rv["BookUnchanged"] and rv["OwnerAbsent"] and rv["SourceSHA256"]==r["saved_workbook_sha"]
        add(revui,"Rev1947/UI/"+revui.name)
        if rv["Passed"]:
            passed.append(revui.name)
            for row,expected in zip(rv["Rows"],(["Yes","No"],["User","Auto"]),strict=True):
                assert row["Restored"] and [x["ReadBack"] for x in row["MenuSelections"]]==expected
                assert [x["Accepted"] for x in row["Api"]]==[True,True,False,False,False]
                assert all(x["Validation"] and x["PopupClass"]=="EXCEL:" for x in row["MenuSelections"])
        else:failed.append(revui.name)
        for p in revui.parent.glob(revui.stem+"_*.png"):
            assert p.read_bytes()[:8]==b"\x89PNG\r\n\x1a\n"
            add(p,"Rev1947/UI/"+p.name);rev_png+=1
    for p in (ORIG/"Native").glob("DropdownsTrial0*"):
        if p not in sources:add(p)
    for n in ("Stage-CoupledPublicIntegration.py","Stage-CoupledPublicComments.py","Test-CoupledPublicDropdowns.ps1",
              "Update-CoupledPublicSettingsCopy.ps1","Check-UserNMTDemoFields.py","Test-CoupledSettingsParity.py"):
        add(REPO/"tools/diagnostics"/n)
    for n in ("Inspect-TestResolutionVBA.py","Inspect-TestASDSourceMerge.py","TestUserNMTQ1941.ps1"):add(REPO/"tmp/material-consistency"/n)
    parsed=run_path(str(REPO/"tools/diagnostics/Check-UserNMTDemoFields.py"))["TestReadDemoTables"]
    table=parsed(book)["rngNDMCoupledFields"]
    control=parsed(OLD/"Ready/RC_Section_NDM_NMTQ_Demo.xlsm")["rngNDMCoupledFields"]
    assert table["headers"]==control["headers"] and len(table["rows"])==len(control["rows"])==208
    def rows(t):
        return b"".join(json.dumps(v[1:5],ensure_ascii=False,separators=(",",":")).encode()+b"\0"+struct.pack("<5d",*map(float,v[5:])) for v in t["rows"])
    signature=sha(rows(table));assert rows(table)==rows(control)
    with ZipFile(book) as z:
        names=ET.fromstring(z.read("xl/workbook.xml")).findall(".//{*}definedName")
        named=next(x.text for x in names if x.get("name")=="rngNDMCoupledFields")
    assert Counter(row[3] for row in table["rows"])=={"StrengthState":104,"CapacityState":104}
    assert named=="Results!$DW$156" and len(table["headers"])==10
    data=dict(data_reference="Results!$DW$157:$EF$364",table_reference=named,field_control_1946_sha256=dig(OLD/"Ready/RC_Section_NDM_NMTQ_Demo.xlsm"),
        fields_1947_per_state={"StrengthState":104,"CapacityState":104},headers=table["headers"],rows=table["rows"],
        field_payload_excluding_RunID_sha256=signature,all_208_rows_equal_1946_except_RunID=True)
    stats=dict(original_native_test_book_sha256=o["saved_workbook_sha"],original_dump_validated_sha256=o["dump_sha"],
        original_dump_component_count=273,ordinary_run_saved_book_sha256=dig(book),ordinary_source_book_sha256=reopened["SourceSHA"],
        ordinary_button_seconds=reopened["ButtonSeconds"],ordinary_peak=o["ordinary_run"]["reserve"],field_header_anchor=named,field_range="Results!$DW$157:$EF$364",
        field_rows=208,compared_field_values=208*5,field_payload_excluding_RunID_sha256=signature,
        native_dropdown_rows=[x["Row"] for x in form["Rows"]],gate_popup_screenshots=4,rev_popup_screenshots=rev_png,rev_closed_UI_passed=passed,rev_closed_UI_negative=failed,
        rev_compiled_sha256=r["saved_workbook_sha"],rev_dump_sha256=r["dump_sha"],transfer_paths=len(r["transfer_manifest"]),
        executable_components_equal=273,native_UI_confirmed_on=["Gate1947"]+(["Rev1947"] if passed else []),ordinary_field_run_executed_on="Gate1947",
        final_revision_check="Native compilation, 273 component executable equivalence, equal worksheet data and validations, native dump.")
    add(REPO/"docs/reports/Coupled6DPublicCommentsButton_2026-12-01.json","Rev1947/OrdinaryRun/ButtonSummary.json")
    final=DEMO/"Trial02"
    record=read(final/"Reopened.json")
    assert read(final/"Closure.json")["Absent"] and read(final/"Click.json")["OnAction"]=="RunSectionCalculation"
    assert record["SourceSHA"]==r["saved_workbook_sha"] and record["ReadOnly"] and record["SpatialRows"]==208
    assert record["Summary"]==reopened["Summary"]
    fbook=final/"RC_Section_NDM_NMTQ_Demo.xlsm";assert dig(fbook)==record["SavedSHA"]
    for p in final.iterdir():
        if p.is_file() and p.suffix.lower()!=".xlsm":add(p,"Rev1947/OrdinaryRun/"+p.name)
    ft=parsed(fbook)["rngNDMCoupledFields"]
    assert table["headers"]==ft["headers"] and len(ft["rows"])==208 and rows(table)==rows(ft)
    data2=dict(data,headers=ft["headers"],rows=ft["rows"])
    stats.update(ordinary_field_run_executed_on=["Gate1947","Rev1947"],rev_ordinary_seconds=record["ButtonSeconds"],
        rev_ordinary_saved_book_sha256=dig(fbook),rev_ordinary_peak=record["Summary"][-1][17],rev_ordinary_source_book_sha256=record["SourceSHA"],
        all_49_final_repository_artifacts_equal_staged_sha256=True,rev_fields_identical_208_to_reference=True)
    return sources,external,(data,data2),stats

def verify(folder,live):
    manifest=read(folder/"Files.json");closed=read(folder/"Verification.json")
    assert dig(folder/"Files.json")==closed["manifest_sha256"]
    archive=folder/"Sources.zip";meta=manifest["archive"]
    assert dig(archive)==meta["sha256"] and archive.stat().st_size==meta["bytes"]
    assert f"{zlib.crc32(archive.read_bytes()):08X}"==meta["crc32"]
    with ZipFile(archive) as z:
        assert z.testzip() is None
        for row in manifest["files"]:
            if row["container"]=="Sources.zip":
                raw=z.read(row["entry"]);assert z.getinfo(row["entry"]).CRC==zlib.crc32(raw)
            else:raw=(folder/row["entry"]).read_bytes()
            assert len(raw)==row["bytes"] and sha(raw)==row["sha256"]
            if live:assert dig(current(row["path"]))==row["sha256"]
    for row in manifest["generated"]:
        path=folder/row["file"];assert dig(path)==row["sha256"] and path.stat().st_size==row["bytes"]
    if live:
        for rel,x in manifest["external_final_repository_artifacts"].items():
            assert dig(current(x["staged"]))==x["sha256"]==dig(REPO/rel)
    return dict(manifest_sha256=dig(folder/"Files.json"),verification_sha256=dig(folder/"Verification.json"),
        total_files=len(manifest["files"]),zip_bytes=archive.stat().st_size,live=live)
def package():
    parent_ok();sources,external,table,stats=inputs()
    new=DEST.with_name(DEST.name+".assembling");assert not new.exists() and not DEST.exists()
    new.mkdir()
    entries=[];payloads=set()
    with ZipFile(new/"Sources.zip","x",compression=ZIP_DEFLATED,compresslevel=6) as z:
        for p,loose in sorted(sources.items()):
            raw=p.read_bytes();h=sha(raw);entry=loose or "Payload/"+h
            if loose:
                out=new/loose;out.parent.mkdir(parents=True,exist_ok=True);out.write_bytes(raw)
            elif h not in payloads:z.writestr(entry,raw);payloads.add(h)
            entries.append(dict(path=label(p),sha256=h,bytes=len(raw),entry=entry,container="directory" if loose else "Sources.zip"))
    save(new/"OrdinaryRun/All208Fields.json",table[0]);save(new/"Rev1947/OrdinaryRun/All208Fields.json",table[1])
    shutil.copyfile(Path(__file__),new/"Reproduce.py")
    computed=[dict(file=f,sha256=dig(new/f),bytes=(new/f).stat().st_size) for f in ("OrdinaryRun/All208Fields.json","Rev1947/OrdinaryRun/All208Fields.json","Reproduce.py")]
    blob=(new/"Sources.zip").read_bytes()
    save(new/"Files.json",dict(files=entries,generated=computed,archive=dict(file="Sources.zip",sha256=sha(blob),bytes=len(blob),
        crc32=f"{zlib.crc32(blob):08X}"),external_final_repository_artifacts=external,parent_manifests_SHA256=PARENT,
        scope=stats,canonical_final_sources="Rev1947/DeliveryManifest.json",initial_ui_and_run_sources="Gate1947/DeliveryManifest.json"))
    save(new/"Verification.json",dict(manifest_sha256=dig(new/"Files.json"),source_paths=len(sources),
        archived_source_files=len(payloads),complete_field_table_sha256=computed[0]["sha256"],stats=stats))
    verify(new,True);assert not DEST.exists();new.rename(DEST);print(json.dumps(verify(DEST,True)))
if __name__=="__main__":
    parent_ok();phase=sys.argv[1]
    if phase=="package":package()
    elif phase=="inspect":
        s,e,t,d=inputs();print(json.dumps(dict(sources=len(s),stats=d)))
    else:
        assert phase in ("verify","compare-sources");print(json.dumps(verify(DEST,phase=="compare-sources")))

