"""Isolated acceptance: never modify the checkout's published files."""
import importlib.util
import json
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
from zipfile import ZipFile
from docx import Document

repo=Path(__file__).resolve().parents[1]
source=repo/"编制依据"
with tempfile.TemporaryDirectory() as d:
    root=Path(d)
    for name in ("00_基准库","04_状态","05_工作流"):
        shutil.copytree(source/name,root/"编制依据"/name)
    base=root/"编制依据"
    sys.path.insert(0,str(base/"05_工作流"/"scripts"))
    import lifecycle as a
    src,old=a.current()
    initial=src.read_bytes()
    original=a.load(a.EVID)
    primary=next(x for x in original["items"] if x["id"]=="C008")
    fixtures=[]
    for i in (1,2):
        fixtures.append(dict(primary,id=f"TEST{i}",code=f"HJ999{i}—2099",proposal=f"《测试用条目{i}》（HJ999{i}—2099）"))
    data=dict(original,items=original["items"]+fixtures)
    a.dump(a.EVID,data)
    s=a.load(a.STATE);s["pending_batch"]=None; a.dump(a.STATE,s)
    a.scan("full")
    batch=a.load(a.STATE)["pending_batch"]; folder=a.REV/batch
    m=a.load(folder/a.MID)
    defaults=a.render(batch,m)
    rows={x["id"]:x for x in m["rows"]}
    mixed=defaults.replace(a.line(rows["C008"]),a.line(rows["C008"],"1")).replace(a.line(rows["TEST1"]),a.line(rows["TEST1"],"0"))
    assert a.votes(batch,m,mixed)=={"C008":"1","TEST1":"0","TEST2":""}
    a.write(folder/a.MD,mixed.replace("原依据","篡改"))
    try: a.apply(batch,"V1.5")
    except ValueError: pass
    else: raise AssertionError("changed non-review content accepted")
    assert a.current()[0].read_bytes()==initial
    a.write(folder/a.MD,mixed)
    a.apply(batch,"V1.5")
    dst,v=a.current(); assert v["version"]=="V1.5"
    assert a.vn("V1.10")>a.vn("V1.9")
    archive=a.HIST/old["version"]/batch; assert (archive/src.name).read_bytes()==initial
    assert (archive/a.MD).read_text()==mixed
    assert (archive/src.with_suffix(".md").name).read_text()==a.render_mobile(archive/src.name)
    assert not src.with_suffix(".md").exists()
    assert dst.with_suffix(".md").read_text()==a.render_mobile(dst)
    assert "HJ 1480—2026" in dst.with_suffix(".md").read_text()
    assert "HJ9991" not in dst.with_suffix(".md").read_text()
    assert "HJ9992" not in dst.with_suffix(".md").read_text()
    with ZipFile(archive/src.name) as f, ZipFile(dst) as g:
        assert [n for n in f.namelist() if f.read(n)!=g.read(n)]==[a.DOC]
        assert f.read("word/numbering.xml")==g.read("word/numbering.xml")
    text="\n".join(p.text for p in Document(dst).paragraphs)
    assert "HJ 1480—2026" in text and "HJ9991" not in text and "HJ9992" not in text
    after=a.load(a.STATE)["pending_batch"]
    assert after!=batch
    next_rows=a.load(a.REV/after/a.MID)["rows"]
    assert any(x["id"]=="TEST2" for x in next_rows) and not any(x["id"]=="TEST1" for x in next_rows)
    try: a.apply(batch)
    except ValueError: pass
    else: raise AssertionError("old batch accepted")
    a.scan("incremental")
    assert a.load(a.DB)["baseline_version"]=="V1.5"
    # Exercise replacement/deletion primitives on real styled Word, without publishing.
    row=next(x for x in a.inventory(dst) if x["category_code"]=="1.1.1.1")
    entry=dict(anchor=row["paragraph"],expected=row["text"],op="UPDATE",new=row["text"]+"【测试】")
    modified=root/"changed.docx"; a.build(dst,modified,[entry])
    assert Document(modified).paragraphs[row["paragraph"]].text==entry["new"]
    deleted=root/"deleted.docx"; a.build(dst,deleted,[dict(entry,op="DELETE",new="")])
    assert len(Document(deleted).paragraphs)==len(Document(dst).paragraphs)-1
    # Execute only from a standalone committed review-table change.
    table=a.REV/after/a.MD
    untouched=(base/"04_状态"/"state.json").read_bytes()
    def git(*cmd):
        return subprocess.check_output(["git","-C",str(root),*cmd],text=True).strip()
    git("init","-q");git("config","user.name","Acceptance");git("config","user.email","test@example.invalid")
    git("add","--","编制依据");git("commit","-qm","before")
    rev1=git("rev-parse","HEAD")
    m2=a.load(table.with_name(a.MID)); test2=next(x for x in m2["rows"] if x["id"]=="TEST2")
    a.write(table,table.read_text().replace(a.line(test2),a.line(test2,"0")))
    unwanted=base/"unwanted.txt";unwanted.write_text("unrelated")
    git("add","--",str(table),str(unwanted));git("commit","-qm","invalid combined approval")
    try: a.approved_event(rev1,git("rev-parse","HEAD"))
    except ValueError: pass
    else: raise AssertionError("combined approval accepted")
    assert a.STATE.read_bytes()==untouched
    git("reset","--hard",rev1)
    a.write(table,table.read_text().replace(a.line(test2),a.line(test2,"0")))
    git("add",str(table));git("commit","-qm","only review table")
    a.approved_event(rev1,git("rev-parse","HEAD"))
    assert a.current()[1]["version"]=="V1.5"
print("PASS: 0/1/空白、拒绝篡改、升至V1.5、旧版归档、字号与编号部件不变、下轮识别、重复拒绝和仅审核表触发")
