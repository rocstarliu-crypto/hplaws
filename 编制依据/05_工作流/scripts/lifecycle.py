"""编制依据：正式版本、逐条审核、校验发布与归档。"""
import argparse, hashlib, json, os, re, tempfile
from copy import deepcopy
from datetime import datetime, timezone
from pathlib import Path
from urllib.parse import urlsplit
from zipfile import ZipFile
from docx import Document
from docx.oxml.ns import qn
from lxml import etree
from basis_workflow import extract_docx_items
from mobile_md import render_mobile

R=Path(__file__).resolve().parents[2]
BASE=R/"00_基准库"; CUR=BASE/"CURRENT.json"; REV=R/"01_待审核"
STATUS=R/"04_状态"; STATE=STATUS/"state.json"; HIST=R/"06_历史版本"
DB=R/"03_数据库"/"basis_library.json"; EVID=R/"05_工作流"/"verified_changes.json"
MID="候选清单.json"; MD="审核表.md"; DOC="word/document.xml"
BATCH=re.compile(r"\d{8}T\d{12}Z_(?:incremental|full)")
OPS={"ADD":"新增","DELETE":"删除","UPDATE":"替换","ERRATA":"勘误"}
TABLE="| 编号 | 操作 | 原依据 | 拟改依据 | 官方链接 | 备注 | 审核（仅填 1 执行） |\n| --- | --- | --- | --- | --- | --- | --- |"
MANUAL=re.compile(r"^\s*(?:[（(][0-9一二三四五六七八九十]+[）)]|\d+[、．.]|[①-⑳])")
def load(p): return json.loads(p.read_text(encoding="utf8"))
def digest(data): return hashlib.sha256(data).hexdigest()
def write(p,data):
    p.parent.mkdir(parents=True,exist_ok=True)
    if isinstance(data,bytes): p.write_bytes(data)
    else: p.write_text(data,encoding="utf8")
def dump(p,x): write(p,json.dumps(x,ensure_ascii=False,indent=2)+"\n")
def now(): return datetime.now(timezone.utc)
def vn(v):
    m=re.fullmatch(r"V(0|[1-9]\d*)\.(0|[1-9]\d*)",v)
    if not m: raise ValueError("版本号必须为 V主号.小号")
    return tuple(map(int,m.groups()))
def current():
    info=load(CUR); v=info["version"]; vn(v)
    if info["file"]!=f"环评编制依据_{v}.docx": raise ValueError("正式版本号与文件名不一致")
    p=BASE/info["file"]
    if p.is_symlink() or digest(p.read_bytes())!=info["sha256"]: raise ValueError("正式 Word 校验失败")
    return p,info
def sync_mobile(src,info):
    md=src.with_suffix(".md")
    write(md,render_mobile(src))
    write(BASE/"README.md",
          f"# 正式基准\n\n当前版本：**{info['version']}**。\n\n"
          f"[手机阅读 Markdown]({md.name}) · [下载正式 Word]({src.name}) · [版本登记](CURRENT.json)\n\n"
          "Word 是唯一正式正文。Markdown 从同版 Word 自动生成，只阅读，不单独编辑。"
          "彩色标注、样式和分页以 Word 为准。\n")
    return md
def inventory(src):
    items=extract_docx_items(src)
    stack=[]; lookup={}
    # Word 的标题顺序是唯一分类顺序，TOC 只辅助定位分类号。
    for n,p in enumerate(Document(src).paragraphs):
        m=re.fullmatch(r"Heading (\d+)",p.style.name)
        if m and p.text.strip():
            k=int(m[1]); stack=[x for x in stack if x[0]<k]+[(k,p.text.strip())]
        lookup[n]=[x[1] for x in stack]
    for x in items: x["category_path"]=lookup[x["paragraph"]]
    return items
def candidates(items,st):
    rows=[]; data=load(EVID)["items"]
    if len({x["id"] for x in data})!=len(data): raise ValueError("候选编号重复")
    for x in data:
        key=digest(json.dumps(x,sort_keys=True,ensure_ascii=False).encode())
        if key in st.get("handled_evidence",{}): continue
        op=x["status"]
        if op not in OPS: raise ValueError("未知操作")
        cat=[i for i in items if i["category_code"]==x["category_code"] and i["category"]==x["category_name"]]
        paths={tuple(i["category_path"]) for i in cat}
        matches=[i for i in cat if x.get("match_text") and x["match_text"] in i["text"]]
        final=x.get("new_text","") or (x.get("proposal","") if op=="ADD" else "")
        if op=="ADD" and any((x.get("code") and re.sub(r"[\s—–-]","",x["code"]) in re.sub(r"[\s—–-]","",i["text"]))
                            or (final and i["text"]==final) for i in items): continue
        if len(matches)==1 and matches[0]["text"]==final: continue
        why=[]; u=urlsplit(x["source_url"])
        if not cat or len(paths)!=1: why.append("原分类未唯一定位")
        if op!="ADD" and len(matches)!=1: why.append("原依据未唯一定位")
        if op!="DELETE" and not final: why.append("缺可直接写入的完整拟改依据")
        if u.scheme!="https" or not (u.hostname or "").endswith(".gov.cn") or not u.path.lower().endswith((".html",".htm",".pdf")):
            why.append("缺指向正式原文或公告的直接链接")
        anchor=(cat[-1] if cat else None) if op=="ADD" else (matches[0] if len(matches)==1 else None)
        rows.append(dict(id=x["id"],key=key,op=op,anchor=anchor["paragraph"] if anchor else None,
                         expected=anchor["text"] if anchor else "",old=anchor["text"] if anchor and op!="ADD" else "",
                         new="" if op=="DELETE" else final,path=list(next(iter(paths))) if len(paths)==1 else [],
                         code=x["category_code"],url=x["source_url"], sort=cat[0]["paragraph"] if cat else 10**7,
                         note="；".join(y for y in (x.get("state"),x.get("note"),"插在本小类最后一项之后" if op=="ADD" else "") if y),
                         blocked="；".join(why)))
    return sorted(rows,key=lambda x:(x["sort"],x["anchor"] or 0,x["id"]))
def esc(x): return str(x).replace("&","&amp;").replace("|","&#124;").replace("\n"," ")
def line(x,v=""):
    return "| "+" | ".join(map(esc,[x["id"],OPS[x["op"]],x["old"],x["new"],f'[官方原文]({x["url"]})',x["note"],v]))+" |"
def render(batch,m):
    out=["# 编制依据审核表","",f'- 批次：{batch}；正式基准：{m["base"]["version"]}。',
         "- 只改最后一列：1＝执行，0＝不执行，空白＝待审；其他列不要改。",""]
    prior=[]
    for x in m["rows"]:
        if x["blocked"]: continue
        if x["path"]!=prior:
            n=0
            for a,b in zip(prior,x["path"]):
                if a!=b: break
                n+=1
            out.append("")
            for k in range(n,len(x["path"])):
                out.append("#"*min(6,k+2)+" "+esc(x["path"][k]+(f'（{x["code"]}）' if k==len(x["path"])-1 else "")))
            out+=["",TABLE]
            prior=x["path"]
        out.append(line(x))
    blocked=[x for x in m["rows"] if x["blocked"]]
    if blocked:
        out+=["","## 待核实，不执行",""]
        out += [f'- {x["id"]}｜{x["code"]}：{esc(x["blocked"])}。{esc(x["note"])}' for x in blocked]
    return "\n".join(out)+"\n"
def votes(batch,m,s):
    old,new=render(batch,m).splitlines(),s.splitlines()
    if len(old)!=len(new): raise ValueError("不得增删审核表行")
    known={line(x):x["id"] for x in m["rows"] if not x["blocked"]}
    result={}
    for a,b in zip(old,new):
        if a not in known:
            if a!=b: raise ValueError("只能修改审核列")
        else:
            prefix=a.rsplit("|",2)[0]
            parts=b.rsplit("|",2)
            if len(parts)!=3 or parts[0]!=prefix or parts[2].strip(): raise ValueError("只能修改审核列")
            val=parts[1].strip()
            if val not in ("","0","1"): raise ValueError("审核值必须是空白、0 或 1")
            result[known[a]]=val
    return result
def scan(mode,st=None):
    p,info=current(); st=load(STATE) if st is None else st
    sync_mobile(p,info)
    items=inventory(p); rows=candidates(items,st); batch=st.get("pending_batch")
    prior=REV/str(batch)/MID
    keep=bool(batch and BATCH.fullmatch(batch) and prior.is_file() and load(prior)["base"]==info)
    if keep:
        existing=load(prior)["rows"]
        available={x["key"] for x in rows}
        active={x["key"] for x in existing if not x["blocked"]}
        # A blocked-only batch must not prevent corrected evidence from reaching review.
        keep=active <= available and (bool(active) or available=={x["key"] for x in existing})
    if not keep:
        batch=now().strftime("%Y%m%dT%H%M%S%fZ")+"_"+mode if rows else None
        if batch:
            m={"base":info,"rows":rows}
            dump(REV/batch/MID,m); write(REV/batch/MD,render(batch,m))
    queued=len({x["key"] for x in rows}-{x["key"] for x in load(prior)["rows"]}) if keep else 0
    st.update(baseline_version=info["version"],baseline_file=info["file"],baseline_sha256=info["sha256"],
              pending_batch=batch,queued_candidate_count=queued,inventory_item_count=len(items),
              official_evidence_candidate_count=len(rows),last_successful_scan_at=now().isoformat(),
              last_full_inventory_at=now().isoformat(),automatic_online_discovery_enabled=False,
              scan_scope="Word 盘点与已登记官方证据比对，非逐项联网核验")
    dump(DB,dict(schema_version="1.2",baseline_version=info["version"],baseline_file=info["file"],
                 baseline_sha256=info["sha256"],count=len(items),items=items))
    dump(STATE,st)
    write(REV/"当前批次.md","# 当前批次\n\n"+(f"[打开本批审核表]({batch}/{MD})\n" if batch else "当前无待审核批次。\n"))
    print(f'基准 {info["version"]}；盘点 {len(items)} 条；候选 {len(rows)} 条；批次 {batch or "无"}')

def ptext(p): return "".join(t.text or "" for t in p.iter(qn("w:t")))
def plain(p):
    for c in p:
        if c.tag==qn("w:pPr"): continue
        if c.tag!=qn("w:r") or any(a.tag not in {qn("w:rPr"),qn("w:t")} for a in c):
            raise ValueError("原段有域、书签、修订、对象或其他复杂格式；正式稿不改")
def change(p,new):
    plain(p); nodes=list(p.iter(qn("w:t")))
    texts=[n.text or "" for n in nodes]; old="".join(texts)
    l=r=0
    while l<min(len(old),len(new)) and old[l]==new[l]: l+=1
    while r<min(len(old),len(new))-l and old[-1-r]==new[-1-r]: r+=1
    end=len(old)-r; newpart=new[l:len(new)-r]
    pos=0; inserted=False
    for n,val in zip(nodes,texts):
        stop=pos+len(val)
        if stop>l and pos<end or (not inserted and pos<=l<=stop):
            n.text=val[:max(0,l-pos)]+(newpart if not inserted else "")+val[max(0,end-pos):]
            if n.text.strip()!=n.text: n.set("{http://www.w3.org/XML/1998/namespace}space","preserve")
            inserted=True
        pos=stop
    if ptext(p)!=new: raise ValueError("逐段文本替换回读失败")
def build(src,out,yes):
    groups={}
    with ZipFile(src) as z:
        root=etree.fromstring(z.read(DOC),etree.XMLParser(resolve_entities=False,no_network=True))
        body=root.find(qn("w:body")); ps=body.findall(qn("w:p"))
        for x in yes:
            k=x["anchor"]
            if not isinstance(k,int) or not 0<=k<len(ps) or ptext(ps[k]).strip()!=x["expected"]:
                raise ValueError("候选原位置与审核表不一致")
            plain(ps[k])
            if x["op"] in ("ADD","DELETE") and (MANUAL.match(x["expected"]) or MANUAL.match(x["new"])):
                raise ValueError("有手工编号，不能自动保证重排")
            groups.setdefault(k,[]).append(x)
        expected=[]
        for k,p in enumerate(ps):
            xs=groups.get(k,[]); singles=[x for x in xs if x["op"]!="ADD"]
            if len(singles)>1: raise ValueError("同一原条目被重复修改")
            op=singles[0]["op"] if singles else ""
            template=deepcopy(p); tail=p
            if singles and op!="DELETE": change(p,singles[0]["new"])
            if op!="DELETE": expected.append(ptext(p))
            for x in xs:
                if x["op"]!="ADD": continue
                new=deepcopy(template)
                for a in tuple(new.attrib):
                    if a.rsplit("}",1)[-1] in ("paraId","textId"): del new.attrib[a]
                change(new,x["new"]); tail.addnext(new); tail=new; expected.append(x["new"])
            if op=="DELETE": body.remove(p)
        with ZipFile(out,"w") as output:
            for f in z.infolist():
                output.writestr(f,etree.tostring(root,encoding="UTF-8",xml_declaration=True,standalone=True)
                                if f.filename==DOC else z.read(f))
    with ZipFile(src) as x, ZipFile(out) as y:
        if y.testzip() or x.namelist()!=y.namelist() or any(x.read(n)!=y.read(n) for n in x.namelist() if n!=DOC):
            raise ValueError("Word 样式、自动编号或其他部件比对失败")
    d=Document(out)
    if [ptext(p._p) for p in d.paragraphs]!=expected: raise ValueError("Word 更新后逐段回读失败")
    headings=lambda d:[(p.style.name,p.text) for p in d.paragraphs if p.style.name.startswith("Heading")]
    if headings(d)!=headings(Document(src)): raise ValueError("原分类标题被改动")
def apply(batch,target=None):
    if not BATCH.fullmatch(batch): raise ValueError("批次无效")
    st=load(STATE)
    if st.get("pending_batch")!=batch: raise ValueError("旧批次或重复提交，不执行")
    src,info=current()
    m=load(REV/batch/MID)
    if m["base"]!=info: raise ValueError("基准已变化，重新核查")
    audit=(REV/batch/MD).read_text(encoding="utf8"); vv=votes(batch,m,audit)
    yes=[x for x in m["rows"] if vv.get(x["id"])=="1"]
    no=[x for x in m["rows"] if vv.get(x["id"])=="0"]
    eligible={x["key"] for x in candidates(inventory(src),st) if not x["blocked"]}
    if any(x["key"] not in eligible for x in yes+no): raise ValueError("本批证据已变化，先重新巡检")
    if not (yes or no):
        print("没有已决定的条目，不升版。"); return
    old=info["version"]; a,b=vn(old); new=target or f"V{a}.{b+1}"
    if target and not yes: raise ValueError("没有批准项，不能升版")
    log=f"# 本次执行结果\n\n- 批次：{batch}\n- 时间（UTC）：{now().isoformat()}\n"
    log+=f'- 审核人：{os.getenv("GITHUB_ACTOR","local-test")}｜提交：{os.getenv("GITHUB_SHA","local-test")}\n'
    log += "- 执行："+(", ".join(x["id"] for x in yes) or "无")+"\n"
    log += "- 不执行："+(", ".join(x["id"] for x in no) or "无")+"\n"
    log += "- 待审核："+(", ".join(x["id"] for x in m["rows"] if not vv.get(x["id"])) or "无")+"\n"
    if yes:
        filename=f"环评编制依据_{new}.docx"; dest=BASE/filename; archive=HIST/old/batch
        if vn(new)<=vn(old) or dest.exists() or (HIST/new).exists() or archive.exists():
            raise ValueError("新版本号无效或已占用")
        with tempfile.TemporaryDirectory() as t:
            temp=Path(t)/filename; build(src,temp,yes); render_mobile(temp); data=temp.read_bytes()
        old_md=src.with_suffix(".md"); old_mobile=render_mobile(src)
        h=digest(data)
        log+=f'\n- 版本：{old} → {new}\n- [新版 Word](../00_基准库/{filename}) · [手机阅读版](../00_基准库/{Path(filename).with_suffix('.md').name})\n- [旧版及审核快照](../06_历史版本/{old}/{batch}/)\n'
        log+=f'- 旧版 SHA256：{info["sha256"]}\n- 新版 SHA256：{h}\n'
        write(archive/src.name,src.read_bytes()); write(archive/old_md.name,old_mobile)
        write(archive/MD,audit); dump(archive/MID,m)
        write(archive/"执行记录.md",log.replace("../00_基准库/","../../../00_基准库/").replace(f"../06_历史版本/{old}/{batch}/","./"))
        write(dest,data); dump(CUR,dict(version=new,file=filename,sha256=h,previous_version=old)); src.unlink()
        old_md.unlink(missing_ok=True)
    else:
        new=old; log+=f"\n正式 Word 仍为 {old}，没有升版。\n"
    for x in yes+no:
        st.setdefault("handled_evidence",{})[x["key"]]=dict(id=x["id"],batch=batch,version=new,decision=vv[x["id"]])
    if yes: st["last_approved_batch"]=batch
    st["pending_batch"]=None
    write(STATUS/"本次执行结果.md",log)
    write(STATUS/"执行记录"/f"{batch}.md",log.replace("../","../../"))
    scan("incremental",st)

def approved_event(before,after):
    """输入来自 Actions，仅批准表单独变更、候选快照与基准未被夹带修改才执行。"""
    import subprocess
    for revision in (before,after):
        if not re.fullmatch(r"[0-9a-f]{40}",revision) or revision=="0"*40:
            raise ValueError("无法确认审批提交")
    files=subprocess.check_output(["git","diff","--name-only","-z",before,after],cwd=R.parent).decode().strip("\0").split("\0")
    if len(files)!=1: raise ValueError("请单独提交一张审核表，不能夹带其他文件")
    path=Path(files[0])
    if len(path.parts)!=4 or path.parts[:2]!=(R.name,REV.name) or path.name!=MD:
        raise ValueError("无有效审核表提交")
    head=subprocess.check_output(["git","rev-parse","HEAD"],text=True,cwd=R.parent).strip()
    if head!=after: raise ValueError("当前工作区不是此次审核提交")
    apply(path.parent.name)
def main():
    p=argparse.ArgumentParser(); sub=p.add_subparsers(dest="cmd",required=True)
    for name in ("scan","apply","approved-event","current","sync-mobile"):
        sp=sub.add_parser(name)
        if name=="scan": sp.add_argument("--mode",choices=["incremental","full"],default="incremental")
        if name=="apply": sp.add_argument("--batch",required=True); sp.add_argument("--version")
        if name=="approved-event": sp.add_argument("--before",required=True); sp.add_argument("--after",required=True)
    x=p.parse_args()
    if x.cmd=="scan": scan(x.mode)
    elif x.cmd=="apply": apply(x.batch,x.version)
    elif x.cmd=="approved-event": approved_event(x.before,x.after)
    elif x.cmd=="sync-mobile": print(sync_mobile(*current()))
    else: print(json.dumps(current()[1],ensure_ascii=False))
if __name__=="__main__": main()
