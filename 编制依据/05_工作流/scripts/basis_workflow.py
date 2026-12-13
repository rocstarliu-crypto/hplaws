# -*- coding: utf-8 -*-
"""
编制依据动态更新工作流 V0.1

【老板可读区】
0 查看流程
1 SCAN：全量巡检（只读基准，不修改正式Word）
2 SCAN：增量巡检（从上次成功日期之后检查）
3 SCAN：专题/地区巡检（预留）
4 APPLY：批准后更新（安全锁：V0.1暂不直接修改Word）

核心安全规则：
SCAN 永远不能修改 CURRENT；APPLY 必须有明确 batch_id + APPROVE 才允许进入，
且 V0.1 先锁住 Word 写入，待原格式回归测试通过后再开放。
"""
from __future__ import annotations
import argparse, hashlib, json, re, sys
from datetime import datetime, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
STATE = ROOT / "04_状态" / "state.json"
BASELINE_DIR = ROOT / "00_基准库"
REVIEW_DIR = ROOT / "01_待审核"

FLOW = """正式Word → SCAN(全量/增量/专题) → 官方核验 → 差异比对 → 单一待审报告
→ 老板批准 → APPLY工作副本 → 回归 → 发布新版CURRENT → 老版归档"""


def load_state():
    return json.loads(STATE.read_text(encoding="utf-8"))


def save_state(s):
    STATE.parent.mkdir(parents=True, exist_ok=True)
    STATE.write_text(json.dumps(s, ensure_ascii=False, indent=2)+"\n", encoding="utf-8")


def current_word():
    target=BASELINE_DIR / "环评编制依据模板.docx"
    if not target.is_file():
        raise FileNotFoundError("未找到唯一模板Word："+str(target))
    return target

def sha256(path):
    h=hashlib.sha256()
    with path.open("rb") as f:
        for b in iter(lambda:f.read(1024*1024), b""):
            h.update(b)
    return h.hexdigest()


def extract_docx_items(path):
    """按Word真实标题及目录映射原类别；跳过目录页；只读。"""
    from docx import Document
    doc=Document(path); codes={}; items=[]; category="未分类"; category_code=""
    for p in doc.paragraphs:
        st=p.style.name.lower() if p.style else ""
        if st.startswith("toc"):
            m=re.match(r"^(\d+(?:\.\d+)+)[、.\s]+([^\t]+)",p.text.strip())
            if m: codes[m.group(2).strip()]=m.group(1)
    std_re=re.compile(r"(?:GB|HJ|DB\d+|AQ|HG)(?:/T|/Z)?\s*\d+(?:\.\d+)?\s*[-—]\s*\d{2,4}",re.I)
    ordinal={}
    for ix,p in enumerate(doc.paragraphs):
        t=p.text.strip(); st=p.style.name if p.style else ""
        if not t or st.lower().startswith("toc"): continue
        if st.startswith("Heading"):
            category=t
            if t in codes:category_code=codes[t]
            continue
        if "《" not in t and not std_re.search(t):continue
        ordinal[category]=ordinal.get(category,0)+1
        items.append({"paragraph":ix,"category":category,"category_code":category_code,
                      "ordinal":ordinal[category],"text":t,"code":"; ".join(std_re.findall(t)),
                      "review_status":"未逐项官方核验"})
    return items

def evaluated_candidates(items):
    """只接收已核验官证线索；不把不存在的网络抓取当已完成。"""
    file=ROOT/"05_工作流"/"verified_changes.json"
    data=json.loads(file.read_text(encoding="utf-8"))["items"]
    result=[]
    for c in data:
        matches=[x for x in items if c.get("match_text") and c["match_text"] in x["text"]]
        if c["status"]!="ADD" and len(matches)!=1:
            raise RuntimeError(c["id"]+"对应原文未唯一命中："+str(len(matches)))
        if c["status"]=="ADD" and c.get("code") and any(c["code"].replace(" ","") in x["text"].replace(" ","") for x in items):
            continue
        item=matches[0] if matches else None
        if item and item["category_code"] != c["category_code"]:
            raise RuntimeError(c["id"]+"类别不匹配："+item["category_code"])
        result.append(dict(c,category=(item["category"] if item else c["category_name"]),
                           old_text=(item["text"] if item else "基准文件该类别未列入"),
                           paragraph=(item["paragraph"] if item else None)))
    return result

def new_batch(mode):
    now=datetime.now(timezone.utc)
    return now.strftime("%Y%m%dT%H%M%SZ")+"_"+mode


def write_report(batch,mode,baseline,items,candidates,state):
    """同一份文本一次渲染为MD+DOCX，确保正文一致。"""
    from docx import Document
    from docx.shared import Pt
    from docx.oxml.ns import qn
    d=REVIEW_DIR/batch
    d.mkdir(parents=True,exist_ok=False)
    md=d/"编制依据巡检及待更新报告.md"
    sections=[("DELETE","一、已失效/废止"),("UPDATE","二、已有替代或新版"),
              ("ADD","三、新增且建议纳入"),("ERRATA","四、有效但有修改/勘误")]
    lines=["# 环评编制依据｜首次盘点及候选更新清单","",
      "- 批次："+batch,"- 方式："+mode,"- 模板："+baseline.name,
      "- 基准SHA256："+sha256(baseline),"- 原文抽取："+str(len(items))+"条",
      "- 已核实官方证据的候选："+str(len(candidates))+"项","",
      "本批为全量原文盘点加重点官方证据核对，不代表全部条目逐条核实；其余条目暂记未核验。",
      "模板全文未修改，所有建议默认不执行，必须用户明确“同意更新”后才可更新。",""]
    for status,title in sections:
        lines.append("## "+title)
        group=[x for x in candidates if x["status"]==status]
        if not group:lines.extend(["本轮无已核实变化。",""]);continue
        for c in group:
            lines.extend(["### "+c["id"]+"｜"+c["category_code"]+" "+c["category"],
              "原条目："+c["old_text"],"核查状态："+c["state"],
              "拟更新内容："+c["proposal"],"依据："+c["source_url"],
              "适用性说明："+c.get("note","待人工复核"),""])
    lines.extend(["## 五、边界及审批",
      "当前官方核验属于已核验线索的确定性比对；自动互联网发现和逐条官方检索尚未开发完成。不得据此推进增量游标或宣称全库已校验。",
      "本报告不执行替换、删除、新增及编号重排。APPLY模块仍上锁。",""])
    text="\n".join(lines);md.write_text(text,encoding="utf-8")
    doc=Document(); normal=doc.styles["Normal"];normal.font.name="宋体"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"),"宋体");normal.font.size=Pt(10.5)
    for line in lines:
        if not line.strip():continue
        if line.startswith("### "):doc.add_heading(line[4:],2)
        elif line.startswith("## "):doc.add_heading(line[3:],1)
        elif line.startswith("# "):doc.add_heading(line[2:],0)
        else:doc.add_paragraph(line)
    doc.save(d/"编制依据巡检及待更新报告.docx")
    return md

def scan(mode):
    state=load_state();baseline=current_word();digest=sha256(baseline)
    items=extract_docx_items(baseline)
    candidates=evaluated_candidates(items)
    previously=set(state.get("previously_reported_candidate_ids",[]))
    new_items=candidates if mode=="full" else [x for x in candidates if x["id"] not in previously]
    now=datetime.now(timezone.utc).isoformat()
    batch=None
    if new_items:
        batch=new_batch(mode)
        report=write_report(batch,mode,baseline,items,new_items,state)
        state["pending_batch"]=batch
        state["previously_reported_candidate_ids"]=sorted(previously|{x["id"] for x in new_items})
    data={"schema_version":"1.1","baseline_version":baseline.name,"baseline_sha256":digest,
          "count":len(items),"items":items}
    db=ROOT/"03_数据库"/"basis_library.json"
    db.parent.mkdir(parents=True,exist_ok=True)
    db.write_text(json.dumps(data,ensure_ascii=False,indent=2)+"\n",encoding="utf-8")
    state["baseline_version"]=baseline.name
    state["baseline_sha256"]=digest
    state["last_successful_scan_at"]=now
    state["last_full_inventory_at"]=now
    state["inventory_item_count"]=len(items)
    state["official_evidence_candidate_count"]=len(candidates)
    state["automatic_online_discovery_enabled"]=False
    state["scan_scope"]="全量盘点+已人工核验的官方证据；非逐项权威核验"
    # 不推进 last_full_scan_at / last_incremental_scan_at；没有实现全量在线核验和增量发现。
    save_state(state)
    print(json.dumps({"batch":batch,"inventory_count":len(items),
          "official_candidates":len(candidates),"new_changes":len(new_items),
          "baseline_sha256":digest},ensure_ascii=False))

def apply(batch, approval):
    state=load_state()
    if approval != "APPROVE":
        raise SystemExit("未收到明确批准。必须传入 --approval APPROVE。")
    if state.get("pending_batch") != batch:
        raise SystemExit("batch_id 与当前待审核批次不一致，拒绝执行。")
    raise SystemExit("安全锁：V0.1 尚未开放 Word 写入。先完成原格式更新与回归测试后再启用 APPLY。")


def main():
    ap=argparse.ArgumentParser()
    sub=ap.add_subparsers(dest="cmd")
    s=sub.add_parser("scan"); s.add_argument("--mode",choices=["full","incremental","topic"],default="full")
    a=sub.add_parser("apply"); a.add_argument("--batch",required=True); a.add_argument("--approval",required=True)
    sub.add_parser("flow")
    args=ap.parse_args()
    if not args.cmd:
        print("0 查看流程\n1 全量SCAN\n2 增量SCAN\n3 专题SCAN\n4 APPLY（当前安全锁定）")
        return
    if args.cmd=="flow": print(FLOW)
    elif args.cmd=="scan":
        if args.mode=="topic": raise SystemExit("专题在线扫描尚未实现，不生成虚假报告")
        scan(args.mode)
    elif args.cmd=="apply": apply(args.batch,args.approval)

if __name__=="__main__": main()
