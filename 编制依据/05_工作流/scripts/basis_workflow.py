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
    files = sorted(BASELINE_DIR.glob("*.docx"))
    if not files:
        raise FileNotFoundError("00_基准库中尚未放入正式基准Word。请放入CURRENT版本后再巡检。")
    current = [p for p in files if "CURRENT" in p.stem.upper()]
    return current[0] if current else files[0]


def sha256(path):
    h=hashlib.sha256()
    with path.open("rb") as f:
        for b in iter(lambda:f.read(1024*1024), b""):
            h.update(b)
    return h.hexdigest()


def extract_docx_items(path):
    """只做结构抽取，不改Word。需要 python-docx。"""
    try:
        from docx import Document
    except ImportError as e:
        raise RuntimeError("缺少 python-docx，请先安装 requirements.txt 中依赖。") from e
    doc=Document(path)
    items=[]; category="未分类"
    heading_re=re.compile(r"^([一二三四五六七八九十]+、|\d+[\.、])")
    std_re=re.compile(r"((?:HJ|GB|DB\s*\d*|HJ/T|GB/T|AQ|HG/T|HJ\s*)[^，。；;（）()]{1,40}\d{2,4}(?:-\d{2,4})?)", re.I)
    for idx,p in enumerate(doc.paragraphs):
        text=p.text.strip()
        if not text: continue
        style=(p.style.name if p.style else "")
        if "标题" in style or "Heading" in style or (len(text)<45 and heading_re.match(text)):
            category=text
            continue
        m=std_re.search(text)
        if "《" in text or m:
            items.append({"paragraph":idx,"category":category,"text":text,"code":m.group(1) if m else ""})
    return items


def new_batch(mode):
    now=datetime.now(timezone.utc)
    return now.strftime("%Y%m%dT%H%M%SZ")+"_"+mode


def write_report(batch, mode, baseline, items, state):
    d=REVIEW_DIR/batch; d.mkdir(parents=True, exist_ok=False)
    report=d/"编制依据巡检及待更新报告.md"
    since=state.get("last_incremental_scan_at") if mode=="incremental" else None
    lines=[
        "# 编制依据巡检及待更新报告", "",
        f"- 批次：`{batch}`", f"- 模式：{mode}", f"- 基准：`{baseline.name}`",
        f"- 增量起点：{since or '首次/全量，不适用'}", f"- 基准抽取候选条目：{len(items)}", "",
        "> 安全状态：本次 SCAN 未修改正式 Word。以下动作默认全部不执行，等待老板批准。", "",
        "## 一、待更新/替代", "当前骨架尚未接入联网核验器。", "",
        "## 二、待新增", "当前骨架尚未接入联网核验器。", "",
        "## 三、待删除/废止", "当前骨架尚未接入联网核验器。", "",
        "## 四、修改/勘误", "当前骨架尚未接入联网核验器。", "",
        "## 五、存疑/需老板判断", "当前无。", "",
        "## 基准结构抽取", "|序号|原分类|标准号/文号|原条目|", "|---:|---|---|---|"
    ]
    for i,x in enumerate(items,1):
        t=x['text'].replace('|','\\|')
        lines.append(f"|{i}|{x['category']}|{x['code']}|{t}|")
    report.write_text("\n".join(lines)+"\n", encoding="utf-8")
    return report


def scan(mode):
    state=load_state(); baseline=current_word(); digest=sha256(baseline)
    items=extract_docx_items(baseline); batch=new_batch(mode)
    report=write_report(batch, mode, baseline, items, state)
    now=datetime.now(timezone.utc).isoformat()
    state["baseline_version"]=baseline.name; state["baseline_sha256"]=digest
    state["last_successful_scan_at"]=now; state["pending_batch"]=batch
    if mode=="full": state["last_full_scan_at"]=now
    if mode=="incremental": state["last_incremental_scan_at"]=now
    save_state(state)
    print(f"SCAN完成：{batch}\n报告：{report}\n正式Word未修改。")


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
    s=sub.add_parser("scan"); s.add_argument("--mode",choices=["full","incremental","topic"],default="incremental")
    a=sub.add_parser("apply"); a.add_argument("--batch",required=True); a.add_argument("--approval",required=True)
    sub.add_parser("flow")
    args=ap.parse_args()
    if not args.cmd:
        print("0 查看流程\n1 全量SCAN\n2 增量SCAN\n3 专题SCAN\n4 APPLY（当前安全锁定）")
        return
    if args.cmd=="flow": print(FLOW)
    elif args.cmd=="scan": scan(args.mode)
    elif args.cmd=="apply": apply(args.batch,args.approval)

if __name__=="__main__": main()
