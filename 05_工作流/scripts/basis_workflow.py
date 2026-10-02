# -*- coding: utf-8 -*-
"""编制依据动态更新工作流。

SCAN 只读取 CURRENT Word，并生成一个结构化待审批批次。官方核验器尚未
接入真实来源时，批次会明确标记为 BLOCKED_NO_EVIDENCE，绝不会推进成功
游标，避免把“没有查到”误当成“没有变化”。
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import tempfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from basis_parser import extract_docx_items
from official_scan_engine import OfficialScanner

ROOT = Path(__file__).resolve().parents[2]
STATE = ROOT / "04_状态" / "state.json"
BASELINE_DIR = ROOT / "00_基准库"
REVIEW_DIR = ROOT / "01_待审核"
SOURCES_FILE = ROOT / "05_工作流" / "sources.yml"
CURRENT_NAME = "环评编制依据_CURRENT.docx"

FLOW = """正式Word → SCAN(全量/增量/专题) → 官方核验 → 差异比对 → 单一待审报告
→ 老板批准 → APPLY工作副本 → 回归 → 发布新版CURRENT → 老版归档"""


REPORT_BUCKETS = {
    "UPDATE": "待更新/替代",
    "NEW": "待新增",
    "REPEALED": "待删除/废止",
    "CORRIGENDUM": "修改/勘误",
    "UNCERTAIN": "存疑/需老板判断",
}


def group_candidates(candidates: list[dict[str, Any]]) -> dict[str, list[dict[str, Any]]]:
    """按 README 规定的五类报告区段归类候选变化。"""
    groups = {name: [] for name in REPORT_BUCKETS}
    for candidate in candidates:
        status = str(candidate.get("status", "UNCERTAIN")).upper()
        if status in {"REVISED", "SUPERSEDES", "SUPERSEDED", "UPDATE"}:
            bucket = "UPDATE"
        elif status in {"NEW", "ADD"}:
            bucket = "NEW"
        elif status in {"REPEALED", "DELETE", "DELETED"}:
            bucket = "REPEALED"
        elif status in {"CORRIGENDUM", "ERRATA"}:
            bucket = "CORRIGENDUM"
        else:
            bucket = "UNCERTAIN"
        groups[bucket].append(candidate)
    return groups


def _candidate_line(candidate: dict[str, Any]) -> str:
    """将候选渲染为简短明细，完整字段仍保存在 report.json。"""
    status = str(candidate.get("status", "UNCERTAIN")).upper()
    name = candidate.get("candidate_name") or candidate.get("old_name") or candidate.get("item_id") or "未命名条目"
    source = candidate.get("source") or "未注明来源"
    evidence = candidate.get("evidence_url") or candidate.get("evidence") or "未提供证据链接"
    return f"- `{status}` {name}（来源：{source}；证据：{evidence}）"


def _append_report_section(
    lines: list[str], title: str, candidates: list[dict[str, Any]], fallback: str
) -> None:
    lines.append(title)
    if candidates:
        lines.extend(_candidate_line(item) for item in candidates)
    else:
        lines.append(fallback)
    lines.append("")


def load_state() -> dict[str, Any]:
    if not STATE.exists():
        return {"schema_version": "1.1", "topics": {}, "regions": {}}
    return json.loads(STATE.read_text(encoding="utf-8"))


def save_state(state: dict[str, Any]) -> None:
    """原子替换状态文件，避免中途终止留下半截 JSON。"""
    STATE.parent.mkdir(parents=True, exist_ok=True)
    fd, temp_name = tempfile.mkstemp(prefix="state-", suffix=".json", dir=STATE.parent)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as handle:
            json.dump(state, handle, ensure_ascii=False, indent=2)
            handle.write("\n")
            handle.flush()
            os.fsync(handle.fileno())
        os.replace(temp_name, STATE)
    finally:
        if os.path.exists(temp_name):
            os.unlink(temp_name)


def current_word() -> Path:
    """只接受唯一精确的 CURRENT 文件，禁止静默选择第一个 docx。"""
    if not BASELINE_DIR.exists():
        raise FileNotFoundError(f"基准目录不存在：{BASELINE_DIR}")
    exact = BASELINE_DIR / CURRENT_NAME
    if exact.is_file():
        return exact
    candidates = sorted(BASELINE_DIR.glob("*.docx"))
    names = ", ".join(p.name for p in candidates) or "无"
    raise FileNotFoundError(
        f"未找到唯一正式基准文件 {CURRENT_NAME}。当前目录中的 docx：{names}"
    )


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest().upper()


def new_batch(mode: str, topics: list[str], regions: list[str]) -> str:
    now = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%S%fZ")
    suffix = "-".join(topics + regions)
    suffix = re.sub(r"[^0-9A-Za-z_\-\u4e00-\u9fff]+", "_", suffix)[:40]
    return f"{now}_{mode}" + (f"_{suffix}" if suffix else "")


def _write_review_files(
    batch: str,
    mode: str,
    baseline: Path,
    baseline_sha256: str,
    items: list[dict[str, Any]],
    candidates: list[dict[str, Any]],
    scan_status: str,
    scan_details: dict[str, Any],
    topics: list[str],
    regions: list[str],
) -> Path:
    destination = REVIEW_DIR / batch
    destination.mkdir(parents=True, exist_ok=False)
    payload = {
        "schema_version": "1.1",
        "batch_id": batch,
        "mode": mode,
        "topics": topics,
        "regions": regions,
        "status": scan_status,
        "baseline": {"name": baseline.name, "sha256": baseline_sha256},
        "item_count": len(items),
        "candidate_count": len(candidates),
        "official_scan": scan_details,
        "candidates": candidates,
    }
    (destination / "report.json").write_text(
        json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )

    reason = scan_details.get("reason", "")
    groups = group_candidates(candidates)
    lines = [
        "# 编制依据巡检及待更新报告",
        "",
        f"- 批次：`{batch}`",
        f"- 模式：`{mode}`",
        f"- 状态：`{scan_status}`",
        f"- 基准：`{baseline.name}`",
        f"- 基准 SHA256：`{baseline_sha256}`",
        f"- 基准条目数：`{len(items)}`",
        f"- 官方核验候选数：`{len(candidates)}`",
        f"- 核验说明：{reason or '无'}",
        "",
        "> SCAN 不会修改 CURRENT Word。只有状态为 SUCCEEDED 且经过人工批准的条目，才允许进入 APPLY。",
        "",
    ]
    _append_report_section(lines, "## 一、待更新/替代", groups["UPDATE"], "当前批次没有可执行候选。")
    _append_report_section(lines, "## 二、待新增", groups["NEW"], "当前批次没有可执行候选。")
    _append_report_section(lines, "## 三、待删除/废止", groups["REPEALED"], "当前批次没有可执行候选。")
    _append_report_section(lines, "## 四、修改/勘误", groups["CORRIGENDUM"], "当前批次没有可执行候选。")
    uncertain_fallback = (
        "官方核验未完成时，所有潜在变化均不得进入可执行清单。"
        if scan_status != "SUCCEEDED"
        else "无。"
    )
    _append_report_section(lines, "## 五、存疑/需老板判断", groups["UNCERTAIN"], uncertain_fallback)
    (destination / "编制依据巡检及待更新报告.md").write_text(
        "\n".join(lines) + "\n", encoding="utf-8"
    )
    return destination


def scan(mode: str, topics: list[str] | None = None, regions: list[str] | None = None) -> int:
    topics = topics or []
    regions = regions or []
    if mode == "topic" and not topics and not regions:
        raise SystemExit("专题巡检必须提供 --topic 或 --region。")

    state = load_state()
    baseline = current_word()
    baseline_digest = sha256(baseline)
    items = extract_docx_items(baseline)
    batch = new_batch(mode, topics, regions)

    scanner = OfficialScanner(SOURCES_FILE)
    try:
        candidates = scanner.scan(items, topics=topics, regions=regions)
        scan_details = scanner.last_run
    except Exception as exc:  # 记录失败，不把异常变成空结果
        candidates = []
        scan_details = {
            "ready": False,
            "reason": "SOURCE_CONFIGURATION_ERROR",
            "errors": [str(exc)],
        }

    scan_status = "SUCCEEDED" if scan_details.get("ready") else "BLOCKED_NO_EVIDENCE"
    review_dir = _write_review_files(
        batch,
        mode,
        baseline,
        baseline_digest,
        items,
        candidates,
        scan_status,
        scan_details,
        topics,
        regions,
    )

    now = datetime.now(timezone.utc).isoformat()
    state["schema_version"] = "1.1"
    state["baseline_version"] = baseline.name
    state["baseline_sha256"] = baseline_digest
    state["last_scan_attempt_at"] = now
    state["last_scan_status"] = scan_status
    state["last_scan_batch"] = batch
    state["pending_batch"] = batch if scan_status == "SUCCEEDED" else None
    state["last_scan_error"] = scan_details.get("errors", [])

    # 只有完成官方证据核验并成功生成报告，才允许推进游标。
    if scan_status == "SUCCEEDED":
        state["last_successful_scan_at"] = now
        if mode == "full":
            state["last_full_scan_at"] = now
        elif mode == "incremental":
            state["last_incremental_scan_at"] = now
        else:
            for topic in topics:
                state.setdefault("topics", {}).setdefault(topic, {})["last_successful_scan_at"] = now
            for region in regions:
                state.setdefault("regions", {}).setdefault(region, {})["last_successful_scan_at"] = now
    save_state(state)

    print(f"SCAN完成：{batch}")
    print(f"状态：{scan_status}")
    print(f"报告：{review_dir}")
    if scan_status != "SUCCEEDED":
        print("官方证据核验尚未完成，本次未推进全量/增量游标。")
    return 0


def apply(batch: str, approval: str) -> None:
    state = load_state()
    if approval != "APPROVE":
        raise SystemExit("未收到明确批准。必须传入 --approval APPROVE。")
    if state.get("pending_batch") != batch:
        raise SystemExit("batch_id 与当前待审核批次不一致，拒绝执行。")
    raise SystemExit("安全锁：当前版本尚未开放 Word 写入，先完成原格式更新与回归测试。")


def main() -> None:
    parser = argparse.ArgumentParser()
    sub = parser.add_subparsers(dest="cmd")
    scan_parser = sub.add_parser("scan")
    scan_parser.add_argument("--mode", choices=["full", "incremental", "topic"], default="incremental")
    scan_parser.add_argument("--topic", action="append", default=[], help="行业专题，可重复指定")
    scan_parser.add_argument("--region", action="append", default=[], help="地区专题，可重复指定")
    apply_parser = sub.add_parser("apply")
    apply_parser.add_argument("--batch", required=True)
    apply_parser.add_argument("--approval", required=True)
    sub.add_parser("flow")
    args = parser.parse_args()
    if args.cmd == "flow":
        print(FLOW)
    elif args.cmd == "scan":
        scan(args.mode, args.topic, args.region)
    elif args.cmd == "apply":
        apply(args.batch, args.approval)
    else:
        print("0 查看流程\n1 全量SCAN\n2 增量SCAN\n3 专题SCAN\n4 APPLY（当前安全锁定）")


if __name__ == "__main__":
    main()
