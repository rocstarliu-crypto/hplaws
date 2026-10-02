# -*- coding: utf-8 -*-
"""官方来源核验器的安全接口。

当前仓库先完成来源配置校验和失败关闭；真实网站适配器接入前，scan() 会
明确返回未就绪状态，而不是把空列表伪装成“没有变化”。
"""
from __future__ import annotations

from dataclasses import asdict, dataclass
from datetime import datetime, timezone
import json
from pathlib import Path
from typing import Any


@dataclass
class CandidateChange:
    item_id: str
    status: str
    source: str
    old_code: str = ""
    old_name: str = ""
    candidate_name: str = ""
    candidate_code: str = ""
    reason: str = ""
    evidence: str = ""
    evidence_url: str = ""
    retrieved_at: str = ""
    evidence_hash: str = ""
    confidence: float = 0.0
    review_status: str = "PENDING"


class OfficialScanner:
    """负责来源配置和扫描状态，不在未接入适配器时制造空结果。"""

    def __init__(self, sources_file: str | Path):
        self.sources_file = Path(sources_file)
        self.last_run: dict[str, Any] = {
            "ready": False,
            "reason": "NOT_STARTED",
            "errors": [],
            "source_count": 0,
            "retrieved_at": None,
        }

    def load_sources(self) -> dict[str, Any]:
        if not self.sources_file.is_file():
            raise FileNotFoundError(f"来源配置不存在：{self.sources_file}")
        try:
            import yaml
        except ImportError as exc:
            raise RuntimeError("缺少 PyYAML，无法读取 sources.yml") from exc
        data = yaml.safe_load(self.sources_file.read_text(encoding="utf-8"))
        if not isinstance(data, dict) or not isinstance(data.get("sources"), list):
            raise ValueError("sources.yml 必须包含 sources 列表")
        for source in data["sources"]:
            if not isinstance(source, dict) or not source.get("id") or not source.get("base_url"):
                raise ValueError("sources.yml 中每个来源必须包含 id 和 base_url")
        return data

    def scan(
        self,
        items: list[dict[str, Any]],
        topics: list[str] | None = None,
        regions: list[str] | None = None,
    ) -> list[dict[str, Any]]:
        """返回候选列表；适配器未接入时 ready=False 且候选为空。"""
        config = self.load_sources()
        self.last_run = {
            "ready": False,
            "reason": "OFFICIAL_ADAPTERS_NOT_IMPLEMENTED",
            "errors": [],
            "source_count": len(config.get("sources", [])),
            "item_count": len(items),
            "topics": topics or [],
            "regions": regions or [],
            "retrieved_at": datetime.now(timezone.utc).isoformat(),
        }
        return []

    @staticmethod
    def save_candidates(items: list[CandidateChange | dict[str, Any]], output: str | Path) -> None:
        serializable = [asdict(item) if isinstance(item, CandidateChange) else item for item in items]
        output_path = Path(output)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        output_path.write_text(json.dumps(serializable, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


if __name__ == "__main__":
    print("官方核验引擎：来源配置校验已启用，具体网站适配器尚未接入。")
