# -*- coding: utf-8 -*-
"""从正式 CURRENT Word 构建统一字段的数字化基准库。"""
from __future__ import annotations

import argparse
import json
from datetime import datetime, timezone
from pathlib import Path

from basis_parser import PARSER_VERSION, extract_docx_items


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--docx", required=True, help="正式 CURRENT Word 路径")
    parser.add_argument("--output", default="basis_library.json", help="输出 JSON 路径")
    args = parser.parse_args()

    docx_path = Path(args.docx).resolve()
    output_path = Path(args.output).resolve()
    records = extract_docx_items(docx_path)
    result = {
        "schema_version": "1.1",
        "parser_version": PARSER_VERSION,
        "created_at": datetime.now(timezone.utc).isoformat(),
        "source": str(docx_path),
        "count": len(records),
        "items": records,
    }
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(json.dumps(result, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    print(f"基准库生成完成：{output_path}")
    print(f"条目数量：{len(records)}")


if __name__ == "__main__":
    main()
