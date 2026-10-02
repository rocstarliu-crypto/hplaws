# -*- coding: utf-8 -*-
"""统一的《环评编制依据》Word 解析器。

解析器只负责从 CURRENT Word 提取条目，不负责判断文件是否有效，也不负责
修改 Word。所有上层流程都使用本文件返回的统一字段，避免 SCAN 和基准库
构建各自解析导致结果不一致。
"""
from __future__ import annotations

import hashlib
import re
from pathlib import Path
from typing import Any

PARSER_VERSION = "1.0"

_HEADING_RE = re.compile(
    r"^\s*(?:[一二三四五六七八九十百千]+[、.．]|\d+(?:\.\d+)*[、.．])\s*\S+"
)
_CODE_PATTERNS = (
    re.compile(
        r"\b(?:HJ(?:/T)?|GB(?:/T)?|DB\s*\d{2,6}(?:/T)?|AQ(?:/T)?|HG/T|NY/T|SL|CJ/T)"
        r"\s*[-—]?\s*\d{1,6}(?:\.\d{1,4})?(?:\s*[-—]\s*\d{2,4})?\b",
        re.IGNORECASE,
    ),
    re.compile(
        r"(?:国令|国务院令|部令|公告|环办(?:应急)?|环发|环评函|鲁政字|鲁政办字|鲁环发|鲁环办)"
        r"[^，。；;（）()]{0,24}(?:\d{2,4})[^，。；;（）()]{0,10}(?:号)?",
        re.IGNORECASE,
    ),
)


def normalize_text(value: str) -> str:
    """压缩空白和常见破折号，保留中文正文语义。"""
    value = value.replace("\u00a0", " ").replace("\u3000", " ")
    value = value.replace("—", "-").replace("－", "-").replace("–", "-")
    return re.sub(r"\s+", " ", value).strip()


def extract_codes(text: str) -> list[str]:
    found: list[str] = []
    for pattern in _CODE_PATTERNS:
        for match in pattern.findall(text):
            code = normalize_text(match)
            if code and code not in found:
                found.append(code)
    return found


def extract_name(text: str, codes: list[str]) -> str:
    """优先提取书名号中的正式名称，避免把整段说明当作名称。"""
    quoted = re.findall(r"《([^》]+)》", text)
    if quoted:
        return normalize_text(quoted[0])
    result = normalize_text(text)
    for code in codes:
        result = result.replace(code, " ")
    return normalize_text(result).strip(" ：:，,；;") or normalize_text(text)


def stable_basis_id(category: str, name: str, code: str) -> str:
    seed = "\n".join(
        [normalize_text(category), normalize_text(name), normalize_text(code).upper()]
    )
    return "BASIS-" + hashlib.sha256(seed.encode("utf-8")).hexdigest()[:20].upper()


def _is_heading(text: str, style_name: str) -> bool:
    if not text:
        return False
    if "标题" in style_name or "Heading" in style_name:
        return True
    # 条目自身通常包含书名号或标准号，不能因为开头有编号就误判成分类标题。
    return bool(_HEADING_RE.match(text)) and "《" not in text and not extract_codes(text)


def _is_toc_entry(raw_text: str, style_name: str) -> bool:
    """目录字段不是正式依据条目，不能因为其中带书名号/编号而入库。"""
    style = style_name.strip().lower()
    if style.startswith("toc") or "目录" in style:
        return True
    return bool(re.search(r"\t\s*\d+\s*$", raw_text))


def _make_record(
    text: str,
    category: str,
    location: dict[str, Any],
) -> dict[str, Any] | None:
    source_text = text.strip()
    if not source_text:
        return None
    codes = extract_codes(source_text)
    if "《" not in source_text and not codes:
        return None
    name = extract_name(source_text, codes)
    code = codes[0] if codes else ""
    content_hash = hashlib.sha256(normalize_text(source_text).encode("utf-8")).hexdigest()
    return {
        "id": stable_basis_id(category, name, code),
        "category": category or "未分类",
        "subcategory": "",
        "name": name,
        "code": code,
        "codes": codes,
        "source_text": source_text,
        "word_location": location,
        "status": "UNKNOWN",
        "publish_date": None,
        "last_checked": None,
        "topics": [],
        "regions": [],
        "content_hash": content_hash,
        "parser_version": PARSER_VERSION,
    }


def extract_docx_items(path: str | Path) -> list[dict[str, Any]]:
    """读取普通段落和表格中的依据条目，返回统一基准库记录。"""
    try:
        from docx import Document
    except ImportError as exc:  # pragma: no cover - 依赖缺失时给出清晰提示
        raise RuntimeError("缺少 python-docx，请先安装编制依据/05_工作流/requirements.txt") from exc

    doc_path = Path(path)
    if not doc_path.is_file():
        raise FileNotFoundError(f"基准 Word 不存在：{doc_path}")

    doc = Document(doc_path)
    records: list[dict[str, Any]] = []
    category = "未分类"

    for paragraph_index, paragraph in enumerate(doc.paragraphs):
        raw_text = paragraph.text
        text = normalize_text(raw_text)
        style_name = paragraph.style.name if paragraph.style else ""
        if _is_toc_entry(raw_text, style_name):
            continue
        if _is_heading(text, style_name):
            category = text
            continue
        record = _make_record(
            text,
            category,
            {"part": "word/document.xml", "paragraph_index": paragraph_index},
        )
        if record:
            records.append(record)

    # 依据可能放在表格中。表格单元格仍沿用最近识别到的正式分类。
    for table_index, table in enumerate(doc.tables):
        for row_index, row in enumerate(table.rows):
            for cell_index, cell in enumerate(row.cells):
                text = normalize_text(cell.text)
                record = _make_record(
                    text,
                    category,
                    {
                        "part": "word/document.xml",
                        "table_index": table_index,
                        "row_index": row_index,
                        "cell_index": cell_index,
                    },
                )
                if record:
                    records.append(record)

    # 同一条目可能因合并单元格或重复引用出现多次，保留首次出现的位置。
    unique: dict[str, dict[str, Any]] = {}
    for record in records:
        unique.setdefault(record["id"], record)
    return list(unique.values())
