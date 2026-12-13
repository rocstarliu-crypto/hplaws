# -*- coding: utf-8 -*-
"""
编制依据基准库构建 V0.2

目标：
正式Word -> 结构化JSON

原则：
1. 只读取，不修改Word；
2. 保留原章节、分类、段落位置；
3. 为后续增量更新、标准核验、原位替换提供定位信息。

运行：
python build_basis_library.py --docx "xxx.docx"
"""
from pathlib import Path
import json
import argparse
import re
from datetime import datetime


def classify_heading(text):
    rules = [
        ("法律法规", ["法律", "行政法规"]),
        ("政策规划", ["政策", "规划", "意见", "方案"]),
        ("地方依据", ["山东", "淄博", "地方"]),
        ("技术规范", ["技术规范", "技术导则", "标准"]),
    ]
    for name, keys in rules:
        if any(k in text for k in keys):
            return name
    return "其他"


def extract(docx):
    from docx import Document
    doc = Document(docx)
    records=[]
    current=[]

    for i,p in enumerate(doc.paragraphs):
        text=p.text.strip()
        if not text:
            continue

        style=p.style.name if p.style else ""
        if "标题" in style or "Heading" in style:
            current=[text]
            continue

        # 捕获标准号/文号/编号
        code=re.findall(r"(?:HJ|GB|GB/T|HJ/T|DB|AQ|HG/T|环\S{0,8}|国令|国务院令)[^；。\n]{0,40}", text)

        if "《" in text or code:
            records.append({
                "paragraph": i,
                "category": classify_heading(" ".join(current)),
                "section": current[-1] if current else "未识别",
                "content": text,
                "codes": code,
                "source": "CURRENT_WORD"
            })

    return records


def main():
    parser=argparse.ArgumentParser()
    parser.add_argument("--docx",required=True)
    parser.add_argument("--output",default="basis_library.json")
    args=parser.parse_args()

    records=extract(Path(args.docx))
    result={
        "version":"0.2",
        "created":datetime.now().isoformat(),
        "source":args.docx,
        "count":len(records),
        "items":records
    }

    Path(args.output).write_text(
        json.dumps(result,ensure_ascii=False,indent=2),
        encoding="utf-8"
    )

    print("基准库生成完成")
    print("条目数量:",len(records))
    print("输出:",args.output)

if __name__=="__main__":
    main()
