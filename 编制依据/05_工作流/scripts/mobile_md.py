"""Read-only Word to GitHub Markdown, with strict content/heading parity."""
from pathlib import Path
import re
import subprocess
from docx import Document

def pandoc(data, source, target):
    return subprocess.run(
        ["pandoc", "-f", source, "-t", target, "--wrap=none", *( [str(data)] if isinstance(data, Path) else [])],
        input=None if isinstance(data, Path) else data,
        text=True, encoding="utf8", capture_output=True, check=True,
    ).stdout

def render_mobile(path):
    doc = Document(path)
    if doc.tables or doc.inline_shapes:
        raise ValueError("手机 Markdown 尚不支持此基准中的表格或图片；不发布不同步版本")
    p = [x for x in doc.paragraphs if x.text.strip() and not x.style.name.lower().startswith("toc")
         and re.sub(r"\s+", "", x.text) != "目录"]
    source = pandoc(path, "docx", "gfm")
    top = re.search(r"^## 编制依据\s*$", source, re.M)
    if not top:
        raise ValueError("Word 正文入口未识别")
    body = source[top.start():].rstrip() + "\n"
    plain = pandoc(body, "gfm", "plain")
    # Markdown 的列表序号属排版，Word 的真实条目文字另行逐段比较。
    normal = lambda t: re.sub(r"\s+", "", t)
    got = [normal(re.sub(r"^\s*\d+\.\s{1,3}(?=\S)", "", line)) for line in plain.splitlines() if line.strip()]
    expected = [normal(x.text) for x in p]
    if got != expected:
        from itertools import zip_longest
        mismatch = next(i for i,(x,y) in enumerate(zip_longest(got,expected),1) if x!=y)
        raise ValueError(f"手机 Markdown 正文逐段核对失败（第 {mismatch} 段，MD {len(got)} / Word {len(expected)}）")
    heading = [(int(x.style.name.split()[-1]),x.text) for x in p if re.fullmatch(r"Heading [2-6]",x.style.name)]
    rendered = [(len(m[1]),m[2]) for m in re.finditer(r"^(#{2,6}) (.+)$",body,re.M)]
    if heading != rendered:
        raise ValueError("手机 Markdown 标题层级或顺序与 Word 不一致")
    # Markdown 使用真实章节标题；Word 的页码目录不作为手机正文重复保留。
    header = (f"# {path.stem.replace('_', ' ')}（手机阅读版）\n\n"
              f"> 由[同版正式 Word]({path.name})自动生成。正文、标题层级和顺序与 Word 一致。"
              "原字体、彩色标注和打印分页以 Word 为准。请勿单独编辑本文件。\n\n")
    return header + body
