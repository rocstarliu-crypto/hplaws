"""Read Word classification. The running workflow is lifecycle.py."""
import re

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
            category_code=codes.get(t,"")
            continue
        if "《" not in t and not std_re.search(t):continue
        ordinal[category]=ordinal.get(category,0)+1
        items.append({"paragraph":ix,"category":category,"category_code":category_code,
                      "ordinal":ordinal[category],"text":t,"code":"; ".join(std_re.findall(t)),
                      "review_status":"未逐项官方核验"})
    return items
