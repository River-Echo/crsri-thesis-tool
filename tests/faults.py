"""Mutate disposable copies only. Each control must trigger a semantic check beyond SHA-256."""
from __future__ import annotations

import re
from pathlib import Path

from lxml import etree as ET
from tests.fixtures import W,M,NS,plain,rewrite


def drop_row(root,files):
    tables=root.findall("w:body/w:tbl",NS)
    table=max(tables,key=lambda v:len(v.findall(W+"tr")))
    rows=table.findall(W+"tr")
    if len(rows)<16:
        raise ValueError("请选择带实际长表的成品")
    table.remove(rows[10])


def wrong_target(root,files):
    refs=[n for n in root.iter(W+"instrText") if re.match(r"^\s*REF\s+CR",n.text or "")]
    names=[n.text.split()[1] for n in refs]
    old=names[0]
    other=next(n for n in names if n!=old)
    if not any(n.get(W+"name")==other for n in root.iter(W+"bookmarkStart")):
        raise ValueError("the control needs an existing valid alternate bookmark")
    refs[0].text=refs[0].text.replace(old,other)


def wrong_continuation(root,files):
    p=next(p for p in root.iter(W+"p") if "（续）" in plain(p) and p.find(".//w:instrText",NS) is not None)
    ref=next(n for n in p.iter(W+"instrText") if (n.text or "").strip().startswith("REF "))
    other=next(n.get(W+"name") for n in root.iter(W+"bookmarkStart") if n.get(W+"name","").startswith("CR") and n.get(W+"name") not in ref.text)
    ref.text=ref.text.replace(ref.text.split()[1],other)


def unresolved(root,files):
    body=root.find(W+"body")
    p=ET.Element(W+"p")
    ET.SubElement(ET.SubElement(p,W+"r"),W+"t").text="遗留模板名 XXXX"
    body.insert(2,p)


def change_number(root,files):
    for p in root.iter(W+"p"):
        st=p.find("w:pPr/w:pStyle",NS)
        if st is None or st.get(W+"val")!="CRText":
            continue
        for t in p.iter(W+"t"):
            if re.search(r"\d+\.\d+",t.text or ""):
                t.text=re.sub(r"\d+\.\d+","999.98765",t.text,count=1)
                return
    raise ValueError("no body numeric run")


def change_formula(root,files):
    expr=next(p for p in root.iter(W+"p") if p.find("w:pPr/w:pStyle[@w:val='CRMath']",NS) is not None)
    target=next(n for n in expr.iter(M+"t") if (n.text or "").strip())
    target.text="Z"+target.text


def change_cell_formula(root,files):
    target=next(t for c in root.iter(W+"tc") for t in c.iter(M+"t") if (t.text or "").strip())
    target.text="Z"+target.text


def change_degree(root,files):
    first=next(n for n in root.iter(W+"t") if "士" in (n.text or "") and ("硕" in n.text or "博" in n.text))
    first.text=first.text.replace("硕","博") if "硕" in first.text else first.text.replace("博","硕")


def add_text(root,files):
    p=next(p for p in root.iter(W+"p") if p.find("w:pPr/w:pStyle[@w:val='CRText']",NS) is not None)
    after=ET.Element(W+"p")
    ET.SubElement(ET.SubElement(after,W+"r"),W+"t").text="这行文字从未在原件出现。"
    p.addnext(after)


def wrong_style(root,files):
    st=next(it for it in root.iter(W+"pStyle") if it.get(W+"val")=="CRText")
    st.set(W+"val","CRBib")


def wrong_permission(root,files):
    tick=next(t for t in root.iter(W+"t") if (t.text or "").strip()=="☐")
    tick.text="☑"


FAULTS={
    "删去长表一条记录":(drop_row,"rows"),
    "有效REF改指另一书签":(wrong_target,"bindings"),
    "续表指向其他对象":(wrong_continuation,"continuation"),
    "遗留占位符":(unresolved,"residue"),
    "篡改正文小数":(change_number,"verbatim"),
    "改变原生数学符号":(change_formula,"math"),
    "改变符号表公式":(change_cell_formula,"math"),
    "封面学位错置":(change_degree,"leaves"),
    "插入额外正文":(add_text,"extra"),
    "替换段落样式":(wrong_style,"styles"),
    "擅自勾选公布权限":(wrong_permission,"leaves"),
}


def make_controls(source,folder):
    folder=Path(folder)
    folder.mkdir(exist_ok=True,parents=True)
    result=[]
    for title,(func,expected) in FAULTS.items():
        path=folder/(title+".docx")
        rewrite(source,path,func)
        result.append((path,expected))
    return result
