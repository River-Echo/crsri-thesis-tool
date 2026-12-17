"""Deliberate semantic faults in copies. A generic file hash failure is insufficient."""
from __future__ import annotations
from copy import deepcopy
from pathlib import Path
import re
from pypdf import PdfReader,PdfWriter
from pypdf.generic import NameObject,TextStringObject,RectangleObject
from lxml import etree as ET
from tests.fixtures import W,M,NS,plain,rewrite


def body_line(root,needle):
    return next(p for p in root.findall("w:body/w:p",NS) if needle in plain(p))


def drop(n):
    n.getparent().remove(n)


def alter(root,files,key):
    if key=="footers":
        sect=next(s for s in root.iter(W+"sectPr") if s.find(W+"pgNumType") is not None)
        for n in sect.findall(W+"footerReference"):
            drop(n)
    elif key=="page-number":
        pg=list(root.iter(W+"pgNumType"))[1]
        pg.set(W+"start","99")
    elif key=="seq":
        code=next(n for n in root.iter(W+"instrText") if re.match(r"\s*SEQ CRFig",n.text or ""))
        code.text=code.text.replace("CRFig","CRTab")
    elif key=="field-reset":
        code=next(n for n in root.iter(W+"instrText") if re.match(r"\s*SEQ CRTab",n.text or ""))
        code.text=code.text.replace("\\r 1","\\r 6")
    elif key in ("tab","br","footnoteReference"):
        drop(next(body_line(root,"折行终点").iter(W+key)))
    elif key in ("subscript","superscript"):
        para=body_line(root,"仪表 8.50")
        node=next(n for n in para.iter(W+"vertAlign") if n.get(W+"val")==key)
        drop(node)
    elif key=="table-unit":
        para=next(p for t in root.iter(W+"tbl") for p in t.iter(W+"p") if "1.20 m" in plain(p))
        drop(next(para.iter(W+"vertAlign")))
    elif key=="data-header":
        row=next(r for r in root.iter(W+"tr") if "1.20 m" in plain(r))
        pr=row.find(W+"trPr")
        if pr is None:
            pr=ET.Element(W+"trPr")
            row.insert(0,pr)
        if pr.find(W+"tblHeader") is not None:
            raise ValueError("基准应为普通数据行")
        ET.SubElement(pr,W+"tblHeader")
    elif key=="list":
        drop(next(body_line(root,"水位测点").iter(W+"numPr")))
    elif key=="link":
        name="word/_rels/document.xml.rels"
        require=b"example.invalid/records"
        if require not in files[name]:
            raise ValueError("missing inert test URL")
        files[name]=files[name].replace(require,b"example.invalid/unrelated")
    elif key=="image":
        pictures=[n for n in root.iter(W+"drawing")]
        obj=pictures[-1]
        line=body_line(root,"折行终点")
        line.find(W+"r").append(obj)
    elif key=="repeat-label":
        table=[t for t in root.iter(W+"tbl") if "G1" in plain(t)][-1]
        label=next(v for v in table.iter(W+"t") if "G" in (v.text or ""))
        label.text=label.text.replace("G","F")
    elif key=="inline-math":
        group=next(root.iter(M+"oMathPara"))
        group.getparent().replace(group,deepcopy(next(group.iter(M+"oMath"))))
    elif key=="authorization":
        p=body_line(root,"提供文件检索")
        run=next(n for n in p.iter(W+"t") if "提供文件检索" in (n.text or ""))
        run.text=run.text.replace("提供文件检索","不提供文件检索")
    else:
        raise ValueError(key)


def controls(source,folder):
    folder=Path(folder)
    folder.mkdir(exist_ok=False)
    cases=dict(footers="geometry",seq="bindings",tab="inline.detail",br="inline.detail",
               footnoteReference="notes",subscript="inline.detail",superscript="inline.detail",
               list="inline.detail",image="inline.detail",link="inline.detail")
    cases.update({"page-number":"geometry","field-reset":"bindings","table-unit":"inline.detail","repeat-label":"rows"})
    cases["inline-math"]="math"
    cases["authorization"]="leaves"
    cases["data-header"]="continuation"
    for key,expected in cases.items():
        name="huge" if key=="repeat-label" else "rich"
        original=source[name]["docx"]
        path=folder/(key+".docx")
        rewrite(original,path,lambda root,files:alter(root,files,key))
        if path.read_bytes()==original.read_bytes():
            raise AssertionError("fault copy not changed")
        yield name,path,expected
    path=folder/"pdf-identity.pdf"
    with PdfReader(source["anon-clean"]["pdf"]) as reader:
        writer=PdfWriter(clone_from=reader)
        writer.add_metadata({"/Author":"顾云岑"})
        writer.write(path)
        writer.close()
    yield "anon-clean",path,"privacy.pdf"
    path=folder/"pdf-hit.pdf"
    with PdfReader(source["anon-clean"]["pdf"]) as reader:
        writer=PdfWriter(clone_from=reader)
        links=next(items for page in writer.pages if len(items:=[
            a.get_object() for a in page.get("/Annots",[]) if a.get_object().get("/Subtype")=="/Link"])>=2)
        # Leave the destinations valid but let a later hit box cover an earlier one.
        links[-1][NameObject("/Rect")]=RectangleObject(links[0]["/Rect"])
        writer.write(path)
        writer.close()
    yield "anon-clean",path,"pdf.hit"
    path=folder/"pdf-link.pdf"
    with PdfReader(source["anon-clean"]["pdf"]) as reader:
        writer=PdfWriter(clone_from=reader)
        changed=False
        for page in writer.pages:
            for ref in page.get("/Annots",[]):
                a=ref.get_object()
                if a.get("/Subtype")=="/Link":
                    a[NameObject("/Contents")]=TextStringObject("BTEST2026008")
                    changed=True
                    break
            if changed:
                break
        if not changed:
            raise ValueError("缺少可用于测试的内部链接")
        writer.write(path)
        writer.close()
    yield "anon-clean",path,"privacy.pdf"
