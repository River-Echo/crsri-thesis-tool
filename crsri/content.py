"""Copy visible runs, math, list definitions, links, notes and original image streams."""
from __future__ import annotations

import io
import posixpath
import re
from dataclasses import replace
from copy import deepcopy

from docx.opc.constants import RELATIONSHIP_TYPE as RT, CONTENT_TYPE as CT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import parse_xml
from docx.shared import Mm,Pt
from docx.text.paragraph import Paragraph
from lxml import etree as ET

from .common import ProjectError, compact, digest, stable
from .intake import EQ_LABEL
from .layout import (CENTER, LEFT, RIGHT, TAB, LATIN, SONG, append_run, field,
                     fonts, linked_number, locus, prop, x)
from .ooxml import (M, NS, R, SPACE, TEXT, W, clean_source_element, cut_text,
                    dump, is_on, local, math_keys, math_signature, raw_rows,
                    relationships, remove, row_fingerprint, text, unwrap, val)


def _emit_substitution(p,span):
    sup=span.kind=="reference"
    if span.prefix:
        append_run(p,span.prefix,super_=sup)
    for i,t in enumerate(span.targets):
        if i:
            append_run(p,",",super_=sup)
        linked_number(p,t,sup)
    if span.suffix:
        if sup and span.suffix.endswith("。"):
            append_run(p,span.suffix[:-1],super_=True)
            append_run(p,"。")
        else:
            append_run(p,span.suffix,super_=sup)


def isolate_objects(element):
    """Split mixed runs before styling anchors or editing text.

    Tabs, line breaks, symbols, images and footnotes have no text offset. Keeping
    each in its own run preserves their order at either end of a replacement.
    """
    for run in list(element.iter(W+"r")):
        if any(a.tag==M+"oMath" for a in run.iterancestors()):
            continue
        parts=[n for n in run if n.tag!=W+"rPr"]
        if len(parts)<2 or all(n.tag==W+"t" for n in parts):
            continue
        parent=run.getparent()
        pos=parent.index(run)
        prop_node=run.find(W+"rPr")
        for i,part in enumerate(parts):
            new=x("w:r")
            if prop_node is not None:
                new.append(deepcopy(prop_node))
            new.append(part)
            parent.insert(pos+i,new)
        remove(run)


def _clip_run(r,lo,hi,offset):
    """Slice a textual run without flattening character emphasis or sub/superscripts."""
    out=deepcopy(r)
    cur=offset
    for child in list(out):
        if child.tag==W+"rPr":
            continue
        if child.tag==W+"t":
            value=child.text or ""
            n=cur+len(value)
            a=max(0,lo-cur)
            z=min(len(value),hi-cur)
            if a<z:
                child.text=value[a:z]
                child.set(SPACE,"preserve")
            else:
                remove(child)
            cur=n
        else:
            raise ProjectError("引用与非文本对象重叠，已停止替换以保留原内容。")
    return out if any(n.tag!=W+"rPr" for n in out) else None


def expected_prose(b):
    raw=text(b.node)
    output=raw
    for span in reversed(b.spans):
        if raw[span.start:span.end]!=span.original:
            raise ProjectError("引用偏移不匹配，请检查 "+b.where)
        output=output[:span.start]+span.value+output[span.end:]
    return output


def format_runs(p_el, *, preserve_font=False):
    for r in list(p_el.iter(W+"r")):
        if any(a.tag==M+"oMath" for a in r.iterancestors()):
            continue
        rp=r.find(W+"rPr")
        if rp is None:
            continue
        keep_font=preserve_font or r.find(W+"sym") is not None
        current=val(rp,"w:rStyle")
        if current.lower() in ("emphasis","strong","强调","着重"):
            if current.lower()=="emphasis" or current=="强调":
                prop(rp,"w:i")
            else:
                prop(rp,"w:b")
        for item in list(rp):
            if item.tag==W+"rFonts" and keep_font:
                continue
            if item.tag==W+"rStyle" and current in ("FootnoteReference","CRSup","Hyperlink"):
                continue
            if local(item) in ("rFonts","sz","szCs","color","lang","spacing","kern","position","rStyle","highlight",
                               "w","fitText","shd","snapToGrid","noProof"):
                remove(item)
        if not len(rp):
            remove(rp)


class Importer:
    def __init__(self,book):
        self.book=book
        self.doc=book.doc
        self.notes=ET.Element(W+"footnotes",nsmap={"w":NS["w"],"m":NS["m"],"r":NS["r"]})
        for key,kind in ((-1,"separator"),(0,"continuationSeparator")):
            note=prop(self.notes,"w:footnote",id=key,type=kind)
            prop(prop(prop(note,"w:p"),"w:r"),"w:"+kind)
        self.note_ids={}
        self.list_ids={}
        self.picture_index=100
        self.note_part=None

    def number(self,b,p,num=None):
        if num is None:
            num=b.node.find("w:pPr/w:numPr",NS)
        if num is None:
            return
        old=val(num,"w:numId")
        if old in ("","0"):
            return
        key=(b.sid,old)
        if key not in self.list_ids:
            src=b.src.nums
            node=src.find('w:num[@w:numId="'+old+'"]',NS) if old.isdigit() and src is not None else None
            aid=val(node,"w:abstractNumId") if node is not None else ""
            abstract=src.find('w:abstractNum[@w:abstractNumId="'+aid+'"]',NS) if aid.isdigit() else None
            if node is None or abstract is None:
                self.book.plan.audit.add("list","question",b.where,"列表级别定义缺失，原行文字已保留。")
                return
            nums=self.doc.part.numbering_part.element
            nid=1+max((int(n.get(W+"numId")) for n in nums.findall(W+"num")),default=0)
            newaid=1+max((int(n.get(W+"abstractNumId")) for n in nums.findall(W+"abstractNum")),default=0)
            root=deepcopy(abstract)
            root.set(W+"abstractNumId",str(newaid))
            for el in list(root.iter()):
                if local(el) in ("pStyle","styleLink","numStyleLink","lvlPicBulletId"):
                    remove(el)
            numcopy=deepcopy(node)
            numcopy.set(W+"numId",str(nid))
            numcopy.find(W+"abstractNumId").set(W+"val",str(newaid))
            first=nums.find(W+"num")
            nums.insert(nums.index(first) if first is not None else len(nums),root)
            nums.append(numcopy)
            self.list_ids[key]=nid
        np=deepcopy(num)
        np.find(W+"numId").set(W+"val",str(self.list_ids[key]))
        p._p.get_or_add_pPr().insert_element_before(np,"w:spacing","w:ind","w:jc")
        p.paragraph_format.first_line_indent=None

    def footnote(self,src,node):
        old=node.get(W+"id")
        key=(src.id,old)
        if key not in self.note_ids:
            note=next((n for n in src.notes if n.get(W+"id")==old),None)
            if note is None:
                raise ProjectError(f"{src.name} 的脚注 {old} 缺少正文。")
            new=len(self.note_ids)+1
            self.note_ids[key]=str(new)
            copy=clean_source_element(parse_xml(ET.tostring(note)))
            isolate_objects(copy)
            copy.set(W+"id",str(new))
            if self.note_part is None:
                self.note_part=Part(PackURI("/word/footnotes.xml"),CT.WML_FOOTNOTES,
                                    b"",self.doc.part.package)
                self.doc.part.relate_to(self.note_part,RT.FOOTNOTES)
            refs=[]
            clean_text=[]
            for i,pp in enumerate(copy.iter(W+"p")):
                pr=pp.find(W+"pPr")
                if pr is not None:
                    remove(pr)
                pr=x("w:pPr")
                prop(pr,"w:pStyle",val=self.doc.styles["Footnote Text"].style_id)
                pp.insert(0,pr)
                format_runs(pp)
                sub=self.book.plan.aux.get(("note",src.id,old,i))
                if sub:
                    self.number(sub,Paragraph(pp,self.doc))
                    clean_text.append(expected_prose(sub))
                    if sub.spans:
                        refs.extend(t.mark for span in sub.spans for t in span.targets)
                        self.substitute(Paragraph(pp,self.doc),sub,pp)
                else:
                    clean_text.append(text(pp))
            self.relate(copy,src,"word/footnotes.xml",self.note_part)
            for ref in copy.iter(W+"footnoteRef"):
                set_note_style(ref.getparent())
            self.notes.append(copy)
            self.book.proof["notes"].append(dict(source=src.id,old=old,new=new,text="".join(clean_text),
                                                  paragraphs=clean_text,refs=refs,math=math_keys(note)))
        node.set(W+"id",self.note_ids[key])
        set_note_style(node.getparent())

    def finish(self):
        if self.note_part:
            self.note_part._blob=dump(self.notes)

    def relate(self,element,src,part="word/document.xml",dest=None):
        dest=dest if dest is not None else self.doc.part
        rels=src.rels if part=="word/document.xml" else relationships(src.files,part)
        for a in element.findall(".//wp:anchor",NS):
            a.tag="{"+NS["wp"]+"}inline"
            for n in list(a):
                if local(n) not in ("extent","effectExtent","docPr","cNvGraphicFramePr","graphic"):
                    remove(n)
            a.attrib.clear()
        for n in list(element.iter()):
            if n.tag==W+"hyperlink" and n.get(W+"anchor") is not None:
                unwrap(n)
                continue
            if n.tag==W+"footnoteReference":
                self.footnote(src,n)
            if local(n) in ("docPr","cNvPr"):
                self.picture_index+=1
                n.set("id",str(self.picture_index))
                n.set("name","Image"+str(self.picture_index))
                if self.book.plan.anon:
                    for a in ("descr","title"):
                        n.attrib.pop(a,None)
            if n.tag=="{"+NS["wp"]+"}extent":
                cx,cy=int(n.get("cx")),int(n.get("cy"))
                ratio=min(1,Mm(159).emu/max(1,cx),Mm(211).emu/max(1,cy))
                if ratio<1:
                    n.set("cx",str(round(cx*ratio)))
                    n.set("cy",str(round(cy*ratio)))
                    for ext in n.getparent().findall(".//a:xfrm/a:ext",NS):
                        ext.set("cx",n.get("cx"))
                        ext.set("cy",n.get("cy"))
            for attr,old in list(n.attrib.items()):
                if not attr.startswith(R):
                    continue
                if old not in rels:
                    raise ProjectError(f"{src.name} 的 {old} 缺少链接，未向 Word 传递无效目标。")
                kind,target,external=rels[old]
                if kind=="image" and not external:
                    blob=src.files[target]
                    try:
                        imagepart=self.doc.part.package.get_or_add_image_part(io.BytesIO(blob))
                    except Exception as exc:
                        raise ProjectError(f"{src.name} 的 {target} 为不支持的图片类型，已保留原件。请提供 PNG/JPEG 等可嵌入版本。") from exc
                    new=dest.relate_to(imagepart,RT.IMAGE)
                    self.book.proof["images"].append(dict(source=src.id,part=target,container=part,hash=digest(blob)))
                elif kind=="hyperlink" and external and re.match(r"^(?:https?://|mailto:)",target,re.I):
                    if self.book.plan.anon:
                        if n.tag==W+"hyperlink":
                            unwrap(n)
                        else:
                            n.attrib.pop(attr,None)
                        continue
                    new=dest.relate_to(target,RT.HYPERLINK,is_external=True)
                else:
                    raise ProjectError(f"未自动迁移 {src.name} 中的关系 {old}（{kind}）。需要原对象的可编辑兼容版本。")
                n.set(attr,new)

    def paragraph(self,p,b):
        node=clean_source_element(deepcopy(b.node))
        for pp in list(node.findall(W+"pPr")):
            remove(pp)
        isolate_objects(node)
        format_runs(node)
        self.relate(node,b.src)
        self.number(b,p)
        self.substitute(p,b,node)
        if b.role=="picture":
            p.alignment=CENTER

    def title(self,p,b):
        """Keep emphasis, links and scientific indices after removing the old label."""
        if not b.title:
            return
        node=clean_source_element(deepcopy(b.node))
        raw=text(node)
        start=raw.rfind(b.title)
        if start>=0:
            for a in list(node.findall(W+"pPr")):
                remove(a)
            cut_text(node,start+len(b.title),len(raw))
            cut_text(node,0,start)
            # A tab or manual break used to separate the old label is not part of the title.
            at=0
            for c in list(node.iter()):
                if c.tag==W+"t":
                    at+=len(c.text or "")
                elif c.tag in (W+"tab",W+"br",W+"cr") and at in (0,len(b.title)):
                    remove(c)
            for link in list(node.iter(W+"hyperlink")):
                if not text(link):
                    remove(link)
            isolate_objects(node)
            format_runs(node)
            self.relate(node,b.src)
        else:
            # Some section names and bibliography separators are standardized.
            # Never silently flatten scientific super/subscripts or links.
            if any(n.tag in (W+"vertAlign",W+"hyperlink") for n in node.iter()):
                self.book.plan.audit.add("title.rich","question",b.where,
                    "规范化后的文字无法与原稿逐字对齐，预览需核对上标、下标或链接。")
            node=x("w:p")
            prop(prop(node,"w:r"),"w:t").text=b.title
        self.substitute(p,replace(b,node=node),node)

    def substitute(self,p,b,node):
        prefix=text(p._p) if p._p is not node else ""
        expected=prefix+expected_prose(b)
        for link in list(node.iter(W+"hyperlink")):
            if link.get(W+"anchor") is not None:
                unwrap(link)
        children=[n for n in list(node) if n.tag!=W+"pPr"]
        if p._p is node:
            for child in children:
                node.remove(child)
        pos=0
        span_i=0
        for n in children:
            length=len(text(n))
            end=pos+length
            if not length:
                p._p.append(n)
                continue
            if not b.spans or span_i>=len(b.spans) or b.spans[span_i].start>=end:
                p._p.append(n)
                pos=end
                continue
            if n.tag!=W+"r":
                raise ProjectError(f"{b.where} 的引用与特殊对象重叠，停止自动替换，避免改动原文。")
            cursor=pos
            while span_i<len(b.spans):
                span=b.spans[span_i]
                if span.start>=end:
                    break
                if cursor<span.start:
                    before=_clip_run(n,cursor,span.start,pos)
                    if before is not None:
                        p._p.append(before)
                if span.start>=pos:
                    _emit_substitution(p,span)
                cursor=max(cursor,span.end)
                if span.end>end:
                    break
                span_i+=1
            if cursor<end:
                rest=_clip_run(n,cursor,end,pos)
                if rest is not None:
                    p._p.append(rest)
            pos=end
        if text(p._p)!=expected:
            raise ProjectError(f"{b.where} 文字与预期替换不符，保留原稿并停止此轮成稿。")

    def equation(self,p,number,b):
        copy=clean_source_element(deepcopy(b.node))
        if b.label_span:
            cut_text(copy,*b.label_span)
        expr=list(copy.iter(M+"oMath"))
        if not expr:
            raise ProjectError("未能提取可编辑数学对象。"+b.where)
        if text(copy,math=False).strip():
            raise ProjectError("独立公式混有其他可见文字，需确认公式边界。"+b.where)
        p.paragraph_format.keep_together=True
        display=prop(p._p,"m:oMathPara")
        prop(prop(display,"m:oMathParaPr"),"m:jc",**{"m:val":"center"})
        for n in expr:
            display.append(n)
        number.add_run("(")
        self.book.number(number,b)
        number.add_run(")")
        return "".join(text(n) for n in expr)+"("+b.new+")", [digest(math_signature(n).encode()) for n in expr]


def set_note_style(run):
    pr=run.find(W+"rPr")
    if pr is None:
        pr=x("w:rPr")
        run.insert(0,pr)
    for child in list(pr):
        if local(child) in ("rStyle","vertAlign"):
            remove(child)
    pr.insert(0,x("w:rStyle",val="FootnoteReference"))
    prop(pr,"w:vertAlign",val="superscript")
