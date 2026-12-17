"""OOXML reading, safe part resolution and canonical content fingerprints."""
from __future__ import annotations

import posixpath
import re
import zipfile
import zlib
from collections import Counter
from copy import deepcopy
from pathlib import Path
from urllib.parse import unquote

from lxml import etree as ET
from docx.oxml import OxmlElement
from docx.oxml.ns import nsmap, qn

from .common import ProjectError, compact, digest, stable

NS = {**nsmap, "v":"urn:schemas-microsoft-com:vml", "o":"urn:schemas-microsoft-com:office:office",
      "mc":"http://schemas.openxmlformats.org/markup-compatibility/2006",
      "rel":"http://schemas.openxmlformats.org/package/2006/relationships"}
W = "{"+NS["w"]+"}"
M = "{"+NS["m"]+"}"
R = "{"+NS["r"]+"}"
SPACE = "{http://www.w3.org/XML/1998/namespace}space"
TEXT = {W+"t", M+"t"}
XML_OPTIONS = dict(no_network=True, load_dtd=False, resolve_entities=False, recover=False, huge_tree=False)
REV_SIMPLE = {"ins", "del", "moveFrom", "moveTo"}
REV_OTHER = {"pPrChange","rPrChange","sectPrChange","tblGridChange","tblPrChange","trPrChange",
             "tcPrChange","cellIns","cellDel","cellMerge","numberingChange"}
CONTROL_NAMES = {"bookmarkStart","bookmarkEnd","commentRangeStart","commentRangeEnd","commentReference",
                 "proofErr","permStart","permEnd","lastRenderedPageBreak","moveFromRangeStart",
                 "moveFromRangeEnd","moveToRangeStart","moveToRangeEnd","customXmlInsRangeStart",
                 "customXmlInsRangeEnd","customXmlDelRangeStart","customXmlDelRangeEnd"}
DANGEROUS = re.compile(r"\b(?:DDE(?:AUTO)?|INCLUDETEXT|INCLUDEPICTURE|DATABASE|LINK|IMPORT|AUTOTEXT|MACROBUTTON)\b",re.I)


def xml(data: bytes):
    try:
        el = ET.fromstring(data, ET.XMLParser(**XML_OPTIONS))
    except ET.XMLSyntaxError as exc:
        raise ProjectError(f"XML 结构无法读取。{exc}") from exc
    if el.getroottree().docinfo.doctype:
        raise ProjectError("此 XML 含外部声明，不在受支持的 Word 范围内。")
    return el


def dump(node):
    return ET.tostring(node, encoding="UTF-8", standalone=True, xml_declaration=True)


def local(node):
    return ET.QName(node).localname if isinstance(node.tag, str) else ""


def is_on(el):
    return el is not None and el.get(W+"val","1") not in ("false","off","0")


def val(el, path, default=""):
    child = el.find(path, NS)
    return child.get(W+"val", default) if child is not None else default


def x(tag, **attrs):
    elem = OxmlElement(tag)
    for k, v in attrs.items():
        name = k if ":" in k else "w:"+k
        elem.set(qn(name), str(v))
    return elem


def prop(el, tag, **attrs):
    item = x(tag, **attrs)
    el.append(item)
    return item


def text(el, math=True, breaks=False, notes=False):
    if el is None:
        return ""
    result = []
    for node in el.iter():
        if node.tag == W+"t" or (math and node.tag == M+"t"):
            result.append(node.text or "")
        elif notes and node.tag==W+"footnoteReference":
            result.append(node.get(W+"id",""))
        elif breaks and node.tag in (W+"tab",W+"br",W+"cr") and node.getparent().tag==W+"r":
            result.append("\t" if node.tag==W+"tab" else "\n")
    return "".join(result)


def style(p):
    return val(p, "w:pPr/w:pStyle")


def raw_rows(table):
    return [[text(c) for c in r.findall("w:tc",NS)] for r in table.findall("w:tr",NS)]


def row_fingerprint(row,overrides=None):
    cells = []
    for c in row.findall("w:tc",NS):
        vm = c.find("w:tcPr/w:vMerge",NS)
        hm = c.find("w:tcPr/w:hMerge",NS)
        cells.append([val(c,"w:tcPr/w:gridSpan","1"),
                      None if vm is None else vm.get(W+"val","continue"),
                      None if hm is None else hm.get(W+"val","continue"),
                      [overrides[p] if overrides and p in overrides else text(p) for p in c.findall("w:p", NS)], math_keys(c)])
    return stable(cells)


def math_signature(om):
    # Word splits/groups runs when saving. Fingerprint the expression tree and operators,
    # disregarding run styling, default properties and run boundaries.
    def walk(e):
        name = local(e)
        if name == "t":
            return e.text or ""
        if name in ("rPr","ctrlPr","oMathParaPr") or name.endswith("Pr"):
            return ""
        if name == "r":
            return "".join(walk(n) for n in e if n.tag in TEXT)
        if not isinstance(e.tag,str) or not e.tag.startswith(M):
            return ""
        atom = ""
        if name in ("acc", "nary", "groupChr", "d", "bar", "f", "rad"):
            pr = e.find(M+name+"Pr")
            if pr is not None:
                atom = "".join(local(n)+"="+n.get(M+"val","") for n in pr
                               if local(n) in ("chr","begChr","endChr","sepChr","pos","type")
                               and not (local(n)=="type" and n.get(M+"val")=="bar"))
        return "<"+name+atom+">"+"".join(walk(n) for n in e)+"</"+name+">"
    return walk(om)


def math_keys(el):
    return [digest(math_signature(n).encode()) for n in el.iter(M+"oMath")]


def cut_text(elem, start, end):
    """Delete only the exact matched span. Math structures outside it remain untouched."""
    pos = 0
    for item in list(elem.iter()):
        if item.tag not in TEXT:
            continue
        s = item.text or ""
        newpos = pos + len(s)
        if pos < end and newpos > start:
            item.text = s[:max(0,start-pos)]+s[max(0,end-pos):]
            if not item.text:
                parent = item.getparent()
                parent.remove(item)
                if local(parent)=="r" and not any(local(child)!="rPr" for child in parent):
                    parent.getparent().remove(parent)
        pos = newpos


def remove(n):
    if n.getparent() is not None:
        n.getparent().remove(n)


def unwrap(n):
    parent = n.getparent()
    if parent is None:
        return
    pos = parent.index(n)
    children=list(n)
    parent.remove(n)
    for j,c in enumerate(children):
        parent.insert(pos+j,c)


def revisions(root):
    return [n for n in root.iter() if isinstance(n.tag,str) and n.tag.startswith(W) and
            local(n) in REV_SIMPLE | REV_OTHER]


def revision_filter(root, choice):
    """Handle text-level accept/reject only. Never synthesize a paragraph/table revision."""
    items=revisions(root)
    hard = [n for n in items if local(n) in REV_OTHER or local(n.getparent()) in
            ("rPr","pPr","trPr","tcPr","tblPr","numPr")]
    if hard:
        raise ProjectError("存在段落标记、表格或格式修订，不能按纯文字重排，需核实对应版本或已有的完整定稿。")
    for n in reversed(items):
        if choice not in ("accept","reject"):
            raise ProjectError("修订尚未决定。")
        if (local(n) in ("ins","moveTo")) == (choice=="accept"):
            for c in n.iter(W+"delText"):
                c.tag = W+"t"
            for c in n.iter(W+"delInstrText"):
                c.tag = W+"instrText"
            unwrap(n)
        else:
            remove(n)


def clean_source_element(e):
    """No field instruction, macro, revision, tracked owner, or embedded code is executed."""
    for n in list(e.iter())[::-1]:
        name = local(n)
        if name in CONTROL_NAMES or n.tag in (W+"instrText",W+"fldChar",W+"delInstrText",W+"sectPr",
                                               W+"customXmlPr",W+"smartTagPr",
                                               W+"attachedTemplate",W+"altChunk",W+"subDoc"):
            remove(n)
        elif n.tag in (W+"fldSimple", W+"smartTag", W+"customXml", W+"sdtContent"):
            unwrap(n)
        elif n.tag == W+"sdt":
            for c in list(n):
                if local(c) in ("sdtPr", "sdtEndPr"):
                    remove(c)
            unwrap(n)
        elif n.tag == W+"br" and n.get(W+"type") in ("page","column"):
            remove(n)
        if n.tag == W+"r" and not any(local(a)!="rPr" for a in n):
            remove(n)
        for a in list(n.attrib):
            if ET.QName(a).localname.startswith(("rsid","paraId","textId")):
                del n.attrib[a]
    return e


def safe_zip(path, max_unpacked=768*1024*1024):
    try:
        with zipfile.ZipFile(path) as z:
            infos=z.infolist()
            if len(infos)>16000 or sum(x.file_size for x in infos)>max_unpacked:
                raise ProjectError("文档解包体积超过本地内存保护阈值。请分卷提供或精简附件。")
            seen=set()
            for i in infos:
                n = i.filename
                if (n in seen or "\\" in n or n.startswith("/") or ".." in n.split("/")
                        or ":" in n or i.flag_bits & 1 or (n.endswith(".xml") and i.file_size>100*1024*1024)):
                    raise ProjectError(f"文档部件重复、加密、过大或路径异常 {n!r}。")
                seen.add(n)
            return {x.filename:z.read(x) for x in infos if not x.is_dir()}
    except (OSError, zipfile.BadZipFile, RuntimeError, NotImplementedError, EOFError, zlib.error) as exc:
        raise ProjectError(f"无法打开 {Path(path).name}，可能已加密、损坏或并非 DOCX。{exc}") from exc


def internal_target(part, target):
    return posixpath.normpath(posixpath.join(posixpath.dirname(part),unquote(target))).lstrip("/")


def rel_path(part):
    return posixpath.join(posixpath.dirname(part),"_rels",posixpath.basename(part)+".rels")


def relationships(files, part="word/document.xml"):
    key=rel_path(part)
    if key not in files:
        return {}
    result={}
    for n in xml(files[key]):
        if not isinstance(n.tag,str):
            continue
        rid=n.get("Id")
        if not rid or rid in result or not n.get("Type") or not n.get("Target"):
            raise ProjectError(f"{key} 的关联标识 {rid!r} 缺失、重复或目标不完整，无法唯一绑定原对象。")
        ext=n.get("TargetMode")=="External"
        target=n.get("Target","")
        result[rid]=(n.get("Type","").rsplit("/",1)[-1],target if ext else internal_target(part,target),ext)
    return result


WRAPPERS={W+k for k in ("sdt","sdtContent","customXml","smartTag","ins","del","moveFrom","moveTo")}


def paragraph_blocks(body, unsupported=None):
    """Yield top-level paragraphs and tables, including those inside Word content controls."""
    def walk(el,path):
        for i,node in enumerate(el):
            loc=path+str(i+1)
            if node.tag in (W+"p",W+"tbl"):
                yield loc, node
            elif node.tag in WRAPPERS:
                yield from walk(node,loc+".")
            elif unsupported is not None and isinstance(node.tag,str) and not (
                    node.tag.startswith(W) and local(node) in CONTROL_NAMES | {
                        "sectPr","sdtPr","sdtEndPr","customXmlPr","smartTagPr"}):
                unsupported.append((loc,node))
    yield from walk(body,"")


def block_name(loc):
    return "正文对象 "+str(loc)


def _problem(kind,loc,detail):
    return dict(type=kind,location=loc,count=1,detail=detail,hold=True)


def _field_results(root,locate,toc_nodes):
    """Keep only visible cached results, including nested and multi-paragraph fields.

    The result of a nested field in an IF instruction is input to the IF, never prose.
    This pass works on the selected in-memory revision only, without evaluating fields.
    """
    stack=[]
    hidden=[]
    outside=set()
    content=TEXT | {W+k for k in ("sym","drawing","object","pict","footnoteReference","endnoteReference",
                                    "tab","br","cr","softHyphen","noBreakHyphen")}

    def kind_of(code):
        return (code.strip().split(maxsplit=1) or [""])[0].upper()

    def check(kind,code,where,seen):
        if not kind:
            yield _problem("域结构异常",where,"未找到域指令，无法区分正文与结果。")
        elif DANGEROUS.fullmatch(kind):
            yield dict(type="外部或活动域",location=where,count=1)
        if kind and not seen and kind not in {"TOC","TC","XE","TA","SET","ASK"} and not (
                kind=="SEQ" and re.search(r"\\h\b",code,re.I)):
            yield _problem("域缺少显示结果",where,f"{kind[:32]} 域没有可迁移的可见缓存，未执行原指令或猜填内容。")

    for n in root.iter():
        if n.tag==W+"fldChar":
            mode=n.get(W+"fldCharType")
            if mode=="begin":
                if len(stack)>=64:
                    yield _problem("域结构异常",locate(n),"域嵌套超过 64 层，未执行指令。")
                    return
                stack.append(dict(loc=locate(n),code=[],result=False,kind="",seen=False))
            elif mode=="separate" and stack and not stack[-1]["result"]:
                stack[-1]["kind"]=kind_of("".join(stack[-1]["code"]))
                stack[-1]["result"]=True
            elif mode=="end" and stack:
                f=stack.pop()
                code="".join(f["code"])
                yield from check(kind_of(code),code,f["loc"],f["seen"])
            else:
                yield _problem("域结构异常",locate(n),"域的开始、分隔或结束标记未正确配对。")
        elif n.tag==W+"instrText":
            if stack and not stack[-1]["result"]:
                stack[-1]["code"].append(n.text or "")
            else:
                yield _problem("域结构异常",locate(n),"域指令缺少匹配的开始标记。")
        elif n.tag==W+"fldSimple":
            code=n.get(W+"instr","")
            seen=any(c.tag in content and c.tag not in (W+"tab",W+"br",W+"cr")
                     and (c.tag not in TEXT or (c.text or "").strip()) for c in n.iter())
            yield from check(kind_of(code),code,locate(n),seen)
        elif n.tag in content:
            if n.tag in (W+"tab",W+"br",W+"cr") and n.getparent().tag!=W+"r":
                continue
            significant=n.tag not in (W+"tab",W+"br",W+"cr") and (n.tag not in TEXT or (n.text or "").strip())
            if significant:
                for f in reversed(stack):
                    if not f["result"]:
                        break
                    f["seen"]=True
            if any(not f["result"] for f in stack):
                hidden.append(n)
                continue
            if significant:
                p=next(n.iterancestors(W+"p"),None)
                if p is not None:
                    toc=any(f["kind"]=="TOC" for f in stack) or any(
                        kind_of(parent.get(W+"instr",""))=="TOC" for parent in n.iterancestors(W+"fldSimple"))
                    (toc_nodes if toc else outside).add(p)
    for f in stack:
        yield _problem("域结构异常",f["loc"],"域缺少结束标记。")
    for p in outside & toc_nodes:
        yield _problem("目录与正文混排",locate(p),"同一段含目录结果和独立文字，不能整段排除。")
    for n in hidden:
        remove(n)


def _table_issues(table,loc):
    """Check the source grid before the writer infers widths or moves whole rows."""
    # Plain XML wrappers can surround rows, cells and paragraphs. They must be removed
    # before direct-child queries, otherwise a whole record can vanish from the ledger.
    for item in reversed(list(table.iter())):
        if item.tag in (W+"customXmlPr",W+"smartTagPr",W+"sdtPr",W+"sdtEndPr"):
            remove(item)
        elif item.tag in (W+"customXml",W+"smartTag",W+"sdtContent",W+"sdt"):
            unwrap(item)
    rows=table.findall(W+"tr")
    grid=table.findall("w:tblGrid/w:gridCol",NS)
    if not rows or len(grid)>63:
        yield _problem("表格网格异常",loc,"未发现可读取的表行，或列数超过 Word 支持范围。")
        return
    for col in grid:
        width=col.get(W+"w","0")
        if not re.fullmatch(r"[0-9]{1,10}",width):
            yield _problem("表格网格异常",loc,"无法确定网格列宽。")
            return
    if any(n.tag in (W+"tbl",W+"tr",W+"tc",W+"p") and n is not table and n.getparent().tag!={
           W+"tbl":W+"tc", W+"tr":W+"tbl", W+"tc":W+"tr", W+"p":W+"tc"}[n.tag] for n in table.iter()):
        yield _problem("表格结构不兼容",loc,"表行、单元格或段落由特殊控件包裹，不能安全展平。")
        return
    ncols=len(grid)
    vertical=set()
    for i,row in enumerate(rows,1):
        where=f"{loc} · 第 {i} 行"
        if is_on(row.find("w:trPr/w:hidden",NS)):
            yield _problem("隐藏表行",where,"无法确定该行应当显示还是隐藏。")
        if any(val(row,"w:trPr/w:"+name,"0")!="0" for name in ("gridBefore","gridAfter")):
            yield _problem("表格缺列",where,"表行首尾留有空网格，直接重排会改变单元格对应关系。")
            continue
        active=set()
        col=0
        horizontal=False
        for j,cell in enumerate(row.findall(W+"tc"),1):
            at=f"{where}第 {j} 格"
            spans=cell.findall("w:tcPr/w:gridSpan",NS)
            span="1" if not spans else spans[0].get(W+"val","")
            if len(spans)>1 or any(len(cell.findall("w:tcPr/w:"+m,NS))>1 for m in ("vMerge","hMerge")):
                yield _problem("合并单元格异常",at,"同一单元格的合并属性重复。")
                return
            if not re.fullmatch(r"[0-9]{1,3}",span) or not 1<=int(span)<=63:
                yield _problem("合并单元格异常",at,"跨列数量应在 1 至 63 之间。")
                return
            if cell.find(W+"p") is None:
                yield _problem("表格结构不兼容",at,"缺少直接可读取的单元格段落。")
            key=(col,int(span))
            vm=cell.find("w:tcPr/w:vMerge",NS)
            hm=cell.find("w:tcPr/w:hMerge",NS)
            v=vm.get(W+"val","continue") if vm is not None else None
            h=hm.get(W+"val","continue") if hm is not None else None
            if (v is not None and v not in ("restart","continue") or
                h is not None and h not in ("restart","continue") or
                v=="continue" and key not in vertical or h=="continue" and not horizontal):
                yield _problem("合并单元格异常",at,"缺少匹配的合并起点，或相邻行合并跨度不一致。")
            if (v=="continue" or h=="continue") and (text(cell).strip() or any(
                    n.tag in (M+"oMath",W+"drawing",W+"footnoteReference",W+"sym") for n in cell.iter())):
                yield _problem("合并单元格异常",at,"合并延续格内含独立内容，Word 可能隐藏或丢弃该内容。")
            if v:
                active.add(key)
            horizontal=bool(h)
            col+=int(span)
        vertical=active
        ncols=ncols or col
        if not 1<=col<=63 or col!=ncols:
            yield _problem("表格网格异常",where,f"本行跨度合计 {col}，原表网格为 {ncols} 列。")


class Source:
    def __init__(self, path, info):
        self.info=info
        self.id=info["id"]
        self.name=info["name"]
        self.files=safe_zip(path)
        if "word/document.xml" not in self.files:
            raise ProjectError("缺少 word/document.xml，请使用普通 DOCX 稿。")
        self.doc=xml(self.files["word/document.xml"])
        self.body=self.doc.find("w:body", NS)
        if self.body is None:
            raise ProjectError("此 Word 变体缺少可安全读取的标准正文。需由 AI 评估能否在副本中转换，或核实是否另有可编辑稿。")
        self.rels=relationships(self.files)
        self.styles={}
        self.style_nodes={}
        self.toc_nodes=set()
        for n in self.part("styles"):
            if n.tag == W+"style":
                sid = n.get(W+"styleId")
                if not sid or sid in self.style_nodes:
                    raise ProjectError("源稿样式标识缺失或重复，无法唯一确定样式。")
                self.styles[sid]=val(n,"w:name",sid)
                self.style_nodes[sid]=n
        self.nums=self.part("numbering")
        self.notes=self.part("footnotes")
        self.ends=self.part("endnotes")
        self.comments=self.part("comments")
        self.hints={}
        self.locations={node:loc for loc,node in paragraph_blocks(self.body)}
        self.original_blocks=set(self.locations.values())
        self._bookmark_hints()

    def part(self, part):
        key="word/"+part+".xml"
        targets=[target for kind,target,ext in self.rels.values() if kind==part and not ext]
        if len(targets)>1:
            raise ProjectError(f"{part} 存在多个关联部件，需核对原稿。")
        if targets:
            key=targets[0]
        if part=="footnotes" and key!="word/footnotes.xml" and rel_path(key) in self.files:
            raise ProjectError(f"脚注使用了特殊关联路径 {key}，无法安全迁移其中的链接或插图。")
        return xml(self.files[key]) if key in self.files else ET.Element(W+part)

    def _bookmark_hints(self):
        # Pandoc wraps a heading and its contents in structurally nested bookmarks.
        # Ignore Word's short internal bookmarks and never promote ordinary running text.
        ends={n.get(W+"id"):i for i,n in enumerate(self.body) if n.tag==W+"bookmarkEnd"}
        stack=[]
        pending=None
        for i,child in enumerate(self.body):
            if (child.tag==W+"bookmarkStart" and not child.get(W+"name","").startswith("_")
                    and ends.get(child.get(W+"id"),-1)>i+2):
                stack.append(child.get(W+"id"))
                pending=len(stack)
            elif child.tag==W+"bookmarkEnd":
                if child.get(W+"id") in stack:
                    stack.remove(child.get(W+"id"))
                pending=None
            elif child.tag==W+"p":
                if pending and 0<len(text(child).strip())<=70 and not re.search(r"[。？！；，]",text(child)):
                    self.hints[child]=pending
                pending=None
            else:
                pending=None

    def where(self, loc):
        return self.name+" · "+block_name(loc)

    def style_chain(self,sid):
        seen=set()
        while sid and sid not in seen:
            seen.add(sid)
            yield sid
            if sid not in self.style_nodes:
                break
            sid=val(self.style_nodes[sid],"w:basedOn")

    def style_names(self,node):
        for sid in self.style_chain(style(node)):
            yield self.styles.get(sid,sid)
            yield sid

    def toc_entry(self,node):
        return node in self.toc_nodes or any(re.fullmatch(
            r"(?:toc|目录|目次)\s*[1-9]|table\s*of\s*figures|图表目录",name,re.I) for name in self.style_names(node))

    def para_level(self, node):
        # Direct outline level 9 explicitly cancels a heading inherited from a style.
        level=val(node,"w:pPr/w:outlineLvl")
        for sid in self.style_chain(style(node)):
            if level:
                break
            if sid in self.style_nodes:
                level=val(self.style_nodes[sid],"w:pPr/w:outlineLvl")
            if not level:
                for label in (self.styles.get(sid,sid),sid):
                    match=re.fullmatch(r"(?:Heading|标题|章标题)\s*([1-9])",label,re.I)
                    if match:
                        return int(match.group(1))
        return int(level)+1 if level in "012345678" and len(level)==1 else 0

    def materialize_styles(self,p):
        """Retain list identity and semantic run formatting when replacing source styles."""
        ids=list(self.style_chain(style(p)))
        props=p.find(W+"pPr")
        direct=p.find("w:pPr/w:numPr",NS)
        if direct is None or direct.find(W+"numId") is None:
            for key in ids:
                if key not in self.style_nodes:
                    continue
                num=self.style_nodes[key].find("w:pPr/w:numPr",NS)
                if num is None or not val(num,"w:numId"):
                    continue
                if val(num,"w:numId")=="0":
                    break
                if props is None:
                    props=ET.Element(W+"pPr")
                    p.insert(0,props)
                if direct is None:
                    direct=ET.SubElement(props,W+"numPr")
                direct.append(deepcopy(num.find(W+"numId")))
                if direct.find(W+"ilvl") is None:
                    level=val(num,"w:ilvl")
                    num_id=val(num,"w:numId")
                    instance=next((e for e in self.nums.findall(W+"num") if e.get(W+"numId")==num_id),None)
                    if instance is not None:
                        abstract=val(instance,"w:abstractNumId")
                        for item in self.nums.findall(W+"abstractNum"):
                            if item.get(W+"abstractNumId")==abstract:
                                for lvl in item.findall(W+"lvl"):
                                    if val(lvl,"w:pStyle") in ids:
                                        level=lvl.get(W+"ilvl",level)
                                        break
                    if level:
                        direct.insert(0,x("w:ilvl",val=level))
                break
        def inherited(keys):
            attrs={}
            for key in keys:
                if key not in self.style_nodes:
                    continue
                source=self.style_nodes[key].find(W+"rPr")
                if source is None:
                    continue
                for name in ("vertAlign","vanish","strike","dstrike"):
                    attr=source.find(W+name)
                    if attr is not None:
                        attrs.setdefault(attr.tag,attr)
            return attrs

        paragraph_attrs=inherited(ids)
        for run in p.iter(W+"r"):
            rp=run.find(W+"rPr")
            if rp is None and not paragraph_attrs:
                continue
            attrs=paragraph_attrs
            if rp is None:
                rp=ET.Element(W+"rPr")
                run.insert(0,rp)
            elif name:=val(rp,"w:rStyle"):
                attrs=paragraph_attrs | inherited(self.style_chain(name))
            for key,attr in attrs.items():
                if rp.find(key) is None:
                    rp.append(deepcopy(attr))

    def all_parts(self):
        yield "正文",self.doc
        yield "脚注",self.notes
        yield "尾注",self.ends
        for part,b in self.files.items():
            if re.match(r"word/(header|footer)\d+\.xml$",part):
                yield part,xml(b)

    def location(self,node):
        if node in self.locations:
            return self.locations[node]
        for parent in node.iterancestors():
            if parent in self.locations:
                return self.locations[parent]
            if parent.tag==W+"footnote":
                return "脚注 "+parent.get(W+"id","?")
            if parent is self.body:
                path=[]
                while node is not self.body:
                    above=node.getparent()
                    path.append(str(above.index(node)+1))
                    node=above
                return ".".join(reversed(path))
        return "正文"

    def prepare_view(self):
        """Prepare only an approved working copy. Leave all source archive bytes intact."""
        for root in (self.body,*self.notes.findall(W+"footnote")):
            yield from _field_results(root,self.location,self.toc_nodes)
            for p in root.iter(W+"p"):
                self.materialize_styles(p)
            for n in root.iter(W+"vanish"):
                run=n.getparent().getparent()
                if is_on(n) and run is not None and (run.tag!=W+"r" or text(run) or
                        any(c.tag in (W+"drawing",W+"sym",W+"footnoteReference") for c in run)):
                    yield _problem("隐藏文字",self.location(n),"存在显式或样式继承的隐藏内容，不能按普通可见文字重排。")
            for n in root.iter(W+"noBreakHyphen",W+"softHyphen"):
                # A missing intra-word hyphen can join an identifier or change a label.
                n.text="\u2011" if n.tag==W+"noBreakHyphen" else "\u00ad"
                n.tag=W+"t"
        for table in self.body.iter(W+"tbl"):
            if next(table.iterancestors(W+"tbl"),None) is None:
                yield from _table_issues(table,self.location(table))
        ids=set()
        normal=set()
        for note in self.notes.findall(W+"footnote"):
            ident=note.get(W+"id")
            if not ident or ident in ids:
                yield _problem("脚注编号异常","脚注 "+str(ident),"脚注编号缺失或重复。")
            ids.add(ident)
            if note.get(W+"type","normal")=="normal":
                normal.add(ident)
            if note.find(".//w:footnoteReference",NS) is not None:
                yield _problem("脚注嵌套","脚注 "+str(ident),"脚注内另有脚注标记，不能安全迁移。")
        for mark in self.body.iter(W+"footnoteReference"):
            ident=mark.get(W+"id")
            if not ident or ident not in normal or not ident.isdecimal():
                yield _problem("脚注编号异常",self.location(mark),"脚注 "+str(ident)+" 缺少匹配的原文。")
        comment_ids={n.get(W+"id") for n in self.comments.findall(W+"comment")}
        for ref in self.body.iter(W+"commentReference"):
            if ref.get(W+"id") not in comment_ids:
                yield _problem("批注标记异常",self.location(ref),"批注标记缺少对应原文。")
        for root,rels in ((self.body,self.rels),(self.notes,relationships(self.files,"word/footnotes.xml"))):
            for node in root.iter():
                if node.tag in (W+"delText",W+"delInstrText"):
                    yield _problem("修订标记异常",self.location(node),"删除内容缺少对应的修订范围。")
                if node.tag==W+"drawing":
                    extent=node.find(".//wp:extent",NS)
                    if extent is None or any(not re.fullmatch(r"[1-9]\d{0,15}",extent.get(attr,"")) for attr in ("cx","cy")):
                        yield _problem("图形尺寸异常",self.location(node),"未找到有效的原图宽高。")
                    if not any(n.get(R+"embed") or n.get(R+"link") for n in node.findall(".//a:blip",NS)):
                        yield _problem("不支持的绘图对象",self.location(node),"未定位到嵌入图片，可能是图表、形状或组合图形。")
                for attr,rid in node.attrib.items():
                    if not attr.startswith(R):
                        continue
                    info=rels.get(rid)
                    if not info or not info[2] and info[1] not in self.files:
                        yield _problem("失效关系",self.location(node),f"{rid} 没有可用的目标。")
                        continue
                    kind,target,external=info
                    if external:
                        if kind!="hyperlink" or not re.match(r"^(?:https?://|mailto:)",target,re.I):
                            yield _problem("外部链接",self.location(node),f"{rid} 不是可直接保留的普通网址，未访问目标。")
                    elif kind not in {"image","header","footer"}:
                        yield _problem("不支持的关联对象",self.location(node),f"{rid} 引用了 {kind} 部件，不能按普通图片迁移。")

    def inventory(self):
        unexpected=[]
        blocks=list(paragraph_blocks(self.body,unexpected))
        locations=[]
        for loc,node in unexpected:
            kind={W+"altChunk":"外部内容",W+"subDoc":"子文档", "{"+NS["mc"]+"}AlternateContent":"兼容分支"}.get(node.tag,"未识别的正文结构")
            locations.append(_problem(kind,loc,f"无法按普通段落或表格读取 {local(node)}，该部分仅保留于原件。"))
        tags={W+"object":"嵌入对象",W+"altChunk":"外部内容",W+"txbxContent":"文本框",
              "{"+NS["wp"]+"}anchor":"浮动图形",W+"vMerge":"合并单元格", W+"gridSpan":"合并单元格",
              W+"hMerge":"合并单元格", W+"pict":"旧式图形", W+"endnoteReference":"尾注",
              W+"sym":"符号字体",W+"subDoc":"子文档",W+"ruby":"拼音指南", W+"contentPart":"关联内容",
              "{"+NS["mc"]+"}AlternateContent":"兼容分支"}
        for root in (self.body,self.notes):
            for ctrl in root.iter(W+"sdt"):
                if ctrl.find(W+"sdtContent") is None or any(local(n) in
                        ("dataBinding","showingPlcHdr","checkBox","checkbox","repeatingSection")
                        for n in ctrl.iter()):
                    locations.append(_problem("内容控件",self.location(ctrl),"控件依赖外部数据、占位状态或交互功能，需核实实际内容。"))
                else:
                    locations.append(dict(type="静态内容控件",location=self.location(ctrl),count=1))
        for note in self.notes.findall(W+"footnote"):
            for n in note.iter():
                if n.tag in tags and n.tag!=W+"sym" or n.tag==W+"tbl":
                    locations.append(_problem(tags.get(n.tag,"脚注表格"),self.location(n),"脚注内的复杂对象无法按普通脚注保真迁移。"))
        tables=[]
        headings=[]
        for loc,node in blocks:
            names=Counter(tags[n.tag] for n in node.iter() if n.tag in tags)
            if node.tag==W+"tbl":
                tables.append({"loc":loc,"rows":len(node.findall("w:tr",NS)),
                               "cols":len(node.findall("w:tblGrid/w:gridCol",NS)),"merges":names["合并单元格"]})
                if node.find(".//w:tbl",NS) is not None:
                    names["嵌套表格"]+=1
            else:
                lev=self.para_level(node)
                if lev or node in self.hints:
                    headings.append([loc,lev or self.hints[node],text(node)[:120]])
            if node.find(".//w:drawing",NS) is not None:
                props=node.findall(".//wp:docPr",NS)
                if any(re.search(r"公式|equation|math|截图|scan",str(n.attrib),re.I) for n in props):
                    names["疑似截图公式或扫描图"]+=1
            for name,n in names.items():
                if n:
                    locations.append(dict(type=name,location=loc,count=n))
        rev_count=0
        contexts={}
        for part,obj in self.all_parts():
            if part not in ("正文","脚注"):
                fields=[n.text or "" for n in obj.iter(W+"instrText")]+[n.get(W+"instr","") for n in obj.iter(W+"fldSimple")]
                if DANGEROUS.search("".join(fields)):
                    locations.append(dict(type="外部或活动域",location=part,count=1))
            for rev in revisions(obj):
                rev_count+=1
                par=next((a for a in rev.iterancestors() if a in self.locations),None)
                anchor=next((p for p in rev.iterancestors() if p.tag==W+"p"),None)
                snippet="".join(n.text or "" for n in rev.iter() if n.tag in (W+"delText",W+"t",M+"t"))
                record=dict(type="修订 "+local(rev),location=self.locations.get(par,part),count=1,text=snippet[:400])
                if anchor is not None and anchor not in contexts:
                    context={}
                    try:
                        for choice,key in (("reject","before"),("accept","after")):
                            viewed=deepcopy(anchor)
                            revision_filter(viewed,choice)
                            context[key]=text(viewed,breaks=True)[:450]
                    except ProjectError:
                        context["unsupported"]="含格式、表格或段落标记修订，需另核版本。"
                    contexts[anchor]=context
                record.update(contexts.get(anchor,{}))
                locations.append(record)
        # Comment ranges can span runs, paragraphs and table cells. Trace each only
        # once and keep a bounded excerpt, even if many annotations share a paragraph.
        anchors={}
        active=set()
        excerpts={}
        if self.comments.find(W+"comment") is not None:
            for loc,block in blocks:
                for n in block.iter():
                    if n.tag in (W+"commentRangeStart",W+"commentReference"):
                        cid=n.get(W+"id")
                        anchors.setdefault(cid,(loc,block))
                        if n.tag==W+"commentRangeStart":
                            active.add(cid)
                            excerpts[cid]=""
                    elif n.tag==W+"commentRangeEnd":
                        active.discard(n.get(W+"id"))
                    elif n.tag in TEXT:
                        for cid in tuple(active):
                            excerpts[cid]=(excerpts[cid]+(n.text or "")[:250])[:250]
                            if len(excerpts[cid])==250:
                                active.discard(cid)
        for c in self.comments.findall("w:comment",NS):
            cid=c.get(W+"id")
            anchor,para=anchors.get(cid,("无锚点",None))
            locations.append(dict(type="批注 "+str(cid),location=anchor,count=1,text=text(c)[:600],
                                  context=text(para)[:350],anchor=excerpts.get(cid,"")))
        for rid,(kind,target,ext) in self.rels.items():
            if ext or target not in self.files:
                label="外部超链接" if ext and kind=="hyperlink" else ("外部链接" if ext else "失效关系")
                locations.append(dict(type=label,location=rid,count=1))
        for k in self.files:
            if k.startswith(("word/embeddings/", "word/activeX/")) or k.lower().endswith("vbaproject.bin"):
                locations.append(dict(type="活动或嵌入部件",location=k,count=1))
        equations=list(self.body.iter(M+"oMath"))
        display=sum(1 for n in equations if any(a.tag==M+"oMathPara" for a in n.iterancestors()))
        drawings=list(self.body.iter(W+"drawing"))
        if (drawings and (len(compact(text(self.body)))<25 or not headings and
                          len(compact(text(self.body)))<35*len(drawings))):
            locations.append(dict(type="疑似扫描稿",location="全文",count=len(drawings)))
        return dict(id=self.id,name=self.name,role=self.info["role"],sha256=self.info["sha256"],
                    blocks=len(blocks),headings=headings,tables=tables,drawings=len(drawings),
                    equations=len(equations),display=display,inline=len(equations)-display,
                    footnotes=len(list(self.body.iter(W+"footnoteReference"))),
                    comments=len(self.comments.findall("w:comment",NS)),
                    revisions=rev_count,
                    fields=sum(n.tag==W+"fldSimple" or n.get(W+"fldCharType")=="begin"
                               for root in (self.body,self.notes) for n in root.iter(W+"fldChar",W+"fldSimple")),
                    media={k:digest(v) for k,v in self.files.items() if k.startswith("word/media/")},
                    flags=locations)
