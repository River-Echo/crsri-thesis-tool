"""Re-open a finished package and compare to a source-derived migration ledger."""
from __future__ import annotations

import io
import re
import unicodedata
from collections import Counter
from pathlib import Path

from docx import Document

from .common import Audit, PLACEHOLDER, ProjectError, compact, digest, roman, sha
from .ooxml import (M, NS, R, W, is_on, local, math_keys, raw_rows, relationships,
                    revisions, row_fingerprint, safe_zip, style, text, val, xml)
from .rules import institute

ERROR=re.compile(r"错误!\s*(?:未找到|未定义|无法|文档中|无效|不存在)|错误！\s*(?:未找到|未定义|无法|文档中|无效|不存在)|Error!\s*(?:Reference|Bookmark|No |Not |Invalid|Unknown)|#REF!|未找到引用源|未定义书签",re.I)
REF=re.compile(r"^\s*REF\s+(\S+)",re.I)
PAGEREF=re.compile(r"^\s*PAGEREF\s+(\S+)",re.I)


def normal(s):
    return compact(unicodedata.normalize("NFKC",s or "")).replace("−","-").replace("–","-").replace("\u200e","")


def facing_n(m):
    return m[0] if m else 0


def paragraph_for(mark):
    # Word can hoist a bookmark whose first run is a field to a sibling of the paragraph.
    if mark is None:
        return None
    cur=mark
    while cur is not None:
        if cur.tag==W+"p":
            return cur
        if cur.tag in (W+"tc",W+"body"):
            break
        cur=cur.getparent()
    n=mark.getnext()
    while n is not None and local(n) in ("bookmarkStart","bookmarkEnd","proofErr"):
        n=n.getnext()
    if n is not None and n.tag==W+"tc" and mark.getparent().tag==W+"tr":
        # Word can move a bookmark around a full display equation to the
        # cell boundary, immediately before the cell containing the formula.
        return n.find(W+"p")
    return n if n is not None and n.tag==W+"p" else None


def content_for(block,marks):
    paragraph=paragraph_for(marks.get(block["mark"]))
    if paragraph is None or not block.get("display_equation"):
        return paragraph
    return next(paragraph.iterancestors(W+"tr"),None)


def inline_ledger(files,proof,doc=None,marks=None):
    """Record semantic positions independent of Word's splitting of runs.

    The first snapshot is made from the generated, inert package before Office
    touches it. The source ledger separately checks text, math and data rows.
    Only nontrivial attributes are recorded, keyed by persistent object anchor.
    """
    if doc is None:
        doc=xml(files["word/document.xml"])
    if marks is None:
        marks={e.get(W+"name"):e for e in doc.iter(W+"bookmarkStart")}
    records={}
    image_cache={}
    num_ids={}
    numbered=xml(files["word/numbering.xml"]) if "word/numbering.xml" in files else ()
    nums={n.get(W+"numId"):n for n in numbered if n.tag==W+"num"}
    formats={n.get(W+"abstractNumId"):n for n in numbered if n.tag==W+"abstractNum"}
    def describe_key(num):
        nid=val(num,"w:numId")
        level=val(num,"w:ilvl","0")
        instance=nums.get(nid)
        abstract=formats.get(val(instance,"w:abstractNumId")) if instance is not None else None
        index=num_ids.setdefault(nid,len(num_ids))
        if abstract is None:
            return [index,level,"未定义"]
        para=next((v for v in abstract.findall(W+"lvl") if v.get(W+"ilvl")==level),None)
        force=next((v for v in instance.findall(W+"lvlOverride") if v.get(W+"ilvl")==level),None)
        if force is not None and force.find(W+"lvl") is not None:
            para=force.find(W+"lvl")
        start=val(force,"w:startOverride") if force is not None else ""
        if para is None:
            return [index,level,"缺少层级"]
        return [index,level,val(para,"w:numFmt","decimal"),val(para,"w:lvlText"),start or val(para,"w:start","1")]
    def read_object(key,element,rels):
        if element is None:
            return
        events=[]
        offset=0
        for line,p in enumerate(element.iter(W+"p")):
            numbering=p.find("w:pPr/w:numPr",NS)
            if numbering is not None and val(numbering,"w:numId") not in ("","0"):
                events.append(["list",line,describe_key(numbering)])
            vertical=""
            for n in p.iter():
                if n.tag==W+"r":
                    rp=n.find(W+"rPr")
                    vertical=""
                    if rp is not None:
                        vertical=val(rp,"w:vertAlign","superscript" if val(rp,"w:rStyle")=="CRSup" else "")
                        if vertical=="baseline":
                            vertical=""
                        for tag in ("strike","dstrike","vanish"):
                            if is_on(rp.find(W+tag)):
                                vertical+="+"+tag
                elif n.tag in (W+"t",M+"t"):
                    end=offset+len(n.text or "")
                    if vertical and n.tag==W+"t" and end>offset:
                        if events and events[-1][:3]==["script",line,vertical] and events[-1][-1]==offset:
                            events[-1][-1]=end
                        else:
                            events.append(["script",line,vertical,offset,end])
                    offset=end
                elif n.tag==W+"ptab":
                    events.append(["tab",line,offset,n.get(W+"alignment"),n.get(W+"relativeTo")])
                elif n.tag in (W+"br",W+"cr",W+"tab",W+"sym",W+"footnoteReference",W+"footnoteRef",
                                W+"noBreakHyphen",W+"softHyphen") and n.getparent().tag==W+"r":
                    kind="br" if n.tag==W+"cr" else local(n)
                    events.append([kind,line,offset,n.get(W+"char",""),n.get(W+"font",""),n.get(W+"id","")])
                elif n.tag==W+"hyperlink" and n.get(R+"id"):
                    link=rels.get(n.get(R+"id"))
                    if link and link[2]:
                        events.append(["url",line,offset,link[1],text(n)])
                    elif not link:
                        events.append(["url",line,offset,"失效"])
                elif n.tag=="{"+NS["a"]+"}blip":
                    link=rels.get(n.get(R+"embed"))
                    target=link[1] if link else ""
                    if target not in image_cache:
                        image_cache[target]=digest(files[target]) if target in files else "失效"
                    events.append(["image",line,offset,image_cache[target]])
                elif n.tag==W+"instrText":
                    code=" ".join((n.text or "").split())
                    code=re.sub(r"\s+\\\*\s+MERGEFORMAT$","",code,flags=re.I)
                    if re.match(r"^(REF|SEQ)\b",code,re.I):
                        events.append(["field",line,offset,code])
        if events:
            records[key]=events
    rels=relationships(files)
    for b in proof["blocks"]:
        read_object(b["mark"],content_for(b,marks),rels)
    for t in proof["tables"]:
        for seg in t["parts"]:
            anchor=marks.get(seg["mark"])
            tbl=next((n for n in anchor.iterancestors() if n.tag==W+"tbl"),None) if anchor is not None else None
            read_object(seg["mark"],tbl,rels)
    if "word/footnotes.xml" in files:
        rels=relationships(files,"word/footnotes.xml")
        for n in xml(files["word/footnotes.xml"]):
            i=n.get(W+"id","")
            if i.isdigit() and int(i)>0:
                read_object("note"+i,n,rels)
    return records


def verify_inline(files,proof,doc,marks,audit):
    if "inline_ledger" not in proof:
        return
    expected=proof["inline_ledger"]
    actual=inline_ledger(files,proof,doc,marks)
    names={b["mark"]:b["where"] for b in proof["blocks"]}
    names.update({s["mark"]:t["where"] for t in proof["tables"] for s in t["parts"]})
    labels={"field":"域指令或位置","list":"列表编号或级别","script":"上下标、隐藏或删除线",
            "image":"图片锚点或内容","url":"链接目标","tab":"制表符","br":"手动换行","sym":"符号"}
    bad=[]
    for key in sorted(set(actual)|set(expected)):
        left,right=expected.get(key,[]),actual.get(key,[])
        if left!=right:
            i=next((i for i,(a,b) in enumerate(zip(left,right)) if a!=b),min(len(left),len(right)))
            kind=(left if i<len(left) else right)[i][0]
            bad.append(names.get(key,"脚注 "+key[4:])+" "+labels.get(kind,"脚注位置或特殊字符")+"变化")
    structure_report(audit,"inline.detail","已按文字位置核对上下标、列表、脚注、换行、制表符、链接、图像及引用指令。",bad)


def content_of_bookmark(mark):
    if mark is None:
        return None
    ident=mark.get(W+"id")
    value=[]
    for n in mark.itersiblings():
        if n.tag==W+"bookmarkEnd" and n.get(W+"id")==ident:
            return "".join(value)
        value.append(text(n))
    return None


def structure_report(audit,code,ok,bad,scope="Word"):
    if bad:
        audit.add(code,"fail",scope,f"{len(bad)} 处异常。"+" / ".join(map(str,bad[:8])))
    else:
        audit.add(code,"pass",scope,ok)


def ref_names(node):
    return [m[1] for n in node.iter(W+"instrText") if (m:=REF.match(n.text or ""))]


def leaf_issues(kind,value,proof):
    """Check field values against the intake ledger, not against another copy of the output."""
    if "leaf_fields" not in proof:
        return []
    fields=proof["leaf_fields"]
    expected=[]
    bad=[]
    degree=proof["degree"]
    clean=normal(value)
    def need(*keys):
        for key in keys:
            if fields.get(key):
                expected.append((key,fields[key]))
    if kind=="cover":
        if (degree=="硕士")!=("学位类别" in clean) or degree+"学位论文" not in clean:
            bad.append("学位封面或专属栏")
        need("secret","student_id","title","subtitle","author","major","direction","cover_date")
        expected+= [("导师",s) for s in re.split(r"[\n;；]",fields.get("supervisor","")) if s.strip()]
        if degree=="硕士":
            need("degree_type")
    elif kind=="spine":
        need("title","author")
        expected.append(("单位","长江科学院"))
    elif kind=="info":
        need("classification","udc","secret","school_code","unit","author","student_id","title","subtitle",
             "title_en","subtitle_en","language","abstract_language","word_count","page_count","major","direction",
             "supervisor_unit","chair","committee")
        expected.extend([("导师",s) for s in re.split(r"[\n;；]",fields.get("supervisor","")) if s.strip()])
        expected.append(("申请级别","申请学位级别："+degree))
        expected.append(("关键词","论文关键词："+"；".join(proof.get("keywords",[]))))
        for prefix,key in (("论文提交日期：","submitted"),("论文答辩日期：","defended"),
                           ("学位授予单位和日期：长江科学院","awarded")):
            expected.append((key,prefix+fields.get(key,"")))
    elif kind=="english":
        need("title_en","subtitle_en","degree_en","author_en","unit_en","cover_date_en")
        expected+=[("英文导师",s) for s in re.split(r"[\n;；]",fields.get("supervisor_en","")) if s.strip()]
        expected.append(("英文机构","Changjiang River Scientific Research Institute"))
    elif kind in ("declaration","authorization"):
        if any(s["role"]==kind for s in proof["signed"]):
            return []
        resource=institute()
        if kind=="declaration":
            form="".join(resource["declaration"])+"论文作者(签名)：年月日"
        else:
            heading,intro,*lines=resource["license"]
            form=heading+intro
            for i,line in enumerate(lines,1):
                if "即时" in line:
                    line=re.sub(r"[☐□](即时|一年|两年)",lambda m:
                                ("☑" if fields.get("release")==m[1] else "☐")+m[1],line)
                form+=str(i)+"."+line
            form+="论文作者(签名)：导师签名（签名）：年月日年月日"
            expected+=[("公布选择",("☑" if fields.get("release")==item else "☐")+item) for item in ("即时","一年","两年")]
        if clean!=normal(form):
            bad.append("院版原文、选项或签字栏与空白表不一致")
    elif kind=="back":
        expected+=[("复制权限",("☑" if fields.get("copy")==item else "☐")+item) for item in ("是","否")]
        for key,left,right in (("partial_year","如复印，从","年起"),("full_year","从","年起可全文"),
                               ("partial_percent","可复印全文的","％"),("declass_year","至","年解密")):
            if fields.get(key) and (key!="declass_year" or fields.get("secret")!="无"):
                expected.append((key,left+fields[key]+right))
        if fields.get("secret")=="无" and "年解密" in clean:
            bad.append("非保密封底多出解密栏")
    for field,want in expected:
        if normal(want) not in clean:
            bad.append(field)
    return bad


def verify_leaves(doc,proof,audit):
    if "leaf_fields" not in proof:
        return
    parts=[[]]
    stray=[]
    tracked={paragraph_for(mark) for mark in doc.iter(W+"bookmarkStart")
             if re.fullmatch("B[a-f0-9]{14}",mark.get(W+"name",""))}
    for node in doc.find(W+"body"):
        if node.tag not in (W+"p",W+"tbl",W+"sdt"):
            continue
        parts[-1].append(node)
        if node.find("w:pPr/w:sectPr",NS) is not None:
            parts.append([])
    errors=[]
    for leaf,nodes in zip(proof["pages"],parts):
        if not leaf["mode"]:
            values="".join(text(v) for v in nodes)
            bad=leaf_issues(leaf["kind"],values,proof)
            if bad:
                errors.append(leaf["title"]+" "+"、".join(bad[:6]))
            if (leaf["kind"] in ("declaration","authorization") and
                    not any(s["role"]==leaf["kind"] for s in proof["signed"])):
                body_style="CRSign" if leaf["kind"]=="authorization" else "CRDeclaration"
                body_size="28" if body_style=="CRSign" else "32"
                expected_count=6 if body_style=="CRSign" else 2
                body=[node for node in nodes if node.tag==W+"p" and style(node)==body_style and text(node)]
                if len(body)!=expected_count or any(el.get(W+"val")!=body_size for p in body
                                                   for el in p.findall("w:r/w:rPr/w:sz",NS)):
                    errors.append(leaf["title"]+" 正文样式或字号不符")
            if leaf["kind"]=="cover":
                tbl=next((v for v in nodes if v.tag==W+"tbl"),None)
                if tbl is None or any(len(r.findall(W+"tc"))<2 or compact(text(r.findall(W+"tc")[1])) for r in tbl.findall(W+"tr")):
                    errors.append("封面分类号和 UDC 未留空")
            continue
        if leaf["kind"] in ("toc","figlist","tablist"):
            continue
        for node in nodes:
            if node.tag!=W+"p" or not text(node):
                continue
            if node not in tracked and style(node)!="CRContinue":
                stray.append(leaf["title"]+" 多出未经登记的段落 "+text(node)[:20])
    leaves=[leaf["title"] for leaf in proof["pages"] if not leaf["mode"]]
    result="按本轮清点资料核对"+"、".join(leaves)+"。" if leaves else "本版按已确认范围不含单独的封面、题名、签署页或封底。"
    structure_report(audit,"leaves",result,errors)
    structure_report(audit,"extra","正文未发现未登记的额外文字段落。",stray)


def verify_styles(files,proof,marks,audit):
    root=xml(files["word/styles.xml"])
    styles={s.get(W+"styleId"):s for s in root.iter(W+"style")}
    names={k:val(st,"w:name").lower() for k,st in styles.items()}
    ids={v:k for k,v in names.items()}
    def effective(key,path,attr):
        seen=set()
        while key in styles and key not in seen:
            seen.add(key)
            st=styles[key]
            item=st.find(path,NS)
            if item is not None and item.get(W+attr) is not None:
                return item.get(W+attr)
            key=val(st,"w:basedOn")
        return ""
    errors=[]
    values={
        "crtext":("宋体",24,288),"crabs":("宋体",24,360),"crinfo":("宋体",28,360),
        "crbib":("宋体",24,288),"crrunning":("宋体",21,240),"crfigure":("黑体",21,288),
        "crtable":("黑体",21,288),"crmath":("宋体",21,288),"crcell":("宋体",21,252),
        "heading 1":("黑体",32,288),"heading 2":("黑体",28,288),"heading 3":("黑体",24,288),
        "crabshead":("黑体",36,288),"crtochead":("宋体",36,288),
        "crdeclaration":("宋体",32,360),"crsign":("宋体",28,360),"crsignhead":("黑体",44,288),
    }
    if effective(ids.get("crsign"),"w:rPr/w:spacing","val")!="-18":
        errors.append("院版空白授权说明字距不符")
    for name,(east,size,line) in values.items():
        key=ids.get(name)
        actual=[effective(key,path,attr) for path,attr in
                [("w:rPr/w:rFonts","eastAsia"),("w:rPr/w:rFonts","ascii"),("w:rPr/w:sz","val"),("w:pPr/w:spacing","line")]]
        if actual!=[east,"Times New Roman",str(size),str(line)]:
            errors.append(name+" 字体、字号或行距不符")
    for b in proof["blocks"]:
        p=paragraph_for(marks.get(b["mark"]))
        if p is not None and names.get(style(p))!=b["style"].lower():
            errors.append(b["where"]+" 段落样式变化")
    structure_report(audit,"styles",f"检查 {len(values)} 种样式的继承字体、字号与行距，逐块核对实际段落样式。",errors)


def check_geometry(files,doc,proof,audit):
    errors=[]
    sections=list(doc.iter(W+"sectPr"))
    rels=relationships(files)
    settings=xml(files["word/settings.xml"])
    if not is_on(settings.find(W+"evenAndOddHeaders")):
        errors.append("未启用奇偶页不同页眉")
    started=set()
    for i,sp in enumerate(sections,1):
        for tag,attrs in (("pgSz",{"w":11906,"h":16838}),
                          ("pgMar",{"left":1417,"right":1417,"top":1417,"bottom":1417,"footer":1020,"header":1020})):
            item=sp.find(W+tag)
            for k,v in attrs.items():
                if item is None or abs(int(item.get(W+k,"0"))-v)>2:
                    errors.append(f"节 {i} 的 {k}")
        if i>len(proof["pages"]):
            errors.append("多余节 "+str(i))
            continue
        leaf=proof["pages"][i-1]
        if leaf["mode"]:
            if is_on(sp.find(W+"titlePg")):
                errors.append(f"节 {i} 启用了独立首页，页眉或页码可能消失")
            pg=sp.find(W+"pgNumType")
            fmt=pg.get(W+"fmt","decimal") if pg is not None else "decimal"
            start=pg.get(W+"start") if pg is not None else None
            if fmt!=("upperRoman" if leaf["mode"]=="front" else "decimal"):
                errors.append(f"节 {i} 页码样式错误")
            if start!=(None if leaf["mode"] in started else "1"):
                errors.append(f"节 {i} 页码起点错误")
            started.add(leaf["mode"])
            headers={}
            for el in sp.findall(W+"headerReference"):
                rel=rels.get(el.get(R+"id"))
                if rel is not None and rel[1] in files:
                    headers[el.get(W+"type")]=text(xml(files[rel[1]]))
            if compact(headers.get("even",""))!="长江科学院"+proof["degree"]+"学位论文":
                errors.append(f"节 {i} 的偶页学位页眉")
            if compact(headers.get("default",""))!=compact(leaf["title"]):
                errors.append(f"节 {i} 的奇页栏目")
            for kind in ("header","footer"):
                if sorted(ref.get(W+"type","") for ref in sp.findall(W+kind+"Reference"))!=["default","even"]:
                    errors.append(f"节 {i} 奇偶页"+("页眉" if kind=="header" else "页脚")+"引用不全")
            for el in sp.findall(W+"footerReference"):
                rel=rels.get(el.get(R+"id"))
                if rel is None or rel[0]!="footer" or rel[1] not in files or not any(re.fullmatch(r"\s*PAGE(?:\s+\\\*\s+MERGEFORMAT)?\s*",n.text or "",re.I)
                                                                  for n in xml(files[rel[1]]).iter(W+"instrText")):
                    errors.append(f"节 {i} 的页脚缺 PAGE 域")
    if len(sections)!=len(proof["pages"]):
        errors.append(f"分节数 {len(sections)}")
    structure_report(audit,"geometry",f"共 {len(sections)} 节，A4，四侧 25 mm，页眉页脚距边 18 mm，奇偶页眉与学位一致。",errors)


def verify_toc(doc,proof,marks,locations,audit,updated):
    codes=[(n.text or "").strip() for n in doc.iter(W+"instrText")]
    n_toc=sum(re.match(r"^TOC\b",c,re.I) is not None for c in codes)
    expected=sum(m["kind"] in ("toc","tablist","figlist") for m in proof["pages"])
    if not updated:
        audit.add("toc","skip","目录","未通过 Word 更新目录和页码。本次仅作结构性预览。")
        return
    errors=[]
    if n_toc!=expected:
        errors.append(f"目录域数 {n_toc} / {expected}")
    toc=[]
    for p in doc.iter(W+"p"):
        codes=[n.text or "" for n in p.iter(W+"instrText")]
        links=[m[1] for code in codes if (m:=PAGEREF.match(code))]
        if not links:
            continue
        for key in links:
            anchor=marks.get(key)
            target=paragraph_for(anchor)
            if target is None:
                errors.append("目录目标丢失 "+key)
                continue
            ids=[n.get(W+"name","") for n in target.iter(W+"bookmarkStart")]
            id_=next((k for k in ids if k in locations),None)
            if not id_:
                errors.append("目录目标无实测页 "+text(target)[:12])
                continue
            pn=locations[id_][1]
            front=next((it["mode"]=="front" for it in proof["pages"] if it["mark"] in ids),False)
            expected_number=roman(pn) if front else str(pn)
            title=text(target)
            toc_text=text(p)
            if normal(toc_text)!=normal(title+expected_number):
                errors.append(f"{title[:15]} 应指向 {expected_number}，实际 {toc_text[-8:]}")
            toc.append((normal(title),expected_number))
    expected_titles=[normal(m["title"]) for m in proof["pages"] if m["mode"] and m["kind"]!="other"]
    expected_titles.extend(normal(b["expected"]) for b in proof["blocks"] if
                           (b["role"]=="heading" and b["level"]<=3) or b["role"] in ("figcap","tabcap"))
    if Counter(x[0] for x in toc)!=Counter(expected_titles):
        missing=Counter(expected_titles)-Counter(t[0] for t in toc)
        extra=Counter(t[0] for t in toc)-Counter(expected_titles)
        errors.append(f"目录缺项 {list(missing)[:3]}，多项 {list(extra)[:3]}")
    structure_report(audit,"toc",f"{n_toc} 个目录及清单域，{len(toc)} 条可跳转条目与 Word 目标页逐条一致。",errors)
    return toc


def verify_blocks(doc,proof,marks,audit,updated):
    bad_text,bad_math,bad_links,bad_order,bad_notes=[],[],[],[],[]
    expected_marks=[b["mark"] for b in proof["blocks"]]
    actual=[m.get(W+"name") for m in doc.iter(W+"bookmarkStart") if re.fullmatch("B[a-f0-9]{14}",m.get(W+"name",""))]
    if actual!=expected_marks:
        bad_order.append("内容块数量或次序不符")
    expected_footnotes=proof["notes"]
    actual_footnotes=[e.get(W+"id") for e in doc.iter(W+"footnoteReference")]
    if actual_footnotes!=[str(v["new"]) for v in expected_footnotes]:
        bad_notes.append("脚注锚点次序变化")
    for b in proof["blocks"]:
        p=content_for(b,marks)
        if p is None:
            bad_text.append(b["where"]+" 无定位标记")
            continue
        if b.get("display_equation"):
            cells=p.findall(W+"tc")
            if (len(cells)!=3 or text(cells[0]) or not is_on(p.find("w:trPr/w:cantSplit",NS))
                    or len(cells[1].findall("w:p/m:oMathPara/m:oMath",NS))!=len(b["math"])
                    or text(cells[2])!="("+b["new"]+")" or val(cells[2],"w:p/w:pPr/w:jc")!="right"):
                bad_math.append(b["where"]+" 独立公式显示、同页布局或右侧编号异常")
        if text(p)!=b["expected"]:
            bad_text.append(b["where"]+" 文本或数字不同")
        if "displayed" in b and text(p,notes=True)!=b["displayed"] and text(p)==b["expected"]:
            bad_notes.append(b["where"]+" 脚注锚点位置变化")
        if math_keys(p)!=b["math"]:
            bad_math.append(b["where"])
        links=[]
        cites=[]
        for n in p.iter(W+"instrText"):
            m=REF.match(n.text or "")
            if not m:
                continue
            links.append(m[1])
            if m[1] not in marks:
                bad_links.append(b["where"]+" 未定义目标")
            r=n.getparent()
            if val(r,"w:rPr/w:rStyle")=="CRSup" or val(r,"w:rPr/w:vertAlign")=="superscript":
                cites.append(m[1])
        if links!=b["refs"]:
            bad_links.append(b["where"]+" 引用串号或缺域")
        if cites!=b["cites"]:
            bad_links.append(b["where"]+" 引文上标或顺序")
        if b["role"]=="reference" and not text(p).startswith("["+b["new"]+"]"):
            bad_links.append(b["where"]+" 文献次序")
        if b["role"] in ("figcap","tabcap"):
            sibs=p.itersiblings(preceding=b["role"]=="figcap")
            obj=next((item for item in sibs if item.tag in (W+"p",W+"tbl")),None)
            if obj is None or (b["role"]=="figcap" and obj.find(".//w:drawing",NS) is None) or (b["role"]=="tabcap" and obj.tag!=W+"tbl"):
                bad_order.append(b["where"]+" 题注位置")
    for obj in proof["sequence"]:
        if content_of_bookmark(marks.get(obj["bookmark"]))!=obj["value"]:
            bad_links.append(obj["target"]+" 目标号码变化")
        stem={"tabcap":"CRTab","figcap":"CRFig","equation":"CREq","reference":"CRBibN"}.get(obj["kind"])
        if stem:
            p=paragraph_for(marks.get(obj["bookmark"]))
            prefix,_,value=obj["value"].rpartition(".")
            expected="SEQ "+stem+prefix+(r" \r 1" if value=="1" else "")+r" \* ARABIC"
            fields=[] if p is None else [" ".join((n.text or "").split()) for n in p.iter(W+"instrText")
                                         if re.match(r"\s*SEQ\b",n.text or "",re.I)]
            if fields!=[expected]:
                bad_links.append(obj["target"]+" SEQ 类型、章号或重置规则变化")
    if len(list(doc.iter(W+"bookmarkStart")))!=len(marks):
        bad_links.append("重名书签")
    if any(ERROR.search(text(n)) for n in doc.iter(W+"p")):
        bad_links.append("域错误文字")
    n_links=sum(len(b["refs"]) for b in proof["blocks"])
    n_seq=sum(1 for n in doc.iter(W+"instrText") if re.match(r"^\s*SEQ\b",n.text or ""))
    if n_seq!=sum(e["kind"] in ("tabcap","figcap","equation","reference") for e in proof["sequence"]):
        bad_links.append("SEQ 编号域数量不符")
    structure_report(audit,"verbatim",f"{len(expected_marks)} 个内容块按来源逐段核对，文字及数字与批准的格式变更一致。",bad_text+bad_order)
    total=sum(len(b["math"]) for b in proof["blocks"])+sum(len(t["math"]) for t in proof["tables"])
    in_tables=sum(len(t["math"]) for t in proof["tables"])
    if total!=proof["summary"]["inline"]+proof["summary"]["equations"]:
        bad_math.append("原稿与成稿公式总数不同")
    for tb in proof["tables"]:
        actual_keys=[]
        for seg in tb["parts"]:
            obj=marks.get(seg["mark"])
            table=next((a for a in obj.iterancestors() if a.tag==W+"tbl"),None) if obj is not None else None
            if table is not None:
                for r in table.findall(W+"tr")[tb["header"] if seg["index"] else 0:]:
                    actual_keys.extend(math_keys(r))
        if actual_keys!=tb["math"]:
            bad_math.append(tb["where"]+" 表内公式变化")
    structure_report(audit,"math",f"原稿 {total} 个公式，其中表内 {in_tables} 个，已按运算结构、符号及上下标核对。",bad_math)
    count_all=sum(bool(REF.match(n.text or "")) for n in doc.iter(W+"instrText"))
    continuation=sum(max(0,len(t["parts"])-1) for t in proof["tables"] if t["caption"])
    table_links=sum(len(row) for t in proof["tables"] for seg in t["parts"] for row in
                    t.get("refs",[])[:t["header"]]+t.get("refs",[])[seg["start"]:seg["end"]])
    if count_all!=n_links+continuation+table_links:
        bad_links.append("REF 总数与清单不一致")
    structure_report(audit,"bindings",f"{n_seq} 个 SEQ 域，{n_links} 个正文、{table_links} 个表内及 {continuation} 个续表 REF 域，位置、目标、序号及正文引文上标一致。",bad_links)
    return bad_notes


def verify_tables(doc,proof,marks,locations,audit):
    errors=[]
    layout_errors=[]
    count=0
    for tb in proof["tables"]:
        output=[]
        formulas=[]
        for seg in tb["parts"]:
            mark=marks.get(seg["mark"])
            tbl=next((a for a in mark.iterancestors() if a.tag==W+"tbl"),None) if mark is not None else None
            if tbl is None:
                errors.append(tb["where"]+" 缺少表段")
                continue
            rows=tbl.findall(W+"tr")
            h=tb["header"]
            actual=[row_fingerprint(r) for r in rows]
            if "refs" in tb and [ref_names(r) for r in rows]!=tb["refs"][:h]+tb["refs"][seg["start"]:seg["end"]]:
                errors.append(tb["where"]+" 表格内引用目标不符")
            if len(rows)!=seg["rows"] or actual[:h]!=tb["keys"][:h]:
                errors.append(tb["where"]+" 数据行数或表头不同")
            if any(not is_on(r.find("w:trPr/w:tblHeader",NS)) for r in rows[:h]):
                layout_errors.append(tb["where"]+" 表头未设重复")
            if any(is_on(r.find("w:trPr/w:tblHeader",NS)) for r in rows[h:]):
                layout_errors.append(tb["where"]+" 数据行被误设为重复表头")
            if seg["index"]:
                prev=next((a for a in tbl.itersiblings(preceding=True) if a.tag in (W+"p",W+"tbl")),None)
                if prev is None or normal(text(prev))!=normal("表"+tb["caption"]+"（续）"):
                    layout_errors.append(tb["where"]+" 续表标记缺失或编号错误")
                elif tb.get("caption_mark") and ref_names(prev)!=[tb["caption_mark"]]:
                    layout_errors.append(tb["where"]+" 续表题指向其他表格")
            offset=h if seg["index"] else 0
            if seg.get("repeat"):
                repeat=seg["repeat"]
                if (not seg["index"] or len(actual)<=h or actual[h]!=repeat["key"] or
                    text(rows[h].find(W+"tc"))!=tb["cells"][repeat["origin"]][0]):
                    errors.append(tb["where"]+" 续页组名、合并或数据与获准的原行不同")
                else:
                    actual[h]=tb["keys"][seg["start"]]
            output.extend(actual[offset:])
            for row in rows[offset:]:
                formulas.extend(math_keys(row))
            if locations:
                a=locations.get(seg["mark"])
                z=locations.get(seg["last"])
                if not a or not z or a[0]!=z[2]:
                    layout_errors.append(tb["where"]+" 一个表段跨页，需再次定位续表")
        if output!=tb["keys"]:
            diff=next((i+1 for i,(a,b) in enumerate(zip(output,tb["keys"])) if a!=b),min(len(output),len(tb["keys"]))+1)
            errors.append(f"{tb['where']} 第 {diff} 行起数据、单位、合并关系或行序不同")
        if formulas!=tb["math"]:
            errors.append(tb["where"]+" 表格内公式结构变化")
        count+=len(output)
    structure_report(audit,"rows",f"{len(proof['tables'])} 张来源表，{count} 行（含每表原始表头一次），逐格文字、合并和行序一致。",errors)
    if locations:
        structure_report(audit,"continuation","重复表头、续表编号与各段实际起止页一致。",layout_errors)
    else:
        audit.add("continuation","skip","Word","未取得实际分页，续表排版待查。")


def verify_placement(proof,locations,audit):
    if not locations:
        audit.add("placement","skip","图表位置","尚无 Word 实测分页。")
        return
    by_id={b["id"]:b for b in proof["blocks"]}
    index={b["id"]:i for i,b in enumerate(proof["blocks"])}
    number_marks={s["target"]:s["bookmark"] for s in proof.get("sequence",[])}
    errors=[]
    checked=set()
    for item in proof["links"]:
        if item["kind"] not in ("tabcap","figcap") or item["id"] not in by_id:
            continue
        mention=by_id[item["id"]]
        for key in item["targets"]:
            if key in checked or key not in by_id:
                continue
            cap=by_id[key]
            if mention["page"]!=cap["page"]:
                continue
            checked.add(key)
            a=locations.get(mention["mark"])
            b=locations.get(cap["mark"])
            if not a or not b or index[mention["id"]]>=index[key] or b[0]<a[0] or b[0]>a[2]+1:
                errors.append(cap["where"]+" 未在本章首次提及的下方或下一页")
    for i,b in enumerate(proof["blocks"]):
        if b.get("display_equation"):
            ident=number_marks.get(b["id"])
            a,c=locations.get(b["mark"]),locations.get(ident)
            if not a or not c or a[0]!=a[2] or a[0]!=c[0] or a[0]!=c[2]:
                errors.append(b["where"]+" 独立公式与编号未能完整同页")
        if b["role"]=="figcap":
            pic=proof["blocks"][i-1] if i else None
            a=locations.get(pic["mark"]) if pic and pic["role"]=="picture" else None
            c=locations.get(b["mark"])
            if not a or not c or a[0]!=c[2]:
                errors.append(b["where"]+" 图与题注不在同页")
    for t in proof["tables"]:
        if t.get("caption_mark") and t["parts"]:
            a=locations.get(t["caption_mark"])
            c=locations.get(t["parts"][0]["mark"])
            if not a or not c or a[0]!=c[0]:
                errors.append(t["where"]+" 表与题注不在同页")
    structure_report(audit,"placement",f"核对了 {len(checked)} 个有同章明确引用的图表相对位置，另查图题、表题与对应对象同页。",errors)


def verify_images(files,doc,proof,audit):
    expected=Counter(b["hash"] for b in proof["images"])
    expected.update(s["image"] for s in proof["signed"])
    if any(p["kind"]=="cover" for p in proof["pages"]):
        expected[institute()["logo_sha256"]]+=1
    actual=Counter()
    errors=[]
    body_hash=[]
    for part in ("word/document.xml","word/footnotes.xml"):
        if part not in files:
            continue
        rels=relationships(files,part)
        for item in xml(files[part]).findall(".//a:blip",NS):
            rel=rels.get(item.get(R+"embed"))
            if not rel or rel[1] not in files:
                errors.append("图片关系丢失")
            else:
                key=digest(files[rel[1]])
                actual[key]+=1
                if part=="word/document.xml" and key in {b["hash"] for b in proof["images"]}:
                    body_hash.append(key)
    if expected!=actual:
        errors.append(f"图像流或引用次数不符。预期 {sum(expected.values())}，实得 {sum(actual.values())}")
    if body_hash!=[i["hash"] for i in proof["images"] if i["part"] and i.get("container","word/document.xml")=="word/document.xml"]:
        errors.append("正文图像顺序或字节不同")
    logo=int(any(p["kind"]=="cover" for p in proof["pages"]))
    structure_report(audit,"images",f"{len(proof['images'])} 张稿内图像按原始字节核对。另核 {logo} 张院徽和 {len(proof['signed'])} 张指定整页图像。",errors)


def image_identity(blob,terms):
    """Examine common embedded identity fields without altering the supplied image."""
    from PIL import Image
    try:
        with Image.open(io.BytesIO(blob)) as image:
            exif=image.getexif()
            fields=dict(exif)
            if exif.get(34665):
                fields.update(exif.get_ifd(34665))
            if any(fields.get(n) for n in (315,33432,34853,40093,42032,42033,42037)):
                return "包含拍摄者、版权、定位或设备标识，需核对授权范围"
            info=dict(image.info)
            if image.format=="PNG":
                info.update(image.text)
            if any(str(k).lower() in ("artist","author","creator","copyright","owner","gps") and v for k,v in info.items()):
                return "图片含作者或其他身份字段"
            for key,value in [*info.items(),*fields.items()]:
                if isinstance(value,(tuple,list)) and key in range(40091,40096):
                    value=bytes(value)
                if isinstance(value,bytes):
                    if key in range(40091,40096):
                        value=value.decode("utf-16-le","replace").rstrip("\0")
                    elif key==37510 and value.startswith(b"UNICODE\0"):
                        value=value[8:].decode("utf-16-be","replace")
                    else:
                        value=value.decode("utf-8","ignore")
                if isinstance(value,str) and any(t in normal(value).lower() for t in terms):
                    return "图片元数据命中身份词"
    except (OSError,ValueError,SyntaxError,OverflowError,TypeError,IndexError,Image.DecompressionBombError):
        return "未能检查图片元数据"
    return ""


def check_sensitive(files,proof,audit,terms,filename=""):
    errors=[]
    visible=xml(files["word/document.xml"])
    core=xml(files["docProps/core.xml"]) if "docProps/core.xml" in files else []
    for node in core:
        if local(node) in ("creator","lastModifiedBy","description","subject","keywords","title") and (node.text or "").strip():
            errors.append("文档属性 "+local(node))
    if revisions(visible) or any("comments" in key.lower() for key in files):
        errors.append("批注或修订残留")
    if proof["purpose"]=="anonymous":
        keys={normal(t).lower() for t in terms if normal(t)}
        if any(key in normal(filename).lower() for key in keys):
            errors.append("文档文件名命中身份词")
        for name,blob in files.items():
            if name.endswith((".xml",".rels")):
                root=xml(blob)
                all_text=normal("".join(root.itertext())+"".join("".join(n.attrib.values()) for n in root.iter()))
                if any(key in all_text.lower() for key in keys):
                    errors.append(name+" 命中身份词")
            elif name.startswith("word/media/"):
                risk=image_identity(blob,keys)
                if risk:
                    errors.append(name+" "+risk)
        structure_report(audit,"anonymous.docx","已扫描文件名、正文、隐藏 XML、文档属性、批注、修订、常见图片元数据和指定身份词。",errors)
        if keys and any(n.startswith("word/media/") for n in files):
            from .ocr import pixels
            hits,scanned,missed=pixels(files,keys)
            if hits:
                audit.add("privacy.ocr","fail","图片文字","本机文字识别发现可能的身份词。请由 AI 对照原图核实。"+"、".join(hits[:8]))
            elif scanned:
                audit.add("privacy.ocr","notice","图片文字",f"本机识别 {scanned} 个图像文件，已识别文字未命中核查词。小字、手写及间接线索仍由 AI 逐图复核。")
            if missed:
                audit.add("privacy.ocr","notice","图片文字",f"有 {missed} 个图像文件未能使用本机文字识别。AI 须放大原图逐一复核身份线索。")
    else:
        structure_report(audit,"metadata.word","未检出批注、修订或作者属性残留。",errors)


def verify_docx(path,proof,meta,audit,terms=()):
    files=safe_zip(path)
    doc=xml(files["word/document.xml"])
    read=Document(path)
    if len(read.paragraphs)==0:
        raise ProjectError("Word 正文没有可编辑段落。")
    if any(is_on(n) or n.get(W+"enforcement")=="1" for n in xml(files["word/settings.xml"]).iter(W+"documentProtection")):
        audit.add("editable","fail","Word","检测到编辑限制。")
    else:
        audit.add("editable","pass","Word",f"重新打开 DOCX，含 {len(read.paragraphs)} 个可编辑顶层段落，未设置编辑限制。")
    marks={e.get(W+"name"):e for e in doc.iter(W+"bookmarkStart")}
    loc=meta.get("locations",{})
    check_geometry(files,doc,proof,audit)
    verify_styles(files,proof,marks,audit)
    verify_leaves(doc,proof,audit)
    bad_notes=verify_blocks(doc,proof,marks,audit,bool(loc))
    verify_inline(files,proof,doc,marks,audit)
    notes={n.get(W+"id"):n for n in xml(files["word/footnotes.xml"])} if "word/footnotes.xml" in files else {}
    for rec in proof["notes"]:
        n=notes.get(str(rec["new"]))
        if n is None or text(n)!=rec["text"] or math_keys(n)!=rec["math"] or ref_names(n)!=rec.get("refs",[]):
            bad_notes.append("脚注 "+rec["old"]+" 内容变化")
    structure_report(audit,"notes",f"{len(proof['notes'])} 条脚注内容与锚点已核对。",bad_notes)
    verify_tables(doc,proof,marks,loc,audit)
    verify_placement(proof,loc,audit)
    verify_images(files,doc,proof,audit)
    verify_toc(doc,proof,marks,loc,audit,bool(loc))
    check_sensitive(files,proof,audit,terms,Path(path).name)
    expected=Counter(h[0] for b in proof["blocks"] for h in PLACEHOLDER.finditer(b["expected"]))
    seen=Counter(h[0] for p in doc.iter(W+"p") for h in PLACEHOLDER.finditer(text(p)))
    if seen-expected:
        audit.add("residue","fail","Word","发现迁移清单以外的样例或占位内容，不能定稿。")
    elif seen:
        audit.add("residue","question","Word",f"存在 {sum(seen.values())} 处来源占位内容，已按原稿保留，仅可预览。")
    else:
        audit.add("residue","pass","Word","已检查模板姓名、英文空位、旧样稿及常见占位符。")
    return files
