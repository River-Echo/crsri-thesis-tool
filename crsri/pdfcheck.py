"""Local PDF postflight: destinations, text coverage, margins and raster review."""
from __future__ import annotations

import collections
import math
import re
import unicodedata
from pathlib import Path

from PIL import Image, ImageChops, ImageDraw
import pypdfium2 as pdfium
from pypdf import PdfReader, PdfWriter
from pypdf.generic import ArrayObject,FloatObject,NameObject,Fit,RectangleObject

from .common import Audit, PLACEHOLDER, ProjectError, compact, roman
from .verify import ERROR, normal, structure_report,leaf_issues
from .ooxml import xml


def quad_bounds(points):
    return min(points[::2]),min(points[1::2]),max(points[::2]),max(points[1::2])


def link_quads(link):
    points=link.get("/QuadPoints")
    if points is None:
        return []
    if not points or len(points)%8:
        raise ValueError("点击范围缺失顶点")
    coords=list(map(float,points))
    if not all(map(math.isfinite,coords)):
        raise ValueError("点击范围坐标无效")
    return [coords[i:i+8] for i in range(0,len(coords),8)]


def trim_empty_quads(link):
    """Word may append a zero-area quad at the paper corner after a line wrap.

    Rect-based viewers otherwise treat the entire space between the text and
    the corner as clickable. Retain all real quads and the original link object.
    """
    quads=link_quads(link)
    real=[]
    for q in quads:
        left,bottom,right,top=quad_bounds(q)
        if right>left and top>bottom:
            real.extend(q)
    if not real or len(real)==8*len(quads):
        return False
    link[NameObject("/QuadPoints")]=ArrayObject(FloatObject(v) for v in real)
    link[NameObject("/Rect")]=RectangleObject(quad_bounds(real))
    return True


def finalize_pdf(raw,dest,proof,meta):
    """Keep Word page streams, tagged structure and links. Add unnumbered leaves to bookmarks."""
    read=PdfReader(raw)
    writer=PdfWriter(clone_from=read)
    trimmed=0
    for page in writer.pages:
        for ref in page.get("/Annots",[]):
            link=ref.get_object()
            if link.get("/Subtype")=="/Link" and link.get("/QuadPoints"):
                trimmed+=trim_empty_quads(link)
    meta["trimmed_links"]=trimmed
    writer.metadata=None
    writer.root_object.pop(NameObject("/Metadata"),None)
    writer.add_metadata({"/Title":("学位论文" if proof["purpose"]=="anonymous" else "长江科学院"+proof["degree"]+"学位论文"),
                         "/Creator":"CRSRI Thesis Tool"})
    writer.root_object.pop(NameObject("/Outlines"),None)
    def add_tree(nodes,parent=None):
        latest=None
        for it in nodes:
            if isinstance(it,list):
                add_tree(it,latest)
                continue
            index=read.get_destination_page_number(it)
            if index is None or index<0:
                raise ProjectError("Word PDF 书签缺少目标页。")
            top=it.get("/Top")
            fit=Fit.xyz(0,float(top),None) if isinstance(top,(float,int)) else Fit.fit()
            latest=writer.add_outline_item(it.title,index,parent=parent,fit=fit)
    for page in proof["pages"]:
        if not page["mode"] and page["kind"]!="back" and page["mark"] in meta["locations"]:
            n=meta["locations"][page["mark"]][0]-1
            writer.add_outline_item(page["title"],n)
    add_tree(read.outline)
    for page in proof["pages"]:
        if page["kind"]=="back" and page["mark"] in meta["locations"]:
            writer.add_outline_item(page["title"],meta["locations"][page["mark"]][0]-1)
    writer.write(dest)
    writer.close()
    read.close()


def _outlines(reader,tree):
    for item in tree:
        if isinstance(item,list):
            yield from _outlines(reader,item)
        else:
            page=reader.get_destination_page_number(item)
            yield normal(item.title),page+1 if page is not None else -1


def math_attachments(reader,proof):
    """Word embeds a MathML accessibility file for equations in tagged PDFs."""
    values=[]
    allowed=sum(len(item.get("math",[])) for kind in ("blocks","tables","notes") for item in proof[kind])
    namespace="{http://www.w3.org/1998/Math/MathML}"
    count=0
    for name,blobs in reader.attachments.items():
        if not re.fullmatch(r"equation-\d+\.xml",name,re.I):
            return False,values
        for data in blobs:
            count+=1
            if count>allowed or not data or len(data)>4*1024*1024:
                return False,values
            try:
                root=xml(data)
            except ProjectError:
                return False,values
            if root.tag!=namespace+"math" or any(not isinstance(el.tag,str) or not el.tag.startswith(namespace)
                                                 for el in root.iter()):
                return False,values
            values.extend(("".join(root.itertext()),"".join("".join(el.attrib.values()) for el in root.iter())))
    return True,values


def check_hit_areas(path,requests,audit,trimmed):
    """Hit-test each active area offline using a second PDF implementation."""
    errors=[]
    raw=pdfium.raw
    checked=0
    with pdfium.PdfDocument(path) as pdf:
        for n,items in requests.items():
            page=pdf[n-1]
            try:
                width,height=page.get_size()
                for order,link,target in items:
                    prefix=f"第 {n} 页链接 {order+1} "
                    try:
                        rect=tuple(map(float,link["/Rect"]))
                        boxes=[quad_bounds(q) for q in link_quads(link)] or [rect]
                        if (not all(map(math.isfinite,rect)) or
                                any(not (-1<=l<r<=width+1 and -1<=b<t<=height+1)
                                    for l,b,r,t in [rect,*boxes])):
                            raise ValueError("点击区域越界或为空")
                        l,b,r,t=rect
                        if t-b>height/2 or any(x<l-1 or z>r+1 or y<b-1 or w>t+1 for x,y,z,w in boxes):
                            raise ValueError("点击区域异常或包含无关版面")
                    except (TypeError,KeyError,ValueError) as exc:
                        errors.append(prefix+str(exc))
                        continue
                    for left,bottom,right,top in boxes:
                        cx,cy=(left+right)/2,(bottom+top)/2
                        hit=raw.FPDFLink_GetLinkAtPoint(page,cx,cy)
                        if not hit or raw.FPDFLink_GetLinkZOrderAtPoint(page,cx,cy)!=order:
                            errors.append(prefix+"点击中央时被其他链接遮挡或无法命中")
                            continue
                        checked+=1
                        if target:
                            dest=raw.FPDFLink_GetDest(pdf,hit)
                            if not dest:
                                action=raw.FPDFLink_GetAction(hit)
                                if action:
                                    dest=raw.FPDFAction_GetDest(pdf,action)
                            if not dest or raw.FPDFDest_GetDestPageIndex(pdf,dest)+1!=target:
                                errors.append(prefix+f"实际点击未到第 {target} 页")
            finally:
                page.close()
    text=f"实测 {checked} 个可点区域中心，核对内部跳转实际落页。外部链接未打开。"
    if trimmed:
        text+=f"已去除 Word 导出时 {trimmed} 个链接中的零面积区域，保留文字所在范围。"
    structure_report(audit,"pdf.hit",text,errors,"PDF")


def scan_pdf_navigation(path,proof,meta,audit,terms):
    r=PdfReader(path)
    outline=list(_outlines(r,r.outline))
    page_index={page.indirect_reference.idnum:i for i,page in enumerate(r.pages,1)}
    errors=[]
    bookmarks=[]
    loc=meta["locations"]
    targets=collections.Counter()
    expected=collections.Counter()
    required=collections.Counter()
    destinations=None
    annotation_values=[]
    hits=collections.defaultdict(list)
    for p in proof["pages"]:
        if p["mark"] in loc:
            page=loc[p["mark"]][0]
            if p["kind"]!="other":
                required[normal(p["title"]),page]+=1
    for item in proof["blocks"]:
        if item["mark"] not in loc:
            continue
        page=loc[item["mark"]][0]
        if item["role"]=="heading" and item["level"]<=3:
            required[normal(item["expected"]),page]+=1
        for key in item["refs"]:
            if key in loc and loc[item["mark"]][2]==page:
                expected[page,loc[key][0]]+=1
    for key in (required-collections.Counter(outline)):
        bookmarks.append(f"{key[0]} → {key[1]}")
    if [num for _,num in outline]!=sorted(num for _,num in outline):
        bookmarks.append("书签顺序与物理页顺序不同")
    for title,page in outline:
        if page<1 or page>len(r.pages):
            bookmarks.append("超出页数 "+title[:30])
    for i,page in enumerate(r.pages,1):
        for order,annotation in enumerate(page.get("/Annots",[])):
            a=annotation.get_object()
            if proof["purpose"]=="anonymous":
                annotation_values.extend(str(a.get(k,"")) for k in ("/Contents","/T","/Subj","/NM","/TU","/RC"))
            if a.get("/Subtype")!="/Link":
                continue
            action=a.get("/A",{})
            if hasattr(action,"get_object"):
                action=action.get_object()
            if proof["purpose"]=="anonymous" and action.get("/URI"):
                from urllib.parse import unquote
                annotation_values.append(unquote(str(action["/URI"])))
            dest=a.get("/Dest") or action.get("/D")
            if not dest:
                hits[i].append((order,a,None))
                if action.get("/S") not in ("/URI",):
                    errors.append(f"第 {i} 页缺少链接目标")
                continue
            if isinstance(dest,str):
                if destinations is None:
                    destinations=r.named_destinations
                named=destinations.get(dest)
                target=r.get_destination_page_number(named)+1 if named else 0
            else:
                target=page_index.get(getattr(dest[0],"idnum",None),0)
            if not target:
                errors.append(f"第 {i} 页链接无法跳转")
            else:
                targets[i,target]+=1
                hits[i].append((order,a,target))
    for (a,b),n in (expected-targets).items():
        errors.append(f"{a} → {b} 缺 {n} 个正文跳转")
    structure_report(audit,"outline",f"{len(outline)} 个 PDF 书签，学位、栏目和各级标题页可定位。",bookmarks,"PDF")
    structure_report(audit,"pdf.links",f"{sum(targets.values())} 个内部跳转可定位，核对了正文引用目标页。",errors,"PDF")
    check_hit_areas(path,hits,audit,meta.get("trimmed_links",0))
    metadata=str(r.metadata)
    if proof["purpose"]=="anonymous":
        attachments_ok,attachment_text=math_attachments(r,proof)
        keys=[path.name,metadata,*annotation_values,*attachment_text]+[t for t,_ in outline]
        unsafe=any(normal(term).lower() in normal(key).lower() for key in keys for term in terms if term.strip())
        audit.check("privacy.pdf","PDF",not unsafe and not (r.metadata or {}).get("/Author") and not r.root_object.get("/Metadata") and attachments_ok,
                    "文件名、书签、文档作者、注释、链接、附件及元数据已检查。","文件名、书签、注释、链接、附件或元数据存在身份风险。")
    r.close()
    return outline


def expected_pages(proof,meta):
    loc=meta["locations"]
    leaves={loc[p["mark"]][0]:p for p in proof["pages"] if p["mark"] in loc}
    present={p[1] for p in meta.get("page_index",[])}
    current=None
    prev=None
    count=0
    result=[]
    for i in range(1,meta["pages"]+1):
        leaf=leaves.get(i)
        if leaf:
            current=leaf
            if not prev or leaf["mode"]!=prev["mode"]:
                count=0
            prev=leaf
        info=current or {"title":"","mode":"","kind":"unknown"}
        if i not in present and present:
            following=leaves.get(i+1,{})
            is_pad=(info["mode"]=="front" and following.get("mode")=="body" and count%2==1)
            result.append(dict(n=i,label="",kind="pad" if is_pad else "unknown",mode="",title="",header="",footer=""))
            continue
        count+=1
        label=""
        header=""
        if info["mode"]:
            label=roman(count) if info["mode"]=="front" else str(count)
            header=info["title"] if count%2 else "长江科学院"+proof["degree"]+"学位论文"
        result.append(dict(n=i,label=label,kind=info["kind"],mode=info["mode"],title=info["title"],header=header,footer=label))
    return result


def norm_math(s):
    return re.sub(r"[\u0304\u0305\u20d7\u200b\u2061\u2062]","",normal(s))


def glyphs(textpage,w,h):
    # Check actual glyph extents. Manual page review remains necessary for raster-only content.
    missing=outside=0
    overlaps=0
    prev=None
    for i in range(textpage.count_chars()):
        code=pdfium.raw.FPDFText_GetUnicode(textpage.raw,i)
        if code in (0xfffd,0xfffe,0xffff):
            missing+=1
            continue
        if code<=32 or code>0x10ffff or chr(code).isspace():
            continue
        l,b,r,t=textpage.get_charbox(i)
        if l<-0.8 or r>w+0.8 or b<-0.8 or t>h+0.8:
            outside+=1
        # Overprinting in running prose. Operators, combining marks and accents overlap by design.
        char=chr(code)
        ordinary=bool(re.match("[\u3400-\u9fffA-Za-z0-9]",char))
        if prev is not None and ordinary:
            l0,b0,r0,t0=prev
            if (min(r,r0)-max(l,l0)>0.76*max(r-l,r0-l0,1)
                    and min(t,t0)-max(b,b0)>0.76*max(t-b,t0-b0,1)):
                overlaps+=1
        prev=(l,b,r,t) if ordinary else None
    return missing,outside,overlaps


def preview_image(pg,target):
    bmp=pg.render(scale=1.6)
    try:
        im=bmp.to_pil().convert("RGB")
        im.save(target,"JPEG",quality=91,subsampling=0)
        grey=im.convert("L")
        ink=grey.point(lambda c:255 if c<215 else 0).getbbox()
        return ink
    finally:
        bmp.close()


def in_order(parts,body):
    # List labels are generated by Word between the original paragraphs.
    at=0
    for part in parts:
        value=norm_math(part)
        if not value:
            continue
        index=body.find(value,at)
        if index<0:
            return False
        at=index+len(value)
    return True


def scan_content(proof,meta,pages,audit,right_edges=None,images=None):
    loc=meta["locations"]
    errors=[]
    notes=[]
    compared=0
    tbl_count=0
    for t in proof["tables"]:
        for seg in t["parts"]:
            if seg["mark"] not in loc:
                errors.append(t["where"]+" 表段缺少页数")
                continue
            start=loc[seg["mark"]][0]
            stop=loc.get(seg["last"],[start,0,start])[2]
            actual="".join(pages[start-1:stop])
            data=t["cells"][:t["header"]]+t["cells"][seg["start"]:seg["end"]]
            if seg.get("repeat"):
                h=t["header"]
                data[h]=[seg["repeat"]["label"],*data[h][1:]]
            at=0
            for j,row in enumerate(data):
                full=norm_math("".join(row))
                pos=actual.find(full,at)
                index=j if j<t["header"] else seg["start"]+j-t["header"]
                if pos!=-1:
                    at=pos+len(full)
                    tbl_count+=1
                elif all(in_order(t.get("paragraphs",{}).get(f"{index}.{k}",[c]),actual) for k,c in enumerate(row)):
                    notes.append(f"第 {start} 页表格第 {j+1} 行发生换行或合并，按单元格核到，需目检行序")
                else:
                    errors.append(f"第 {start} 页表 {t['caption']} 第 {j+1} 行缺文字")
            if seg["index"] and normal("表"+t["caption"]+"（续）") not in actual:
                errors.append(f"第 {start} 页缺续表号")
    for rec in proof["blocks"]:
        a=loc.get(rec["mark"])
        if not a:
            errors.append(rec["where"]+" 缺少 Word 页定位")
            continue
        contents="".join(pages[a[0]-1:a[2]])
        expr=norm_math(rec.get("displayed",rec["expected"]))
        if rec["role"]=="equation":
            expr="("+rec["new"]+")"
            if right_edges is not None and not any(expr in edge for edge in right_edges[a[0]-1:a[2]]):
                errors.append(rec["where"]+f" 的式号 {expr} 未靠右边界")
        if expr and expr not in contents:
            if rec["math"] and rec["role"]!="equation":
                notes.append(f"第 {a[0]} 页含复杂公式，PDF 线性提取与正文不同，请复核")
            else:
                errors.append(rec["where"]+f" 在第 {a[0]} 页未完整匹配")
        else:
            compared+=1
    anchors={}
    expected_images=collections.Counter()
    for mark,events in proof.get("inline_ledger",{}).items():
        if mark not in loc:
            continue
        for event in events:
            if event[0]=="footnoteReference":
                anchors[event[-1]]=loc[mark]
            if event[0]=="image" and loc[mark][0]==loc[mark][2]:
                expected_images[loc[mark][0]]+=1
    if images is not None:
        for page,count in expected_images.items():
            if images[page-1]<count:
                errors.append(f"第 {page} 页原稿图片数不足，应至少有 {count} 个图像对象")
    for note in proof["notes"]:
        span=anchors.get(str(note["new"]),[1,0,len(pages)])
        body="".join(pages[span[0]-1:min(len(pages),span[2]+1)])
        if not in_order(note.get("paragraphs",[note["text"]]),body):
            errors.append("脚注 "+note["old"]+" 缺文字")
    structure_report(audit,"pdf.coverage",f"{compared} 个段落或对象定位检查，{tbl_count} 行表格按页顺序核对（含重复表头）。独立公式检查号码，公式结构在 DOCX 中核对。",errors,"PDF")
    if notes:
        audit.add("pdf.wrap","notice","PDF"," / ".join(notes[:6]))


_UNIT_START=re.compile(
    r"^(?:[npμµumckMG]?(?:m|g|s|N|Pa|J|W|V|A|Hz|L)|mmHg|min|mol|bar|dB|rad|°C|%|‰)"
    r"(?![A-Za-z])")


_SIGNED=re.compile(r"(?:(?<![0-9A-Za-z_./+\-])|(?<=\d[eE]))[+\-−±∓](?=\d|\.\d)")
SIGN_REASON="正负号和数值分行"


def sign_index(proof,meta):
    """Index genuine signed values in source paragraphs, not hyphens in dates or IDs."""
    index=collections.defaultdict(list)
    for rec in proof["blocks"]:
        if rec["role"]!="p":
            continue
        span=meta["locations"].get(rec["mark"])
        if not span:
            continue
        raw=unicodedata.normalize("NFKC",rec.get("displayed",rec["expected"]))
        # Match against the text *before* PDF normalization removes whitespace.
        # A Latin word followed by a space and -1 is different from Fig-1.
        start=offset=0
        offsets=set()
        for token in _SIGNED.finditer(raw):
            offset+=len(normal(raw[start:token.end()]))
            start=token.end()
            offsets.add(offset)
        if offsets:
            record=(rec["id"],normal(raw),offsets)
            for n in range(span[0],span[2]+1):
                index[n].append(record)
    return index


def sign_wraps(index,body):
    """Find line or page breaks through a sign, with context from one source paragraph."""
    found=collections.defaultdict(list)
    lines={n:[s.strip() for s in text.splitlines() if s.strip()] for n,text in body.items() if n in index}
    for n,records in index.items():
        rows=lines.get(n)
        if not rows:
            continue
        following=lines.get(n+1,[])
        for i,(left,right) in enumerate(zip(rows,rows[1:]+following[:1])):
            a,b=normal(left)[-24:],normal(right)[:24]
            if not a.endswith(("-","+","±","∓")) or not re.match(r"(?:\d|\.\d)",b):
                continue
            cross=i+1==len(rows)
            matches=[]
            for uid,raw,offsets in records:
                if cross and not any(other[0]==uid for other in index.get(n+1,())):
                    continue
                if any(pos>=len(a) and raw[pos-len(a):pos+len(b)]==a+b for pos in offsets):
                    matches.append(uid)
            if matches:
                found[n].append(dict(id=matches[0] if len(matches)==1 else "",reason=SIGN_REASON,
                                     before=left[-16:],after=right[:16],next_page=cross))
    return found


def measured_sign_wraps(path,proof,meta):
    index=sign_index(proof,meta)
    if not index:
        return {}
    body={}
    with pdfium.PdfDocument(path) as doc:
        for n in index:
            pg=doc[n-1]
            try:
                tp=pg.get_textpage()
                try:
                    body[n]=tp.get_text_bounded(0,66,pg.get_width(),pg.get_height()-66)
                finally:
                    tp.close()
            finally:
                pg.close()
    return sign_wraps(index,body)


def line_break_hints(records,main):
    """Point the reviewer to physical wraps within one matched source paragraph.

    Neighbouring cells, unrelated entries and two different paragraphs must not
    be paired just because the PDF text layer places their lines together.
    """
    records=[(r,normal(r.get("displayed",r["expected"]))) for r in records]
    lines=[s.strip() for s in main.splitlines() if s.strip()]
    found=[]
    for left,right in zip(lines,lines[1:]):
        a,b=normal(left),normal(right)
        if len(a)<10 or not b:
            continue
        reason=""
        reference=end=False
        if a[-1].isdigit() and _UNIT_START.match(b):
            reason="数值和单位分行"
        elif re.fullmatch(r"[\u3400-\u9fff]{1,2}[。！？.!?]?",b):
            reason="段尾仅余一两个字"
            end=True
        elif re.fullmatch(r"\d{1,5}(?:-\d{1,5})?\.?",b):
            reason="题录末行仅余页码"
            reference=end=True
        elif re.search(r"\d{4}-(?:\d{1,2}-)?$",a) and re.match(r"\d{1,2}(?:-|\]|\))",b):
            reason="题录日期分行"
            reference=True
        if not reason:
            continue
        near=a[-24:]+b[:24]
        matches=[r for r,text in records if (not reference or r["role"]=="reference") and
                 (text.endswith(near) if end else near in text)]
        if len(matches)==1:
            found.append(dict(id=matches[0]["id"],reason=reason,
                              before=left[-16:].strip(),after=right[:16].strip()))
    return found


def verify_pdf(path,proof,meta,audit,terms=(),render_dir=None):
    if not meta.get("locations"):
        audit.add("pdf","skip","PDF","未生成配套 PDF，不能判断实际分页。")
        return []
    if render_dir:
        render_dir.mkdir(exist_ok=True,parents=True)
    expected=expected_pages(proof,meta)
    pages=[]
    right_edges=[]
    report=[]
    errors=[]
    risk=[]
    glyph_errors=[]
    sign_pages=sign_index(proof,meta)
    sign_text={}
    paragraphs=collections.defaultdict(list)
    for rec in proof["blocks"]:
        span=meta["locations"].get(rec["mark"])
        if span and rec["role"] in ("p","reference"):
            for page in range(span[0],span[2]+1):
                paragraphs[page].append(rec)
    with pdfium.PdfDocument(path) as pdf:
        if len(pdf)!=len(expected):
            audit.add("pagecount","fail","PDF",f"Word 实测 {len(expected)} 页，PDF 实际 {len(pdf)} 页。")
            return []
        for item in expected:
            i=item["n"]
            pg=pdf[i-1]
            w,h=pg.get_size()
            tp=pg.get_textpage()
            flags=[]
            try:
                full=tp.get_text_bounded()
                header=tp.get_text_bounded(0,h-67,w,h)
                footer=tp.get_text_bounded(0,0,w,67)
                main=tp.get_text_bounded(0,66,w,h-66)
                if i in sign_pages:
                    sign_text[i]=main
                pages.append(norm_math(main))
                right_edges.append(norm_math(tp.get_text_bounded(w-140,66,w-60,h-66)))
                if abs(w-595.28)>1 or abs(h-841.89)>1:
                    flags.append("非 A4 幅面")
                present=sum(1 for _ in pg.get_objects(filter=[pdfium.raw.FPDF_PAGEOBJ_IMAGE]))
                if item["kind"]=="pad":
                    if compact(full) or present:
                        flags.append("预期为印刷留白，实际含内容")
                elif not compact(main) and not present:
                    flags.append("意外空白页")
                if item["mode"]:
                    if normal(header)!=normal(item["header"]):
                        flags.append("奇偶页眉或章节名")
                    if normal(footer)!=normal(item["footer"]):
                        flags.append("页码")
                elif item["kind"]!="pad":
                    if any(p["kind"]==item["kind"] for p in report):
                        flags.append("固定版面跨页")
                    flags.extend("版面缺少 "+key for key in leaf_issues(item["kind"],full,proof))
                    if any(s["role"]==item["kind"] for s in proof["signed"]) and not present:
                        flags.append("指定整页图像缺失")
                if item["kind"]=="cover" and proof["degree"]+"学位论文" not in compact(full):
                    flags.append("封面学位")
                if item["kind"]=="cover" and ("学位类别" in compact(full))!=(proof["degree"]=="硕士"):
                    flags.append("硕博专属栏")
                if ERROR.search(full):
                    flags.append("域错误")
                if PLACEHOLDER.search(full) and not any(PLACEHOLDER.search(b["expected"]) for b in proof["blocks"]):
                    flags.append("未登记的占位内容")
                if proof["purpose"]=="anonymous" and any(normal(term).lower() in normal(full).lower() for term in terms if term.strip()):
                    risk.append("第 "+str(i)+" 页命中身份关键词")
                miss,bounds,over=glyphs(tp,w,h)
                if miss or bounds or over:
                    glyph_errors.append(f"第 {i} 页替代字符 {miss}，越界 {bounds}，重字 {over}")
                ink=None
                if render_dir:
                    ink=preview_image(pg,render_dir/f"{i:03d}.jpg")
                    if ink is None and item["kind"]!="pad":
                        flags.append("渲染为空")
                    if ink is not None and item["kind"]=="pad":
                        flags.append("留白含墨迹")
                hints=line_break_hints(paragraphs[i],main) if paragraphs[i] else []
                report.append(dict(**item,actual_header=compact(header),actual_footer=compact(footer),hints=hints,
                                   chars=len(compact(main)),images=present,issues=flags,missing=miss,outside=bounds,overlap=over,ink=ink))
                if flags:
                    errors.append(f"第 {i} 页 "+"、".join(flags))
            finally:
                tp.close()
                pg.close()
    padding=[r["n"] for r in report if r["kind"]=="pad"]
    add="".join(f"第 {n} 页为正文右起的装订留白。" for n in padding)
    structure_report(audit,"pdf.page",f"共 {len(report)} 页，已逐页核对纸张、眉题、显示页码和意外空白。"+add,errors,"PDF")
    structure_report(audit,"pdf.glyph","未检出文本替代字符、字形越出纸面或明显叠印。图片内文字和细部仍需目检。",glyph_errors,"PDF")
    signed=sign_wraps(sign_pages,sign_text)
    if signed:
        for n,items in signed.items():
            report[n-1]["hints"].extend(items)
        audit.add("pdf.sign","fail","PDF 数值",
                  f"{sum(map(len,signed.values()))} 处正负号留在上行，数字另起一行。见物理页 "
                  +"、".join(map(str,sorted(signed)[:12]))+(" 等" if len(signed)>12 else "")
                  +"。请由 AI 对照原稿和实际页面，调整断行后重新制作，不得改动符号或数值。")
    indicated=[str(p["n"]) for p in report if p["hints"]]
    if indicated:
        total=sum(len(p["hints"]) for p in report)
        audit.add("pdf.lines","notice","PDF 断行",f"{total} 处断行值得目检，见物理页 "
                  +"、".join(indicated[:12])+(" 等" if len(indicated)>12 else "")
                  +"。逐页清单标有对应段落和行末、行首文字。请看实际图片后判断。")
    if proof["purpose"]=="anonymous":
        structure_report(audit,"privacy.body","PDF 可提取文字未命中指定的身份词。",risk,"PDF")
    scan_content(proof,meta,pages,audit,right_edges,[p["images"] for p in report])
    scan_pdf_navigation(path,proof,meta,audit,terms)
    return report
