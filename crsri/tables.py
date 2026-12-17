"""True editable tables, repeated headings and measured continuation breaks."""
from __future__ import annotations

import math
import re
import unicodedata
from copy import deepcopy

from docx.shared import Pt
from docx.oxml import parse_xml
from lxml import etree as ET
from docx.text.paragraph import Paragraph

from .common import ProjectError, stable
from .content import format_runs,expected_prose,isolate_objects
from .layout import CENTER, LEFT, RIGHT, TWIPS, linked_number, prop, x
from .mapping import header_count,table_headers
from .ooxml import (M, NS, W, clean_source_element, local, math_keys, raw_rows,
                    remove, row_fingerprint, text, val)


def units(s):
    return sum(1.0 if unicodedata.east_asian_width(ch) in ("W","F") else 0.53 for ch in s)


def table_widths(table,headers=None):
    grid=table.findall("w:tblGrid/w:gridCol",NS)
    rows=table.findall(W+"tr")
    if not rows:
        raise ProjectError("表格缺少行。")
    n=max(sum(int(val(c,"w:tcPr/w:gridSpan","1")) for c in row.findall(W+"tc")) for row in rows)
    if not n or n>63:
        raise ProjectError("表格列数异常。请核实合并关系。")
    n=max(n,len(grid))
    weights=[1.0]*n
    minimums=[0]*n
    if headers is None:
        headers=header_count(table)
    for i,r in enumerate(rows):
        j=0
        for c in r.findall(W+"tc"):
            span=int(val(c,"w:tcPr/w:gridSpan","1"))
            length=max((units(text(p)) for p in c.findall(W+"p")),default=0)+1.2
            want=min(length,18 if n<5 else 12)/span
            if span==1 and j<n:
                weights[j]=max(weights[j],want if i<headers else want*.9)
                if i<headers:
                    # Allow for wide Latin unit glyphs and the two cell margins.
                    label=max((units(text(p))+.3*len(re.findall("[mwMW]",text(p)))
                               for p in c.findall(W+"p")),default=0)
                    minimums[j]=max(minimums[j],math.ceil(20*(label*10.5+9)))
            j+=span
    # Keep declared unequal widths where possible, with enough space for units and identifiers.
    w=[int(c.get(W+"w","0")) for c in grid]
    if len(w)!=n or min(w,default=0)<=0:
        w=[1]*n
    ratios=[0.39*(a/sum(w))+0.61*(b/sum(weights)) for a,b in zip(w,weights)]
    result=[int(TWIPS*f) for f in ratios]
    if all(minimums) and sum(minimums)<=TWIPS and any(a<b for a,b in zip(result,minimums)):
        # Rebalance only enough to give each unmerged header a single line.
        spare=[max(0,a-b) for a,b in zip(result,minimums)]
        rest=TWIPS-sum(minimums)
        result=[a+int(rest*s/max(1,sum(spare))) for a,s in zip(minimums,spare)]
    result[-1]+=TWIPS-sum(result)
    return result


def continuation(row):
    return any(v.get(W+"val","continue")=="continue" for v in row.findall("w:tc/w:tcPr/w:vMerge",NS))


def safe_cuts(rows,h,b=None):
    """Indices of the first row of a fragment, outside every vertical merge."""
    repeats=getattr(b,"_repeat_groups",{})
    return [i for i in range(h+1,len(rows)) if i in repeats or not continuation(rows[i])]


def merged_cell(row):
    """Only a single, plain leading label can be repeated under explicit consent."""
    cells=row.findall(W+"tc")
    if len(cells)<2 or any(c.find("w:tcPr/w:vMerge",NS) is not None for c in cells[1:]):
        return None
    head=cells[0]
    if head.find("w:tcPr/w:vMerge",NS) is None or len(head.findall(W+"p"))!=1:
        return None
    if any(n.tag in (W+"numPr",W+"hyperlink",W+"footnoteReference",W+"br",W+"sym",W+"drawing",
                     W+"tab",W+"pict",W+"fldChar",M+"oMath") for n in head.iter()):
        return None
    return head


def plan_continuations(plan):
    """Offer a lossless label repeat when a merged group exceeds a printable leaf.

    Keep the source tree and its accounting intact. A second fragment restarts
    just its group label. It does not add a data row or renumber the source.
    """
    for b in (b for s in plan.sections for b in s.blocks if b.role=="table" and b.linked):
        rows=b.node.findall(W+"tr")
        h=table_headers(b)
        if h>=len(rows) or continuation(rows[h]) or not any(continuation(r) for r in rows[h:]):
            continue
        if any(n.tag in (W+"numPr",W+"footnoteReference") for r in rows[:h] for n in r.iter()):
            continue
        heights=estimate_heights(rows,table_widths(b.node,h))
        groups=[h]+safe_cuts(rows,h)+[len(rows)]
        b._repeat_groups={}
        for a,z in zip(groups,groups[1:]):
            if z-a<4 or sum(heights[a:z])+sum(heights[:h])<680:
                continue
            heads=[merged_cell(row) for row in rows[a:z]]
            if any(c is None for c in heads):
                continue
            label=text(heads[0]).strip()
            if (not label or len(label)>50 or any(text(c) for c in heads[1:]) or
                len({val(c,"w:tcPr/w:gridSpan","1") for c in heads})!=1 or
                any(obj.spans for (typ,*key),obj in plan.aux.items()
                    if typ=="cell" and key[0]==b.uid and key[1]==a and key[2]==0)):
                continue
            key=f"repeat.{b.uid}.{a}.{z}."+stable([label,h,len(rows)])[:10]
            answer=plan.question("table.group",b.where,
                f"表 {b.linked.new} 第 {a+1} 至 {z} 行的“{label}”是一整组合并单元格，预计超过一页。是否允许在续页重列组名？各条读数只列一次。",
                key,{"repeat":"允许按整行分页，仅在续页重复同一组名","keep":"保留整组合并，不重列组名。放不下时只给预览"})
            if answer=="repeat":
                for i in range(a+2,z-1):
                    b._repeat_groups[i]=a
                plan.audit.add("table.group","notice",b.where,
                    f"已获准将第 {a+1} 至 {z} 行的“{label}”分段，续页重列组名，其余数据不重复。")


def repeated_row(rows,idx,original):
    new=deepcopy(rows[idx])
    old=new.find(W+"tc")
    new.replace(old,deepcopy(rows[original].find(W+"tc")))
    return new


def estimate_heights(rows,widths):
    heights=[]
    for r in rows:
        maxheight=1
        k=0
        for c in r.findall(W+"tc"):
            span=int(val(c,"w:tcPr/w:gridSpan","1"))
            available=max(10,sum(widths[k:k+span])/20-5.3)
            lines=sum(max(1,math.ceil(units(line)*10.5/available)) for p in c.findall(W+"p")
                      for line in text(p,breaks=True).split("\n"))
            figures=sum(min(int(ext.get("cy",0))/12700,available*int(ext.get("cy",0))/max(1,int(ext.get("cx",0))))
                        for ext in c.findall(".//wp:extent",NS))
            maxheight=max(maxheight,lines+figures/14)
            k+=span
        heights.append(14.0*maxheight+0.5)
    return heights


def init_split(b):
    rows=b.node.findall(W+"tr")
    h=table_headers(b)
    if len(rows)<=h+1 or not b.linked or b.owner.kind=="symbols":
        return []
    if continuation(rows[h]):
        return []
    widths=table_widths(b.node,h)
    estimates=estimate_heights(rows,widths)
    first=max(260,585-sum(estimates[:h]))
    rest=max(260,684-sum(estimates[:h]))
    if sum(estimates[h:])<=first:
        return []
    groups=[h]+safe_cuts(rows,h,b)+[len(rows)]
    cuts=[]
    total=0
    for i,j in zip(groups,groups[1:]):
        group=sum(estimates[i:j])
        if total and total+group>(rest if cuts else first):
            cuts.append(i)
            total=0
        total+=group
    if cuts and len(rows)-cuts[-1]<4:
        possible=[i for i in groups if (cuts[-2] if len(cuts)>1 else h)<i<=len(rows)-3
                  and sum(estimates[i:])<=rest]
        if possible:
            start=cuts[-2] if len(cuts)>1 else h
            target=max(start+1,len(rows)-min(9,(len(rows)-start)//3))
            cuts[-1]=min(possible,key=lambda i:abs(i-target))
    return cuts


def prose_columns(rows,h):
    """Choose one default alignment per logical column across all fragments."""
    result=set()
    for r in rows[h:]:
        col=0
        for c in r.findall(W+"tc"):
            span=int(val(c,"w:tcPr/w:gridSpan","1"))
            if span==1 and any(units(text(p))>10 and re.search(r"[一-鿿a-zA-Z]",text(p))
                               for p in c.findall(W+"p")):
                result.add(col)
            col+=span
    return result


def table_fragment(book,b,rows,indices,widths,h,hold_note,left_columns):
    tbl=x("w:tbl")
    pr=prop(tbl,"w:tblPr")
    prop(pr,"w:tblW",w=TWIPS,type="dxa")
    prop(pr,"w:jc",val="center")
    borders=prop(pr,"w:tblBorders")
    for pos in ("top","left","bottom","right","insideH","insideV"):
        out=pos in ("top","bottom")
        prop(borders,"w:"+pos,val="single" if out else "nil",sz=10 if out else 0,color="000000")
    prop(pr,"w:tblLayout",type="fixed")
    margin=prop(pr,"w:tblCellMar")
    for key,value in (("top",6),("left",50),("bottom",6),("right",50)):
        prop(margin,"w:"+key,w=value,type="dxa")
    grid=prop(tbl,"w:tblGrid")
    for w in widths:
        prop(grid,"w:gridCol",w=w)
    for i,idx in enumerate(indices):
        source=rows[idx]
        if i==h and idx in getattr(b,"_repeat_groups",{}):
            source=repeated_row(rows,idx,b._repeat_groups[idx])
        r=clean_source_element(parse_xml(ET.tostring(source)))
        isolate_objects(r)
        for old in list(r.findall(W+"trPr")):
            remove(old)
        rpr=x("w:trPr")
        prop(rpr,"w:cantSplit")
        if i<h:
            prop(rpr,"w:tblHeader")
        r.insert(0,rpr)
        col=0
        for j,c in enumerate(r.findall(W+"tc")):
            old=c.find(W+"tcPr")
            new=x("w:tcPr")
            span=int(val(c,"w:tcPr/w:gridSpan","1"))
            prop(new,"w:tcW",w=sum(widths[col:col+span]),type="dxa")
            if old is not None:
                for name in ("gridSpan","hMerge","vMerge"):
                    arg=old.find(W+name)
                    if arg is not None:
                        new.append(deepcopy(arg))
                remove(old)
            if i==h-1:
                prop(prop(new,"w:tcBorders"),"w:bottom",val="single",sz=6,color="000000")
            prop(new,"w:vAlign",val="center")
            c.insert(0,new)
            for m,pe in enumerate(c.findall(W+"p")):
                old=pe.find(W+"pPr")
                number=pe.find("w:pPr/w:numPr",NS)
                direct=val(pe,"w:pPr/w:jc")
                if old is not None:
                    remove(old)
                p=Paragraph(pe,book.doc)
                p.style="CRCell"
                if number is not None:
                    book.importer.number(b,p,number)
                p.paragraph_format.widow_control=False
                p.paragraph_format.keep_together=True
                p.paragraph_format.keep_with_next=((len(indices)<20 and i<len(indices)-1 and not getattr(b,"_allow_break",False))
                                    or i<h or (i==len(indices)-1 and hold_note))
                if i>=h:
                    if direct in ("left","right","center"):
                        p.alignment={"left":LEFT,"right":RIGHT,"center":CENTER}[direct]
                    elif (span==1 and col in left_columns) or (span>1 and units(text(pe))>10):
                        p.alignment=LEFT
                format_runs(pe)
                sub=book.plan.aux.get(("cell",b.uid,idx,j,m))
                if sub and sub.spans:
                    book.importer.substitute(p,sub,pe)
            # Proportional scaling is bounded by the actual cell, not the full page.
            for ext in c.findall(".//wp:extent",NS):
                width=(sum(widths[col:col+span])-110)*635
                if width<=0:
                    raise ProjectError("表格列宽不足以容纳图片。"+b.where)
                if int(ext.get("cx","0"))>width:
                    height=max(1,round(int(ext.get("cy"))*width/int(ext.get("cx"))))
                    for size in [ext,*ext.getparent().findall(".//a:xfrm/a:ext",NS)]:
                        size.set("cx",str(width))
                        size.set("cy",str(height))
            col+=span
        tbl.append(r)
    book.importer.relate(tbl,b.src)
    book.doc._element.body.insert_element_before(tbl,"w:sectPr")
    return tbl


def emit_table(book,b,hold_note):
    rows=b.node.findall(W+"tr")
    h=table_headers(b)
    widths=table_widths(b.node,h)
    if not rows or not 0<=h<=len(rows):
        raise ProjectError("无法识别表头。"+b.where)
    if not hasattr(b,"_split_init"):
        b.split=init_split(b)
        b._split_init=True
        if len(rows)>h and continuation(rows[h]) and b.linked:
            book.plan.audit.add("table.merge","question",b.where,
                "表头与数据跨行合并，无法独立重复表头。已保留原始合并，请核实表头范围。")
        # A repeated footnote anchor or numbered list changes its meaning on the next page.
        b._nonrepeat=any(el.tag in (W+"footnoteReference",W+"numPr") for r in rows[:h] for el in r.iter())
        if b.split and b._nonrepeat:
            b.split=[]
            book.plan.audit.add("table.header","question",b.where,
                "跨页表头中有脚注或自动列表，重复会改变编号。保留原表，需核实续表的标注方式。")
    pieces=[]
    overrides={}
    cells=raw_rows(b.node)
    paragraphs={}
    rowrefs=[[] for _ in rows]
    for j,r in enumerate(rows):
        for col,c in enumerate(r.findall(W+"tc")):
            for k,pe in enumerate(c.findall(W+"p")):
                sub=book.plan.aux.get(("cell",b.uid,j,col,k))
                if sub and sub.spans:
                    overrides[pe]=expected_prose(sub)
                    rowrefs[j].extend(t.mark for span in sub.spans for t in span.targets)
            lines=[overrides.get(n,text(n)) for n in c.findall(W+"p")]
            if len(lines)>1:
                paragraphs[f"{j}.{col}"]=lines
            cells[j][col]="".join(lines)
    bounds=[h]+b.split+[len(rows)]
    left_columns=prose_columns(rows,h)
    rowmarks={}
    for i,(start,end) in enumerate(zip(bounds,bounds[1:])):
        indices=list(range(h))+list(range(start,end))
        if i:
            p=book.doc.add_paragraph(style="CRContinue")
            p.paragraph_format.page_break_before=True
            p.add_run("表 ")
            if b.linked is not None:
                linked_number(p,b.linked)
            p.add_run("（续）")
        fragment=table_fragment(book,b,rows,indices,widths,h,hold_note and end==len(rows),left_columns)
        label="T"+stable(b.uid)[:10]+"_"+str(i)
        for j,r in enumerate(fragment.findall(W+"tr")):
            # A continuation cell has no visible paragraph in Word.
            cell=None
            for c in r.findall(W+"tc"):
                merge=c.find("w:tcPr/w:vMerge",NS)
                if merge is None or merge.get(W+"val")=="restart":
                    cell=c.find(W+"p")
                    if cell is not None:
                        break
            if cell is None:
                cell=r.find("w:tc/w:p",NS)
            if cell is None:
                raise ProjectError("表格行中没有可用的首单元格。"+b.where)
            if j==0 or j>=h or j==len(indices)-1:
                mark=label+"r"+str(j)
                book.tag(Paragraph(cell,book.doc),mark)
                book.marks.append(mark)
                rowmarks[mark]=indices[j]
        pieces.append(dict(mark=label+"r0",last=label+"r"+str(len(indices)-1),
                           start=start,end=end,rows=len(indices),index=i))
        if start in getattr(b,"_repeat_groups",{}):
            origin=b._repeat_groups[start]
            observed=repeated_row(rows,start,origin)
            alternate={}
            for row_cell,original_cell in zip(observed.findall(W+"tc")[1:],rows[start].findall(W+"tc")[1:]):
                for p,q in zip(row_cell.findall(W+"p"),original_cell.findall(W+"p")):
                    if q in overrides:
                        alternate[p]=overrides[q]
            pieces[-1]["repeat"]=dict(origin=origin,label=cells[origin][0],key=row_fingerprint(observed,alternate))
    book.proof["tables"].append(dict(id=b.uid,where=b.where,header=h,
        caption=b.linked.new if b.linked else "",title=b.linked.title if b.linked else "",
        keys=[row_fingerprint(r,overrides) for r in rows],cells=cells,paragraphs=paragraphs,parts=pieces,marks=rowmarks,
        refs=rowrefs,caption_mark=b.linked.mark if b.linked and b.linked.new else "",
        math=math_keys(b.node)))


def measured_breaks(parts,marks,locations,heights,h):
    """Reflow a uniform table as a whole when Word overflows successive fragments.

    Each continuation begins with an explicit page break. Adding a local cut to
    every overflowing page while retaining all the old cuts strands a few rows
    on each intervening page. Use the smallest observed continuation capacity
    and distribute all remaining rows. Subsequent Word passes recheck the fit.
    """
    if len(parts)<2 or len(set(heights[h:]))!=1:
        return None
    first_planned=initial=parts[0]["end"]-h
    capacities=[]
    fitted=[]
    for seg in parts:
        first=locations.get(seg["mark"])
        last=locations.get(seg["last"])
        if not first or not last:
            return None
        if first[0]==last[2]:
            if seg["index"]:
                fitted.append(seg["end"]-seg["start"])
            continue
        a,z=seg["start"],seg["end"]
        spill=[row for mark,row in marks.items() if a<=row<z and mark in locations
               and locations[mark][2]>first[0]]
        if not spill or min(spill)-a<3:
            return None
        if seg["index"]==0:
            initial=min(spill)-h
        else:
            capacities.append(min(spill)-a)
    if not capacities:
        # Only the first fragment spilled. The page after it should not end
        # at an obsolete boundary when a later, taller uniform fragment has
        # already been measured to fit on a continuation page. The last
        # fragment may contain a note, so never increase it past that capacity.
        if initial==first_planned or len(fitted)<2:
            return None
        capacity=max(fitted)
        if capacity<4 or first_planned-initial>=capacity:
            return None
        cuts=list(range(h+initial,len(heights),capacity))
        if len(cuts)>1 and len(heights)-cuts[-1]<4:
            cuts[-1]=(cuts[-2]+len(heights)+1)//2
        return cuts
    capacity=min(capacities)
    rest=len(heights)-h-initial
    count=math.ceil(rest/capacity)
    if count==1 and rest<4:
        initial-=min(initial//3,capacity-rest)
        rest=len(heights)-h-initial
    base,extra=divmod(rest,count)
    return [h+initial+i*base+min(i,extra) for i in range(count)]


def adjust_splits(plan,proof,locations):
    """Use actual Word pagination. Never split a vertical merge or fabricate a row."""
    changed=False
    changed_ends=set()
    originals={b.uid:b for s in plan.sections for b in s.blocks if b.role=="table"}
    for t in proof["tables"]:
        b=originals[t["id"]]
        rows=b.node.findall(W+"tr")
        h=t["header"]
        if not b.linked or getattr(b,"_nonrepeat",False) or len(rows)<=h or continuation(rows[h]):
            continue
        first=locations.get(t["parts"][0]["mark"])
        if first and first[0] in changed_ends:
            # Its start page will gain or lose space. Do not hard-code a
            # second break from the obsolete layout of the preceding table.
            continue
        allowed=safe_cuts(rows,h,b)
        cuts=set(b.split)
        heights=None
        if b.split and len(allowed)==len(rows)-h-1 and not getattr(b,"_repeat_groups",{}):
            heights=estimate_heights(rows,table_widths(b.node,h))
            new=measured_breaks(t["parts"],t["marks"],locations,heights,h)
            if new and new!=b.split:
                if new[-1]!=b.split[-1]:
                    changed_ends.add(locations[t["parts"][-1]["last"]][2])
                b.split=new
                b._allow_break=True
                changed=True
                continue
        for position,seg in enumerate(t["parts"]):
            first=locations.get(seg["mark"])
            last=locations.get(seg["last"])
            if not first or not last:
                continue
            if seg["index"]==0 and not getattr(b,"force_page",False):
                cap=locations.get(t["caption_mark"])
                if cap and cap[0]!=first[0]:
                    b.force_page=True
                    changed=True
            if first[0]==last[2]:
                continue
            a,z=seg["start"],seg["end"]
            other=[row for name,row in t["marks"].items() if row>=seg["start"] and row<seg["end"]
                   and name in locations and locations[name][2]>first[0]]
            split=min(other) if other else z-1
            choices=[i for i in allowed if a<i<z and i<=split]
            if (not choices and not seg["index"] and not getattr(b,"force_page",False)
                    and any(a<i<z for i in allowed)):
                b.force_page=True
                changed=True
                continue
            if not choices:
                choices=[i for i in allowed if a<i<z]
                if choices:
                    choices=choices[:1]
            if not choices:
                if not getattr(b,"_reported_oversize",False):
                    plan.audit.add("table.merge","fail",b.where,
                        f"第 {a+1} 至 {z} 行的单行或合并组超过一页，无法在保留合并的同时拆分。已保留原文，需核实拆分方式。")
                    b._reported_oversize=True
                continue
            split=choices[-1]
            if z-split==1 and len(choices)>2:
                split=choices[-2]
            if split not in cuts:
                # A few overflow rows often fit at the top of the *next*
                # fragment. Shift the shared boundary if the next page has room.
                # Otherwise retain both cuts to avoid a cascading overflow.
                if z in cuts and position+1<len(t["parts"]) and not getattr(b,"_repeat_groups",{}):
                    if heights is None:
                        heights=estimate_heights(rows,table_widths(b.node,h))
                    following=t["parts"][position+1]
                    nxt=locations.get(following["mark"])
                    tail=locations.get(following["last"])
                    if (nxt and tail and nxt[0]==tail[2] and
                        sum(heights[:h])+sum(heights[split:following["end"]])<=655):
                        cuts.remove(z)
                cuts.add(split)
                b._allow_break=True
                changed=True
        b.split=sorted(cuts)
    return changed
