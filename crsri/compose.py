"""From an already bound plan to an independent, editable Word document."""
from __future__ import annotations

from collections import Counter
from pathlib import Path
from copy import deepcopy
import re

from docx.shared import Pt,Mm
from docx.text.paragraph import Paragraph

from .common import ProjectError, compact, inside, stable
from .assist import ADJUSTMENTS,TRACKING,may_track
from .content import Importer, expected_prose
from .intake import FRONT
from .layout import (CENTER, RIGHT, LEFT, SONG, HEI, TAB, append_run, baseline, field,
                     locus, minimal, prop, section, x, table_grid, small_borders)
from .mapping import ROLE_LABEL, display_title
from .ooxml import M, NS, W, local, math_keys, text, safe_zip
from .verify import inline_ledger
from .prelim import Prelim
from .tables import emit_table


class Book:
    def __init__(self,plan,*,sign_reflow=()):
        self.plan=plan
        self.sign_reflow=sign_reflow
        self.doc=baseline()
        self.importer=Importer(self)
        self.pre=Prelim(self)
        self.proof=dict(pages=[],blocks=[],tables=[],images=[],notes=[],signed=[],sequence=[],links=plan.bindings,
                        degree=plan.degree,purpose=plan.purpose,summary=plan.stats,
                        leaf_fields=self.pre.fields,keywords=plan.keywords)
        self.marks=[]
        self.next_id=20
        self.sections=0
        self.started=set()
        self.seqs=Counter()
        self.current=None

    def tag(self,p,label):
        self.next_id+=1
        locus(p,label,self.next_id,at_start=True)
        locus(p,label,self.next_id,begin=False)

    def page_anchor(self,p):
        self.tag(p,self.current["mark"])
        self.marks.append(self.current["mark"])

    def new_page(self,title,kind,mode):
        self.sections+=1
        name="Leaf"+str(self.sections)
        self.current=dict(mark=name,title=title,mode=mode,kind=kind)
        self.proof["pages"].append(self.current)
        restart=mode not in self.started
        self.started.add(mode)
        return section(self.doc,self.sections==1,mode,title,self.plan.degree,restart)

    def number(self,p,b):
        self.next_id+=1
        nid=self.next_id
        locus(p,b.mark,nid)
        if b.role in ("figcap","tabcap","equation","reference"):
            prefix,_,num=b.new.rpartition(".")
            if prefix:
                p.add_run(prefix+".")
            key={"figcap":"CRFig","tabcap":"CRTab","equation":"CREq","reference":"CRBibN"}[b.role]+prefix
            self.seqs[key]+=1
            if self.seqs[key]!=int(num):
                raise ProjectError("编号与对象顺序冲突。"+b.where)
            code="SEQ "+key+(r" \r 1" if num=="1" else "")+r" \* ARABIC"
            field(p,code,num)
        else:
            append_run(p,b.new)
        locus(p,b.mark,nid,begin=False)
        self.proof["sequence"].append(dict(target=b.uid,bookmark=b.mark,kind=b.role,value=b.new))
        self.marks.append(b.mark)

    def remember(self,p,b,expected,math=None,*,display_row=None):
        decision=self.plan.state.get("adjustments",{}).get(b.uid)
        if not decision and b.uid in self.sign_reflow and may_track(b):
            decision=dict(action="spread")
        if decision:
            option=decision["action"]
            if option=="new-page":
                p.paragraph_format.page_break_before=True
            elif option=="keep-next":
                p.paragraph_format.keep_with_next=True
            elif option=="keep-lines":
                p.paragraph_format.keep_together=True
            elif option in TRACKING and may_track(b):
                # Limit tracking to plain text and visible field results, preserving the math and instructions.
                for run in p._p.findall(W+"r"):
                    if run.find(W+"t") is None:
                        continue
                    properties=run.get_or_add_rPr()
                    spacing=properties.find(W+"spacing")
                    if spacing is None:
                        spacing=x("w:spacing")
                        properties.insert_element_before(spacing,"w:w","w:kern","w:position","w:sz","w:szCs",
                                                         "w:highlight","w:u","w:vertAlign","w:lang")
                    spacing.set(W+"val",str(TRACKING[option]))
            else:
                raise ProjectError("未识别的排版调整。"+b.where)
            if "reason" in decision:
                self.plan.audit.add("adjust","notice",b.where,"已执行"+ADJUSTMENTS[option]+"。"+decision["reason"])
        label="B"+stable(b.uid)[:14]
        self.tag(p,label)
        self.marks.append(label)
        refs=[t.mark for s in b.spans for t in s.targets]
        signed=[t.mark for s in b.spans if s.kind=="reference" for t in s.targets]
        element=display_row if display_row is not None else p._p
        if expected!=text(element):
            raise ProjectError(f"{b.where} 生成文字偏离迁移清单。")
        self.proof["blocks"].append(dict(id=b.uid,mark=label,where=b.where,role=b.role,
            expected=expected,math=math if math is not None else math_keys(b.node),
            displayed=text(element,notes=True),display_equation=display_row is not None,
            refs=refs,cites=signed,style=p.style.name,page=self.current["mark"],
            source_text=b.raw,level=b.level,old=b.old,new=b.new))
        return p

    def heading(self,s,mode):
        self.new_page(s.title,s.kind,mode)
        sty={"abstract":"CRAbsHead","abstract_en":"CREnHead","toc":"CRTocHead","chapter":"Heading 1",
             "appendix":"CRSection"}.get(s.kind,"CRSection")
        p=self.doc.add_paragraph(style=sty)
        if s.kind=="chapter":
            self.number(p,s.head)
            if s.head.title:
                p.add_run("　")
                self.importer.title(p,s.head)
        elif s.kind=="appendix":
            p.add_run("附录 ")
            self.number(p,s.head)
            if s.head.title:
                p.add_run("\n")
                self.importer.title(p,s.head)
        else:
            p.add_run(s.title)
        if s.head:
            expected=s.title if s.kind!="appendix" else "附录 "+s.head.new+display_title(s.head)
            self.remember(p,s.head,expected,[])
        self.page_anchor(p)

    def table_of_contents(self,kind):
        p=self.doc.add_paragraph(style="toc 1")
        if kind=="toc":
            instruction=r'TOC \o "1-3" \h \z \u'
        else:
            ident="CRFigure" if kind=="figlist" else "CRTable"
            instruction=r'TOC \h \z \t "'+ident+',1"'
        field(p,instruction,"")

    def block(self,b,next_b):
        if b.role=="table":
            emit_table(self,b,bool(next_b and next_b.role=="note"))
            if next_b and next_b.role in ("equation","table"):
                # Word otherwise merges consecutive tables when saving.
                minimal(self.doc.add_paragraph())
            return
        if b.role=="heading":
            p=self.doc.add_paragraph(style="Heading "+str(min(9,b.level)))
            value=(b.new+"　" if b.new else "")+display_title(b)
            if b.new:
                self.number(p,b)
                p.add_run("　")
            self.importer.title(p,b)
            self.remember(p,b,value,[])
            return
        if b.role=="equation":
            # Word turns a display expression into inline math when a text
            # number or a tab shares its paragraph. Isolate the editable SEQ
            # field, retaining symmetric margins and a single unsplittable row.
            margin=max(15,min(26,9+len(b.new)*2))
            table=table_grid(self.doc,1,[margin,160-2*margin,margin])
            small_borders(table)
            prop(table._tbl.tblPr,"w:tblCaption",val="CRDisplayEquation")
            row=table.rows[0]
            prop(row._tr.get_or_add_trPr(),"w:cantSplit")
            left,formula,number=(c.paragraphs[0] for c in row.cells)
            minimal(left)
            formula.style=number.style="CRMath"
            formula.alignment=CENTER
            number.alignment=RIGHT
            expected,keys=self.importer.equation(formula,number,b)
            self.remember(formula,b,expected,keys,display_row=row._tr)
            if next_b and next_b.role in ("equation","table"):
                minimal(self.doc.add_paragraph())
            return
        if b.role in ("figcap","tabcap"):
            fig=b.role=="figcap"
            p=self.doc.add_paragraph(style="CRFigure" if fig else "CRTable")
            if not fig and b.linked is not None and getattr(b.linked,"force_page",False):
                p.paragraph_format.page_break_before=True
            prefix="图 " if fig else "表 "
            p.add_run(prefix)
            self.number(p,b)
            p.add_run(" ")
            self.importer.title(p,b)
            p.paragraph_format.keep_together=True
            if next_b and next_b.role=="note":
                p.paragraph_format.keep_with_next=True
            self.remember(p,b,prefix+b.new+" "+display_title(b),[])
            return
        if b.role=="reference":
            p=self.doc.add_paragraph(style="CRBib")
            p.add_run("[")
            self.number(p,b)
            p.add_run("]\t")
            self.importer.title(p,b)
            p.paragraph_format.keep_together=True
            self.remember(p,b,"["+b.new+"]"+b.title,[])
            return
        if b.role in ("keywords","keywords_en"):
            p=self.doc.add_paragraph(style="CRKeys")
            label="关键词：" if b.role=="keywords" else "Keywords: "
            append_run(p,label,bold=True)
            self.importer.title(p,b)
            self.remember(p,b,label+b.title,[])
            return
        sty={"picture":"CRPicture","note":"CRNote"}.get(b.role,"CRAbs" if b.owner.kind in ("abstract","abstract_en") else "CRText")
        p=self.doc.add_paragraph(style=sty)
        if b.owner.kind in ("symbols","glossary") and next_b and next_b.role=="table":
            p.alignment=CENTER
            p.paragraph_format.first_line_indent=Pt(0)
            p.paragraph_format.keep_with_next=True
            p.paragraph_format.space_after=Pt(6)
        if b.owner.kind=="results" and len(b.raw)<40:
            p.paragraph_format.space_after=Pt(8)
        if next_b and next_b.role=="equation":
            p.paragraph_format.keep_with_next=True
        if b.role=="picture" and hasattr(b,"attachment"):
            from PIL import Image
            info=b.attachment
            path=inside(self.plan.root,info["path"])
            with Image.open(path) as image:
                width,height=image.size
                image.verify()
            p.add_run().add_picture(str(path),width=Mm(min(152,208*width/height,width*25.4/115)))
            self.proof["images"].append(dict(source=b.sid,part=info["path"],container="word/document.xml",hash=info["sha256"]))
        else:
            self.importer.paragraph(p,b)
        self.remember(p,b,expected_prose(b))

    def save(self,path):
        self.pre.render()
        for s in self.plan.sections:
            mode="front" if s.kind in FRONT else "body"
            if s.kind=="other":
                self.new_page("","other",mode)
                self.page_anchor(minimal(self.doc.add_paragraph()))
            else:
                self.heading(s,mode)
            if s.kind in ("toc","figlist","tablist"):
                self.table_of_contents(s.kind)
            for i,b in enumerate(s.blocks):
                self.block(b,s.blocks[i+1] if i+1<len(s.blocks) else None)
        self.pre.back()
        self.importer.finish()
        self.doc.save(path)
        self.proof["inline_ledger"]=inline_ledger(safe_zip(path),self.proof)
        return self.proof
