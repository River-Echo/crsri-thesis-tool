"""Institute-specific leaves. Never infer names, rights, dates or the English degree."""
from __future__ import annotations

import io
import re
from pathlib import Path

from PIL import Image,ImageOps
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_TAB_ALIGNMENT as TAB
from docx.shared import Mm,Pt

from .common import DATA, ProjectError, clean_value, inside, digest
from .layout import (CENTER, LEFT, RIGHT, HEI, KAI, LATIN, SONG, append_run, font, front_line,
                     minimal, prop, section, set_bottom, small_borders, table_grid)
from .rules import institute

IDENTITY={"author","author_en","student_id","supervisor","supervisor_unit","supervisor_en","unit","unit_en"}
COMMITTEE={"chair","committee"}


def balanced(s,size=26,points=440):
    if "\n" in s:
        return s
    units=lambda c:1 if ord(c)>255 else 0.53
    total=sum(map(units,s))
    if total*size<=points:
        return s
    lines=int((total*size-1)//points)+1
    out=[]
    while lines>1:
        target=total/lines
        current=0
        options=[]
        for i,ch in enumerate(s[:-1],1):
            current+=units(ch)
            if current*size>points:
                break
            if ch in "《（【“" or s[i] in "》）】”，。：；、":
                continue
            cost=abs(current-target)+(4 if ch.isascii() and ch.isalnum() and s[i].isascii() and s[i].isalnum() else 0)
            options.append((cost,i,current))
        if not options:
            break
        _,i,used=min(options)
        out.append(s[:i])
        s=s[i:]
        total-=used
        lines-=1
    return "\n".join(out+[s])


def cell_line(c,value,size=12,align=LEFT,east=SONG,bold=False):
    p=c.paragraphs[0]
    p.style="CRFront"
    p.alignment=align
    append_run(p,value,size,east,bold)
    return p


def signed_bytes(file):
    if file.suffix.lower()==".pdf":
        import pypdfium2 as pdfium
        with pdfium.PdfDocument(file) as source:
            if len(source)!=1:
                raise ProjectError("签署附件须为单独一页。")
            page=source[0]
            if max(page.get_size())>3000:
                raise ProjectError("签署附件幅面过大，请提供 A4 版面。")
            image=page.render(scale=300/72).to_pil().copy()
            page.close()
    else:
        with Image.open(file) as src:
            image=ImageOps.exif_transpose(src).convert("RGB")
    buff=io.BytesIO()
    image.save(buff,"PNG")
    return buff.getvalue(),image.size


class Prelim:
    def __init__(self,book):
        self.book=book
        self.doc=book.doc
        self.plan=book.plan
        self.assets=institute()
        self.fields={k:clean_value(v) for k,v in self.plan.fields.items()}
        if "identity" in self.plan.omit:
            for k in IDENTITY:
                self.fields[k]=""
        if "committee" in self.plan.omit:
            for k in COMMITTEE:
                self.fields[k]=""

    def f(self,key):
        return self.fields.get(key,"")

    def start(self,title,kind):
        self.book.new_page(title,kind,"")

    def line(self,txt,**kwargs):
        return front_line(self.doc,txt,**kwargs)

    def render(self):
        if "cover" not in self.plan.omit:
            self.cover()
            self.spine()
        if "titlepages" not in self.plan.omit:
            self.info()
            self.english()
        if "signatures" not in self.plan.omit:
            for role in ("declaration","authorization"):
                if role in self.plan.signs:
                    self.signed(role)
                elif role=="declaration":
                    self.declaration()
                else:
                    self.license()

    def cover(self):
        f=self.f
        self.start(self.plan.degree+"学位论文封面","cover")
        p=self.doc.add_paragraph(style="CRFront")
        p.paragraph_format.left_indent=Mm(10)
        p.paragraph_format.space_after=Pt(34)
        p.paragraph_format.line_spacing=1.0
        p.add_run().add_picture(str(DATA/"emblem.jpeg"),width=Mm(69))
        self.book.page_anchor(p)
        t=table_grid(self.doc,2,[29,41,17,25,47])
        small_borders(t)
        for i,row in enumerate(t.rows):
            row.height=Mm(9)
            c=row.cells
            cell_line(c[0],"分 类 号：" if i==0 else "U   D   C：")
            cell_line(c[1],"")
            set_bottom(c[1])
            cell_line(c[3],"密  级：" if i==0 else "学  号：",align=RIGHT)
            cell_line(c[4],f("secret" if i==0 else "student_id"),align=CENTER)
            set_bottom(c[4])
        self.line("　".join(self.plan.degree+"学位论文"),size=22,east=HEI,before=24,after=16)
        title=balanced(f("title"))
        self.line(title,size=26,east=KAI,line=1.25,bold=False,after=6 if f("subtitle") else 26)
        if f("subtitle"):
            self.line(f("subtitle"),size=18,east=KAI,line=1.25,after=16)
        entries=[("研究生姓名","author")]
        if self.plan.degree=="硕士":
            entries.append(("学位类别","degree_type"))
        entries.extend([("指导教师","supervisor"),("专业名称","major"),("研究方向","direction")])
        t=table_grid(self.doc,len(entries),[35,7,86])
        small_borders(t)
        for row,(label,key) in zip(t.rows,entries):
            row.height=Mm(15.4)
            a,b,c=row.cells
            cell_line(a,label,16,RIGHT)
            cell_line(b,"：",16,CENTER)
            cell_line(c,re.sub(r"[；;]\s*","\n",f(key)) if key=="supervisor" else f(key),16,LEFT)
        date=f("cover_date")
        when=(date+"　　" if date else "")+"中 国  ·  武 汉"
        dense=(title.count("\n")>=2 or len(f("supervisor"))>30 or len(f("subtitle"))>24)
        self.line(when,size=16,before=(20 if len(entries)==5 else 38) if dense else (36 if len(entries)==5 else 70))

    def spine(self):
        self.start("书脊","spine")
        t=table_grid(self.doc,3,[18],WD_TABLE_ALIGNMENT.LEFT)
        small_borders(t,5,5,5)
        data=[(self.f("title"),148),(self.f("author"),39),("长江科学院",46)]
        if any(len(s)*14.4+5>h*2.8346 for s,h in data):
            # Redistribute unused height, keeping the institute's 14 pt type.
            count=sum(max(1,len(s)) for s,h in data)
            pitch=max(14.0,min(16.0,680/count))
            free=max(0,686-pitch*count)
            data=[(s,(max(1,len(s))*pitch+free*h/233)/2.8346) for s,h in data]
            if pitch*count>686:
                self.plan.audit.add("spine","question","书脊","按四号宋体单列书脊无法容纳完整题名和署名，请核实装订方案。预览不删字。")
        else:
            pitch=None
        for j,(row,(s,h)) in enumerate(zip(t.rows,data)):
            row.height=Mm(h)
            row.height_rule=WD_ROW_HEIGHT_RULE.AT_LEAST
            p=row.cells[0].paragraphs[0]
            p.style="CRSpine"
            if j==0:
                self.book.page_anchor(p)
            p.paragraph_format.line_spacing=Pt(pitch if pitch else min(18,max(14.4,(h*2.8346-5)/max(1,len(s)))))
            append_run(p,"\n".join(s),14)

    def info_line(self,items):
        p=self.doc.add_paragraph(style="CRInfo")
        p.paragraph_format.space_after=Pt(self.info_padding)
        for limit,key,value in items:
            if limit:
                p.paragraph_format.tab_stops.add_tab_stop(Mm(limit),TAB.LEFT)
            append_run(p,key,14)
            if value or limit:
                append_run(p,value+("\t" if limit else ""),14).underline=True
        return p

    def info(self):
        f=self.f
        self.start("中文题名页","info")
        dense=sum(len(f(k)) for k in ("title","subtitle","supervisor","committee"))+(len(f("title_en"))+len(f("subtitle_en")))*.48
        self.info_padding=0 if dense>165 else 2 if dense>115 else 4
        p=self.info_line([(59,"分类号(中图法)：",f("classification")),(119," UDC(DDC)：",f("udc")),(159," 密级：",f("secret"))])
        self.book.page_anchor(p)
        self.info_line([(78,"学校代码：",f("school_code")),(159," 培养单位：",f("unit"))])
        self.info_line([(53 if len(f("author"))<=3 else 57,"论文作者姓名：",f("author")),
                        (112," 学号：",f("student_id")),(159," 单位：","长江科学院")])
        for key,label in (("title","论文中文题名"),("subtitle","论文中文副题名"),("title_en","论文英文题名"),("subtitle_en","论文英文副题名")):
            self.info_line([(159,label+"：",f(key))])
        self.info_line([(56,"论文语种：",f("language")),(159," 论文摘要语种：",f("abstract_language"))])
        self.info_line([(70,"论文页数：",f("page_count")),(159," 论文字数（万）：",f("word_count"))])
        self.info_line([(159,"论文关键词：","；".join(self.plan.keywords))])
        self.info_line([(66,"申请学位级别：",self.plan.degree),(159," 专业名称：",f("major"))])
        self.info_line([(159,"研究方向：",f("direction"))])
        self.info_line([(159,"指导教师姓名：",f("supervisor").replace("\n","、"))])
        self.info_line([(159,"指导教师单位：",f("supervisor_unit").replace("\n","、"))])
        self.info_line([(159,"论文提交日期：",f("submitted"))])
        self.info_line([(159,"论文答辩日期：",f("defended"))])
        self.info_line([(159,"学位授予单位和日期：","长江科学院　"+f("awarded"))])
        self.info_line([(159,"答辩委员会主席：",f("chair"))])
        self.info_line([(159,"答辩委员会成员：",f("committee"))])

    def english(self):
        f=self.f
        self.start("英文题名页","english")
        title=f("title_en")+("\n"+f("subtitle_en") if f("subtitle_en") else "")
        dense=len(title)>195 or len(f("supervisor_en"))>105
        p=self.line(title,size=22,bold=True,line=1.2,before=8,after=32 if dense else 55)
        self.book.page_anchor(p)
        self.line("Dissertation Submitted to",size=15,line=1.5)
        self.line("Changjiang River Scientific Research Institute",size=15,line=1.5,bold=True)
        self.line("In Fulfillment of the Requirement For the Degree of",size=15,line=1.5)
        self.line(f("degree_en"),size=15,line=1.5,bold=True,after=26 if dense else 38)
        self.line("By",line=1.5)
        self.line(f("author_en"),bold=True,line=1.5)
        self.line(f("unit_en"),bold=True,line=1.5,after=28 if dense else 42)
        self.line("Dissertation Supervisor: "+f("supervisor_en").replace("\n","; "),line=1.5,after=36 if dense else 52)
        self.line("Wuhan, P. R. China"+("　"+f("cover_date_en") if f("cover_date_en") else ""),line=1.5)

    def signed(self,role):
        title="学位论文独创性声明" if role=="declaration" else "学位论文使用授权说明"
        self.start(title,role)
        info=self.plan.signs[role]
        data,(w,h)=signed_bytes(inside(self.plan.root,info["path"]))
        p=self.doc.add_paragraph(style="CRFrontCenter")
        p.paragraph_format.line_spacing=1.0
        self.book.page_anchor(p)
        p.add_run().add_picture(io.BytesIO(data),width=Mm(min(159,239*w/h)))
        self.book.proof["signed"].append(dict(role=role,source=info["id"],sha256=info["sha256"],image=digest(data)))
        self.plan.audit.add("sign","notice",info["name"],"按所给整页等比例置入。PDF 以 300 dpi 渲染，原签署文件单独保存；不验证电子签章。")

    def declaration(self):
        title,*lines=self.assets["declaration"]
        self.start(title,"declaration")
        p=self.doc.add_paragraph(title,style="CRSignHead")
        self.book.page_anchor(p)
        for i,txt in enumerate(lines):
            part=self.doc.add_paragraph(txt,style="CRDeclaration")
            if i:
                part.paragraph_format.first_line_indent=Pt(28)
        line=self.line("论文作者(签名)：",size=16,align=LEFT,bold=True,before=95,line=1.5)
        for x in (296.65,349.2,391.2,433.35):
            line.paragraph_format.tab_stops.add_tab_stop(Pt(x))
        append_run(line,"\t",16,bold=True).underline=True
        append_run(line,"\t年\t月\t日",16,bold=True)

    def license(self):
        title,intro,*lines=self.assets["license"]
        self.start(title,"authorization")
        p=self.doc.add_paragraph(title,style="CRSignHead")
        self.book.page_anchor(p)
        self.doc.add_paragraph(intro,style="CRSign")
        for i,s in enumerate(lines,1):
            p=self.doc.add_paragraph(style="CRSign")
            p.add_run(str(i)+". ")
            if "即时" in s:
                # Only the tick changes. A blank value never implies immediate release.
                pieces=re.split(r"([☐□])",s)
                idx=0
                for part in pieces:
                    if part in ("☐","□"):
                        choice=("即时","一年","两年")[idx]
                        sym="☑" if self.f("release")==choice else "☐"
                        append_run(p,sym,14,"Segoe UI Symbol",False,"Segoe UI Symbol")
                        idx+=1
                    else:
                        p.add_run(part)
            else:
                p.add_run(s)
        line=self.line("论文作者(签名)：",size=14,align=LEFT,bold=True,before=78,line=1.5)
        for x in (75,84,159):
            line.paragraph_format.tab_stops.add_tab_stop(Mm(x))
        append_run(line,"\t",14,bold=True).underline=True
        append_run(line,"\t导师签名（签名）：",14,bold=True)
        append_run(line,"\t",14,bold=True).underline=True
        date=self.line("\t年\t月\t日\t年\t月\t日",size=14,align=LEFT,bold=True,line=1.5)
        for x in (32,48,64,116,132,148):
            date.paragraph_format.tab_stops.add_tab_stop(Mm(x))

    def back(self):
        f=self.f
        if "back" in self.plan.omit:
            return
        self.start("封底","back")
        p=self.doc.add_paragraph(style="CRInfo")
        p.paragraph_format.space_before=Pt(200)
        self.book.page_anchor(p)
        if f("secret")!="无":
            self.info_line([(159,"论文密级：",f("secret"))])
            self.line("至　"+(f("declass_year") or "________")+"　年解密",align=LEFT,before=10,after=10)
        val=f("copy")
        s=self.doc.add_paragraph(style="CRInfo")
        for key in ("是","否"):
            append_run(s,"☑" if val==key else "☐",14,"Segoe UI Symbol",False,"Segoe UI Symbol")
            append_run(s," "+key+"　　")
        s.add_run("可以复印")
        self.line("如复印，从　"+(f("partial_year") or "________")+"　年起可复印全文的　"+
                  (f("partial_percent") or "______")+"　％；",align=LEFT,before=12,after=10)
        self.line("从　"+(f("full_year") or "________")+"　年起可全文复印。",align=LEFT)
