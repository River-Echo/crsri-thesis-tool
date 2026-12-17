"""Fictional acceptance inputs. No production code imports this module."""
from __future__ import annotations

import argparse
import io
import json
import re
from pathlib import Path
from copy import deepcopy
from zipfile import ZIP_DEFLATED,ZipFile

from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Mm
from lxml import etree as ET
from PIL import Image,ImageDraw,ImageFont

W="{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
M="{http://schemas.openxmlformats.org/officeDocument/2006/math}"
NS={"w":W[1:-1],"m":M[1:-1]}

DOCTOR_META={
    "title":"窄槽水位记录的分段归档与编号核对",
    "title_en":"Segmented Archiving and Index Checks for Water Level Records in a Narrow Channel",
    "author":"顾云岑","author_en":"GU Yuncen","student_id":"BTEST2026008",
    "major":"水力学及河流动力学","direction":"水位记录归档","language":"中文",
    "abstract_language":"中文、英文","unit":"演示水工研究所","unit_en":"Demonstration Hydraulics Laboratory",
    "supervisor":"江砚秋 教授；沈溪禾 正高级工程师",
    "supervisor_en":"Professor JIANG Yanqiu; Senior Engineer SHEN Xihe",
    "supervisor_unit":"演示水工研究所","degree_en":"Doctor of Engineering",
    "cover_date":"2026 年 12 月","cover_date_en":"December 2026",
    "classification":"TV131","udc":"532.5","school_code":"TEST0","secret":"无",
    "submitted":"2026 年 9 月 15 日","defended":"2026 年 11 月 20 日","awarded":"2026 年 12 月 10 日",
    "chair":"江远浦","committee":"江远浦、谷望川、苏沉舟、陆明滩、张南川",
    "release":"一年","copy":"是","partial_year":"2028","partial_percent":"35","full_year":"2031"
}


def plain(node):
    return "".join(n.text or "" for n in node.iter() if n.tag in (W+"t",M+"t"))


def serialize(root):
    return ET.tostring(root,encoding="utf-8",xml_declaration=True,standalone=True)


def rewrite(source,dest,transform):
    if Path(source).resolve()==Path(dest).resolve():
        raise ValueError("inputs are read only")
    with ZipFile(source) as z:
        files={n:z.read(n) for n in z.namelist() if not n.endswith("/")}
    root=ET.fromstring(files["word/document.xml"])
    transform(root,files)
    files["word/document.xml"]=serialize(root)
    with ZipFile(dest,"x",ZIP_DEFLATED) as z:
        for key,val in files.items():
            z.writestr(key,val)


def figure(points=(1.10,1.14,1.12,1.18,1.16,1.21)):
    # An original miniature chart for test data, with unambiguous axis and unit labels.
    im=Image.new("RGB",(1460,565),"white")
    draw=ImageDraw.Draw(im)
    def font(n):
        try:
            return ImageFont.truetype("times.ttf",n)
        except OSError:
            return ImageFont.load_default(size=n)
    a,b,c,d=175,38,1380,455
    y=lambda value:d-(value-1.08)/(1.24-1.08)*(d-b)
    for tick in range(108,125,4):
        height=y(tick/100)
        draw.line((a,height,c,height),fill="#d4dce1",width=2)
        draw.text((a-26,height),f"{tick/100:.2f}",font=font(32),anchor="rm",fill="#142d43")
    draw.text((42,(b+d)/2),"m",font=font(37),fill="#142d43",anchor="mm")
    draw.line((a,b,a,d,c,d),fill="#142d43",width=3)
    x=lambda i:a+(c-a)*(i+.38)/(len(points)-.24)
    draw.line([(x(i),y(value)) for i,value in enumerate(points)],fill="#015d67",width=6)
    for i,value in enumerate(points):
        draw.ellipse((x(i)-10,y(value)-10,x(i)+10,y(value)+10),fill="#015d67")
        draw.text((x(i),d+21),f"P{i+1}",font=font(34),anchor="mt",fill="#142d43")
        draw.text((x(i),y(value)-26),f"{value:.2f}",font=font(29),anchor="mb",fill="#153347")
    out=io.BytesIO()
    im.save(out,"PNG")
    out.seek(0)
    return out


def equation(doc,num="9.7"):
    p=doc.add_paragraph()
    om=ET.SubElement(p._p,M+"oMathPara")
    e=ET.SubElement(om,M+"oMath")
    for t in ("Δ","h","=","h","₂","−","h","₁","　　","(",num,")"):
        r=ET.SubElement(e,M+"r")
        ET.SubElement(r,M+"t").text=t


def doctor_source(path):
    doc=Document()
    doc.core_properties.author=DOCTOR_META["author"]
    doc.core_properties.last_modified_by=DOCTOR_META["supervisor"].split()[0]
    doc.add_heading(DOCTOR_META["title"],level=0)
    doc.add_paragraph(DOCTOR_META["title_en"])
    doc.add_paragraph("研究生姓名：顾云岑　学号：BTEST2026008　学位类别：学术学位")
    doc.add_paragraph("专业名称：水力学及河流动力学　研究方向：水位记录归档")
    doc.add_heading("中文摘要",1)
    doc.add_paragraph("这是一份虚构排版测试稿。以六个测点的水位读数演示记录归档、图表对照与编号迁移。读数按原有位数记录，保留相邻测点差值所用的可编辑公式。正文的两份登记摘录采用各自来源中的书写精度。")
    doc.add_paragraph("关键词：窄槽；水位；归档；测点")
    doc.add_heading("ABSTRACT",1)
    doc.add_paragraph("This fictional typesetting fixture contains six level readings. The source includes a plot, a merged table and an editable expression for the difference between two readings.")
    doc.add_paragraph("Keywords: narrow channel; water level; archive; station")
    doc.add_heading("第一章 引言",1)
    doc.add_heading("1.1 记录来源",2)
    doc.add_paragraph("六个示意测点沿窄槽顺序排列。记录用两位小数表示，单位为 m。编号方法见文献[7]。另一份登记表保留了原有的 8.70 与 8.90 两个条目。")
    doc.add_heading("1.2 索引",2)
    doc.add_paragraph("本稿按分组给出测点索引，图形与记录表的对应方式见文献[3]。原始分组见附录 A。")
    doc.add_heading("第二章 水位记录与图表",1)
    doc.add_heading("2.1 测点顺序",2)
    p=doc.add_paragraph("水位示意如图 ")
    p.add_run("9").bold=True
    p.add_run(".4 所示，各测点记录见表 8.2。")
    doc.add_picture(figure(),width=Mm(136))
    doc.add_paragraph("图 9.4 六个测点的水位记录")
    doc.add_paragraph("表 8.2 测点编号与水位")
    tbl=doc.add_table(rows=7,cols=3)
    for i,v in enumerate(["分段","测点编号","记录水位（m）"]):
        tbl.cell(0,i).text=v
    for j,v in enumerate(["1.10","1.14","1.12","1.18","1.16","1.21"],1):
        tbl.cell(j,1).text="P"+str(j)
        tbl.cell(j,2).text=v
    tbl.cell(1,0).merge(tbl.cell(3,0)).text="上段"
    tbl.cell(4,0).merge(tbl.cell(6,0)).text="下段"
    doc.add_paragraph("注：分段仅供测试合并单元格。")
    doc.add_heading("2.2 相邻记录",2)
    doc.add_paragraph("相邻测点的记录差采用式（9.7）表示。单位仍为 m。")
    equation(doc)
    doc.add_heading("2.3 本章小结",2)
    doc.add_paragraph("图 9.4 和表 8.2 各列出六个测点。分组按上段和下段标注。")
    doc.add_heading("第三章 结论与展望",1)
    doc.add_paragraph("这组虚构记录用于核对图形、合并单元格和数学符号的迁移。表 8.2 保留两位小数，图 9.4 采用相同顺序。")
    doc.add_heading("3.1 本章小结",2)
    doc.add_paragraph("两次引用的来源标识保留在原稿中[7,3]。")
    doc.add_heading("附录 A 分段索引",1)
    doc.add_paragraph("上段 P1、P2、P3。下段 P4、P5、P6。")
    doc.add_heading("参考文献",1)
    doc.add_paragraph("[3] 数据编目组. 水位记录表的列项〔虚构示例〕[J]. 演示期刊, 2024, 3(1): 17-21.")
    doc.add_paragraph("[7] 测点记录组. 测点索引手册〔虚构示例〕[M]. 演示市: 演示出版社, 2023: 6-9.")
    doc.add_heading("致谢",1)
    doc.add_paragraph("本页仅用于测试致谢中的姓名。感谢江砚秋、沈溪禾参与本虚构稿的演示。")
    doc.add_heading("攻读硕士学位期间所取得的研究成果",1)
    doc.add_paragraph("一、主要科研成果")
    doc.add_paragraph("顾云岑. 窄槽水位归档记录〔虚构示例〕[R]. 演示市: 演示出版社, 2026.")
    doc.add_paragraph("二、参加的科研项目")
    doc.add_paragraph("院内演示项目，测点数据归档（项目编号：TEST-0626），参与时间 2026.01—2026.06，承担记录整理。")
    doc.add_paragraph("三、获奖情况")
    doc.add_paragraph("2026 年 6 月，演示水工研究所颁发的归档演示奖。")
    doc.save(path)


def part(path,name,rank):
    doc=Document()
    doc.add_heading("第一章 "+name,1)
    doc.add_paragraph("见图 1，数据来源按本稿记录[1]。")
    doc.add_picture(figure([1.12,1.17,1.14] if rank==1 else [1.19,1.21,1.09]),width=Mm(108))
    doc.add_paragraph("图 1 "+name+"观测点")
    doc.add_heading("参考文献",1)
    doc.add_paragraph("[1] "+name+"编写组. "+name+"登记册〔虚构示例〕[M]. 演示市: 演示出版社, 2025: 1-2.")
    doc.save(path)


def revisions_source(path):
    doc=Document()
    doc.add_heading("第一章 引言",1)
    doc.add_paragraph("此稿有两个同号表格。")
    p=doc.add_paragraph("记录取值为 ")
    for j,(role,value) in enumerate((("del","11.20"),("ins","11.80")),1):
        el=ET.SubElement(p._p,W+role,{W+"id":str(j),W+"author":"虚构审阅人",W+"date":"2026-09-09T22:08:00Z"})
        r=ET.SubElement(el,W+"r")
        ET.SubElement(r,W+("delText" if role=="del" else "t")).text=value
    p.add_run(" mm。")
    q=doc.add_paragraph()
    r=q.add_run("数据见表 1。")
    doc.add_comment(r,text="测试批注，请核对所指表格。",author="虚构批注人",initials="QC")
    for title,number in (("试件甲","15.70"),("试件乙","15.85")):
        doc.add_paragraph("表 1 "+title)
        t=doc.add_table(rows=2,cols=2)
        t.cell(0,0).text="编号"
        t.cell(0,1).text="读数（mm）"
        t.cell(1,0).text=title
        t.cell(1,1).text=number
    doc.save(path)


def nested_source(path):
    """Test first-citation order across a note, a cell and a body paragraph."""
    from docx.opc.constants import RELATIONSHIP_TYPE as RT,CONTENT_TYPE as CT
    from docx.opc.part import Part
    from docx.opc.packuri import PackURI
    doc=Document()
    doc.add_heading("第一章 引言",1)
    p=doc.add_paragraph("记录按表 6 的分组登记")
    ET.SubElement(p.add_run()._r,W+"footnoteReference",{W+"id":"4"})
    p.add_run("。")
    notes=ET.Element(W+"footnotes",nsmap={"w":NS["w"]})
    note=ET.SubElement(notes,W+"footnote",{W+"id":"4"})
    line=ET.SubElement(note,W+"p")
    ET.SubElement(ET.SubElement(line,W+"r"),W+"footnoteRef")
    ET.SubElement(ET.SubElement(line,W+"r"),W+"t").text=" 来源参见文献[9]。"
    part=Part(PackURI("/word/footnotes.xml"),CT.WML_FOOTNOTES,serialize(notes),doc.part.package)
    doc.part.relate_to(part,RT.FOOTNOTES)
    doc.add_paragraph("表 6 测点目次")
    t=doc.add_table(rows=2,cols=2)
    for cell,value in zip(t._cells,["编号","数据来源","P1","记录表[3]"]):
        cell.text=value
    doc.add_paragraph("表 6 的记录为 1.000 mm。[2]")
    doc.add_heading("参考文献",1)
    for n in [2,3,9]:
        doc.add_paragraph(f"[{n}] 资料组. 第 {n} 册〔虚构示例〕[M]. 演示市: 演示出版社, 2026: 1-2.")
    doc.save(path)


def unsigned_materials(folder):
    """Distinct test leaves without handwritten marks. These cannot prove authorization."""
    folder=Path(folder)
    for name,fmt,description in [("声明测试整页.png","PNG","DECLARATION"),
                                 ("授权测试整页.pdf","PDF","AUTHORIZATION")]:
        im=Image.new("RGB",(1240,1754),"white")
        draw=ImageDraw.Draw(im)
        draw.rectangle((70,70,1170,1684),outline="#153d62",width=3)
        draw.text((112,201),description,font=ImageFont.load_default(size=45),fill="#153d62")
        draw.text((112,345),"FICTIONAL INPUT FOR LAYOUT TESTS ONLY",font=ImageFont.load_default(size=35),fill="#153d62")
        draw.text((112,438),"NO SIGNATURE. NO AUTHORIZATION.",font=ImageFont.load_default(size=35),fill="#9d3816")
        im.save(folder/name,fmt,resolution=150.0)


def damage_bridge(doc,files):
    body=doc.find(W+"body")
    replacements={"图 3.1":"图 9-7","图 3.2":"图 8-6","表 4.2":"表 7-9","表 A.1":"表 A-8"}
    headings=0
    for p in body.findall(W+"p"):
        style=p.find("w:pPr/w:pStyle",NS)
        if style is not None and style.get(W+"val","").startswith("Heading"):
            style.set(W+"val","Normal" if headings%3 else "Heading3")
            headings+=1
        txt=plain(p)
        for a,b in replacements.items():
            if a in txt:
                nodes=list(p.iter(W+"t"))
                if not nodes:
                    break
                # This generated fault only changes the matched run spans.
                ranges=[]
                off=0
                for n in nodes:
                    ranges.append((off,off+len(n.text or ""),n))
                    off+=len(n.text or "")
                s="".join(n.text or "" for n in nodes)
                for m in list(re.finditer(re.escape(a),s))[::-1]:
                    for left,right,n in ranges:
                        if left<m.end() and right>m.start():
                            v=n.text or ""
                            n.text=v[:max(0,m.start()-left)]+(b if left<=m.start()<right else "")+v[max(0,m.end()-left):]
                txt=plain(p)
    target=next(t for t in body.findall(W+"tbl") if len(t.findall(W+"tr"))==73)
    second=deepcopy(target)
    for row in target.findall(W+"tr")[31:]:
        target.remove(row)
    for row in second.findall(W+"tr")[1:31]:
        second.remove(row)
    cap=ET.Element(W+"p")
    ET.SubElement(ET.SubElement(cap,W+"r"),W+"t").text="续表 A-8"
    target.addnext(cap)
    cap.addnext(second)
    assert headings>40


def generate(folder,bridge=None):
    folder=Path(folder)
    folder.mkdir(parents=True,exist_ok=True)
    if any(folder.iterdir()):
        raise ValueError("测试材料目录必须为空，避免覆盖。")
    doctor_source(folder/"博士虚构原稿.docx")
    (folder/"博士确认信息.json").write_text(json.dumps(DOCTOR_META,ensure_ascii=False,indent=2),encoding="utf8")
    part(folder/"上段独立稿.docx","上段",1)
    part(folder/"下段独立稿.docx","下段",2)
    revisions_source(folder/"候选乙-修订与重号.docx")
    nested_source(folder/"单元格与脚注引文.docx")
    unsigned_materials(folder)
    (folder/"匿名测试依据.txt").write_text(
        "仅用于软件初验的虚构要求，不能据此处理真实送审稿。第 1 条，测试副本去除姓名、学号、导师、培养单位、委员会、完整签署页、致谢、成果和封底。第 2 条，复查元数据、作者标记和文件名。"
        "第 3 条，仅在无前页的补充测试中，另去掉封面、书脊与中英文题名页，保留正文院名页眉。",encoding="utf8")
    if bridge:
        rewrite(bridge,folder/"纸桥-打乱层级编号与续表.docx",damage_bridge)


if __name__=="__main__":
    p=argparse.ArgumentParser()
    p.add_argument("folder",type=Path)
    p.add_argument("--bridge",type=Path)
    args=p.parse_args()
    generate(args.folder,args.bridge)
