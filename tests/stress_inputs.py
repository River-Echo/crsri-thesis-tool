"""Deterministic, fictional sources for real Word stress tests. No project internals."""
from __future__ import annotations

from hashlib import sha256
import json
import io
from pathlib import Path
from docx import Document
from docx.shared import Mm
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from tests.fixtures import DOCTOR_META, figure, equation, W, M, rewrite, serialize
from lxml import etree as ET
from docx.opc.constants import RELATIONSHIP_TYPE as RT, CONTENT_TYPE as CT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from PIL import Image,ImageDraw,ImageFont,PngImagePlugin


def dump(file, obj):
    with Path(file).open("x",encoding="utf-8") as stream:
        json.dump(obj,stream,ensure_ascii=False,indent=2)


def store(directory,doc,expect,meta=None):
    directory.mkdir(parents=True,exist_ok=False)
    path=directory/"原稿.docx"
    doc.save(path)
    expect["original_sha256"]=sha256(path.read_bytes()).hexdigest()
    dump(directory/"预期.json",expect)
    dump(directory/"资料.json",meta or DOCTOR_META)


def start():
    doc=Document()
    doc.core_properties.author=DOCTOR_META["author"]
    doc.add_heading("中文摘要",1)
    doc.add_paragraph("这是一份纯虚构的排版和完整性测试稿。所列读数、设备、人员和文献均为测试数据。")
    doc.add_paragraph("关键词：窄槽；水位；归档；测点")
    doc.add_heading("ABSTRACT",1)
    doc.add_paragraph("This fictional manuscript tests typesetting and data integrity. No records describe an actual experiment.")
    doc.add_paragraph("Keywords: narrow channel; water level; archive; station")
    return doc


def end(doc,refs):
    doc.add_heading("参考文献",1)
    for i in sorted(refs):
        doc.add_paragraph(f"[{i}] 示例组. 虚构档案集 R{i:04d}[M]. 演示市: 虚构出版社, {1990+i%35}: {i}-{i+2}.")
    doc.add_heading("致谢",1)
    doc.add_paragraph("本页仅用于测试致谢和姓名，感谢虚构人物江砚秋。")
    doc.add_heading("攻读博士学位期间所取得的研究成果",1)
    doc.add_paragraph("一、主要科研成果")
    doc.add_paragraph("顾云岑. 水位归档〔虚构示例〕[R]. 演示市: 演示出版社, 2026.")
    doc.add_paragraph("二、参加的科研项目")
    doc.add_paragraph("虚构项目，数据归档演示（项目编号：DEMO-2026），参与时间 2026.01—2026.06，承担记录整理。")


def long_book(directory):
    doc=start()
    refs=[(i*73+27)%128+1 for i in range(128)]
    expect=dict(paragraphs=[],records=[],pictures=[],refs=refs,equations=16,superscript=960,headings=80)
    channels=("入流口","回水段","下游段","转弯段","侧壁旁","整流段","静水井","测桥下")
    modes=("定时抄录","间隔复核","逐列登记","手工补记","多段比对")
    for ch in range(1,17):
        doc.add_heading(f"第{ch}章 {channels[ch%8]}第{ch}批记录",1)
        for sec in range(1,6):
            doc.add_heading(f"{ch}.{sec} {modes[sec-1]}",2)
            if sec==1:
                for j in range(8):
                    n=(ch-1)*8+j
                    doc.add_paragraph(f"第{n+1}组编目顺序另见虚构资料[{refs[n]}]。")
                doc.add_paragraph(f"示意记录见图 {ch}.8，登记顺序见表 {ch}.6，两点之差采用式（{ch}.9）。")
                chart=figure([1.1+(ch+j*3)%13/100 for j in range(6)]+[1.10+ch*0.003])
                expect["pictures"].append(sha256(chart.getvalue()).hexdigest())
                doc.add_picture(chart,width=Mm(136))
                doc.add_paragraph(f"图 {ch}.8 批次 {ch} 的测点示意")
                doc.add_paragraph(f"表 {ch}.6 批次 {ch} 的抽样数据")
                table=doc.add_table(rows=9,cols=4)
                for i,row in enumerate(table.rows):
                    values=["序号","记录位置","相对水位（m）","登记值（mm）"] if not i else [
                        f"C{ch:02}G{i:02}",channels[(i+ch)%8],f"{1.223+ch*.021+i*.001:.3f}",f"{i*.3+ch:.2f}"]
                    for c,v in zip(row.cells,values):
                        c.text=v
                    if i:
                        expect["records"].append(values)
                equation(doc,f"{ch}.9")
            for k in range(12):
                num=(ch*100+sec)*100+k
                tag=f"D{ch:02}S{sec:02}P{k:02}"
                pos=channels[num%8]
                rate=(num%453)/17.0
                txt=(f"{tag}　{pos}第{k+1}次{modes[sec-1]}的原始读数为 {rate:.3f} mm，"
                    f"对应零点偏差为 {rate-10.58:+.4f} mm。记录员按相邻位置的顺序核对页码，"
                    f"将{channels[(num+1)%8]}与{channels[(num+3)%8]}分列登记，保留末位为零的观测值。"
                    f"工作表以 {num%33+1} s 为间隔，连续抄录 {num%83+10} 次，段末时间单独写入索引。"
                    f"核对范围包括分段号、日期、读数和记录顺序。同一批次各次读数仅用作演示，"
                    f"这里的数值没有工程含义。登记面积为 {rate/2:.3f} m")
                tail=f"，次序码为 K{num:06}。"
                p=doc.add_paragraph(txt)
                p.add_run("2").font.superscript=True
                p.add_run(tail)
                expect["paragraphs"].append(txt+"2"+tail)
    doc.add_heading("附录 A 分批登记",1)
    doc.add_paragraph("下面按原始表格行号核对记录。")
    doc.add_paragraph("表 A.3 连续测点记录")
    table=doc.add_table(rows=301,cols=4)
    for i,row in enumerate(table.rows):
        values=["测点代码","段名","时间（s）","记录读数（mm）"] if not i else [
            f"Z{i:05}",channels[i%8],str(i*8),f"{2.143+i*.001:.3f}"]
        for c,v in zip(row.cells,values):
            c.text=v
        if i:
            expect["records"].append(values)
    end(doc,refs)
    store(directory,doc,expect)


def merged_book(directory,mode):
    doc=start()
    doc.add_heading("第一章 绪论",1)
    doc.add_paragraph("各分段记录见表 1.6 和虚构文献[1]，请保持原始行序。")
    doc.add_paragraph("表 1.6 多级表头及不同位置的汇总记录")
    wide=mode=="wide"
    n=15 if wide else 5
    size=dict(wide=43,grouped=120,huge=68,wrapped=13,compact=77)[mode]
    table=doc.add_table(rows=2+size,cols=n)
    rows=list(table.rows)
    cells=[r.cells for r in rows]
    for i in range(2):
        pr=rows[i]._tr.get_or_add_trPr()
        pr.append(OxmlElement("w:tblHeader"))
    cells[0][0].merge(cells[1][0]).text="分组"
    cells[0][1].merge(cells[0][2]).text="登记编号"
    cells[0][3].merge(cells[0][-1]).text="相对读数（mm）"
    for j,v in enumerate(["测点","批次"]+[f"P{i+1}" for i in range(n-3)],1):
        cells[1][j].text=v
    records=[]
    for i in range(size):
        row=cells[i+2]
        code=f"Z{i:03}"
        values=[code,str(i%15+1)]+[f"{(i+1)/13+j*.01:.2f}" for j in range(n-3)]
        if mode=="wrapped":
            values[-1]=("原始记录逐项留存，测试跨段和跨页情况。"*6)+code+"终"
        if mode=="grouped" and i%13==4:
            values[1]="水位登记值（补记）"
        for c,v in zip(row[1:],values):
            c.text=v
        records.append(values)
    group=dict(wide=1,grouped=5,huge=size,wrapped=1,compact=1)[mode]
    for i in range(0,size,group):
        head=cells[i+2][0]
        if group>1:
            head=head.merge(cells[min(i+group+1,len(cells)-1)][0])
        head.text=f"G{i//group+1}"
    doc.add_paragraph("注：以上记录全部为虚构数据。")
    doc.add_heading("第二章 结论",1)
    doc.add_paragraph("记录序号与行号用于测试。")
    end(doc,[1])
    store(directory,doc,dict(records=records,headers=2,group=group))


def long_fields(directory):
    doc=start()
    doc.add_heading("第一章 绪论",1)
    doc.add_paragraph("原始资料来自虚构文献[1]。")
    doc.add_heading("第二章 结论",1)
    doc.add_paragraph("本测试稿只用于核对长题名。")
    end(doc,[1])
    meta=dict(DOCTOR_META,title="长江上游典型窄槽多尺度水位记录时空差异条件下测点联合采集与分段归档方法的校核研究",
              subtitle="以虚构水工试验场五组示意性原始观测材料为例",
              title_en="An Investigation of Joint Observations and Archive Verification for Time-Dependent Water Level Records in Narrow Hydraulic Channels Across Multiple Spatial and Temporal Scales",
              subtitle_en="A Case Study Using Five Fictional Sets of Original Measurements",
              supervisor="江砚秋 教授级高级工程师；沈溪禾 正高级工程师；魏澜 正高级工程师",
              supervisor_en="Professor of Engineering JIANG Yanqiu; Senior Engineer SHEN Xihe; Senior Engineer WEI Lan")
    store(directory,doc,dict(title=meta["title"],title_en=meta["title_en"]),meta)


def word_link(paragraph,visible,uri):
    rid=paragraph.part.relate_to(uri,RT.HYPERLINK,is_external=True)
    tag=OxmlElement("w:hyperlink")
    tag.set(qn("r:id"),rid)
    run=paragraph.add_run(visible)
    tag.append(run._r)
    paragraph._p.append(tag)


def rich_book(directory):
    doc=start()
    doc.add_heading("第八章 绪论",1)
    head=doc.add_heading("8.6 含单位 m",2)
    head.add_run("2").font.superscript=True
    head.add_run(" 的对照文献[7]")
    doc.add_paragraph("分组方法见第 8.6 节，另见图 8.7、表 8.5 和式（8.4）。")
    p=doc.add_paragraph("仪表 8.50 mm、读数代表 8.5%，区间 [4,5]，数组 a[5]。")
    p.add_run("上限 8.700 m")
    p.add_run("3").font.superscript=True
    p.add_run("/s，水深 H")
    p.add_run("0").font.subscript=True
    p.add_run("。符号索引见文献[4]–[6]。")
    chart=figure()
    doc.add_picture(chart,width=Mm(138))
    cap=doc.add_paragraph("图 8.7 测点记录与面积 m")
    cap.add_run("2").font.superscript=True
    cap.add_run("，另见文献[5]")
    doc.add_paragraph("表 8.5 测点项目与记录值")
    tbl=doc.add_table(rows=3,cols=3)
    for i,r in enumerate(tbl.rows):
        for c,v in zip(r.cells,[["测项","位置","记录"],["Z001","D1","1.20"],["Z002","D2","1.30"]][i]):
            c.text=v
    tp=tbl.cell(1,2).paragraphs[0]
    tp.add_run(" m")
    tp.add_run("2").font.superscript=True
    tbl.cell(2,1).add_paragraph("二次记录",style="List Number")
    equation(doc,"8.4")
    p=doc.add_paragraph()
    run=p.add_run("脚注锚点文献[5]")
    ET.SubElement(run._r,W+"footnoteReference",{W+"id":"7"})
    run.add_tab()
    run.add_break()
    run.add_text("折行终点")
    notes=ET.Element(W+"footnotes",nsmap={"w":W[1:-1]})
    note=ET.SubElement(notes,W+"footnote",{W+"id":"7"})
    for i,line in enumerate(("脚注索引[4]。","脚注列表项甲","脚注列表项乙")):
        par=ET.SubElement(note,W+"p")
        if i:
            ET.SubElement(ET.SubElement(par,W+"pPr"),W+"pStyle",{W+"val":"ListNumber"})
        else:
            ET.SubElement(ET.SubElement(par,W+"r"),W+"footnoteRef")
        ET.SubElement(ET.SubElement(par,W+"r"),W+"t").text=line
    note_part=Part(PackURI("/word/footnotes.xml"),CT.WML_FOOTNOTES,serialize(notes),doc.part.package)
    doc.part.relate_to(note_part,RT.FOOTNOTES)
    doc.add_paragraph("水位测点",style="List Number")
    doc.add_paragraph("水位记录",style="List Number")
    p=doc.add_paragraph("链接仅供测试，")
    word_link(p,"虚构资料主页","https://example.invalid/records?id=5&src=2026")
    p.add_run("。图 8.7 中给出了编号。")
    doc.add_heading("第九章 结论",1)
    doc.add_paragraph("测试材料仅用于核对符号和题注格式。")
    end(doc,[4,5,6,7])
    store(directory,doc,dict(pictures=[sha256(chart.getvalue()).hexdigest()],refs=[7,4,5,6],equations=1))


def atom(element,string):
    ET.SubElement(ET.SubElement(element,M+"r"),M+"t").text=string


def math_book(directory,large=False):
    doc=start()
    doc.add_heading("第一章 绪论",1)
    doc.add_paragraph("本例采用可编辑数学对象，资料仅用于测试[1]。")
    for i in range(1,5):
        doc.add_paragraph(f"第 {i} 组记录采用式（7.{i}）标识。")
        p=doc.add_paragraph()
        m=ET.SubElement(ET.SubElement(p._p,M+"oMathPara"),M+"oMath")
        if large:
            atom(m,"H=")
            for j in range(8*i):
                if j:
                    atom(m,"+")
                part=ET.SubElement(m,M+"sSub")
                atom(ET.SubElement(part,M+"e"),"q")
                atom(ET.SubElement(part,M+"sub"),str(j+1))
        elif i==1:
            atom(m,"V=")
            frac=ET.SubElement(m,M+"f")
            atom(ET.SubElement(frac,M+"num"),"Δh")
            atom(ET.SubElement(frac,M+"den"),"Δt")
        elif i==2:
            atom(m,"a=")
            rad=ET.SubElement(m,M+"rad")
            atom(ET.SubElement(rad,M+"deg"),"3")
            ss=ET.SubElement(ET.SubElement(rad,M+"e"),M+"sSubSup")
            for name,s in (("e","v"),("sub","i"),("sup","2")):
                atom(ET.SubElement(ss,M+name),s)
        elif i==3:
            atom(m,"Q=")
            nary=ET.SubElement(m,M+"nary")
            prop=ET.SubElement(nary,M+"naryPr")
            ET.SubElement(prop,M+"chr",{M+"val":"∑"})
            ET.SubElement(prop,M+"limLoc",{M+"val":"undOvr"})
            atom(ET.SubElement(nary,M+"sub"),"i=1")
            atom(ET.SubElement(nary,M+"sup"),"n")
            atom(ET.SubElement(nary,M+"e"),"x−y")
        else:
            atom(m,"A=")
            delim=ET.SubElement(m,M+"d")
            pr=ET.SubElement(delim,M+"dPr")
            ET.SubElement(pr,M+"begChr",{M+"val":"["})
            ET.SubElement(pr,M+"endChr",{M+"val":"]"})
            matrix=ET.SubElement(ET.SubElement(delim,M+"e"),M+"m")
            for j in range(3):
                row=ET.SubElement(matrix,M+"mr")
                for k in range(3):
                    atom(ET.SubElement(row,M+"e"),"1" if j==k else "0")
        p.add_run(f" (7.{i})")
    doc.add_heading("第二章 结论",1)
    doc.add_paragraph("以上公式均为单元测试例。")
    end(doc,[1])
    store(directory,doc,dict(equations=4))


def anonymous_book(directory,risk):
    doc=start()
    doc.add_heading("第一章 绪论",1)
    doc.add_paragraph("测试规定只用于内部演示。示意测点见图 2.7 和文献[1]。")
    chart=figure()
    im=Image.open(chart)
    info=PngImagePlugin.PngInfo()
    if risk=="metadata":
        info.add_itxt("Author","顾云岑")
    if risk=="pixels":
        draw=ImageDraw.Draw(im)
        try:
            font=ImageFont.truetype("times.ttf",40)
        except OSError:
            font=ImageFont.load_default(size=40)
        draw.text((200,32),"Student BTEST2026008",fill="#912030",font=font)
    buf=io.BytesIO()
    im.save(buf,"PNG",pnginfo=info)
    buf.seek(0)
    shape=doc.add_picture(buf,width=Mm(139))
    shape._inline.docPr.set("descr","顾云岑 · BTEST2026008")
    doc.add_paragraph("图 2.7 测点与水位")
    if risk=="body":
        p=doc.add_paragraph("登记人顾")
        p.add_run("云").italic=True
        p.add_run("岑。")
    doc.add_heading("第二章 结论",1)
    doc.add_paragraph("匿名演示仅测材料范围。")
    end(doc,[1])
    store(directory,doc,dict(risk=risk,pictures=[sha256(buf.getvalue()).hexdigest()]))
    (directory/"匿名试验依据.txt").write_text("虚构的匿名演示要求。移除封面、题名页、签署页、致谢、成果、封底及本人和导师身份信息，不代表真实规定。",encoding="utf8")


if __name__=="__main__":
    import sys
    long_book(Path(sys.argv[1]))
