"""Seeded, independent mixed Word features for preservation checks."""
from __future__ import annotations
import random
from lxml import etree as E
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from tests.stress_inputs import store, W

Q=20261216
N=1536


def mark(p,key):
    E.SubElement(p.add_run()._r,W+"fldChar",{W+"fldCharType":key})

def fragments(rng,p,s,tag="instrText"):
    while s:
        size=rng.randint(1,4)
        E.SubElement(p.add_run()._r,W+tag).text=s[:size]
        s=s[size:]

def nested(rng,p,raw,level):
    mark(p,"begin")
    if level:
        fragments(rng,p," IF ")
        nested(rng,p,"STALE-"+str(level),level-1)
        fragments(rng,p,' = "X" "T" "F" ')
    else:
        fragments(rng,p," DOCPROPERTY COUNTER ")
    mark(p,"separate")
    fragments(rng,p,raw,"t")
    mark(p,"end")

def matrix_book(directory):
    rng=random.Random(Q)
    doc=Document()
    doc.add_heading("第一章 引言",1)
    style=doc.styles.add_style("试验下标",WD_STYLE_TYPE.CHARACTER)
    style.font.subscript=True
    expected=dict(seed=Q,lines=[],tables=[],indices=[],lists=0)
    for i in range(N):
        p=doc.add_paragraph()
        label=f"R{i:04d}｜"
        p.add_run(label)
        value=f"{rng.randint(-87310,50140)/1000:+09.3f}"
        mode=i%6
        if mode==0:
            nested(rng,p,value,rng.randint(1,7))
        elif mode==1:
            p.add_run("A")
            E.SubElement(p.runs[-1]._r,W+"noBreakHyphen")
            fragments(rng,p,value,"t")
            value="A‑"+value
        elif mode==2:
            p.add_run("x")
            p.add_run(str(i),style=style)
            p.add_run("="+value)
            expected["indices"].append(str(i))
            value=f"x{i}="+value
        elif mode==3:
            p.style="List Number"
            p.add_run(value)
            expected["lists"]+=1
        elif mode==4:
            ctrl=E.SubElement(p._p,W+"sdt")
            run=E.SubElement(E.SubElement(ctrl,W+"sdtContent"),W+"r")
            E.SubElement(run,W+"t").text=value
        else:
            E.SubElement(E.SubElement(E.SubElement(p._p,W+"fldSimple",{W+"instr":" DOCPROPERTY label "}),W+"r"),W+"t").text=value
        p.add_run("。")
        expected["lines"].append(label+value+"。")
    for i in range(24):
        doc.add_paragraph(f"表 {i+1} 样本组{i:02}")
        tbl=doc.add_table(13,3)
        expected_table=[]
        for j,row in enumerate(tbl.rows):
            z=[f"T{i:02}L{j:02}",f"样本{j}号",f"{rng.random()*27:.6f}"]
            expected_table.append(z)
            for cell,v in zip(row.cells,z):
                cell.text=v
        for j,row in enumerate(list(tbl.rows)):
            if j%3==1:
                box=E.Element(W+"customXml")
                row._tr.addprevious(box)
                box.append(row._tr)
        expected["tables"].append(expected_table)
    store(directory,doc,expected)
