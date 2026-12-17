"""Fictional DOCX round trips. Expected targets come from named source content."""
from __future__ import annotations

import hashlib
import io
import random
import re
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT, CONTENT_TYPE as CT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from lxml import etree as ET
from PIL import Image

from crsri.mapping import header_count,parse_cites
from crsri.project import commit, decide, init, load, pair_picture, register, set_structure
from crsri.workflow import build, inspect
from tests.fixtures import NS, W, equation, plain, serialize


def table(doc,label,title,header="项目",entry="40.025"):
    doc.add_paragraph(f"表 {label} {title}")
    obj=doc.add_table(2,1)
    obj.cell(0,0).text=header
    obj.cell(1,0).text=entry
    return obj


def references(doc,labels):
    doc.add_heading("参考文献",1)
    for label in labels:
        doc.add_paragraph(f"[{label}] 虚构资料组. 册{label}[J]. 资料汇编, 2025: 10-18.")


def add_note(doc,run,contents):
    ET.SubElement(run._r,W+"footnoteReference",{W+"id":"7"})
    notes=ET.Element(W+"footnotes",nsmap={"w":NS["w"]})
    note=ET.SubElement(notes,W+"footnote",{W+"id":"7"})
    line=ET.SubElement(note,W+"p")
    ET.SubElement(ET.SubElement(line,W+"r"),W+"footnoteRef")
    ET.SubElement(ET.SubElement(line,W+"r"),W+"t").text=contents
    part=Part(PackURI("/word/footnotes.xml"),CT.WML_FOOTNOTES,serialize(notes),doc.part.package)
    doc.part.relate_to(part,RT.FOOTNOTES)


def figure_stream():
    buf=io.BytesIO()
    Image.new("RGB",(40,20),"white").save(buf,"PNG")
    buf.seek(0)
    return buf


def output_titles(xml):
    # Locate REF fields independently of the engine's proof/mapping records.
    bookmarks={}
    for p in xml.iter(W+"p"):
        for mark in p.iter(W+"bookmarkStart"):
            bookmarks[mark.get(W+"name")]=plain(p)
    titles=[]
    for instr in xml.iter(W+"instrText"):
        found=re.match(r"\s*REF\s+(\S+)",instr.text or "",re.I)
        if found:
            titles.append(bookmarks[found[1]])
    return titles


class MappingStress(unittest.TestCase):
    def setUp(self):
        temp=tempfile.TemporaryDirectory(prefix="引用复测 ")
        self.addCleanup(temp.cleanup)
        self.root=Path(temp.name)
        self.case=self.root/"任务"
        self.files={}
        self.doc=Document()
        self.doc.add_heading("第六章 绪论",1)

    def start(self,*documents):
        state=init(self.case,"master","layout")
        docs=documents or [self.doc]
        paths=[]
        for i,d in enumerate(docs,1):
            path=self.root/f"虚构分稿 {i}.docx"
            d.save(path)
            self.files[path]=hashlib.sha256(path.read_bytes()).digest()
            paths.append(path)
        self.ids=register(self.case,state,paths,"part" if len(docs)>1 else "candidate")
        return inspect(self.case)

    def answer(self,plan,question,value):
        decide(self.case,load(self.case),plan.audit.rows,question.key,value)
        return inspect(self.case)

    def render(self):
        directory,report=build(self.case,docx_only=True)
        issues=[r for r in report["checks"] if r["status"]=="fail"]
        self.assertFalse(issues,issues)
        self.assertIn("docx",report["files"])
        with ZipFile(directory/report["files"]["docx"]) as z:
            xml=ET.fromstring(z.read("word/document.xml"))
            self.notes=ET.fromstring(z.read("word/footnotes.xml")) if "word/footnotes.xml" in z.namelist() else None
        for path,digest in self.files.items():
            self.assertEqual(hashlib.sha256(path.read_bytes()).digest(),digest)
        self.paras=[plain(p) for p in xml.find(W+"body").findall(W+"p")]
        return xml

    def test_record_only_table_splits_without_repeating_or_underlining_first_observation(self):
        self.doc.add_paragraph("表 6.1 各测段记录")
        records=[[f"段-{i:03}",f"第{i}次",f"{i/20-3:+.4f}"] for i in range(105)]
        obj=self.doc.add_table(len(records),3)
        for row,values in zip(obj.rows,records):
            for c,v in zip(row.cells,values):
                c.text=v
        plan=self.start()
        self.assertEqual(plan.stats["data_rows"],[105])
        self.assertTrue(any(q.code=="table.header" and not q.blocking for q in plan.audit.rows))
        xml=self.render()
        tables=[t for t in xml.find(W+"body").findall(W+"tbl") if "段-" in plain(t)]
        self.assertGreaterEqual(len(tables),3)
        actual=[]
        for t in tables:
            self.assertFalse(list(t.iter(W+"tblHeader")))
            self.assertFalse(t.findall(".//w:tcPr/w:tcBorders/w:bottom",NS))
            actual.extend([[plain(c) for c in r.findall(W+"tc")] for r in t.findall(W+"tr")])
        self.assertEqual(actual,records)
        self.assertEqual(self.paras.count("表 1.1（续）"),len(tables)-1)

    def test_explicit_header_wins_and_plain_labels_still_form_three_line_table(self):
        for index in (1,2):
            self.doc.add_paragraph(f"表 {index} 栏目测试")
            obj=self.doc.add_table(3,2)
            for row,values in zip(obj.rows,[["编号","读数（m）"],["A-1","-1.1"],["A-2","-1.2"]]):
                for c,v in zip(row.cells,values):
                    c.text=v
            if index==2:
                obj.cell(0,0).text="A-0"
                obj.cell(0,1).text="-1.0"
                for row in obj.rows[:2]:
                    ET.SubElement(row._tr.get_or_add_trPr(),W+"tblHeader")
            self.assertEqual(header_count(obj._tbl),index)
        plan=self.start()
        self.assertEqual(plan.stats["data_rows"],[2,1])
        xml=self.render()
        tables=[t for t in xml.find(W+"body").findall(W+"tbl") if "A-2" in plain(t)]
        self.assertEqual([len(list(t.iter(W+"tblHeader"))) for t in tables],[1,2])
        for n,t in enumerate(tables):
            self.assertTrue(t.findall(W+"tr")[n].findall(".//w:tcPr/w:tcBorders/w:bottom",NS))

    def test_ambiguous_numeric_columns_wait_for_one_specific_repeat_decision(self):
        self.doc.add_paragraph("表 6.5 分年统计")
        obj=self.doc.add_table(3,3)
        for row,values in zip(obj.rows,[["班次","2023","2024"],["甲","9.1","9.4"],["乙","9.2","9.5"]]):
            for c,v in zip(row.cells,values):
                c.text=v
        plan=self.start()
        q=next(q for q in plan.audit.rows if q.code=="table.header" and q.key)
        self.assertEqual(set(q.options),{"header","data"})
        self.assertEqual(plan.stats["data_rows"],[3])
        self.assertFalse(self.render().findall(".//w:tblHeader",NS))
        plan=self.answer(plan,q,"header")
        self.assertEqual(plan.stats["data_rows"],[2])
        self.assertFalse(any(q.code=="table.header" and q.blocking for q in plan.audit.rows))
        self.assertEqual(len(self.render().findall(".//w:tblHeader",NS)),1)

    def test_matching_undeclared_first_records_are_not_redundant_continuation_headings(self):
        for begin,end in (("A1","A2"),("A1","A3")):
            self.doc.add_paragraph("表 9 分组" if end=="A2" else "续表 9")
            obj=self.doc.add_table(2,2)
            for row,values in zip(obj.rows,[[begin,"1.230"],[end,"2.340"]]):
                for c,v in zip(row.cells,values):
                    c.text=v
        plan=self.start()
        self.assertEqual(plan.stats["data_rows"],[2,2])
        self.assertTrue(any(r.code=="continuation" and r.blocking for r in plan.audit.rows))
        xml=self.render()
        self.assertEqual(plain(xml).count("A11.230"),2)
        self.assertFalse(xml.findall(".//w:tblHeader",NS))

    def test_years_dates_units_and_serials_need_different_header_evidence(self):
        examples=[
            (["2022","2023","2024"],["1.30","1.34","1.50"],0,True),
            (["1","2","3"],["−1.0","5.0","1.0"],0,True),
            (["年份","2023年","2024年"],["一期","18","17"],0,True),
            (["桩号","2023-01-12","2024/03/11"],["测段","2","3"],0,True),
            (["距离","10 m","20 m"],["标准差","0.24","0.32"],0,True),
            (["2023-02-01","0.3","1.2"],["2023-02-02","0.1","4.1"],0,False),
            (["日期","颗粒（μm）","面积（m²）"],["2024/03/11","0.1","54.12"],1,False),
            (["编号","P1","P2"],["A01","1.00","5.20"],1,False),
            (["G-1","3.01e-4","24%"],["G-2","2.54e-3","33%"],0,False),
        ]
        for idx,(first,second,_,_) in enumerate(examples,1):
            self.doc.add_paragraph(f"表 {idx} 记录组")
            obj=self.doc.add_table(2,3)
            for row,values in zip(obj.rows,(first,second)):
                for c,v in zip(row.cells,values):
                    c.text=v
        plan=self.start()
        expected=[2-h for _,_,h,_ in examples]
        self.assertEqual(plan.stats["data_rows"],expected)
        tables=[b for s in plan.sections for b in s.blocks if b.role=="table"]
        q=[r for r in plan.audit.rows if r.code=="table.header" and r.key]
        self.assertEqual([r.where for r in q],[t.where for t,ex in zip(tables,examples) if ex[3]])
        plan=self.answer(plan,q[0],"data")
        self.assertEqual(plan.stats["data_rows"],expected)
        self.assertFalse(any(r.key==q[0].key for r in plan.audit.rows))
        xml=self.render()
        self.assertEqual(len(xml.findall(".//w:tblHeader",NS)),2)

    def test_single_and_numeric_only_tables_do_not_gain_artificial_headers(self):
        for i,rows in enumerate((["独立记录"],["−0.80","1.15","0.000"]),1):
            self.doc.add_paragraph(f"表 {i} 原始数据")
            obj=self.doc.add_table(len(rows),1)
            for row,v in zip(obj.rows,rows):
                row.cells[0].text=v
            self.assertEqual(header_count(obj._tbl),0)
        plan=self.start()
        self.assertEqual(plan.stats["data_rows"],[1,3])
        self.assertFalse(self.render().findall(".//w:tblHeader",NS))

    def test_values_intervals_and_long_identifiers(self):
        prose=["仪表 7.50 mm，读数代表 7.5%。","表达式 7.5×3，数据范围为[4, 5]，数组 a[5] 与 x[4]。",
               "区间[0,1]，95% CI [5,6]，每个端点分别计数。"]
        for line in prose:
            self.doc.add_paragraph(line)
        self.doc.add_paragraph("采用文献[6]。")
        self.doc.add_paragraph("观测点见表 7.50，另见表 7.50.3。")
        self.doc.add_paragraph("参见式（7.5）及第6章。")
        table(self.doc,"7.50","甲批")
        table(self.doc,"7.5","乙批")
        equation(self.doc,"7.5")
        references(self.doc,[4,5,6])
        plan=self.start()
        self.assertTrue(any(r.code=="range" and r.blocking for r in plan.audit.rows))
        self.assertEqual([r["original"] for r in plan.bindings],["[6]","7.50","7.5","第6章"])
        xml=self.render()
        for line in prose:
            self.assertIn(line,self.paras)
        self.assertIn("观测点见表 1.1，另见表 7.50.3。",self.paras)
        self.assertIn("参见式（1.1）及第一章。",self.paras)
        self.assertEqual(len(output_titles(xml)),4)

    def test_range_lists_and_original_target_titles(self):
        self.doc.add_paragraph("对照文献[4]–[6]，再次核对［６、４、４］。")
        self.doc.add_paragraph("表 6.1、6.2 和 6.3 的资料见第6章。")
        self.doc.add_paragraph("对照表 6.1～6.3。")
        self.doc.add_paragraph("Other records appear in Table ６－３.")
        for n in (3,1,2):
            table(self.doc,f"6.{n}",f"原批{n}")
        references(self.doc,[5,4,6])
        plan=self.start()
        self.assertFalse([r for r in plan.audit.rows if r.key])
        xml=self.render()
        self.assertIn("对照文献[1,2,3]，再次核对[1,1,3]。",self.paras)
        self.assertIn("表 1.2、1.3 和 1.1 的资料见第一章。",self.paras)
        self.assertIn("对照表 1.2,1.3,1.1。",self.paras)
        self.assertIn("Other records appear in Table 1.1.",self.paras)
        titles=output_titles(xml)
        self.assertEqual([re.search(r"册(\d+)",v)[1] for v in titles if "册" in v],list("456446"))
        self.assertEqual([v[-1] for v in titles if "原批" in v],list("1231233"))

    def test_each_occurrence_of_a_duplicate_has_its_own_choice(self):
        self.doc.add_paragraph("据文献[3,3]，对照表 2。")
        table(self.doc,"2","甲表")
        self.doc.add_heading("第七章 复核",1)
        self.doc.add_paragraph("本章见表 2。")
        table(self.doc,"2","乙表")
        self.doc.add_heading("参考文献",1)
        for title in ("甲册","乙册"):
            self.doc.add_paragraph(f"[3] 虚构组. {title}[J]. 试刊, 2026: 2-3.")
        plan=self.start()
        self.assertFalse(plan.bindings)
        questions=[r for r in plan.audit.rows if r.code=="ambiguous"]
        self.assertEqual(len(set(r.key for r in questions)),4)
        selected={"表":["乙表","甲表"],"册":["乙册","甲册"]}
        for q in questions:
            kind="册" if "[3,3]" in q.message else "表"
            title=selected[kind].pop(0)
            choice=next(k for k,v in q.options.items() if title in v)
            plan=self.answer(plan,q,choice)
        self.assertFalse([q for q in plan.audit.rows if q.key])
        xml=self.render()
        self.assertIn("据文献[1,2]，对照表 2.1。",self.paras)
        self.assertIn("本章见表 1.1。",self.paras)
        self.assertEqual([re.search(r"([甲乙][表册])",t)[1] for t in output_titles(xml)],
                         ["乙册","甲册","乙表","甲表"])

    def test_multi_source_reverse_order_and_explicit_foreign_origin(self):
        docs=[]
        for name in ("甲","乙","丙"):
            d=Document()
            d.add_heading("第六章 "+name+"稿",1)
            d.add_paragraph("引文[4]及表 8。")
            if name=="甲":
                d.add_paragraph("另外查表 9。")
            table(d,"8",name+"表")
            if name=="乙":
                table(d,"9",name+"补表")
            d.add_heading("参考文献",1)
            d.add_paragraph("[4] "+name+"册[J]. 试刊, 2024: 1.")
            docs.append(d)
        plan=self.start(*docs)
        q=next(q for q in plan.audit.rows if q.code=="order")
        plan=self.answer(plan,q,",".join(reversed(self.ids)))
        self.assertEqual([r["display"] for r in plan.bindings],["[1]","1.1","[2]","2.1","[3]","3.1"])
        for row in plan.bindings:
            self.assertTrue(all(uid.split("_")[0]==row["id"].split("_")[0] for uid in row["targets"]))
        q=next(q for q in plan.audit.rows if q.code=="ambiguous")
        plan=self.answer(plan,q,next(k for k,v in q.options.items() if "乙补表" in v))
        self.assertEqual(plan.bindings[-1]["display"],"2.2")
        xml=self.render()
        self.assertEqual([re.search(r"[甲乙丙]补?[册表]",v)[0] for v in output_titles(xml)],
                         ["丙册","丙表","乙册","乙表","甲册","甲表","乙补表"])

    def test_section_chapter_appendix_and_a_missing_parent(self):
        self.doc.add_paragraph("参见第六章及第6.4.2节，另见附录 2。")
        self.doc.add_heading("6.4.2 缺上级",3)
        self.doc.add_heading("6.5 主节",2)
        self.doc.add_heading("6.5.9 细则",3)
        self.doc.add_paragraph("参见第6.5节与第6.5.9节。")
        self.doc.add_heading("附录 2 汇总",1)
        self.doc.add_paragraph("附表参照 Section 6.5 and Appendix 2.")
        plan=self.start()
        self.assertTrue(any(r.code=="heading" and r.blocking for r in plan.audit.rows))
        xml=self.render()
        self.assertNotIn("1.0.1",plain(xml))
        self.assertIn("6.4.2　缺上级",self.paras)
        self.assertIn("参见第一章及第6.4.2节，另见附录 A。",self.paras)
        self.assertIn("参见第1.1节与第1.1.1节。",self.paras)
        self.assertIn("附表参照 Section 1.1 and Appendix A.",self.paras)

    def test_bibliography_tail_never_moves_to_another_record(self):
        self.doc.add_paragraph("参阅文献[3]及[2]。")
        self.doc.add_heading("参考文献",1)
        for n in (2,3):
            self.doc.add_paragraph(f"[{n}] 虚构组. 册{n}[M]. 甲市: 甲社, 2026.")
            self.doc.add_paragraph(f"https://example.invalid/source-{n}")
        plan=self.start()
        questions=[r for r in plan.audit.rows if r.code=="references" and r.key]
        self.assertEqual(len(questions),2)
        for stage in (0,1,2):
            self.render()
            for n in (2,3):
                i=next(i for i,p in enumerate(self.paras) if f"册{n}[M]" in p)
                self.assertEqual(self.paras[i+1],f"https://example.invalid/source-{n}")
            if stage<2:
                self.assertIn("参阅文献[2]及[1]。",self.paras)
                plan=self.answer(plan,questions[stage],"previous")
        self.assertIn("参阅文献[1]及[2]。",self.paras)
        self.assertFalse(any(r.code=="references" and r.key for r in plan.audit.rows))

    def test_footnote_before_equal_offset_body_and_caption_order(self):
        p=self.doc.add_paragraph("测点")
        add_note(self.doc,p.add_run(),"参见[6]。")
        p.add_run("[4]，见表 7。")
        table(self.doc,"7","标志[5]",entry="来源[3]")
        self.doc.add_heading("6.8 记录[2]",2)
        self.doc.add_paragraph("文献[3-6]。")
        references(self.doc,[2,3,4,5,6])
        self.start()
        xml=self.render()
        self.assertIn("参见[1]。",plain(self.notes))
        self.assertIn("测点[2]，见表 1.1。",self.paras)
        self.assertIn("表 1.1 标志[3]",self.paras)
        self.assertIn("来源[4]",plain(xml))
        self.assertIn("1.1　记录[5]",self.paras)
        self.assertEqual([re.search(r"册(\d+)",p)[1] for p in self.paras if "虚构资料组" in p],list("64532"))

    def test_literal_decision_and_numeric_identity_survive_restart(self):
        self.doc.add_paragraph("数组 x[5]，另见文献[5]。")
        references(self.doc,[5])
        plan=self.start()
        questions=[q for q in plan.audit.rows if q.code=="ambiguous"]
        self.assertEqual(len(questions),1,"与文献号相同的数组下标未单独确认")
        question=questions[0]
        plan=self.answer(plan,question,"literal")
        self.assertEqual(len(plan.bindings),1)
        self.assertFalse(any(q.code=="ambiguous" for q in inspect(self.case).audit.rows))
        self.render()
        self.assertIn("数组 x[5]，另见文献[1]。",self.paras)

    def test_word_ref_cache_disagrees_with_bookmark(self):
        for simple in (True,False):
            p=self.doc.add_paragraph("对照表 ")
            if simple:
                field=ET.SubElement(p._p,W+"fldSimple",{W+"instr":r" REF _RefB \h "})
                ET.SubElement(ET.SubElement(field,W+"r"),W+"t").text="7"
            else:
                ET.SubElement(p.add_run()._r,W+"fldChar",{W+"fldCharType":"begin"})
                for chunk in (" RE","F _RefB ",r"\h "):
                    ET.SubElement(p.add_run()._r,W+"instrText").text=chunk
                ET.SubElement(p.add_run()._r,W+"fldChar",{W+"fldCharType":"separate"})
                p.add_run("7")
                ET.SubElement(p.add_run()._r,W+"fldChar",{W+"fldCharType":"end"})
            p.add_run("。")
        p=self.doc.add_paragraph("沿用原编号 ")
        field=ET.SubElement(p._p,W+"fldSimple",{W+"instr":r" REF _RefB \h "})
        ET.SubElement(ET.SubElement(field,W+"r"),W+"t").text="8"
        p.add_run("。")
        table(self.doc,7,"甲表")
        caption=self.doc.add_paragraph("表 ")
        ET.SubElement(caption._p,W+"bookmarkStart",{W+"name":"_RefB",W+"id":"42"})
        caption.add_run("8")
        ET.SubElement(caption._p,W+"bookmarkEnd",{W+"id":"42"})
        caption.add_run(" 乙表")
        self.doc.add_table(2,1).cell(1,0).text="15.25"
        plan=self.start()
        questions=[r for r in plan.audit.rows if r.code=="ambiguous"]
        self.assertEqual(len(questions),2)
        self.assertEqual([b["original"] for b in plan.bindings],["8"])
        for q,title in zip(questions,("乙表","甲表")):
            self.assertIn("原书签",q.message)
            self.assertTrue(any("原书签" in v and "乙表" in v for v in q.options.values()))
            plan=self.answer(plan,q,next(k for k,v in q.options.items() if title in v))
        xml=self.render()
        self.assertEqual([t[-2:] for t in output_titles(xml)],["乙表","甲表","乙表"])

    def test_numbered_title_uses_title_relative_offsets(self):
        self.doc.paragraphs[0].text="第六章 绪论与文献[8]"
        self.doc.add_heading("6.2 术语[6]",2)
        self.doc.add_paragraph("本节见第 6.2 节，另见附录 B。")
        self.doc.add_heading("附录 B 附记[7]",1)
        self.doc.add_paragraph("附加材料。")
        references(self.doc,[6,7,8])
        plan=self.start()
        self.assertIn("第一章　绪论与文献[1]",[s.title for s in plan.sections])
        self.assertIn("附录 A　附记[3]",[s.title for s in plan.sections])
        xml=self.render()
        self.assertIn("第一章　绪论与文献[1]",self.paras)
        self.assertIn("1.1　术语[2]",self.paras)
        self.assertIn("附录 A附记[3]",self.paras)
        titles=output_titles(xml)
        self.assertEqual([re.search(r"册(\d+)",p)[1] for p in titles if "虚构资料组" in p],list("867"))
        self.assertIn("1.1　术语[2]",titles)
        self.assertIn("附录 A附记[3]",titles)

    def test_consecutive_tables_with_captions_below(self):
        self.doc.add_paragraph("核对表 8 和表 9。")
        for index,title,number in ((8,"甲批","4.150"),(9,"乙批","9.002")):
            obj=self.doc.add_table(2,1)
            obj.cell(0,0).text="水位"
            obj.cell(1,0).text=number
            self.doc.add_paragraph(f"表 {index} {title}")
        plan=self.start()
        self.assertFalse([q for q in plan.audit.rows if q.code=="caption" and q.blocking])
        xml=self.render()
        body=xml.find(W+"body")
        pairs=[(plain(t.getprevious()),plain(t)) for t in body.findall(W+"tbl") if "水位" in plain(t)]
        self.assertEqual(pairs,[("表 1.1 甲批","水位4.150"),("表 1.2 乙批","水位9.002")])
        self.assertEqual(output_titles(xml),["表 1.1 甲批","表 1.2 乙批"])

    def test_one_caption_between_two_tables_requires_a_decision(self):
        self.doc.add_paragraph("对照表 7。")
        self.doc.add_table(1,1).cell(0,0).text="甲数据"
        self.doc.add_paragraph("表 7 观测")
        self.doc.add_table(1,1).cell(0,0).text="乙数据"
        plan=self.start()
        self.assertFalse(plan.bindings)
        question=next(r for r in plan.audit.rows if r.code=="caption" and r.key)
        self.assertEqual(len(question.options),2)
        plan=self.answer(plan,question,next(k for k,v in question.options.items() if "乙数据" in v))
        self.assertEqual([b["display"] for b in plan.bindings],["1.1"])
        xml=self.render()
        chosen=next(t for t in xml.find(W+"body").findall(W+"tbl") if "甲数据" in plain(t))
        self.assertEqual(plain(chosen.getprevious()),"表 1.1 观测")
        # A nonprinting separator prevents Word from joining adjacent data tables.
        after=chosen.getnext()
        if after.tag==W+"p" and not plain(after):
            after=after.getnext()
        self.assertEqual(after.tag,W+"tbl")
        self.assertEqual(plain(after),"乙数据")

    def test_english_and_nonbreaking_dash_equations_figures(self):
        self.doc.add_paragraph("See Fig. 8.3, Table 8.5 and Eq. (8.2).")
        self.doc.add_paragraph("对比图 ８‑３、表 ８－５和式（８．２）。")
        self.doc.add_picture(figure_stream())
        self.doc.add_paragraph("图 8—3 虚构定位")
        table(self.doc,"８‐５","观测登记")
        equation(self.doc,"8−2")
        plan=self.start()
        self.assertFalse([q for q in plan.audit.rows if q.key])
        self.assertEqual([b["kind"] for b in plan.bindings],["figcap","tabcap","equation"]*2)
        xml=self.render()
        self.assertIn("See Fig. 1.1, Table 1.1 and Eq. (1.1).",self.paras)
        self.assertIn("对比图 1.1、表 1.1和式（1.1）。",self.paras)
        targets=output_titles(xml)
        self.assertEqual(targets[:3],targets[3:])
        self.assertEqual(targets[:2],["图 1.1 虚构定位","表 1.1 观测登记"])

    def test_dashed_number_can_be_a_single_id_or_a_range(self):
        self.doc.add_paragraph("观察表 1-3，2 个样品。")
        for old in (1,2,3,"1.3"):
            table(self.doc,old,f"批{old}")
        plan=self.start()
        self.assertFalse(plan.bindings)
        q=next(q for q in plan.audit.rows if "range" in q.options)
        plan=self.answer(plan,q,"range")
        xml=self.render()
        self.assertIn("观察表 1.1,1.2,1.3，2 个样品。",self.paras)
        self.assertEqual([p[-1] for p in output_titles(xml)],list("123"))

    def test_explicit_range_words_survive_and_discontinuous_range_asks(self):
        self.doc.add_paragraph("见表 6.1 至表 6.3，另见表 6.2～表 6.3。")
        self.doc.add_paragraph("See Tables 6.2 to 6.3.")
        for n in (2,3,1):
            table(self.doc,f"6.{n}",f"原批{n}")
        plan=self.start()
        questions=[q for q in plan.audit.rows if q.code=="range"]
        self.assertEqual(len(questions),1)
        self.render()
        self.assertIn("见表 6.1 至表 6.3，另见表 1.1～表 1.2。",self.paras)
        self.assertIn("See Tables 1.1 to 1.2.",self.paras)
        plan=self.answer(plan,questions[0],"expand")
        xml=self.render()
        self.assertIn("见表 1.3,1.1,1.2，另见表 1.1～表 1.2。",self.paras)
        self.assertEqual([p[-1] for p in output_titles(xml)],list("1232323"))

    def test_array_names_and_addresses_are_not_bibliography_links(self):
        rows=["向量 arr[5]、X_2[6]、α[7]，阈值为 [5,7]。",
              "路径 https://example.invalid/item[5]，赋值 matrix[6] = 5。",
              "概率范围为 [0,1]，处理 [5,6] 个数据。"]
        for row in rows:
            self.doc.add_paragraph(row)
        self.doc.add_paragraph("据文献[7,5,6]。")
        references(self.doc,[5,6,7])
        plan=self.start()
        self.assertEqual([b["original"] for b in plan.bindings],["[7,5,6]"])
        self.render()
        for row in rows:
            self.assertIn(row,self.paras)

    def test_chapter_lists_and_ranges_preserve_text_or_ask(self):
        self.doc.add_paragraph("参阅第六章和第八章，验证第6章至第8章。")
        self.doc.add_paragraph("另查第六、七、八章。")
        self.doc.add_heading("第七章 复核",1)
        self.doc.add_paragraph("另一章。")
        self.doc.add_heading("第八章 附记",1)
        self.doc.add_paragraph("后续。")
        plan=self.start()
        self.render()
        self.assertIn("参阅第一章和第三章，验证第一章至第三章。",self.paras)
        self.assertIn("另查第六、七、八章。",self.paras)
        choices=[q for q in plan.audit.rows if q.code=="range"]
        self.assertEqual(len(choices),1,"共享章号缺少逐项列出的确认")
        self.answer(plan,choices[0],"expand")
        self.render()
        self.assertIn("另查第一章,第二章,第三章。",self.paras)

    def test_continuation_citation_preserves_original_row_location(self):
        self.doc.add_paragraph("详见表 7。")
        table(self.doc,7,"原记录",header="来源",entry="文献[9]")
        self.doc.add_paragraph("续表 7")
        second=self.doc.add_table(2,1)
        second.cell(0,0).text="来源"
        second.cell(1,0).text="文献[5]"
        references(self.doc,[5,9])
        plan=self.start()
        self.assertEqual(plan.stats["tables"],1)
        self.assertEqual([r["location"] for r in plan.bindings if r["kind"]=="reference"],
                         ["4.行2.列1.段1","6.行2.列1.段1"])
        xml=self.render()
        table_out=next(t for t in xml.find(W+"body").findall(W+"tbl") if "文献[1]" in plain(t))
        self.assertEqual(plain(table_out),"来源文献[1]文献[2]")

    def test_shared_prefix_section_appendix_groups(self):
        self.doc.add_paragraph("参见第6.3、6.4节，另核对第6.3至第6.4节。")
        self.doc.add_paragraph("对照附录 B、C 及正文，另见附录 B 至附录 C。")
        self.doc.add_heading("6.3 观测",2)
        self.doc.add_heading("6.4 记录",2)
        self.doc.add_heading("附录 B 甲批",1)
        self.doc.add_paragraph("虚构甲。")
        self.doc.add_heading("附录 C 乙批",1)
        self.doc.add_paragraph("虚构乙。")
        plan=self.start()
        self.assertFalse([q for q in plan.audit.rows if q.key])
        xml=self.render()
        self.assertIn("参见第1.1、1.2节，另核对第1.1至第1.2节。",self.paras)
        self.assertIn("对照附录 A、B 及正文，另见附录 A 至附录 B。",self.paras)
        self.assertEqual(len(output_titles(xml)),8)

    def test_bibliography_chemical_index_and_url_remain_intact(self):
        self.doc.add_paragraph("参见文献[3,8]。")
        self.doc.add_heading("参考文献",1)
        address="https://example.invalid/data?k=2025–2026&x=3"
        self.doc.add_paragraph("[8] 作者. 数据集[DS/OL]. 2026 [2026-01-01]. "+address)
        p=self.doc.add_paragraph("[3] 作者. CO")
        p.add_run("2").font.subscript=True
        p.add_run(" 溶解[J]. 虚构刊，2026：24–27。")
        plan=self.start()
        self.assertTrue(any(q.code=="references" and "上下标" in q.message for q in plan.audit.rows))
        xml=self.render()
        line=next(p for p in xml.iter(W+"p") if "溶解" in plain(p))
        self.assertTrue(plain(line).startswith("[1]"))
        self.assertEqual(line.find(".//w:vertAlign",NS).get(W+"val"),"subscript")
        self.assertTrue(any(p.endswith(address) for p in self.paras))

    def test_inverted_range_stays_intact(self):
        self.doc.add_paragraph("出自文献[7]–[5]。表 9.2～9.1。")
        for n in (1,2):
            table(self.doc,f"9.{n}",f"原批{n}")
        references(self.doc,[5,6,7])
        plan=self.start()
        self.assertFalse(plan.bindings)
        self.assertEqual({r.code for r in plan.audit.rows if r.code in ("range","citation")},{"range","citation"})
        self.render()
        self.assertIn("出自文献[7]–[5]。表 9.2～9.1。",self.paras)

    def test_citation_parser_many_spellings(self):
        for dash in "-–—－‐‑−~～至到":
            for comma in ",，、;；":
                for raw in (f"［３{dash}５{comma}７］",f"[3] {dash} [5{comma}7]"):
                    self.assertEqual(parse_cites(raw),["3","4","5","7"],raw)
        for raw in ("[5-3]","[0]","[1-700]","[1]-[2]-[3]","[7,]","[2-3-5]","[1,3", "[2]..[3]"):
            self.assertEqual(parse_cites(raw),[],raw)

    def test_inactive_source_picture_is_dormant_not_lost(self):
        self.doc.add_paragraph("见图 7。")
        self.doc.add_paragraph("图 7 测点")
        plan=self.start()
        state=load(self.case)
        picture=self.root/"底图.png"
        picture.write_bytes(figure_stream().read())
        image_id=register(self.case,state,[picture],"attachment")[0]
        plan=inspect(self.case)
        uid=next(b.uid for b in plan.blocks if b.raw=="图 7 测点")
        pair_picture(self.case,state,plan,image_id,uid,"虚构图号 7")
        self.assertEqual(inspect(self.case).stats["figures"],1)
        other=Document()
        other.add_heading("第二章 另一稿",1)
        other.add_paragraph("本稿没有图。")
        path=self.root/"别稿.docx"
        other.save(path)
        other_id=register(self.case,state,[path],"candidate")[0]
        plan=inspect(self.case)
        q=next(r for r in plan.audit.rows if r.code=="version")
        plan=self.answer(plan,q,other_id)
        self.assertEqual(plan.stats["figures"],0)
        self.assertFalse(any(r.code=="picture" and r.blocking for r in plan.audit.rows))
        self.assertEqual(plan.state["picture_links"][image_id]["caption"],uid)
        state=load(self.case)
        old=state["decisions"].pop(q.key)
        commit(self.case,state,"撤回决定",dict(key=q.key,old=old))
        plan=self.answer(inspect(self.case),q,self.ids[0])
        self.assertEqual(plan.stats["figures"],1)
        set_structure(self.case,load(self.case),plan,uid,"p")
        plan=inspect(self.case)
        self.assertTrue(any(r.code=="picture" and r.blocking for r in plan.audit.rows))
        self.assertEqual(plan.stats["figures"],0)

    def test_continuation_headers_are_not_reduced_to_plain_text(self):
        for i,marker in enumerate(("same","super","note","picture","break","other-id","other-title"),1):
            first=table(self.doc,str(i),f"批次{i}",header="m",entry=f"首行{i}")
            line=first.cell(0,0).paragraphs[0]
            if marker=="break":
                line.add_run().add_break()
            last=line.add_run("2")
            if marker=="super":
                last.font.superscript=True
            if marker=="note":
                add_note(self.doc,line.add_run(),"表头脚注。")
            if marker=="picture":
                line.add_run().add_picture(figure_stream())
            label=str(i) if marker!="other-id" else "91"
            title=f"批次{i}" if marker!="other-title" else "另批"
            self.doc.add_paragraph(f"续表 {label} {title}")
            following=self.doc.add_table(2,1)
            following.cell(0,0).text="m2"
            following.cell(1,0).text=f"末行{i}"
        plan=self.start()
        self.assertEqual(plan.stats["tables"],13)
        self.assertEqual(len([x for x in plan.moves if x.get("rows")==1]),1)
        self.assertEqual(len([r for r in plan.audit.rows if r.code=="continuation" and r.blocking]),6)
        xml=self.render()
        tables=xml.find(W+"body").findall(W+"tbl")
        self.assertEqual(len([t for t in tables if "末行" in plain(t)]),7)
        self.assertEqual(sum(len(t.findall(W+"tr")) for t in tables if "行" in plain(t)),27)
        self.assertIn("表头脚注。",plain(self.notes))
        self.assertTrue(any(t.find(".//w:drawing",NS) is not None for t in tables))
        self.assertTrue(any(t.find(".//w:vertAlign",NS) is not None for t in tables))
        self.assertTrue(any(t.find(".//w:br",NS) is not None for t in tables))

    def test_seeded_first_citation_stress(self):
        rng=random.Random(71013)
        ids=list(range(30,90))
        shuffled=rng.sample(ids,len(ids))
        groups=[shuffled[i:i+5] for i in range(0,len(shuffled),5)]
        groups.extend(rng.choices(ids,k=7) for _ in range(45))
        for i,group in enumerate(groups):
            self.doc.add_paragraph("记录"+str(i)+"见文献["+"，".join(map(str,group))+"]。")
        references(self.doc,ids)
        plan=self.start()
        self.assertFalse([r for r in plan.audit.rows if r.key])
        xml=self.render()
        first={n:i+1 for i,n in enumerate(shuffled)}
        target_ids=[x for group in groups for x in sorted(group,key=first.get)]
        self.assertEqual([int(re.search(r"册(\d+)",p)[1]) for p in output_titles(xml)],target_ids)
        self.assertEqual([int(re.search(r"册(\d+)",p)[1]) for p in self.paras if "虚构资料组" in p],shuffled)
        self.assertEqual([p for p in self.paras if p.startswith("记录")],
                         ["记录"+str(i)+"见文献["+",".join(str(first[x]) for x in sorted(g,key=first.get))+"]。"
                          for i,g in enumerate(groups)])


if __name__=="__main__":
    unittest.main()
