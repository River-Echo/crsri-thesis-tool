"""Layout and final review regressions. All positive flags here are in-memory unit data only."""
from __future__ import annotations

import tempfile
import unittest
from unittest.mock import patch
from copy import deepcopy
from pathlib import Path
from types import SimpleNamespace
from zipfile import ZipFile

from docx import Document
from lxml import etree as ET

from crsri.assist import apply_review_status,concrete,signed_off,review_labels
from crsri.common import ProjectError,read_json,save_json,sha
from crsri.pdfcheck import line_break_hints,math_attachments,trim_empty_quads,sign_index,sign_wraps
from crsri.intake import display_paragraph
from crsri.project import decide,init,load,register
from crsri.tables import measured_breaks,init_split,safe_cuts,repeated_row
from crsri.workflow import build,inspect,read_report,recheck
from tests.fixtures import NS,W,plain,equation
from tests.stress_inputs import math_book,merged_book


class ReviewEvidence(unittest.TestCase):
    def sample(self):
        pages=[dict(n=1),dict(n=2)]
        fingerprints={"pages/001.jpg":"abc","pages/002.jpg":"xyz"}
        v=dict(complete=True,seen=2,remaining=0,issues=0,edition="demo",final_required=True,
               current={"1":dict(n=1,reviewer="AI",status="pass",note="前页标题下有单列的模拟对象",sha256="abc"),
                        "2":dict(n=2,reviewer="AI",status="pass",note="末页带页脚和模拟表格的末行",sha256="xyz")},
               final=dict(edition="demo",reviewer="AI",status="pass",
                          source="单元测试，模拟原稿对象数量一致",layout="单元测试，模拟两页标号对应"))
        return dict(pages=pages,fingerprints=fingerprints,visual=v,failed=False,checks=[],mode="layout")

    def test_only_current_complete_ai_review_can_release(self):
        baseline=self.sample()
        self.assertTrue(signed_off(baseline))
        for change in [
                lambda v:v.update(remaining=1),lambda v:v.update(seen=1),
                lambda v:v["final"].update(reviewer="人工"),lambda v:v["final"].update(edition="old"),
                lambda v:v["final"].update(source=""),lambda v:v["final"].update(status="uncertain"),
                lambda v:v["final"].update(layout=v["final"]["source"]),
                lambda v:v["current"]["2"].update(reviewer="人工"),lambda v:v["current"]["1"].update(n=2),
                lambda v:v["current"]["1"].update(sha256="old"),
                lambda v:v["current"]["2"].update(note="第2页"+v["current"]["1"]["note"]),
                lambda v:v["current"].pop("2"),lambda v:v.update(final=None,final_required=False)]:
            with self.subTest(action=change):
                data=deepcopy(baseline)
                change(data["visual"])
                apply_review_status(data)
                self.assertTrue(data["blocked"])
                self.assertFalse(signed_off(data))
                self.assertIn("预览",data["status"])

    def test_anonymous_requires_separate_current_review(self):
        data=self.sample()
        data.update(mode="anonymous",private_preview=True,checks=[dict(code="privacy.visual",status="pass",blocking=False)])
        self.assertFalse(signed_off(data))
        item=dict(edition="demo",reviewer="AI",status="pass",note="模拟单元，只用于测试图像的独立复核")
        data["visual"]["privacy_history"]=[item]
        self.assertTrue(signed_off(data))
        apply_review_status(data)
        self.assertFalse(data["private_preview"])
        item["edition"]="old"
        apply_review_status(data)
        self.assertTrue(data["private_preview"])
        self.assertTrue(data["blocked"])
        self.assertIn("不得送审",data["status"])

    def test_generic_observations_do_not_qualify(self):
        for text in ("已检查版面没有问题。","第 28 页，已仔细看过，排版正常","已经仔细目检无异常",
                     "本页已经全部检查通过","没问题","第1页 123-456-789"):
            self.assertFalse(concrete(text),text)
        self.assertTrue(concrete("题注在折线图下方，最后一项 P6 清晰。"))

    def test_anonymous_file_names_distinguish_pending_checks_and_withdrawal(self):
        with tempfile.TemporaryDirectory() as temp:
            root=Path(temp)
            (root/"内部核对-不得送审").mkdir()
            paths={k:"内部核对-不得送审/身份风险待核-不得送审预览."+k for k in ("pdf","docx")}
            for k,rel in paths.items():
                (root/rel).write_text(k,encoding="utf8")
            row=dict(code="privacy.visual",status="pass",blocking=False)
            rep=dict(mode="anonymous",blocked=True,private_preview=True,review_labels=True,files=paths.copy(),
                     checks=[row],fingerprints={rel:sha(root/rel) for rel in paths.values()})
            with review_labels(root,rep):
                for k,rel in rep["files"].items():
                    self.assertIn("待终核-不得送审预览",rel)
                    self.assertEqual(sha(root/rel),rep["fingerprints"][rel])
            row.update(status="question",blocking=True)
            with review_labels(root,rep):
                self.assertEqual(paths,rep["files"])


class MeasuredLayout(unittest.TestCase):
    def setUp(self):
        tmp=tempfile.TemporaryDirectory(prefix="虚构版面回归 ")
        self.addCleanup(tmp.cleanup)
        self.root=Path(tmp.name)
        self.case=self.root/"制作"

    def start(self,source):
        state=init(self.case,"doctor","layout")
        register(self.case,state,[source],"candidate")
        return inspect(self.case)

    def test_old_index_is_not_enough_to_reactivate_an_earlier_edition(self):
        doc=Document()
        doc.add_heading("第一章 绪论",1)
        doc.add_paragraph("模拟测试。")
        source=self.root/"材料.docx"
        doc.save(source)
        self.start(source)
        first,_=build(self.case,docx_only=True)
        latest=self.case/"latest.json"
        previous=latest.read_bytes()
        second,_=build(self.case,docx_only=True)
        self.assertNotEqual(first,second)
        latest.write_bytes(previous)
        audit=recheck(self.case)
        self.assertTrue(any(r.code=="state" and r.blocking for r in audit.rows))
        third,record=build(self.case,docx_only=True)
        self.assertFalse(any(r.code=="state" and r.blocking for r in recheck(third).rows))
        record["visual"]=dict(current={},complete=False,issues=0,remaining=1)
        save_json(third/"audit.json",record)
        with self.assertRaisesRegex(ProjectError,"记录缺失或损坏"):
            read_report(third)

    def test_reread_rejects_mid_check_changes_to_any_deliverable(self):
        src=self.root/"测试.docx"
        d=Document()
        d.add_heading("第一章 绪论",1)
        d.add_paragraph("模拟回读期间保存。")
        d.save(src)
        self.start(src)
        folder,rep=build(self.case,docx_only=True)
        self.assertFalse(any(r.code=="fingerprint" and r.blocking for r in recheck(self.case).rows))
        for rel in (*rep["files"].values(),"核查报告.md","核查报告.html","evidence/mapping.json"):
            with self.subTest(path=rel):
                path=folder/rel
                before=path.read_bytes()
                def save_during(*args):
                    path.write_bytes(before+b"changed")
                with patch("crsri.workflow.verify_docx",side_effect=save_during):
                    audit=recheck(self.case)
                path.write_bytes(before)
                self.assertEqual([(r.where,r.status) for r in audit.rows if r.code=="fingerprint"],[(rel,"fail")])
                self.assertTrue(audit.blocked)

    def test_signed_values_are_located_across_lines_and_page_boundaries(self):
        for a,b in [("测得值为 -","2.304 mm。"),("A plate −","0.625 m."),("读数+","1.3 mm"),
                    ("数值±",".12 km"),("数据 1.8e-","05。"),("温度为－","２ ℃")]:
            rec=dict(mark="mark",id="P1",role="p",expected=a+b)
            for split in (False,True):
                with self.subTest(content=a+b,cross=split):
                    meta=dict(locations={"mark":[2,1,3 if split else 2]})
                    index=sign_index(dict(blocks=[rec]),meta)
                    body={2:a,3:b} if split else {2:a+"\r\n"+b}
                    item=sign_wraps(index,body)[2][0]
                    self.assertEqual((item["id"],item["next_page"]),("P1",split))
                    self.assertFalse(sign_wraps(index,{2:a+b}))

    def test_signed_breaks_exclude_codes_dates_and_unrelated_lines(self):
        for a,b in [("报告码 DH-","23 组"),("范围 23-","30 m"),("日期 2024-","11-01")]:
            rec=dict(mark="m",id="test",role="p",expected=a+b)
            index=sign_index(dict(blocks=[rec]),dict(locations={"m":[1,1,1]}))
            self.assertFalse(sign_wraps(index,{1:a+"\n"+b}))
        rec=dict(mark="m",id="P",role="p",expected="本行末 -1.000 mm")
        meta=dict(locations={"m":[1,1,1]})
        index=sign_index(dict(blocks=[rec]),meta)
        self.assertFalse(sign_wraps(index,{1:"另一行末 -\n1.000 mm"}))
        self.assertFalse(sign_wraps(index,{1:"本行末 -",2:"1.000 mm"}))
        both=sign_index(dict(blocks=[rec,dict(rec,id="Q")]),meta)
        self.assertEqual(sign_wraps(both,{1:"本行末 -\n1.000 mm"})[1][0]["id"],"")

    def test_consecutive_small_overflows_reflow_as_a_whole(self):
        cuts=[1,40,86,132,178,224,270,301]
        parts,marks,locations=[],{},{}
        for pos,(a,z) in enumerate(zip(cuts,cuts[1:])):
            header=f"h{pos}"
            first=2*pos+10
            locations[header]=[first,1,first]
            for row in range(a,z):
                key=f"r{row}"
                marks[key]=row
                page=first+(row-a>=(44 if pos else 37))
                locations[key]=[page,1,page]
            parts.append(dict(mark=header,last=key,start=a,end=z,index=pos))
        heights=[14.5]*301
        result=measured_breaks(parts,marks,locations,heights,1)
        bounds=[1,*result,301]
        self.assertEqual([b-a for a,b in zip(bounds,bounds[1:])],[37,44,44,44,44,44,43])
        heights[101]=36
        self.assertIsNone(measured_breaks(parts,marks,locations,heights,1))

    def test_only_first_part_spills_after_a_figure(self):
        parts,marks,locations=[],{},{}
        for k,(a,b,page) in enumerate(((0,40,7),(40,87,9),(87,116,10))):
            for j in range(a,b):
                key=f"row{j}"
                marks[key]=j
                pos=8 if k==0 and j>=15 else page
                locations[key]=[pos,pos-6,pos]
            parts.append(dict(start=a,end=b,index=k,mark=f"row{a}",last=key))
        heights=[14.5]*116
        cuts=measured_breaks(parts,marks,locations,heights,0)
        self.assertEqual(cuts,[15,62,109])
        self.assertEqual([z-a for a,z in zip([0,*cuts],[*cuts,116])],[15,47,47,7])
        heights[44]=35
        self.assertIsNone(measured_breaks(parts,marks,locations,heights,0))
        self.assertIsNone(measured_breaks(parts[:2],marks,locations,[14.5]*87,0))

    def test_repeating_merged_text_requires_explicit_permission(self):
        merged_book(self.root/"大组","huge")
        source=self.root/"大组/原稿.docx"
        plan=self.start(source)
        question=next(r for r in plan.audit.rows if r.code=="table.group" and r.key)
        def table(plan):
            return next(b for s in plan.sections for b in s.blocks if b.role=="table")
        self.assertEqual(init_split(table(plan)),[])
        for value in ("keep","repeat"):
            with self.subTest(value=value):
                if value=="repeat":
                    self.case=self.root/"重复分组"
                    plan=self.start(source)
                decide(self.case,load(self.case),plan.audit.rows,question.key,value)
                block=table(inspect(self.case))
                cuts=init_split(block)
                if value=="keep":
                    self.assertFalse(cuts)
                    continue
                self.assertTrue(cuts)
                rows=block.node.findall(W+"tr")
                for pos in cuts:
                    self.assertIn(pos,safe_cuts(rows,2,block))
                    copied=repeated_row(rows,pos,2)
                    self.assertEqual(plain(copied.find(W+"tc")),"G1")
                    self.assertEqual(plain(rows[pos].find(W+"tc")),"")
                    self.assertEqual(plain(copied)[2:],plain(rows[pos]))

    def test_number_on_right_margin_for_wrapped_equation(self):
        math_book(self.root/"长公式",True)
        self.start(self.root/"长公式/原稿.docx")
        folder,report=build(self.case,docx_only=True)
        with ZipFile(folder/report["files"]["docx"]) as z:
            doc=ET.fromstring(z.read("word/document.xml"))
        anchors=doc.findall(".//w:tr/w:tc/w:p/m:oMathPara/m:oMath",NS)
        self.assertEqual(len(anchors),4)
        for index,math in enumerate(anchors,1):
            row=next(math.iterancestors(W+"tr"))
            groups=row.findall(W+"tc")
            self.assertEqual(len(groups),3)
            self.assertEqual(plain(groups[-1]),f"(1.{index})")
            self.assertEqual(groups[-1].find("w:p/w:pPr/w:jc",NS).get(W+"val"),"right")
            self.assertIsNotNone(row.find("w:trPr/w:cantSplit",NS))

    def test_data_table_and_equation_are_distinct_and_reimport_safely(self):
        doc=Document()
        doc.add_heading("第一章 绪论",1)
        doc.add_paragraph("表 1.1 用于验证相邻的独立公式。")
        doc.add_paragraph("表 1.1 记录")
        table=doc.add_table(rows=3,cols=2)
        for row,values in zip(table.rows,[["位置","含义"],["01","水位"],["02","上游测点本次读取的水位"]]):
            for cell,data in zip(row.cells,values):
                cell.text=data
        equation(doc,"1.2")
        source=self.root/"表与式.docx"
        doc.save(source)
        self.start(source)
        folder,data=build(self.case,docx_only=True)
        with ZipFile(folder/data["files"]["docx"]) as z:
            body=ET.fromstring(z.read("word/document.xml")).find(W+"body")
        expr=next(t for t in body.findall(W+"tbl") if t.find("w:tblPr/w:tblCaption",NS) is not None)
        sep=expr.getprevious()
        self.assertEqual(sep.tag,W+"p")
        self.assertFalse(plain(sep).strip())
        tbl=sep.getprevious()
        self.assertEqual(tbl.tag,W+"tbl")
        for row in tbl.findall(W+"tr")[1:]:
            self.assertEqual(row.findall(W+"tc")[1].find("w:p/w:pPr/w:jc",NS).get(W+"val"),"left")
        incoming=display_paragraph(expr)
        self.assertEqual(incoming.tag,W+"p")
        self.assertEqual(plain(incoming),plain(expr))
        left=expr.find("w:tr/w:tc/w:p",NS)
        ET.SubElement(ET.SubElement(left,W+"r"),W+"t").text="作者新增说明"
        self.assertIs(display_paragraph(expr),expr)
        self.assertIn("作者新增说明",plain(expr))

    def test_physical_wrap_hints_require_a_matching_source_paragraph(self):
        cases=[("p","布设方案的最大跨度为 120 ","mm，另有两个测点。","数值和单位分行"),
               ("p","该段需在下一轮对照原始记录进行复","查。","段尾仅余一两个字"),
               ("reference","[13] 文献集. 期刊，2019: 19-","27.","题录末行仅余页码"),
               ("reference","[16] 文献集. (2025-03-21)[2026-","01-01].","题录日期分行")]
        for role,a,b,reason in cases:
            item=dict(id="source",role=role,expected=a+b)
            with self.subTest(reason=reason):
                self.assertEqual(line_break_hints([item],a+"\n"+b)[0]["reason"],reason)
                self.assertFalse(line_break_hints([item],a+b))
                self.assertFalse(line_break_hints([dict(item,expected=a),dict(item,expected=b)],a+"\n"+b))
                self.assertFalse(line_break_hints([item,dict(item,id="duplicate")],a+"\n"+b))
        item=dict(id="p",role="p",expected="测试中的名称编号为 231 Named set")
        self.assertFalse(line_break_hints([item],"测试中的名称编号为 231\nNamed set"))

    def test_nested_bookmarks_outweigh_damaged_styles(self):
        doc=Document()
        def start(p,n):
            p._p.addprevious(ET.Element(W+"bookmarkStart",{W+"id":str(n),W+"name":"demo"+str(n)}))
        def finish(p,n):
            p._p.addnext(ET.Element(W+"bookmarkEnd",{W+"id":str(n)}))
        for index,title in enumerate(("引言","材料记录","结论"),1):
            start(doc.add_heading(title,3 if index==2 else 1),index)
            doc.add_paragraph("独立段落。")
            start(doc.add_heading("分项记载",3),index+10)
            finish(doc.add_paragraph("数据记录。"),index+10)
            finish(doc.add_paragraph("该章收尾。"),index)
        source=self.root/"标题样式错误.docx"
        doc.save(source)
        plan=self.start(source)
        chapters=[s for s in plan.sections if s.kind=="chapter"]
        self.assertEqual([s.head.title for s in chapters],["引言","材料记录","结论"])
        self.assertEqual([q.new for s in chapters for q in s.blocks if q.role=="heading"],["1.1","2.1","3.1"])
        self.assertTrue(any(r.code=="heading.order" for r in plan.audit.rows))

    def test_empty_link_area_does_not_cover_other_destinations(self):
        from pypdf.generic import ArrayObject,FloatObject,NameObject,DictionaryObject,RectangleObject
        q1=[435,100,522,100,522,114,435,114]
        q2=[71,82,107,82,107,97,71,97]
        zero=[0,842]*4
        for valid in (q1,q1+q2):
            link=DictionaryObject({NameObject("/Subtype"):NameObject("/Link"),
                                   NameObject("/Dest"):NameObject("/chapter"),
                                   NameObject("/Rect"):RectangleObject([0,60,522,842]),
                                   NameObject("/QuadPoints"):ArrayObject(FloatObject(x) for x in valid+zero)})
            self.assertTrue(trim_empty_quads(link))
            self.assertEqual(link["/Rect"],[min(valid[::2]),min(valid[1::2]),522,114])
            self.assertEqual(link["/QuadPoints"],valid)
            self.assertEqual(link["/Dest"],"/chapter")
            self.assertFalse(trim_empty_quads(link))

    def test_word_math_accessibility_payload_is_still_scanned(self):
        proof={"blocks":[{"math":["one"]}],"tables":[],"notes":[]}
        data=b'<math xmlns="http://www.w3.org/1998/Math/MathML"><mi alttext="DEMO">x</mi></math>'
        def inspect_files(items):
            return math_attachments(SimpleNamespace(attachments=items),proof)
        valid,text=inspect_files({"equation-1.xml":[data]})
        self.assertTrue(valid)
        self.assertIn("DEMO","".join(text))
        for name,payload in (("other.xml",[data]),("equation-1.xml",[data,data]),("equation-1.xml",[b"<math/>"]),
                             ("equation-1.xml",[data.replace(b"<mi ",b'<mi xmlns="other" ')]),
                             ("equation-2.xml",[b"not XML"])):
            self.assertFalse(inspect_files({name:payload})[0])


if __name__=="__main__":
    unittest.main()
