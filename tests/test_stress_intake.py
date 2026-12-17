"""Synthetic OOXML controls. Expectations come from the source literals, not the migration plan."""
from __future__ import annotations

import hashlib
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from lxml import etree as ET

from crsri.project import decide, init, load, register, set_policy
from crsri.workflow import build, inspect
from tests.fixtures import M, NS, W, plain, rewrite, serialize

MC="{http://schemas.openxmlformats.org/markup-compatibility/2006}"


def draft():
    doc=Document()
    doc.add_heading("第一章 引言",1)
    doc.add_paragraph("独立对照 318.500。")
    return doc


def field_mark(p,kind):
    ET.SubElement(p.add_run()._r,W+"fldChar",{W+"fldCharType":kind})


def instruction(p,code):
    ET.SubElement(p.add_run()._r,W+"instrText").text=code


def cached(p,code,value):
    field_mark(p,"begin")
    instruction(p,code)
    field_mark(p,"separate")
    p.add_run(value)
    field_mark(p,"end")


def put(node,s):
    ET.SubElement(ET.SubElement(node,W+"r"),W+"t").text=s


def expression(doc,s):
    p=doc.add_paragraph()
    obj=ET.SubElement(ET.SubElement(p._p,M+"oMathPara"),M+"oMath")
    ET.SubElement(ET.SubElement(obj,M+"r"),M+"t").text=s
    return p


class IntakeStress(unittest.TestCase):
    def setUp(self):
        directory=tempfile.TemporaryDirectory(prefix="虚构稿导入 ")
        self.addCleanup(directory.cleanup)
        self.root=Path(directory.name)
        self.round=0

    def run_case(self,doc,transform=None):
        self.round+=1
        filename=self.root/f"虚构来稿 {self.round}.docx"
        doc.save(filename)
        if transform:
            changed=self.root/f"改造样本 {self.round}.docx"
            rewrite(filename,changed,transform)
            filename=changed
        baseline=hashlib.sha256(filename.read_bytes()).digest()
        self.addCleanup(lambda: self.assertEqual(hashlib.sha256(filename.read_bytes()).digest(),baseline))
        self.case=self.root/f"任务 {self.round}"
        state=init(self.case,"master","layout")
        register(self.case,state,[filename],"candidate")
        return inspect(self.case)

    def preview(self):
        folder,audit=build(self.case,docx_only=True)
        failures=[row for row in audit["checks"] if row["status"]=="fail"]
        self.assertFalse(failures,failures)
        self.assertIn("docx",audit["files"])
        with ZipFile(folder/audit["files"]["docx"]) as z:
            self.assertIsNone(z.testzip())
            self.notes=ET.fromstring(z.read("word/footnotes.xml")) if "word/footnotes.xml" in z.namelist() else None
            return ET.fromstring(z.read("word/document.xml"))

    def held(self,doc,reason,position):
        p=self.run_case(doc)
        self.assertTrue(p.hold)
        self.assertTrue(any(reason in row.message and position in row.where and row.blocking
                            for row in p.audit.rows),p.audit.dump())
        _,audit=build(self.case,docx_only=True)
        self.assertNotIn("docx",audit["files"])

    def test_inherited_heading_outline_cancellation_and_tab_label(self):
        doc=Document()
        base=doc.styles.add_style("作者自用章题",WD_STYLE_TYPE.PARAGRAPH)
        base.base_style=doc.styles["Heading 1"]
        other=doc.styles.add_style("章题副本",WD_STYLE_TYPE.PARAGRAPH)
        other.base_style=base
        doc.add_paragraph("原始对照",other)
        body=doc.add_paragraph("有意取消层级",other)
        ET.SubElement(body._p.get_or_add_pPr(),W+"outlineLvl",{W+"val":"9"})
        doc.add_heading("结论",2)
        doc.add_heading("８\t复测",1)
        doc.add_heading("８．２\t重复观测",2)
        for value in ("3.2 mm","4 kg","7.5 MPa","8 m³/s","3.20 %","6 min"):
            doc.add_paragraph(value)
        p=self.run_case(doc)
        self.assertEqual([(s.head.old,s.head.title) for s in p.sections if s.kind=="chapter"],
                         [("","原始对照"),("8","复测")])
        self.assertEqual([(b.level,b.title) for b in p.blocks if b.role=="heading"],[(2,"结论"),(2,"重复观测")])
        self.assertEqual(sum(b.role=="p" for b in p.blocks),7)
        out=plain(self.preview())
        self.assertIn("第二章　复测",out)
        self.assertNotIn("第二章　８",out)
        self.assertIn("3.2 mm4 kg7.5 MPa8 m³/s3.20 %6 min",out)

    def test_manual_toc_does_not_consume_uncertain_text(self):
        doc=Document()
        doc.add_paragraph("目 录")
        doc.add_paragraph("第一章 旧目次…… iv")
        doc.add_paragraph("第二章 另一条旧目次\t３")
        doc.add_paragraph("测点代号甲\t31")
        doc.add_paragraph("随后记录 12.004。")
        doc.add_heading("第一章 引言",1)
        doc.add_paragraph("新章记录。")
        p=self.run_case(doc)
        self.assertEqual(p.stats["chapters"],1)
        self.assertTrue(any(r.code=="structure" and r.blocking for r in p.audit.rows))
        out=plain(self.preview())
        self.assertNotIn("旧目次",out)
        self.assertIn("测点代号甲31随后记录 12.004。",out)

    def test_separate_number_lines_and_title_starting_with_another_number(self):
        doc=Document()
        doc.add_heading("第一章",1)
        doc.add_paragraph("章号下面的内容应当保留。")
        doc.add_heading("1.1 2026 年的测站",2)
        doc.add_heading("1.2",2)
        doc.add_paragraph("后续观测记录。")
        plan=self.run_case(doc)
        self.assertEqual(sum(row.code=="heading" and row.blocking for row in plan.audit.rows),2)
        self.assertEqual([(b.old,b.title) for b in plan.blocks if b.role=="heading"],
                         [("1.1","2026 年的测站"),("1.2","")])
        out=plain(self.preview())
        self.assertIn("第一章章号下面的内容应当保留。",out)
        self.assertIn("1.1　2026 年的测站",out)
        self.assertNotIn("1.2　1.2",out)

    def test_mixed_cover_table_does_not_discard_non_metadata_rows(self):
        doc=Document()
        doc.add_paragraph("封面信息")
        table=doc.add_table(2,2)
        for c,t in zip(table._cells,("姓名：","虚构姓名甲","原始读数甲","57.400")):
            c.text=t
        doc.add_heading("第一章 引言",1)
        doc.add_paragraph("原始数据。")
        p=self.run_case(doc)
        self.assertTrue(any(r.code=="structure" and r.blocking for r in p.audit.rows))
        self.assertEqual(p.fields["author"],"虚构姓名甲")
        out=self.preview()
        self.assertTrue(any("原始读数甲57.400" in plain(tbl) for tbl in out.iter(W+"tbl")))

    def test_generated_toc_spans_paragraphs_and_excludes_only_field_results(self):
        doc=Document()
        a=doc.add_paragraph()
        field_mark(a,"begin")
        instruction(a," TO")
        instruction(a,'C \\o "1-3" ')
        field_mark(a,"separate")
        a.add_run("第一章 缓存标题")
        cached(a," PAGEREF p1 ","1")
        b=doc.add_paragraph("第二章 过期标题")
        cached(b," PAGEREF p2 ","3")
        field_mark(b,"end")
        box=ET.Element(W+"sdt")
        a._p.addprevious(box)
        content=ET.SubElement(box,W+"sdtContent")
        content.extend((a._p,b._p))
        doc.add_heading("第一章 引言",1)
        doc.add_paragraph("保留后文。")
        p=self.run_case(doc)
        self.assertFalse(p.hold)
        self.assertEqual(p.stats["chapters"],1)
        self.assertEqual(len([r for r in p.skipped if r["role"]=="重建目录条目"]),2)
        out=plain(self.preview())
        self.assertNotIn("缓存标题",out)
        self.assertNotIn("过期标题",out)
        self.assertIn("保留后文。",out)
        a._p.insert(0,ET.Element(W+"r"))
        ET.SubElement(a._p[0],W+"t").text="此文字位于目录之外"
        self.held(doc,"目录与正文混排","1.1.1")

    def test_cached_nested_fields_exclude_intermediate_values(self):
        doc=draft()
        p=doc.add_paragraph("打印值为 ")
        field_mark(p,"begin")
        instruction(p," IF ")
        cached(p," REF comparator ","930.60")
        instruction(p,' = "930.60" "70.11" "70.22" ')
        field_mark(p,"separate")
        cached(p," REF selected ","70.11")
        field_mark(p,"end")
        p.add_run("，总计 ")
        put(ET.SubElement(p._p,W+"fldSimple",{W+"instr":" REF total "}),"93.400")
        p.add_run("。")
        plan=self.run_case(doc)
        self.assertEqual(plan.inventory[0]["fields"],4)
        result=self.preview()
        self.assertIn("打印值为 70.11，总计 93.400。",plain(result))
        self.assertNotIn("930.60",plain(result))
        self.assertFalse(any("comparator" in (n.text or "") for n in result.iter(W+"instrText")))

    def test_missing_or_malformed_fields_stop_with_source_position(self):
        for case in ("empty","unclosed","orphan","noseparator","blank","duplicate"):
            with self.subTest(case=case):
                doc=draft()
                p=doc.add_paragraph("保留位置。")
                if case=="empty":
                    ET.SubElement(p._p,W+"fldSimple",{W+"instr":" REF missing "})
                elif case=="orphan":
                    field_mark(p,"end")
                else:
                    field_mark(p,"begin")
                    instruction(p," REF missing ")
                    if case!="noseparator":
                        field_mark(p,"separate")
                    if case=="duplicate":
                        field_mark(p,"separate")
                    if case!="blank":
                        p.add_run("17.0")
                    if case!="unclosed":
                        field_mark(p,"end")
                self.held(doc,"域","3")

    def test_wrapped_table_and_merged_grid_remain_editable(self):
        doc=draft()
        doc.add_paragraph("表 ８—３ 原始台账")
        tbl=doc.add_table(3,3)
        for c,s in zip(tbl._cells,("位置","两列数据","","上段","甲","1.104","","乙","1.105")):
            c.text=s
        tbl.cell(0,1).merge(tbl.cell(0,2))
        tbl.cell(1,0).merge(tbl.cell(2,0))
        last=tbl.rows[-1]._tr
        wrap=ET.Element(W+"customXml")
        last.addprevious(wrap)
        wrap.append(last)
        cell=last.findall(W+"tc")[-1]
        controller=ET.Element(W+"sdt")
        cell.addprevious(controller)
        ET.SubElement(controller,W+"sdtContent").append(cell)
        p=self.run_case(doc)
        self.assertEqual(p.inventory[0]["tables"][0]["rows"],3)
        self.assertEqual(p.stats["table_rows"],[3])
        self.assertEqual(next(t.old for t in p.targets if t.role=="tabcap"),"8.3")
        out=self.preview()
        table=next(t for t in out.iter(W+"tbl") if "两列数据" in plain(t))
        self.assertEqual([[plain(c) for c in r.findall(W+"tc")] for r in table.findall(W+"tr")],
                         [["位置","两列数据"],["上段","甲","1.104"],["","乙","1.105"]])
        self.assertEqual([n.get(W+"val") for n in table.iter(W+"gridSpan")],["2"])
        self.assertEqual([n.get(W+"val","continue") for n in table.iter(W+"vMerge")],["restart","continue"])

    def test_invalid_grid_and_hidden_values_never_produce_a_partial_table(self):
        for kind,value in (("gridSpan","0"),("gridSpan","2"),("gridSpan","x"),("gridSpan","-1"),
                           ("vMerge","continue"),("hMerge","continue"),("vMerge","wrong"),("hidden","1")):
            with self.subTest(kind=kind,value=value):
                doc=draft()
                tbl=doc.add_table(2,2)
                tbl.cell(1,0).text="不应丢弃 54.300"
                parent=tbl.rows[-1]._tr.get_or_add_trPr() if kind=="hidden" else tbl.cell(1,0)._tc.tcPr
                ET.SubElement(parent,W+kind,{W+"val":value})
                self.held(doc,"表" if kind=="hidden" or value=="2" else "合并单元格","第 2 行")

    def test_unreadable_objects_are_located_before_book_creation(self):
        for tag,reason in ((MC+"AlternateContent","兼容分支"),(W+"altChunk","外部内容"),
                           (W+"subDoc","子文档"),(W+"unknownExtension","未识别的正文结构")):
            with self.subTest(tag=tag):
                doc=draft()
                box=ET.Element(tag)
                doc.paragraphs[-1]._p.addnext(box)
                put(ET.SubElement(box,W+"p"),"额外数据 19.28")
                self.held(doc,reason,"3")
        for tag,reason in (("drawing","图形尺寸异常"),("object","嵌入对象"),("pict","旧式图形"),
                           ("endnoteReference","尾注"),("footnoteReference","脚注编号异常"),
                           ("commentReference","批注标记异常"),("delText","修订标记异常")):
            with self.subTest(tag=tag):
                doc=draft()
                ET.SubElement(doc.add_paragraph().add_run()._r,W+tag,{W+"id":"71"})
                self.held(doc,reason,"3")

    def test_whitespace_before_argument_is_not_evidence_of_label(self):
        doc=draft()
        expression(doc,"sin (2)")
        expression(doc,"f　（3）")
        expression(doc,"y=x+1").add_run("\t（８—３）")
        mixed=expression(doc,"z=u+2")
        mixed.add_run("，含义见原始记录。")
        p=self.run_case(doc)
        self.assertEqual(sum(r.code=="math.label" for r in p.audit.rows),2)
        self.assertEqual([b.old for b in p.blocks if b.role=="equation"],["","","8.3"])
        out=self.preview()
        self.assertEqual([plain(n) for n in out.iter(M+"oMath")],["sin (2)","f　（3）","y=x+1","z=u+2"])
        self.assertIn("z=u+2，含义见原始记录。",plain(out))

    def test_identifier_variants_and_three_component_number(self):
        doc=draft()
        separators="-.．－–—‐‑−"
        for i,sep in enumerate(separators,1):
            doc.add_paragraph(f"表 ８{sep}{i} 虚构台账 {i}")
            doc.add_table(1,1).cell(0,0).text=f"Z{i:02}"
        doc.add_paragraph("表 3.1.2 不可只取前两位")
        doc.add_table(1,1).cell(0,0).text="记录壬"
        p=self.run_case(doc)
        self.assertEqual([b.old for b in p.blocks if b.role=="tabcap"],[f"8.{i}" for i in range(1,len(separators)+1)])
        self.assertIn("表 3.1.2 不可只取前两位",plain(self.preview()))

    def test_inherited_lists_and_scripts_in_paragraphs_cells_and_notes(self):
        doc=draft()
        base=doc.styles.add_style("作者下标",WD_STYLE_TYPE.CHARACTER)
        base.font.subscript=True
        child=doc.styles.add_style("下标副本",WD_STYLE_TYPE.CHARACTER)
        child.base_style=base
        p=doc.add_paragraph("化学记号 CO")
        p.add_run("2",style=child)
        p.add_run("，编号 E")
        ET.SubElement(p.runs[-1]._r,W+"noBreakHyphen")
        p.add_run("17。")
        for value in ("编号甲","编号乙"):
            doc.add_paragraph(value,"List Number")
        doc.add_paragraph("表 2 分组")
        table=doc.add_table(2,1)
        table.cell(0,0).text="顺序"
        table.cell(1,0).text="表内编号"
        table.cell(1,0).paragraphs[0].style="List Number"
        r=doc.add_paragraph().add_run("文献[5]")
        ET.SubElement(r._r,W+"footnoteReference",{W+"id":"19"})
        r.add_tab()
        r.add_break()
        notes=ET.Element(W+"footnotes",nsmap={"w":NS["w"]})
        line=ET.SubElement(ET.SubElement(notes,W+"footnote",{W+"id":"19"}),W+"p")
        ET.SubElement(ET.SubElement(line,W+"pPr"),W+"pStyle",{W+"val":"ListNumber"})
        ET.SubElement(ET.SubElement(line,W+"r"),W+"footnoteRef")
        put(line,"虚构脚注 902.035")
        part=Part(PackURI("/word/footnotes.xml"),CT.WML_FOOTNOTES,serialize(notes),doc.part.package)
        doc.part.relate_to(part,RT.FOOTNOTES)
        doc.add_heading("参考文献",1)
        doc.add_paragraph("[5] 示意研究组. 河段测点[M]. 虚构市: 验证出版社, 2024.")
        self.run_case(doc)
        root=self.preview()
        self.assertEqual(len(list(root.iter(W+"numPr"))),3)
        self.assertEqual(len(list(self.notes.iter(W+"numPr"))),1)
        self.assertIn("虚构脚注 902.035",plain(self.notes))
        self.assertIn("CO2，编号 E‑17。",plain(root))
        run=next(r for r in root.iter(W+"r") if plain(r)=="2" and "化学记号" in plain(r.getparent()))
        self.assertEqual(run.find("w:rPr/w:vertAlign",NS).get(W+"val"),"subscript")
        paragraph=next(p for p in root.iter(W+"p") if plain(p)=="文献[1]")
        self.assertEqual([n.tag for n in paragraph.iter() if n.tag in (W+"footnoteReference",W+"tab",W+"br")],
                         [W+"footnoteReference",W+"tab",W+"br"])

    def test_conflicting_metadata_cells_are_independently_selectable(self):
        doc=Document()
        doc.add_paragraph("封面信息")
        tbl=doc.add_table(2,4)
        for c,s in zip(tbl._cells,("姓名：","虚构甲","学号：","S345","姓名：","虚构乙","专业：","水工测试")):
            c.text=s
        doc.add_heading("第一章 引言",1)
        doc.add_paragraph("记录原文。")
        p=self.run_case(doc)
        self.assertEqual(p.fields["student_id"],"S345")
        self.assertEqual(p.fields["major"],"水工测试")
        self.assertNotIn("author",p.fields)
        q=next(row for row in p.audit.rows if row.key.startswith("meta.author."))
        self.assertEqual(len(q.options),2)
        selected=next(key for key,value in q.options.items() if "虚构乙" in value)
        decide(self.case,load(self.case),p.audit.rows,q.key,selected)
        self.assertEqual(inspect(self.case).fields["author"],"虚构乙")

    def test_malformed_relationships_fail_before_migration(self):
        def duplicate(root,files):
            key="word/_rels/document.xml.rels"
            tree=ET.fromstring(files[key])
            tree[1].set("Id",tree[0].get("Id"))
            files[key]=serialize(tree)
        p=self.run_case(draft(),duplicate)
        self.assertTrue(p.hold)
        self.assertTrue(any(row.code=="source" and "关联标识" in row.message for row in p.audit.rows))

    def test_cross_paragraph_comment_and_repeated_revisions(self):
        doc=draft()
        a=doc.add_paragraph().add_run("第一处意见起点")
        b=doc.add_paragraph().add_run("第二段终点")
        doc.add_comment([a,b],text="核对两段数值",author="虚构核对人")
        p=doc.add_paragraph()
        for i in range(24):
            for j,kind in enumerate(("del","ins")):
                box=ET.SubElement(p._p,W+kind,{W+"id":str(i*2+j),W+"author":"虚构修改人"})
                tag="delText" if kind=="del" else "t"
                ET.SubElement(ET.SubElement(box,W+"r"),W+tag).text=f"Q{i:02}-{j}。"
        plan=self.run_case(doc)
        self.assertTrue(plan.hold)
        flags=plan.inventory[0]["flags"]
        comment=next(f for f in flags if f["type"].startswith("批注 "))
        self.assertEqual(comment["anchor"],"第一处意见起点第二段终点")
        self.assertEqual(comment["location"],"3")
        edits=[f for f in flags if f["type"].startswith("修订 ")]
        self.assertEqual(len(edits),48)
        before="".join(f"Q{i:02}-0。" for i in range(24))
        after="".join(f"Q{i:02}-1。" for i in range(24))
        self.assertTrue(all((f["before"],f["after"])==(before,after) for f in edits))
        for code,answer in (("revision","reject"),("comment","omit")):
            q=next(r for r in plan.audit.rows if r.code==code and r.key)
            decide(self.case,load(self.case),plan.audit.rows,q.key,answer)
            plan=inspect(self.case)
        result=plain(self.preview())
        self.assertIn(before,result)
        self.assertNotIn(after,result)

    def test_implicit_hidden_style_and_disabled_direct_setting(self):
        doc=draft()
        s=doc.styles.add_style("隐藏类",WD_STYLE_TYPE.PARAGRAPH)
        s.font.hidden=True
        p=doc.add_paragraph("不可误导入的隐藏记录",s)
        self.held(doc,"隐藏文字","3")
        p.runs[0].font.hidden=False
        p.runs[0].text="作者已显式开启的记录"
        self.assertFalse(self.run_case(doc).hold)
        self.assertIn("作者已显式开启的记录",plain(self.preview()))

    def test_unselected_or_omitted_damaged_signatures_stay_in_private_inventory(self):
        from PIL import Image
        good=self.root/"有效测试材料.png"
        bad=self.root/"破损测试材料.png"
        Image.new("RGB",(12,18),"white").save(good)
        bad.write_bytes(b"invalid test image")
        self.run_case(draft())
        state=load(self.case)
        register(self.case,state,[bad],"declaration")
        self.assertTrue(inspect(self.case).hold)
        selected=register(self.case,state,[good],"declaration")[0]
        plan=inspect(self.case)
        question=next(row for row in plan.audit.rows if row.code=="version")
        decide(self.case,state,plan.audit.rows,question.key,selected)
        plan=inspect(self.case)
        self.assertFalse(plan.hold)
        self.assertTrue(any(rec.get("error") and rec["name"]==bad.name for rec in plan.inventory))
        self.assertFalse(any(row.code=="attachment" and row.blocking for row in plan.audit.rows))
        anon=self.root/"匿名副本"
        state=init(anon,"master","anonymous")
        register(anon,state,[self.root/"虚构来稿 1.docx"],"candidate")
        register(anon,state,[bad],"authorization")
        policy=self.root/"虚构范围.txt"
        policy.write_text("本测试不带签署页。",encoding="utf-8")
        sid=register(anon,state,[policy],"policy")[0]
        set_policy(anon,state,dict(source=sid,basis="虚构范围第一条",confirmed=True,omit=["signatures"],terms=[]))
        plan=inspect(anon)
        self.assertFalse(plan.hold)
        self.assertFalse(any(row.code=="attachment" and row.blocking for row in plan.audit.rows))


if __name__=="__main__":
    unittest.main()
