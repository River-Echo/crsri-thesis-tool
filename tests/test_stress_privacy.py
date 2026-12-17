"""Fictional anonymous manuscripts and local delivery checks. No Word or review entries."""
from __future__ import annotations

from contextlib import redirect_stdout
import io
import json
from pathlib import Path
import tempfile
import unittest

from docx import Document
from PIL import Image

from crsri.cli import parser, run
from crsri.common import Audit
from crsri.project import init, register, set_fields, set_policy
from crsri.verify import check_sensitive
from crsri.workflow import build, identity_terms, inspect


def scan(terms, text="", image=None):
    doc=Document()
    doc.add_paragraph(text)
    files={"word/document.xml":doc.part.blob}
    if image is not None:
        files["word/media/image1.jpeg"]=image
    audit=Audit()
    check_sensitive(files,{"purpose":"anonymous"},audit,terms,"匿名预览.docx")
    return next(r for r in audit.rows if r.code=="anonymous.docx")


def jpeg(fields):
    tags=Image.Exif()
    tags.update(fields)
    out=io.BytesIO()
    Image.new("RGB",(24,16),"white").save(out,"JPEG",exif=tags)
    return out.getvalue()


class ImagePrivacy(unittest.TestCase):
    def test_owner_and_serial_numbers_inside_exif_ifd(self):
        # These fields live inside the Exif IFD, not the top-level IFD.
        for tag in (42032,42033,42037):
            with self.subTest(tag=tag):
                value=f"DEMO-{tag}"
                blob=jpeg({34665:{tag:value}})
                with Image.open(io.BytesIO(blob)) as source:
                    self.assertEqual(source.getexif().get_ifd(34665)[tag],value)
                finding=scan(["虚构甲号"],image=blob)
                self.assertEqual(finding.status,"fail",finding)
        self.assertEqual(scan(["虚构甲号"],image=jpeg({})).status,"pass")

    def test_windows_image_text_uses_utf16le(self):
        for tag in (40091,40092,40094,40095):
            with self.subTest(tag=tag):
                encoded="图件提供者虚构甲号\0".encode("utf-16le")
                blob=jpeg({tag:encoded})
                with Image.open(io.BytesIO(blob)) as source:
                    self.assertEqual(source.getexif()[tag],encoded)
                self.assertEqual(scan(["虚构甲号"],image=blob).status,"fail")
        ordinary=jpeg({40095:"水面高程\0".encode("utf-16le")})
        self.assertEqual(scan(["虚构甲号"],image=ordinary).status,"pass")


class OmittedFrontMatter(unittest.TestCase):
    """Identity evidence survives even when the confirmed output has no such fields."""
    def setUp(self):
        tmp=tempfile.TemporaryDirectory(prefix="匿名旧封面 ")
        self.addCleanup(tmp.cleanup)
        self.root=Path(tmp.name)
        self.source=self.root/"含旧信息页.docx"
        doc=Document()
        for text in ("封面","姓名：顾云岑","指导教师：江砚秋教授；沈溪禾研究员",
                     "导师英文名：Professor JIANG Yanqiu","英文学位：Master of Engineering",
                     "题名页","姓名：顾云岚","密级：无","论文题目："+"题"*31):
            doc.add_paragraph(text)
        doc.add_heading("第一章 绪论",1)
        doc.add_paragraph("分段记录水面高程 7.521。")
        doc.save(self.source)
        self.basis=self.root/"测试范围.txt"
        self.basis.write_text("虚构匿名演示，不作正式依据。",encoding="utf8")

    def create(self,name,mode="anonymous",omit=None):
        case=self.root/name
        state=init(case,"doctor",mode)
        register(case,state,[self.source],"candidate")
        if omit is not None:
            sid=register(case,state,[self.basis],"policy")[0]
            set_policy(case,state,dict(source=sid,basis="虚构演示，按本轮确认范围制副本",confirmed=True,
                                      omit=omit,terms=["顾云岑"]))
        return case,state

    def test_omitted_information_still_contributes_identity_terms_and_risk_checks(self):
        case,state=self.create("已排除",omit=["cover","titlepages","identity","committee","signatures","back"])
        plan=inspect(case)
        fields={"作者姓名","英文题名页","指导教师","封面"}
        self.assertEqual({r.where for r in plan.audit.rows if r.status=="notice" and r.where in fields},fields)
        self.assertFalse(any(r.blocking and r.where in fields for r in plan.audit.rows))
        self.assertTrue(any(r.blocking and r.code=="classification" for r in plan.audit.rows))
        self.assertTrue(any(r.blocking and r.code=="privacy.visual" for r in plan.audit.rows))
        self.assertNotIn("author",plan.fields)
        self.assertEqual({v["value"] for v in plan.evidence["author"]},{"顾云岑","顾云岚"})
        terms=identity_terms(plan)
        for name in ("顾云岑","顾云岚","江砚秋","沈溪禾","JIANG Yanqiu"):
            self.assertIn(name,terms)
            self.assertEqual(scan(terms,"记录者 "+name+"。").status,"fail")
        set_fields(case,state,dict(secret="无密级",copy="否",partial_year="2032",declass_year="2033"))
        risks={r.code for r in inspect(case).audit.rows if r.blocking}
        self.assertTrue({"classification","permissions","privacy.visual"}<=risks)

    def test_ordinary_missing_or_partial_scope_still_blocks_visible_conflicts(self):
        all_conflicts={"作者姓名","英文题名页","指导教师","封面"}
        for purpose,omit,expected in (
                ("layout",None,all_conflicts),("anonymous",None,all_conflicts),
                ("anonymous",[],all_conflicts),("anonymous",["cover"],all_conflicts),
                ("anonymous",["titlepages"],{"作者姓名","封面"}),
                ("anonymous",["identity"],{"英文题名页","封面"}),
                ("anonymous",["cover","titlepages"],set())):
            with self.subTest(purpose=purpose,omit=omit):
                case,_=self.create(purpose+"-"+str(omit),purpose,omit)
                rows=inspect(case).audit.rows
                self.assertEqual({r.where for r in rows if r.blocking}&all_conflicts,expected)
                self.assertTrue(any(r.code=="sign" and r.blocking for r in rows))
                if purpose=="anonymous" and omit is None:
                    self.assertTrue(any(r.code=="privacy" and r.blocking for r in rows))

    def test_returning_a_title_page_restores_its_questions(self):
        case,state=self.create("范围改变",omit=["cover","titlepages"])
        self.assertFalse(any(r.key.startswith("meta.author.") for r in inspect(case).audit.rows))
        set_policy(case,state,dict(state["anonymous"],omit=["cover"]))
        rows=inspect(case).audit.rows
        self.assertTrue(any(r.key.startswith("meta.author.") and r.blocking and len(r.options)==2 for r in rows))
        self.assertTrue(any(r.code=="degree" and r.blocking for r in rows))


class AnonymousDelivery(unittest.TestCase):
    def setUp(self):
        tmp=tempfile.TemporaryDirectory(prefix="虚构匿名交付 ")
        self.addCleanup(tmp.cleanup)
        root=Path(tmp.name)
        self.case=root/"匿名任务"
        self.state=init(self.case,"doctor","anonymous")
        doc=Document()
        doc.add_heading("第一章 引言",1)
        doc.add_paragraph("分段记录水面高程 7.521。")
        manuscript=root/"原稿.docx"
        doc.save(manuscript)
        register(self.case,self.state,[manuscript],"candidate")
        basis=root/"虚构说明.txt"
        basis.write_text("虚构要求，仅作匿名范围测试。",encoding="utf8")
        sid=register(self.case,self.state,[basis],"policy")[0]
        set_policy(self.case,self.state,dict(source=sid,basis="虚构匿名范围第一条",confirmed=True,
                   omit=["cover","identity","committee","signatures","titlepages","back"],terms=["虚构甲号"]))

    def test_supervisor_without_professional_title(self):
        set_fields(self.case,self.state,{"supervisor_en":"Professor XU Yunfan; Senior Engineer QI Wentao"})
        terms=identity_terms(inspect(self.case))
        for name in ("XU Yunfan","QI Wentao"):
            with self.subTest(name=name):
                self.assertEqual(scan(terms,"Data supplied by "+name+".").status,"fail")
        self.assertEqual(scan(terms,"The Senior Engineer reviewed the chart.").status,"pass")

    def test_corrected_identity_only_keeps_old_spelling_for_checks(self):
        set_fields(self.case,self.state,{"author_en":"LIU Yuming","student_id":"DTEST0812"})
        set_fields(self.case,self.state,{"author_en":"LIU Yueming","student_id":"DTEST0813"})
        plan=inspect(self.case)
        self.assertEqual(plan.fields["author_en"],"LIU Yueming")
        self.assertEqual(plan.fields["student_id"],"DTEST0813")
        terms=identity_terms(plan)
        for value in ("LIU Yuming","LIU Yueming","DTEST0812","DTEST0813"):
            with self.subTest(value=value):
                self.assertEqual(scan(terms,value).status,"fail")

    def command(self,action):
        with redirect_stdout(io.StringIO()) as out:
            code=run(parser().parse_args(["--json",action,str(self.case)]))
        return code,json.loads(out.getvalue())

    def preview(self):
        folder,report=build(self.case,docx_only=True)
        self.assertFalse(report["failed"],report["checks"])
        _,before=self.command("verify")
        self.assertFalse(before["failed"],before["checks"])
        self.assertFalse(before["ready"])
        return folder,report["files"]

    def test_missing_or_mismatched_private_reports_fail_verification(self):
        folder,_=self.preview()
        for name in ("核查报告.html","核查报告.md"):
            report=folder/name
            original=report.read_bytes()
            for mode in ("missing","changed"):
                with self.subTest(name=name,mode=mode):
                    try:
                        if mode=="missing":
                            report.unlink()
                        else:
                            report.write_bytes(original+b"\nother edition")
                        code,result=self.command("verify")
                        self.assertEqual(code,1)
                        self.assertTrue(result["failed"])
                        self.assertTrue(any(r["code"]=="fingerprint" and r["status"]=="fail"
                                            for r in result["checks"]),result["checks"])
                    finally:
                        report.write_bytes(original)

    def test_missing_deliverables_are_never_offered_as_links(self):
        folder,files=self.preview()
        for key in ("docx","rebuild"):
            path=folder/files[key]
            missing=path.with_name(path.name+".absent")
            path.rename(missing)
            try:
                for action in ("verify","review"):
                    with self.subTest(key=key,action=action):
                        code,result=self.command(action)
                        if action=="verify":
                            self.assertEqual(code,1)
                            self.assertTrue(result["failed"])
                        self.assertNotIn(key,result["files"])
                        self.assertNotIn(files[key],result["files"].values())
            finally:
                missing.rename(path)


if __name__=="__main__":
    unittest.main()
