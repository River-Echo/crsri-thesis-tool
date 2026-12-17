"""Offline, non-destructive input, migration and negative-control tests."""
from __future__ import annotations

import hashlib
import json
import tempfile
import unittest
from unittest.mock import patch
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from lxml import etree as ET

from crsri.assist import adjust,apply_review_status,brief,excerpt,register_review,review_labels
from crsri.common import ProjectError,inside,read_json,save_json,stable
from crsri.report import print_note
from crsri import rules
from crsri.project import assign_role,decide,init,load,register,set_fields,set_policy,set_structure,pair_picture
from crsri.workflow import build,inspect,recheck,resume
from crsri.word import guard
from tests.fixtures import (DOCTOR_META, W, M, NS,generate,plain,rewrite,serialize)


def identity(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def find_one(items,pred):
    found=[a for a in items if pred(a)]
    if len(found)!=1:
        raise AssertionError("expected a single match, got "+str(found))
    return found[0]


def find_code(plan,code):
    return find_one(plan.audit.rows,lambda r:r.code==code and r.key)


def failures(report):
    return [r for r in report["checks"] if r["status"]=="fail"]


class BundledResourcesTest(unittest.TestCase):
    def test_institute_ready_without_import(self):
        forms = rules.institute()
        self.assertEqual(forms["declaration"][0], "学位论文独创性声明")
        self.assertEqual(forms["license"][0], "学位论文使用授权说明")
        self.assertEqual(forms["logo_sha256"], "702a4086c7670eb7362dad3dc0e66dccf2efbcaecfc8178348c03b2958d7d18f")

    def test_missing_or_damaged_resources_block_use(self):
        original = rules.DATA
        with tempfile.TemporaryDirectory() as temp, patch.object(rules, "DATA", Path(temp)):
            with self.assertRaisesRegex(ProjectError, "缺少内置院版资源"):
                rules.institute()
            form = Path(temp)/"institute.json"
            form.write_bytes(b"{")
            (Path(temp)/"emblem.jpeg").write_bytes(b"invalid")
            with self.assertRaisesRegex(ProjectError, "表单校验"):
                rules.institute()
            form.write_bytes((original/form.name).read_bytes())
            with self.assertRaisesRegex(ProjectError, "院徽校验"):
                rules.institute()


class CaseTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        super().setUpClass()
        r=tempfile.TemporaryDirectory(prefix="研究生测试 ")
        cls.addClassCleanup(r.cleanup)
        cls.raw=Path(r.name)
        generate(cls.raw)
        cls.doctor=cls.raw/"博士虚构原稿.docx"
        cls.choice=cls.raw/"候选乙-修订与重号.docx"

    def setUp(self):
        temp=tempfile.TemporaryDirectory(prefix="论文试验 ")
        self.addCleanup(temp.cleanup)
        self.root=Path(temp.name)
        self.case=self.root/"任务 A"
        self.state=None

    def new(self,path=None,degree="doctor",purpose="layout"):
        state=init(self.case,degree,purpose)
        if path:
            register(self.case,state,[path],"candidate")
        return state

    def answer(self,code,value):
        p=inspect(self.case)
        q=find_code(p,code)
        decide(self.case,load(self.case),p.audit.rows,q.key,value)
        return inspect(self.case)

    def preview(self):
        d,report=build(self.case,docx_only=True)
        self.assertFalse(failures(report),failures(report))
        self.assertIn("docx",report["files"])
        self.assertNotIn("pdf",report["files"])
        self.assertTrue(report["blocked"])
        self.assertIn("预览",report["status"])
        self.assertTrue((d/"核查报告.html").is_file())
        return d,d/report["files"]["docx"]

    def draft(self,lines,name="普通.docx"):
        doc=Document()
        for s in lines:
            if isinstance(s,tuple):
                doc.add_heading(*s)
            else:
                doc.add_paragraph(s)
        path=self.root/name
        doc.save(path)
        return path

    def test_scope_and_immutable_copy(self):
        with self.assertRaises(ProjectError):
            init(self.case,"","defense")
        original=identity(self.doctor)
        state=self.new(self.doctor)
        register(self.case,state,[self.doctor],"candidate")
        self.assertEqual(len(state["inputs"]),1)
        with self.assertRaises(ProjectError):
            init(self.case,"master","layout")
        with self.assertRaises(ProjectError):
            inside(self.case,"../其他.docx")
        archived=self.case/state["inputs"][0]["path"]
        with archived.open("ab") as f:
            f.write(b"copy changed")
        with self.assertRaisesRegex(ProjectError,"指纹变化"):
            inspect(self.case)
        self.assertEqual(identity(self.doctor),original)

    def test_edition_order_and_context(self):
        state=self.new()
        ids=register(self.case,state,[self.doctor,self.choice],"candidate")
        first=inspect(self.case)
        self.assertTrue(first.hold)
        self.assertEqual([q.code for q in first.audit.rows if q.key],["version"])
        self.assertEqual(len(first.inventory),2)
        self.assertEqual(first.inventory[1]["revisions"],2)
        d,r=build(self.case,docx_only=True)
        self.assertEqual(r["files"],{})
        p=self.answer("version",ids[1])
        self.assertEqual({r.code for r in p.audit.rows if r.key},{"revision","comment"})
        needed={r["code"]:r for r in brief(p)["required"]}
        self.assertEqual(brief(p)["selected"],[self.choice.name])
        self.assertEqual(brief(p)["pending_count"],2)
        self.assertIn("11.20",needed["revision"]["evidence"][0]["before"])
        self.assertIn("11.80",needed["revision"]["evidence"][0]["after"])
        self.assertIn("请核对所指表格",needed["comment"]["evidence"][0]["text"])
        self.assertIn("数据见表",needed["comment"]["evidence"][0]["anchor"])
        self.assertFalse(p.sources)
        p=self.answer("revision","reject")
        self.assertTrue(p.hold)
        p=self.answer("comment","omit")
        self.assertFalse(p.hold)
        a=find_code(p,"ambiguous")
        opts=[k for k in a.options if k!="literal"]
        self.assertEqual(len(opts),2)
        pending=next(r for r in brief(p)["required"] if r["key"]==a.key)
        self.assertIn("数据见表 1",str(pending["context"]))
        self.assertIn("11.20",str(excerpt(p,pending["object"])))
        before,path=self.preview()
        body=Document(path)
        self.assertTrue(any("数据见表 1。" in p.text for p in body.paragraphs))
        p=self.answer("ambiguous",opts[1])
        self.assertEqual(p.bindings[0]["targets"],[opts[1]])
        self.assertEqual(p.bindings[0]["display"],"1.2")
        self.assertFalse(any(r.key for r in inspect(self.case).audit.rows))
        after,path=self.preview()
        self.assertNotEqual(after,before)
        with ZipFile(path) as z:
            raw=plain(ET.fromstring(z.read("word/document.xml")))
            self.assertNotIn("word/comments.xml",z.namelist())
        self.assertIn("11.20",raw)
        self.assertNotIn("11.80",raw)
        self.assertIn("数据见表 1.2。",raw)

    def test_accept_and_hold(self):
        self.new(self.choice)
        self.answer("revision","accept")
        p=self.answer("comment","omit")
        source="".join(b.raw for b in p.blocks)
        self.assertIn("11.80",source)
        self.assertNotIn("11.20",source)
        q=find_code(p,"ambiguous")
        with self.assertRaises(ProjectError):
            decide(self.case,load(self.case),p.audit.rows,q.key,"伪造")
        other=self.root/"另一个任务"
        state=init(other,"master","layout")
        register(other,state,[self.choice],"candidate")
        p=inspect(other)
        decide(other,state,p.audit.rows,find_code(p,"revision").key,"hold")
        self.assertTrue(inspect(other).hold)

    def test_parallel_manuscripts_do_not_cross_link(self):
        state=self.new()
        ids=register(self.case,state,[self.raw/"上段独立稿.docx",self.raw/"下段独立稿.docx"],"part")
        self.assertTrue(inspect(self.case).hold)
        with self.assertRaises(ProjectError):
            self.answer("order",ids[0]+","+ids[0])
        p=self.answer("order",",".join(reversed(ids)))
        self.assertEqual(p.sources[0].id,ids[1])
        self.assertEqual([b["display"] for b in p.bindings],["1.1","[1]","2.1","[2]"])
        for b in p.bindings:
            self.assertTrue(all(x.split("_")[0]==b["id"].split("_")[0] for x in b["targets"]))
        self.assertFalse(p.hold)
        self.preview()

    def test_nested_citations(self):
        self.new(self.raw/"单元格与脚注引文.docx")
        p=inspect(self.case)
        self.assertEqual([i["display"] for i in p.bindings if i["kind"]=="reference"],["[1]","[2]","[3]。"])
        d,path=self.preview()
        with ZipFile(path) as z:
            self.assertIn("来源参见文献[1]。",plain(ET.fromstring(z.read("word/footnotes.xml"))))
        doc=Document(path)
        self.assertTrue(any("记录表[2]" in c.text for t in doc.tables for c in t._cells))
        refs=[s.text for s in doc.paragraphs if "资料组." in s.text]
        self.assertEqual(len(refs),3)
        for r,n in zip(refs,[9,3,2]):
            self.assertIn("第 "+str(n)+" 册",r)

    def test_scope_and_privacy(self):
        state=self.new(self.doctor,purpose="anonymous")
        set_fields(self.case,state,DOCTOR_META)
        p=inspect(self.case)
        self.assertTrue(any(r.code=="privacy" and r.blocking for r in p.audit.rows))
        d,report=build(self.case,docx_only=True)
        self.assertIn("不得送审",report["files"]["docx"])
        self.assertTrue(report["blocked"])
        sid=register(self.case,state,[self.raw/"匿名测试依据.txt"],"policy")[0]
        policy=dict(source=sid,basis="虚构要求，第 1 条",confirmed=False,
                    omit=["identity","committee","acknowledgments","results","back","signatures"],
                    terms=["顾云岑","江砚秋","沈溪禾","BTEST2026008"])
        with self.assertRaises(ProjectError):
            set_policy(self.case,state,policy)
        policy["confirmed"]=True
        set_policy(self.case,state,policy)
        d,path=self.preview()
        with ZipFile(path) as z:
            words=plain(ET.fromstring(z.read("word/document.xml")))
            for term in [*policy["terms"],"GU Yuncen","致谢","研究成果","演示水工研究所"]:
                self.assertNotIn(term,words)
        self.assertIn("8.70 与 8.90",words)
        assign_role(self.case,state,sid,"reference")
        self.assertFalse(inspect(self.case).policy)

    def test_sign_fields_and_doctor(self):
        state=self.new(self.doctor,purpose="archive")
        with self.assertRaises(ProjectError):
            set_fields(self.case,state,{"partial_percent":"190"})
        set_fields(self.case,state,DOCTOR_META)
        d,path=self.preview()
        with ZipFile(path) as z:
            alltext=plain(ET.fromstring(z.read("word/document.xml")))
        for term in ("博士","Doctor of Engineering","8.70 与 8.90","授予单位和日期：长江科学院　2026 年 12 月 10 日",
                     "☑一年","2028","35","2031","论文提交日期：2026 年 9 月 15 日","论文答辩日期：2026 年 11 月 20 日"):
            self.assertIn(term,alltext)
        self.assertNotIn("硕士",alltext)
        self.assertNotIn("学位类别",alltext)
        self.assertNotIn("学术学位",alltext)
        with ZipFile(d/"重建材料-私有.zip") as z:
            self.assertIsNone(z.testzip())
            self.assertEqual(json.loads(z.read("case.json"))["inputs"][0]["origin"],self.doctor.name)
        register(self.case,state,[self.raw/"声明测试整页.png"],"declaration")
        register(self.case,state,[self.raw/"授权测试整页.pdf"],"authorization")
        d,path=self.preview()
        self.assertEqual(len(read_json(d/"evidence/proof.json")["signed"]),2)
        self.assertNotIn("本人郑重声明","".join(p.text for p in Document(path).paragraphs))

    def test_identity_in_filename_and_image_properties(self):
        from io import BytesIO
        from PIL import Image,PngImagePlugin
        from crsri.verify import check_sensitive
        from crsri.common import Audit
        with ZipFile(self.doctor) as source:
            files={"word/document.xml":source.read("word/document.xml")}
        proof={"purpose":"anonymous"}
        a=Audit()
        check_sensitive(files,proof,a,["测试档案号672"],"匿名.docx")
        self.assertFalse(a.failed)
        check_sensitive(files,proof,a,["测试档案号672"],"测试档案号672.docx")
        self.assertTrue(a.failed)
        buf=BytesIO()
        info=PngImagePlugin.PngInfo()
        info.add_itxt("Description","归档账号为测试档案号672")
        Image.new("RGB",(40,60),"white").save(buf,"PNG",pnginfo=info)
        files["word/media/test.png"]=buf.getvalue()
        image_check=Audit()
        check_sensitive(files,proof,image_check,["测试档案号672"],"匿名.docx")
        self.assertTrue(image_check.failed)
        self.assertIn("图片元数据",image_check.rows[0].message)

    def test_raw_structure_correction_and_new_output(self):
        path=self.draft(["目录","第一章 目次.....1","实验条件与对象","小组值为 3.14159。",("第二章 结论",1),"记录原样保留。"])
        state=self.new(path)
        p=inspect(self.case)
        self.assertTrue(any(r.code=="structure" for r in p.audit.rows))
        uid=next(b.uid for b in p.blocks if b.raw=="实验条件与对象")
        set_structure(self.case,state,p,uid,"chapter")
        p=inspect(self.case)
        self.assertEqual(p.stats["chapters"],2)
        uid=next(b.uid for b in p.blocks if "3.14159" in b.raw)
        adjust(self.case,p,uid,"new-page","测试在第二页定位原文")
        d,doc=self.preview()
        q=next(v for v in Document(doc).paragraphs if "3.14159" in v.text)
        self.assertTrue(q.paragraph_format.page_break_before)
        self.assertIn("3.14159",q.text)
        self.assertNotIn("目次.....1","".join(s.text for s in Document(doc).paragraphs))
        self.assertFalse(recheck(d).failed)
        adjust(self.case,inspect(self.case),uid,"tighten","验证正文短末行的局部字距调整")
        refined,new_file=self.preview()
        saved=next(v for v in Document(new_file).paragraphs if "3.14159" in v.text)
        self.assertEqual(saved.text,q.text)
        self.assertEqual(saved.style.name,q.style.name)
        self.assertEqual(saved._p.find("w:r/w:rPr/w:spacing",NS).get(W+"val"),"-8")
        adjust(self.case,inspect(self.case),uid,"auto","撤回局部试验")
        self.assertNotIn(uid,load(self.case)["adjustments"])
        with self.assertRaises(ProjectError):
            register_review(d,{"edition":"old","reviewer":"AI","pages":[]})

    def test_unknown_revision_and_unsafe_inputs(self):
        fake=self.root/"错误稿.docx"
        fake.write_bytes(b"not a package")
        self.new(fake)
        p=inspect(self.case)
        self.assertTrue(p.hold)
        self.assertTrue(p.audit.failed)
        unsafe=self.root/"embedded.docx"
        def add_member(doc,files):
            files["word/embeddings/fixture.bin"]=b"not executable"
        rewrite(self.doctor,unsafe,add_member)
        with self.assertRaises(ProjectError):
            guard(unsafe)

    def test_chat_only_picture_and_portable_resume(self):
        from tests.fixtures import figure
        path=self.draft([("第一章 引言",1),"测点顺序见图 9。","图 9 测点位置","样件按 3.82 mm 登记。"])
        state=self.new(path)
        image=self.root/"作者给的原图.png"
        image.write_bytes(figure().read())
        sid=register(self.case,state,[image],"attachment")[0]
        p=inspect(self.case)
        caption=next(b.uid for b in p.blocks if b.raw.startswith("图 9"))
        self.assertTrue(any(r.code=="picture" and r.blocking for r in p.audit.rows))
        self.assertFalse(any(r.code=="ambiguous" for r in p.audit.rows))
        self.assertFalse(p.bindings)
        pair_picture(self.case,state,p,sid,caption,"虚构作者明确说明图 9 的附件")
        paired=inspect(self.case)
        self.assertEqual(paired.stats["figures"],1)
        self.assertEqual(paired.bindings[0]["display"],"1.1")
        d,doc=self.preview()
        with ZipFile(doc) as z:
            self.assertTrue(any(z.read(n)==image.read_bytes() for n in z.namelist() if n.startswith("word/media/")))
        dest=self.root/"全新 续排"
        resume(dest,d/"重建材料-私有.zip")
        self.assertEqual(inspect(dest).bindings,paired.bindings)
        with self.assertRaises(ProjectError):
            resume(dest,d/"重建材料-私有.zip")
        invalid=self.root/"非法成员.zip"
        with ZipFile(d/"重建材料-私有.zip") as a,ZipFile(invalid,"x") as z:
            for item in a.namelist():
                z.writestr(item,a.read(item))
            z.writestr("../不该写入.txt","x")
        with self.assertRaises(ProjectError):
            resume(self.root/"禁止导入",invalid)
        self.assertFalse((self.root/"不该写入.txt").exists())

    def test_trailing_argument_is_not_stripped(self):
        doc=Document()
        doc.add_heading("第一章 引言",1)
        para=doc.add_paragraph()
        om=ET.SubElement(ET.SubElement(para._p,M+"oMathPara"),M+"oMath")
        ET.SubElement(ET.SubElement(om,M+"r"),M+"t").text="f(2)"
        path=self.root/"数学.docx"
        doc.save(path)
        self.new(path)
        p=inspect(self.case)
        self.assertTrue(find_code(p,"math.label"))
        self.answer("math.label","math")
        d,out=self.preview()
        with ZipFile(out) as z:
            root=ET.fromstring(z.read("word/document.xml"))
            self.assertEqual([plain(s) for s in root.iter(M+"oMath")],["f(2)"])

    def test_explicit_classification_reply_only(self):
        state=self.new(self.doctor)
        for value in ("无密级","无"," 无密级 "):
            with self.subTest(author_said=value):
                set_fields(self.case,state,{"secret":value})
                p=inspect(self.case)
                self.assertEqual(p.fields["secret"],"无")
                self.assertEqual(load(self.case)["fields"]["secret"],value)
                self.assertFalse(any(r.blocking for r in p.audit.rows if r.code in ("confidential","classification")))
        set_fields(self.case,state,{"declass_year":"2037"})
        self.assertTrue(any(r.code=="classification" and r.blocking for r in inspect(self.case).audit.rows))
        for value in ("","尚未定密","无密级？","秘密","无密级或内部","未告知"):
            with self.subTest(author_said=value):
                set_fields(self.case,state,{"secret":value,"declass_year":""})
                p=inspect(self.case)
                self.assertNotEqual(p.fields.get("secret"),"无")
                self.assertTrue(any(r.blocking and (r.code=="confidential" or r.code=="metadata" and "密级" in r.message)
                                    for r in p.audit.rows))

    def test_blank_or_placeholder_does_not_become_consent(self):
        state=self.new(self.doctor,degree="master")
        set_fields(self.case,state,{"degree_en":"Doctor of Engineering","student_id":"XXXX","secret":"","degree_type":"专业学位"})
        d,path=self.preview()
        body="".join(p.text for p in Document(path).paragraphs)
        self.assertNotIn("Doctor of Engineering",body)
        self.assertNotIn("XXXX",body)
        self.assertNotIn("☑",body)
        self.assertIn("专业学位","".join(c.text for t in Document(path).tables for c in t._cells))
        self.assertTrue(any(r["code"]=="degree" and r["status"]=="question" for r in read_json(d/"audit.json")["checks"]))

    def test_edition_and_chat_decisions_remain_in_sync(self):
        state=self.new(self.doctor)
        set_fields(self.case,state,{"copy":"否"})
        p=inspect(self.case)
        missing="".join(r.message for r in p.audit.rows if r.code=="metadata")
        self.assertNotIn("复印比例",missing)
        self.assertNotIn("复印起始",missing)
        d,path=self.preview()
        self.assertFalse(recheck(self.case).failed)
        set_fields(self.case,state,{"copy":"是","author":"试验名"})
        self.assertTrue(any(r.code=="state" and r.status=="fail" for r in recheck(self.case).rows))
        self.assertFalse(recheck(d).failed)
        self.assertIn("复印比例","".join(r.message for r in inspect(self.case).audit.rows if r.code=="metadata"))

    def test_approval_requires_page_review_and_no_other_blockers(self):
        sample=dict(visual=dict(complete=False,issues=0),checks=[],failed=False)
        apply_review_status(sample)
        self.assertTrue(sample["blocked"])
        self.assertIn("预览",sample["status"])
        sample["visual"]["complete"]=True
        apply_review_status(sample)
        self.assertTrue(sample["blocked"])
        self.assertIn("终核",sample["status"])
        sample["checks"].append(dict(code="privacy.visual",blocking=True))
        apply_review_status(sample)
        self.assertTrue(sample["blocked"])
        self.assertIn("匿名",sample["status"])
        sample["checks"].append(dict(code="sign",blocking=True))
        apply_review_status(sample)
        self.assertTrue(sample["blocked"])
        self.assertIn("待确认",sample["status"])
        sample["visual"].update(complete=False,issues=1)
        apply_review_status(sample)
        self.assertIn("页面待处理",sample["status"])

    def test_print_front_follows_real_abstract(self):
        pages=[dict(n=1,kind="abstract",mode="front"),dict(n=2,kind="pad",mode=""),dict(n=3,kind="chapter",mode="body")]
        note=print_note(dict(pages=pages))
        self.assertIn("第 1 页中文摘要起双面",note)
        self.assertNotIn("1–0",note)
        self.assertIn("第 2 页是双面装订",note)
        self.assertIn("位于 PDF 第 3 页",note)
        for p in pages:
            p["n"]+=6
        self.assertIn("第 1–6 页单面",print_note(dict(pages=pages)))
        self.assertIn("未确定",print_note(dict(pages=pages[1:])))

    def test_preview_labels_and_rollback(self):
        initial={"docx":"预览/匿名预览.docx","pdf":"预览/匿名预览.pdf"}
        folder=self.root.resolve()
        (folder/"预览").mkdir()
        for rel in initial.values():
            (folder/rel).write_bytes(rel.encode())
        keys={k:identity(folder/k) for k in initial.values()}
        report=dict(mode="anonymous",review_labels=True,blocked=False,files=initial.copy(),fingerprints=keys.copy())
        with self.assertRaisesRegex(OSError,"模拟写入失败"):
            with review_labels(folder,report):
                self.assertTrue((folder/"排版稿/匿名排版稿.pdf").is_file())
                raise OSError("模拟写入失败")
        self.assertEqual(report["files"],initial)
        self.assertEqual(report["fingerprints"],keys)
        with review_labels(folder,report):
            for k,rel in report["files"].items():
                self.assertEqual(rel,f"排版稿/匿名排版稿.{k}")
                self.assertEqual(identity(folder/rel),keys[initial[k]])
        report["blocked"]=True
        with review_labels(folder,report):
            self.assertEqual(report["files"],initial)
        occupied=folder/"排版稿/匿名排版稿.pdf"
        occupied.write_bytes(b"another result")
        report["blocked"]=False
        with self.assertRaisesRegex(ProjectError,"未覆盖"):
            with review_labels(folder,report):
                self.fail("不应覆盖已有文件")
        self.assertEqual(occupied.read_bytes(),b"another result")
        self.assertEqual(report["files"],initial)
        self.assertTrue(all(identity(folder/f)==k for f,k in keys.items()))

    def test_stale_decision_cannot_be_reviewed_by_case_or_build(self):
        state=self.new(self.doctor)
        folder=self.case/"builds/first"
        folder.mkdir(parents=True)
        save_json(folder/"audit.json",dict(case_fingerprint=stable(load(self.case))))
        save_json(self.case/"latest.json",{"build":"builds/first"})
        set_fields(self.case,state,{"copy":"否"})
        for path in (self.case,folder):
            with self.assertRaisesRegex(ProjectError,"任务已变更"):
                register_review(path,{})
        save_json(folder/"audit.json",dict(case_fingerprint=stable(load(self.case))))
        save_json(self.case/"builds/second/audit.json",{})
        save_json(self.case/"latest.json",{"build":"builds/second"})
        with self.assertRaisesRegex(ProjectError,"当前构建"):
            register_review(folder,{})


if __name__=="__main__":
    unittest.main()
