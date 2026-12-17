"""Fictional, offline multi-turn cases. No Word session or real review is required."""
from __future__ import annotations

import json
import shutil
import tempfile
import unittest
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from threading import Barrier
from unittest.mock import patch
from zipfile import ZipFile,ZipInfo

from docx import Document
from docx.oxml.ns import qn
from lxml import etree as ET
from PIL import Image

from crsri import VERSION
from crsri.assist import adjust,prepare_pages,register_review
from crsri.common import ProjectError,read_json,save_json,sha
from crsri.project import (RETIRED,assign_role,commit,decide,init,load,register,
                           set_fields,set_policy,set_structure)
from crsri.workflow import (CHECKSUMS,build,current_build_status,inspect,private_source,
                            recheck,resolve_build,resume,verify_docx)


def manuscript(path,heading,body,*,revision=False):
    doc=Document()
    if heading:
        doc.add_heading(heading,1)
    if revision:
        p=doc.add_paragraph()
        for n,(role,value) in enumerate((("del","旧版式说明。"),("ins","新正文 7.21。"))):
            node=ET.SubElement(p._p,qn("w:"+role),{qn("w:id"):str(n),qn("w:author"):"虚构审阅人"})
            run=ET.SubElement(node,qn("w:r"))
            ET.SubElement(run,qn("w:delText" if not n else "w:t")).text=value
    doc.add_paragraph(body)
    path.parent.mkdir(parents=True)
    doc.save(path)
    return path


def answer(case,code,value):
    plan=inspect(case)
    q=next(q for q in plan.audit.rows if q.key and q.code==code)
    decide(case,load(case),plan.audit.rows,q.key,value)
    return q.key


def withdraw(case,key):
    state=load(case)
    old=state["decisions"].pop(key)
    commit(case,state,"撤回决定",dict(key=key,old=old))


def doc_text(path):
    with ZipFile(path) as z:
        xml=ET.fromstring(z.read("word/document.xml"))
    return "".join(t.text or "" for t in xml.iter(qn("w:t")))


class MultiTurnState(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.source=tempfile.TemporaryDirectory(prefix="虚构多轮材料 ")
        cls.addClassCleanup(cls.source.cleanup)
        p=Path(cls.source.name)
        cls.a=manuscript(p/"甲"/"分稿.docx","第一章 引言","上午读数甲 3.72。")
        cls.b=manuscript(p/"乙"/"分稿.docx","第一章 结论","下午读数乙 6.54。")
        cls.c=manuscript(p/"丙"/"分稿.docx",None,"末段丙 9.18。")
        cls.d=manuscript(p/"丁"/"分稿.docx","第一章 引言","独立段落 88.65。",revision=True)
        cls.hashes={f:sha(f) for f in (cls.a,cls.b,cls.c,cls.d)}

    def setUp(self):
        tmp=tempfile.TemporaryDirectory(prefix="私有任务 ")
        self.addCleanup(tmp.cleanup)
        self.root=Path(tmp.name)
        self.case=self.root/"初稿"

    def tearDown(self):
        self.assertEqual({f:sha(f) for f in self.hashes},self.hashes)

    def new(self,purpose="layout"):
        state=init(self.case,"master",purpose)
        register(self.case,state,[self.a],"candidate")
        return state

    def archive(self):
        s=self.new("anonymous")
        register(self.case,s,[self.b],"reference")
        set_fields(self.case,s,{"author":"虚构林檬","copy":"否","release":"两年"})
        basis=self.root/"测试说明.txt"
        basis.write_text("虚构要求，仅用于本机试验",encoding="utf-8")
        sid=register(self.case,s,[basis],"policy")[0]
        set_policy(self.case,s,dict(source=sid,basis="虚构范围第 2 条",confirmed=True,
                                    terms=["虚构林檬"],omit=["identity","signatures"]))
        path=self.root/"私有任务.zip"
        private_source(self.case,s,path)
        return s,path

    def test_batch_rejects_partial_and_duplicate_registration(self):
        s=init(self.case,"doctor","layout")
        for paths in ([self.a,self.root/"无此文件.docx"],[self.a,self.root]):
            with self.assertRaises(ProjectError):
                register(self.case,s,paths,"part")
            self.assertEqual(load(self.case)["inputs"],[])
            self.assertEqual(s["inputs"],[])
        calls=[]
        original=shutil.copyfileobj
        def fail_second(src,dst):
            calls.append(src.name)
            if len(calls)==2:
                raise OSError("模拟复制中断")
            original(src,dst)
        with patch("crsri.project.shutil.copyfileobj",side_effect=fail_second):
            with self.assertRaisesRegex(OSError,"复制中断"):
                register(self.case,s,[self.a,self.b],"part")
        self.assertEqual(load(self.case)["inputs"],[])
        self.assertEqual(list((self.case/"inputs").iterdir()),[])
        ids=register(self.case,s,[self.a,self.b,self.a],"part")
        self.assertEqual(ids[0],ids[2])
        self.assertNotEqual(ids[0],ids[1])
        self.assertEqual(len(s["inputs"]),2)
        self.assertEqual(len(s["history"]),3)
        with self.assertRaises(ProjectError):
            register(self.case,s,[self.c,self.b],"candidate")
        self.assertEqual(s,load(self.case))

    def test_same_name_continuation_does_not_change_chapter_silently(self):
        s=init(self.case,"master","layout")
        a,b,c=register(self.case,s,[self.a,self.b,self.c],"part")
        q=next(r for r in inspect(self.case).audit.rows if r.code=="order")
        self.assertEqual(len(set(q.options.values())),3)
        order=answer(self.case,"order",",".join([a,b,c]))
        key=answer(self.case,"heading","continue")
        self.assertTrue(any(t.head and t.head.sid==b and t.blocks[-1].sid==c
                            for t in inspect(self.case).sections))
        withdraw(self.case,order)
        answer(self.case,"order",",".join([b,a,c]))
        plan=inspect(self.case)
        self.assertNotIn(key,plan.state["decisions"])
        self.assertTrue(any(r.key==key for r in plan.audit.rows))
        self.assertFalse(any(t.head and t.head.sid==a and t.blocks[-1].sid==c for t in plan.sections))
        self.assertEqual(plan.state["history"][-1]["action"],RETIRED)

    def test_revision_invalidates_only_changed_text_and_preserves_unchanged_choice(self):
        state=init(self.case,"master","layout")
        register(self.case,state,[self.d],"candidate")
        key=answer(self.case,"revision","reject")
        p=inspect(self.case)
        changed=next(x.uid for x in p.blocks if "旧版式" in x.raw)
        same=next(x.uid for x in p.blocks if "88.65" in x.raw)
        set_structure(self.case,load(self.case),p,changed,"layout")
        set_structure(self.case,load(self.case),inspect(self.case),same,"p")
        adjust(self.case,inspect(self.case),same,"keep-lines","虚构的段落排版测试")
        withdraw(self.case,key)
        answer(self.case,"revision","accept")
        p=inspect(self.case)
        self.assertNotIn("structure."+changed,p.state["decisions"])
        self.assertEqual(p.state["decisions"]["structure."+same],"p")
        self.assertEqual(p.state["adjustments"][same]["action"],"keep-lines")
        folder,report=build(self.case,docx_only=True)
        words=doc_text(folder/report["files"]["docx"])
        self.assertIn("7.21",words)
        self.assertIn("88.65",words)
        self.assertNotIn("旧版式",words)
        self.assertFalse(report["failed"])

    def test_later_choice_cannot_reactivate_a_contradictory_older_version(self):
        s=init(self.case,"doctor","layout")
        a,b=register(self.case,s,[self.a,self.b],"candidate")
        set_fields(self.case,s,{"supervisor":"齐观潮教授","submitted":"2026 年 10 月 1 日"})
        key=answer(self.case,"version",a)
        c=register(self.case,load(self.case),[self.c],"candidate")[0]
        answer(self.case,"version",b)
        assign_role(self.case,load(self.case),c,"reference")
        plan=inspect(self.case)
        self.assertTrue(plan.hold)
        self.assertTrue(any(r.key==key for r in plan.audit.rows))
        answer(self.case,"version",b)
        self.assertEqual(inspect(self.case).fields["supervisor"],"齐观潮教授")
        folder,data=build(self.case,docx_only=True)
        words=doc_text(folder/data["files"]["docx"])
        self.assertIn("6.54",words)
        self.assertNotIn("3.72",words)

    def test_parallel_writer_and_stale_question_are_rejected(self):
        s=self.new()
        register(self.case,s,[self.b],"candidate")
        p=inspect(self.case)
        key=next(r.key for r in p.audit.rows if r.code=="version")
        barrier=Barrier(2)
        def save(value):
            old=load(self.case)
            barrier.wait(timeout=15)
            try:
                set_fields(self.case,old,{"copy":value})
                return value
            except ProjectError as exc:
                self.assertIn("任务已变更",str(exc))
                return None
        with ThreadPoolExecutor(max_workers=2) as pool:
            answers=list(pool.map(save,["否","是"]))
        self.assertEqual(answers.count(None),1)
        self.assertEqual(load(self.case)["fields"]["copy"],next(x for x in answers if x))
        with self.assertRaisesRegex(ProjectError,"任务已变更"):
            decide(self.case,load(self.case),p.audit.rows,key,s["inputs"][0]["id"])
        with self.assertRaisesRegex(ProjectError,"任务已变更"):
            set_fields(self.case,s,{"title":"旧对话的版本"})
        self.assertNotIn("title",load(self.case)["fields"])

    def test_anonymous_scope_and_omitted_signatures(self):
        state,_=self.archive()
        policy=state["anonymous"].copy()
        for n in (1,2):
            image=self.root/f"仅测试版面{n}.png"
            Image.new("RGB",(25,30),(255,255,n)).save(image)
            register(self.case,state,[image],"authorization")
        self.assertFalse(inspect(self.case).hold)
        changed=dict(policy,omit=["identity"])
        set_policy(self.case,state,changed)
        self.assertTrue(any(r.code=="version" for r in inspect(self.case).audit.rows))
        assign_role(self.case,state,policy["source"],"reference")
        assign_role(self.case,state,policy["source"],"policy")
        self.assertEqual(load(self.case)["anonymous"],{})
        set_policy(self.case,state,policy)
        self.assertFalse(inspect(self.case).hold)
        with self.assertRaises(ProjectError):
            set_policy(self.case,state,dict(policy,confirmed=1))
        with self.assertRaises(ProjectError):
            set_policy(self.case,state,dict(policy,omit=[{}]))
        for blank in ("\u200b","〔待确认〕","      "):
            with self.assertRaises(ProjectError):
                set_policy(self.case,state,dict(policy,terms=[blank]))
            with self.assertRaises(ProjectError):
                set_policy(self.case,state,dict(policy,basis=blank))
        empty=self.root/"空白依据.txt"
        empty.write_bytes(b"")
        sid=register(self.case,state,[empty],"policy")[0]
        with self.assertRaises(ProjectError):
            set_policy(self.case,state,dict(policy,source=sid))

    def test_revoking_copy_permission_does_not_reactivate_previous_years_or_percentage(self):
        state=self.new()
        consent=dict(copy="是",partial_year="2032",partial_percent="36",full_year="2038",release="一年")
        set_fields(self.case,state,consent)
        for change in ({"copy":"否"},{"copy":"是"},consent,{"copy":""}):
            set_fields(self.case,state,change)
            folder,report=build(self.case,docx_only=True)
            text="".join(doc_text(folder/report["files"]["docx"]).split())
            self.assertIn("☑一年",text)
            for field in ("partial_year","partial_percent","full_year"):
                self.assertEqual(consent[field] in text,change==consent)
                self.assertEqual(bool(state["fields"].get(field)),change==consent)
            self.assertEqual("☑否" in text,change["copy"]=="否")
            self.assertEqual("☑是" in text,change["copy"]=="是")
        # Preserve an explicit same-turn contradiction so the AI can ask about it.
        set_fields(self.case,state,{"copy":"否","partial_year":"2033"})
        self.assertTrue(any(r.code=="permissions" and r.blocking for r in inspect(self.case).audit.rows))
        self.assertEqual(state["fields"]["partial_year"],"2033")
        set_fields(self.case,state,{"copy":"否"})
        self.assertNotIn("partial_year",state["fields"])
        self.assertTrue(any(e["action"]==RETIRED for e in state["history"]))

    def test_portable_restore_repeated_build_and_current_only_verification(self):
        state,archive=self.archive()
        original=sha(archive)
        dest=self.root/"恢复 1"
        dest.mkdir()
        new=resume(dest,archive)
        self.assertEqual(new["anonymous"],state["anonymous"])
        self.assertEqual(new["fields"],state["fields"])
        self.assertTrue(all(i["origin"]==i["name"] for i in new["inputs"]))
        self.assertFalse((dest/"latest.json").exists())
        first,r1=build(dest,docx_only=True)
        second,r2=build(dest,docx_only=True)
        self.assertNotEqual(first,second)
        self.assertEqual(doc_text(first/r1["files"]["docx"]),doc_text(second/r2["files"]["docx"]))
        self.assertTrue(current_build_status(first,r1))
        self.assertFalse(current_build_status(second,read_json(second/"audit.json")))
        self.assertTrue(any(r.code=="state" and r.blocking for r in recheck(first).rows))
        for data in (r1,r2):
            self.assertTrue(data["blocked"])
            self.assertNotIn("visual",data)
        set_fields(dest,new,{"author":"虚构新名"})
        self.assertTrue(recheck(dest).failed)
        self.assertTrue(any(r.code=="state" and r.blocking for r in recheck(second).rows))
        self.assertEqual(sha(archive),original)
        again=resume(self.root/"恢复 2",second/r2["files"]["rebuild"])
        self.assertEqual(again["fields"],state["fields"])
        self.assertEqual(again["anonymous"],state["anonymous"])

    def test_interrupted_restore_allows_clean_retry(self):
        _,archive=self.archive()
        dest=self.root/"中断恢复"
        with patch("crsri.project.save_json",side_effect=OSError("模拟写入失败")):
            with self.assertRaisesRegex(OSError,"模拟写入失败"):
                resume(dest,archive)
        self.assertFalse(dest.exists())
        self.assertFalse(list(self.root.glob(".resume-*")))
        resume(dest,archive)
        before=sha(dest/"case.json")
        with self.assertRaises(ProjectError):
            resume(dest,archive)
        self.assertEqual(sha(dest/"case.json"),before)

    def test_old_format_requires_original_rules_consistent_history_and_no_review(self):
        _,package=self.archive()
        with ZipFile(package) as z:
            files={name:z.read(name) for name in z.namelist() if name!=CHECKSUMS}
        def old_bundle(tag,edit=None,wrong_rules=False):
            legacy=json.loads(files["case.json"])
            legacy["tool"]="0.9.0"
            for event in legacy["history"]:
                if event["action"]=="材料入档":
                    event["details"]={k:event["details"][k] for k in ("id","role","sha256")}
            if edit:
                edit(legacy)
            payload=dict(files)
            payload["case.json"]=json.dumps(legacy).encode()
            if wrong_rules:
                payload["rules.json"]=b"{}"
            archive=self.root/f"{tag}.zip"
            with ZipFile(archive,"x") as z:
                for name,data in payload.items():
                    z.writestr(name,data)
            return archive
        good=old_bundle("正常升级")
        old_hash=sha(good)
        restored=resume(self.root/"新版本",good)
        self.assertEqual(restored["tool"],VERSION)
        self.assertEqual(restored["fields"]["copy"],"否")
        self.assertIn("重新制作",restored["history"][-1]["details"]["migration_note"])
        self.assertEqual(sha(good),old_hash)
        edits=[
            lambda s:s["fields"].update(copy="是"),
            lambda s:s["inputs"][0].update(role="reference"),
            lambda s:s["inputs"][0].update(size=1),
            lambda s:s.update(purpose="archive"),
            lambda s:s["anonymous"].update(omit=[]),
            lambda s:s.update(visual={"complete":True}),
            lambda s:s.update(tool="99.99.99"),
            lambda s:s["decisions"].update({"structure."+s["inputs"][0]["id"]+"_2":"layout"}),
            lambda s:s["inputs"][0].pop("size"),
            lambda s:s.update(history=[None]),
            None,
        ]
        for n,edit in enumerate(edits):
            with self.subTest(fault=n):
                dest=self.root/f"禁止导入{n}"
                with self.assertRaises(ProjectError):
                    resume(dest,old_bundle(str(n),edit,wrong_rules=edit is None))
                self.assertFalse(dest.exists())

    def test_rebuild_manifest_and_links_are_checked_before_restore(self):
        _,archive=self.archive()
        with ZipFile(archive) as z:
            files={name:z.read(name) for name in z.namelist()}
        self.assertIn(CHECKSUMS,files)
        for tag in ("清单缺失","决定被修改","异常链接","多余目录","重复字段"):
            bad=self.root/(tag+".zip")
            with ZipFile(bad,"x") as z:
                for name,data in files.items():
                    if name==CHECKSUMS and tag=="清单缺失":
                        continue
                    if name=="case.json" and tag=="决定被修改":
                        data=data.replace("虚构林檬".encode(),"虚构同学".encode())
                    if name=="case.json" and tag=="重复字段":
                        data=b'{"version":1,'+data[1:]
                    if name=="重建说明.txt" and tag=="异常链接":
                        name=ZipInfo(name)
                        name.external_attr=0o120777<<16
                    z.writestr(name,data)
                if tag=="多余目录":
                    z.writestr("extra/",b"")
            with self.subTest(tag=tag):
                with self.assertRaises(ProjectError):
                    resume(self.root/tag,bad)
                self.assertFalse((self.root/tag).exists())

    def test_build_and_verification_cannot_publish_concurrently_outdated_links(self):
        state=self.new()
        first,_=build(self.case,docx_only=True)
        def change_when_writing(message):
            if "保存可复测" in message:
                set_fields(self.case,state,{"author":"虚构乙号"})
        outdated,result=build(self.case,docx_only=True,emit=change_when_writing)
        self.assertNotEqual(outdated,first)
        self.assertEqual(resolve_build(self.case),first)
        self.assertEqual(result["files"],{})
        self.assertTrue(result["blocked"] and result["failed"])
        current,_=build(self.case,docx_only=True)
        def changed(*args):
            set_fields(self.case,state,{"copy":"否"})
            verify_docx(*args)
        with patch("crsri.workflow.verify_docx",side_effect=changed):
            checked=recheck(self.case)
        self.assertEqual(checked.folder,current)
        self.assertTrue(any(r.code=="state" and r.status=="fail" for r in checked.rows))

    def test_review_rolls_back_reports_if_pointer_save_fails(self):
        # Synthetic queue only. Never register a pass or manufacture a reviewed PDF.
        self.new()
        folder,data=build(self.case,docx_only=True)
        (folder/"pages").mkdir()
        Image.new("RGB",(20,20),"white").save(folder/"pages/001.jpg")
        data["pages"]=[dict(n=1,kind="chapter",title="虚构故障测试",label="1",issues=[],
                            mode="body",missing=[],outside=[],overlap=[])]
        prepare_pages(folder,data,dict(run=dict(locations={}),blocks=[],tables=[]))
        save_json(folder/"audit.json",data)
        latest=self.case/"latest.json"
        from crsri.workflow import publish_pointer
        publish_pointer(self.case,dict(read_json(latest),audit_sha256=sha(folder/"audit.json")))
        paths=[latest,self.case/"builds/current.json",folder/"audit.json",folder/"核查报告.html",folder/"核查报告.md"]
        prior=[sha(p) for p in paths]
        record=dict(edition=data["visual"]["edition"],revision=0,reviewer="AI",
                    pages=[dict(n=1,status="uncertain",note="仅模拟写入中断，保留未核实状态。")])
        for value in (None,False,0.0,"0",1,-1):
            with self.subTest(revision=value),self.assertRaisesRegex(ProjectError,"revision"):
                register_review(self.case,dict(record,revision=value))
        with self.assertRaisesRegex(ProjectError,"revision"):
            register_review(self.case,{k:v for k,v in record.items() if k!="revision"})
        def no_pointer(path,value):
            if path==latest:
                raise OSError("模拟索引写入失败")
            save_json(path,value)
        with patch("crsri.assist.save_json",side_effect=no_pointer):
            with self.assertRaisesRegex(OSError,"模拟索引"):
                register_review(self.case,record)
        self.assertEqual([sha(p) for p in paths],prior)
        revised=register_review(self.case,record)
        self.assertFalse(revised["complete"])
        self.assertEqual(revised["revision"],1)
        with self.assertRaisesRegex(ProjectError,"revision"):
            register_review(self.case,record)
        self.assertEqual(sha(folder/"audit.json"),read_json(latest)["audit_sha256"])
        damaged=read_json(folder/"audit.json")
        damaged["visual"]["seen"]=0
        save_json(folder/"audit.json",damaged)
        self.assertTrue(recheck(self.case).failed)
        with self.assertRaises(ProjectError):
            register_review(self.case,record)
        save_json(folder/"audit.json",{})
        with self.assertRaises(ProjectError):
            recheck(self.case)


if __name__=="__main__":
    unittest.main()
