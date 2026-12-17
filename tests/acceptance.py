"""Real local end-to-end acceptance with an independent CLI, fictional data only.

Run from the source root. The tested executable is resolved before switching to
a new, empty working directory. No test ever opens an existing manuscript in Word.
"""
from __future__ import annotations

import argparse
import datetime
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import time
import traceback
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from lxml import etree as ET
from pypdf import PdfReader

from tests import fixtures
from tests.faults import make_controls
from tests.fixtures import M,W,NS,DOCTOR_META,plain

BRIDGE_SHA="4127ff02f0e8e0cd6bf0451d2b8beec69aa3ab0c7ef1fe3b01d0e2edb82d9d93"
BRIDGE_COUNTS={"chapters":6,"appendices":3,"figures":4,"tables":10,"numbered_tables":9,
               "equations":4,"inline":12,"footnotes":1,"references":28,"keywords":6}
ROOT=Path(__file__).resolve().parents[1]


def expect(condition,message):
    if not condition:
        raise AssertionError(message)


def load(p):
    return json.loads(Path(p).read_text("utf-8-sig"))


def save(p,obj):
    Path(p).write_text(json.dumps(obj,ensure_ascii=False,indent=2)+"\n",encoding="utf-8")


def sha(p):
    with Path(p).open("rb") as f:
        return hashlib.file_digest(f,"sha256").hexdigest()


def norm(x):
    return re.sub(r"\s+","",x)


def original_cells(table):
    return [[plain(cell) for cell in r.findall(W+"tc")] for r in table.findall(W+"tr")]


def root_xml(path):
    with ZipFile(path) as z:
        expect(not z.testzip(),f"损坏的 DOCX {path}")
        return ET.fromstring(z.read("word/document.xml"))


def find_question(data,code):
    questions=[r for r in data["required"] if r["code"]==code and r.get("key")]
    expect(len(questions)==1,f"{code} 唯一待答项不成立 {questions}")
    return questions[0]


class Suite:
    def __init__(self,tool,out,bridge):
        self.out=out.resolve()
        if self.out.exists() and any(self.out.iterdir()):
            raise FileExistsError("初验必须指定新的空目录。")
        self.out.mkdir(parents=True,exist_ok=True)
        self.cmd=[str(tool.resolve())] if tool else [sys.executable,"-X","utf8","-m","crsri"]
        self.bridge=bridge.resolve()
        self.env=dict(os.environ)
        if tool:
            self.env.pop("PYTHONPATH",None)
            self.env.pop("PYTHONHOME",None)
            self.env["PYTHONNOUSERSITE"]="1"
        else:
            self.env["PYTHONPATH"]=str(ROOT)
        self.src=self.out/"输入"
        self.results=[]
        self.calls=[]
        self.report=self.out/"初验实测.json"
        self.current=None
        self.summary={"started":datetime.datetime.now().astimezone().isoformat(),
                      "runner":"独立入口" if tool else "源码模块","cases":self.results,"steps":self.calls,"completed":False}
        self.stamp()

    def stamp(self):
        save(self.report,self.summary)

    def shorten(self,value):
        return str(value).replace(str(self.out),".").replace(str(self.bridge),"<纸桥原稿>")

    def run(self,*args,allowed=(0,)):
        args=[str(i) for i in args]
        t=time.monotonic()
        p=subprocess.run([*self.cmd,"--json",*args],capture_output=True,env=self.env,encoding="utf8",errors="replace",
                         cwd=self.out,timeout=2000,stdin=subprocess.DEVNULL)
        row=dict(args=[self.shorten(x) for x in args],seconds=round(time.monotonic()-t,2),exit=p.returncode)
        self.calls.append(row)
        if p.stderr:
            row["stderr"]=self.shorten(p.stderr[:800])
        self.stamp()
        expect(p.returncode in allowed,str(row)+" "+p.stdout[:1200]+" "+p.stderr[-1200:])
        try:
            return json.loads(p.stdout)
        except ValueError as e:
            raise RuntimeError(str(row)+" 返回非 JSON "+p.stdout[:450]) from e

    def record(self,name,expected,actual,**kwargs):
        self.results.append(dict(name=name,expected=expected,actual=actual,**kwargs))
        print(name,"通过",actual,flush=True)
        self.stamp()

    def new(self,name,degree,purpose,*filenames,role="candidate"):
        case=self.out/name
        self.current=case
        self.run("init",case,"--degree",degree,"--purpose",purpose)
        if filenames:
            self.run("add",case,*[self.src/f for f in filenames],"--role",role)
        return case

    def build(self,case,*,expect_failure=False):
        out=self.run("build",case,allowed=(1,) if expect_failure else (0,))
        folder=Path(out["build"])
        data=load(folder/"audit.json")
        expect(data["failed"]==expect_failure,str(out.get("issues")))
        expect(data["blocked"],"虚构样件必须停留在预览")
        expect("预览" in data["status"],"虚构样件缺预览标识")
        expect(data["word"].get("reopened"),"Word 未重新打开成稿")
        expect(set(data["files"])=={"docx","pdf","rebuild"},"缺交付文件")
        for r,s in data["fingerprints"].items():
            expect(sha(folder/r)==s,f"摘要校验未通过 {r}")
        docx=folder/data["files"]["docx"]
        pdf=folder/data["files"]["pdf"]
        expect("预览" in docx.name and "预览" in pdf.name,"实际目检之前不得把文件标成排版稿")
        expect(load(case/"latest.json")["status"]==data["status"]==out["status"],"最近一版状态未同步")
        with ZipFile(folder/data["files"]["rebuild"]) as z:
            expect(z.testzip() is None,"重建材料损坏")
        expect(len(Document(docx).paragraphs)>10,"成品不可编辑")
        with PdfReader(pdf) as f:
            expect(len(f.pages)==len(data["pages"])==data["word"]["pages"],"物理页数不一致")
            expect(len(f.outline)>0,"无 PDF 书签")
        expect(len(list((folder/"pages").glob("*.jpg")))==len(data["pages"]),"逐页图未生成完整")
        expect((folder/"核查报告.html").exists() and (folder/"核查报告.md").exists(),"核查报告缺失")
        expect(data["visual"]["seen"]==0,"未目检不能默认视为通过")
        if not expect_failure:
            checked={r["code"] for r in data["checks"] if r["status"]=="pass"}
            required={"editable","word","verbatim","bindings","notes","rows","images","math","toc","styles",
                      "geometry","outline","pdf.page","pdf.glyph","pdf.coverage","pdf.links","pdf.hit","leaves","placement","source","ledger"}
            expect(not required-checked,"关键检查缺失 "+str(required-checked))
            expect(not any(p["issues"] or p["outside"] or p["overlap"] or p["missing"] for p in data["pages"]),
                   "PDF 仍有字形或版面异常")
        return folder,data,docx,pdf

    def result(self,case,expected,actual,folder,data):
        self.record(case.name,expected,actual,pages=len(data["pages"]),build=folder.relative_to(self.out).as_posix(),
                    status=data["status"],checks={r["code"]:r["status"] for r in data["checks"]})

    def bridge_check(self,case):
        folder,data,docx,pdf=self.build(case)
        s=data["statistics"]
        for k,v in BRIDGE_COUNTS.items():
            expect(s[k]==v,f"清点不符 {k} {s[k]} / {v}")
        old=root_xml(self.bridge)
        main=root_xml(docx)
        expect(len(list(main.iter(M+"oMath")))==16,"原生 OMML 总数有误")
        displays=[t for t in main.iter(W+"tbl")
                  if any("SEQ CREq" in (n.text or "") for n in t.iter(W+"instrText"))]
        expect(len(displays)==4 and all(len(t.findall(".//m:oMathPara/m:oMath",NS))==1
                                       for t in displays),"四个编号独立公式未保持独立数学段落")
        # Word canonicalizes a stand-alone symbol in a table cell to oMathPara.
        # Count the six unnumbered symbols separately from the six in running text.
        expect(sum(len(list(p.iter(M+"oMath"))) for p in main.findall("w:body/w:p",NS))==6
               and sum(len(list(t.iter(M+"oMath"))) for t in main.iter(W+"tbl") if t not in displays)==6,
               "正文或符号表的行内数学对象数量变化")
        expect(sum("SEQ CRTab" in (n.text or "") for n in main.iter(W+"instrText"))==9,"表格题注编号数量有误")
        expect(len(list(main.iter(W+"footnoteReference")))==1,"脚注锚点有误")
        expect(len(list(main.iter(W+"drawing")))==5,"院标或四张原图有误")
        expect("学位类别" in plain(main),"硕士类别缺失")
        source=next(t for t in old.iter(W+"tbl") if len(t.findall(W+"tr"))==73)
        rows=original_cells(source)
        split=[original_cells(t) for t in main.iter(W+"tbl") if original_cells(t) and original_cells(t)[0]==rows[0]]
        expect(len(split)>=2,"未找到两个或更多的连续表段")
        got=[r for piece in split for r in piece[1:]]
        expect(got==rows[1:] and len(got)==72,"附录数据、单位或顺序与原件不同")
        texts=[plain(p) for p in main.iter(W+"p")]
        expect(sum("表A.1（续）" in norm(t) for t in texts)==len(split)-1,"续表号不匹配")
        numbers=[t for t in texts if "关键词：" in t]
        expect(any("纸桥，跨度，加劲布置，峰值荷载，失效模式，模拟数据" in n for n in numbers),"摘要 6 个关键词未完整保留")
        expect(any("纸桥；跨度；加劲布置；峰值荷载；失效模式；模拟数据" in n for n in numbers),"信息页关键词未保留")
        expect(len([r for r in data["checks"] if r["code"]=="placeholder"])==3,"原有待填项未保留")
        with PdfReader(pdf) as f:
            content=[norm(p.extract_text()) for p in f.pages]
            expect("硕士学位论文" in content[0] and "博士学位论文" not in "".join(content),"硕博联动错误")
            expect(any("N-80-01" in t for t in content) and any("X-120-08" in t for t in content),"PDF 首尾行缺失")
            expect(sum("（续）" in t for t in content)==len(split)-1,"PDF 续表数量有误")
        self.result(case,"6 章、3 附录、4 图、10 表、16 个公式、1 条脚注、28 条文献。独立比对 72 行。",
                    f"{len(data['pages'])} 页，原生公式 16 个，附录 72 条按原单元格完全一致，分段 {[len(t)-1 for t in split]}。",folder,data)
        return folder,data,docx

    def prepare(self):
        expect(sha(self.bridge)==BRIDGE_SHA,"请提供交接版本的虚构纸桥原稿，禁止用真实论文代替初验输入。")
        fixtures.generate(self.src,self.bridge)
        shutil.copyfile(self.bridge,self.src/"paper-bridge-full-validation.docx")
        self.raw_hash={f.name:sha(f) for f in self.src.iterdir()}
        self.summary["input_hashes"]=self.raw_hash
        guide=self.run("guide")
        expect(len(guide["degree"])==2 and len(guide["purpose"])==4,"首次引导不完整")
        if Path(self.cmd[0]).name.lower()=="crsri.exe" and (Path(self.cmd[0]).parent/"_internal").is_dir():
            # A missing disposable input exercises Chinese diagnostics before Word starts.
            job=self.out/"只读校验.job.json"
            save(job,dict(src=str(self.out/"缺少的构建副本.docx")))
            rejected=subprocess.run([self.cmd[0],"--word-worker",str(job)],capture_output=True,env=self.env,
                                    cwd=self.out,timeout=30,stdin=subprocess.DEVNULL)
            expect(rejected.returncode==1 and "同一个构建目录" in rejected.stderr.decode("utf8"),"后台错误未以 UTF-8 输出")
            self.record("后台错误回读","无效任务应拒绝且中文错误可读。","启动 Word 前拒绝，中文 UTF-8 原样回读。")
        doctor=self.run("doctor","--word")
        expect(all(v=="通过" for v in doctor["checks"].values()),"环境自检未通过")
        self.summary.update(version=guide["version"],environment=doctor)
        self.record("自检和引导","两种学位、四种用途。真实 Word 输出一页。",str(doctor["checks"]))
        no_decision=self.run("init",self.out/"没有学位",allowed=(1,))
        expect("error" in no_decision and not (self.out/"没有学位").exists(),"擅自推断了学位或用途")

    def masters(self):
        case=self.new("01 硕士纸桥","master","layout","paper-bridge-full-validation.docx")
        d,data,sample=self.bridge_check(case)
        check=self.run("verify",d)
        expect(not check["failed"],"基准成品复核未通过")
        broken=self.new("03 故障恢复","master","layout","纸桥-打乱层级编号与续表.docx")
        fd,report,docx=self.bridge_check(broken)
        expect(any(m.get("rows")==42 for m in report["moves"]),"旧续表未在复核重复表头后并入")
        expect([o["number"] for o in report["objects"]]==[o["number"] for o in data["objects"]],"恢复后的对象编号不一致")
        master_body=[plain(p) for p in root_xml(sample).iter(W+"p") if p.find("w:pPr/w:pStyle[@w:val='CRText']",NS) is not None]
        new_body=[plain(p) for p in root_xml(docx).iter(W+"p") if p.find("w:pPr/w:pStyle[@w:val='CRText']",NS) is not None]
        expect(master_body==new_body and len(master_body)>40,"重排后正文不同")
        self.record("故障恢复对照","编号和正文恢复至未损坏基线。",f"{len(new_body)} 段正文逐字相同，手拆的后 42 条记录正确接回。")
        rebuilt=self.out/"11 冷重建"
        self.run("resume",rebuilt,d/data["files"]["rebuild"])
        cd,repeated,cold_doc=self.bridge_check(rebuilt)
        expect(repeated["statistics"]==data["statistics"] and repeated["bindings"]==data["bindings"],"冷重建数据和绑定不一致")
        expect(plain(root_xml(cold_doc))==plain(root_xml(sample)),"冷重建可见原文有差异")
        expect(load(d/"逐页复核清单.json")["edition"]!=load(cd/"逐页复核清单.json")["edition"],"不同轮次不应共用复核记录")
        self.record("重建对照","独立解包再次制作，不依赖原始路径。","可见文字、清点和引用绑定一致。")
        return d,sample

    def doctorate(self):
        case=self.new("02 博士答辩","doctor","defense","博士虚构原稿.docx")
        self.run("meta",case,"--file",self.src/"博士确认信息.json")
        d,data,docx,pdf=self.build(case)
        xml=root_xml(docx)
        text=plain(xml)
        expect("学位类别" not in text and "硕士" not in text,"博士稿残留硕士专属文字")
        expected=["顾云岑","Doctor of Engineering","沈溪禾","江砚秋","8.70 与 8.90","☑一年","35","2031","2028",
                  "论文提交日期：2026 年 9 月 15 日","论文答辩日期：2026 年 11 月 20 日","授予单位和日期：长江科学院　2026 年 12 月 10 日"]
        for s in expected:
            expect(norm(s) in norm(text),"博士字段缺 "+s)
        expect(len(list(xml.iter(W+"vMerge")))==6,"合并关系未保留")
        expect(any(r["code"]=="purpose.defense" for r in data["checks"]),"缺答辩用途提示")
        with PdfReader(pdf) as f:
            whole="".join(norm(p.extract_text()) for p in f.pages)
            expect("博士学位论文" in whole and "硕士" not in whole and "DoctorofEngineering" in whole,"博士页面联动错误")
            expect("攻读博士学位期间所取得的研究成果" in whole,"成果页未联动")
        self.result(case,"博士专属页、双导师、三日期、跨行合并、独立权限、不同数值均保留。","DOCX 与 PDF 均已核对，合并单元格标记 6 个，旧硕士栏和标题无残留。",d,data)
        return d

    def choices(self):
        for i,action,value,target in [(4,"reject","11.20",1),(5,"accept","11.80",0)]:
            case=self.new(f"0{i} 版本与"+("拒绝修订" if i==4 else "接受修订"),"master","defense",
                          "博士虚构原稿.docx","候选乙-修订与重号.docx")
            data=self.run("brief",case,allowed=(2,))
            expect([r["code"] for r in data["required"]]==["version"],"未按依赖顺序确认版本")
            expect(len(load(case/"inventory.json")["inventory"])==2,"未独立清点所有候选稿")
            q=find_question(data,"version")
            sid=next(k for k,v in q["options"].items() if "候选乙" in v)
            self.run("answer",case,q["key"],sid)
            data=self.run("brief",case,allowed=(2,))
            qr=find_question(data,"revision")
            qc=find_question(data,"comment")
            expect("11.20" in qr["evidence"][0]["before"] and "11.80" in qr["evidence"][0]["after"],"缺修订前后依据")
            expect("请核对所指表格" in qc["evidence"][0]["text"],"批注提取有误")
            self.run("answer",case,qr["key"],action)
            self.run("answer",case,qc["key"],"omit")
            data=self.run("brief",case)
            q=find_question(data,"ambiguous")
            expect(not data["hold"] and "数据见表" in str(q["context"]),"歧义不能阻断其他工作")
            self.run("answer",case,q["key"],[k for k in q["options"] if k!="literal"][target])
            remember=self.run("brief",case)
            expect(not any(r["key"] for r in remember["required"]),"未复用已有决定")
            d,report,docx,pdf=self.build(case)
            raw=plain(root_xml(docx))
            expect(value in raw and ("11.20" if i==5 else "11.80") not in raw,"修订选择未执行")
            expect("数据见表1."+str(target+1) in norm(raw),"同号表绑定错位")
            expect(not report["word"]["comments"] and not report["word"]["revisions"],"排版稿仍有批注或修订")
            self.result(case,"先问版本，再问修订与批注，最后定位同号表。",f"采用 {value}，引用表 1.{target+1}，批注及修订清零。",d,report)

    def multi(self):
        case=self.new("06 多稿同号","master","layout","上段独立稿.docx","下段独立稿.docx",role="part")
        question=find_question(self.run("brief",case,allowed=(2,)),"order")
        ids=list(reversed(question["options"]))
        self.run("answer",case,question["key"],",".join(ids))
        d,data,docx,pdf=self.build(case)
        expect([r["display"] for r in data["bindings"]]==["1.1","[1]","2.1","[2]"],"同号引用未重新定位")
        for b in data["bindings"]:
            expect(all(t.split("_")[0]==b["id"].split("_")[0] for t in b["targets"]),"不同原稿引用串号")
        expect(data["bindings"][0]["id"].startswith(ids[0]),"稿件顺序未执行")
        self.result(case,"两个图 1、两个 [1] 按稿件绑定，倒排来源。","下段在前，上段在后，图和文献均指向本稿目标。",d,data)

    def privacy(self):
        for yes,name in [(False,"07 匿名缺依据"),(True,"08 匿名虚构依据")]:
            case=self.new(name,"doctor","anonymous","博士虚构原稿.docx")
            self.run("meta",case,"--file",self.src/"博士确认信息.json")
            words=["顾云岑","江砚秋","沈溪禾","BTEST2026008","GU Yuncen","JIANG Yanqiu","SHEN Xihe","演示水工研究所"]
            if yes:
                r=self.run("add",case,self.src/"匿名测试依据.txt","--role","policy")
                source=r["sources"][-1]["id"]
                policy=dict(source=source,basis="仅为初验设计的虚构规定第 1–2 条，不代表学院要求",confirmed=True,
                            omit=["identity","committee","signatures","acknowledgments","results","back"],terms=words)
                save(case/"测试选择.json",policy)
                self.run("policy",case,case/"测试选择.json")
            d,data,docx,pdf=self.build(case,expect_failure=not yes)
            text=plain(root_xml(docx))
            if yes:
                with PdfReader(pdf) as f:
                    text+=str(f.metadata)+"".join(p.extract_text() for p in f.pages)
                    expect(not f.metadata.get("/Author") and not f.root_object.get("/Metadata"),"未去除 PDF 作者属性")
                expect(not any(norm(w).lower() in norm(text).lower() for w in words+["致谢","攻读博士学位期间","独创性声明"]),"匿名稿仍含身份线索")
                expect(any(r["code"]=="privacy.visual" and r["status"]=="skip" for r in data["checks"]),"不得自动认定人工匿名复核完成")
                self.result(case,"仅按虚构依据处理，元数据和姓名清除，保留人工复核提示。","指定身份词在两类成稿中未检出，未冒充正式送审结论。",d,data)
            else:
                expect("不得送审" in data["files"]["docx"] and "顾云岑" in text,"无依据的匿名处置不符合要求")
                expect(any(x["code"]=="privacy" and x["blocking"] for x in data["checks"]),"无依据未阻断")
                self.result(case,"预期命中姓名并阻断，无依据不能送审。","身份检查触发，仅生成带不得送审标记的内部预览。",d,data)

    def no_cover(self):
        case=self.new("12 匿名首页即摘要","doctor","anonymous","博士虚构原稿.docx")
        self.run("meta",case,"--file",self.src/"博士确认信息.json")
        source=self.run("add",case,self.src/"匿名测试依据.txt","--role","policy")["sources"][-1]["id"]
        policy=dict(source=source,basis="虚构测试条款第 1–3 条，仅校验无单面前页的版式",confirmed=True,
                    omit=["cover","titlepages","identity","committee","signatures","acknowledgments","results","back"],
                    terms=["顾云岑","BTEST2026008","江砚秋","沈溪禾","演示水工研究所"])
        save(case/"测试选择.json",policy)
        self.run("policy",case,case/"测试选择.json")
        d,data,docx,pdf=self.build(case)
        with PdfReader(pdf) as f:
            first=norm(f.pages[0].extract_text())
            expect("摘要" in first and "顾云岑" not in first and "窄槽水位记录的分段归档" not in first,"首页不符合范围")
        expect(data["pages"][0]["label"]=="I" and data["pages"][0]["kind"]=="abstract","第一页不是中文摘要 I")
        for ext in ("md","html"):
            note=(d/("核查报告."+ext)).read_text("utf8")
            expect("第 1 页中文摘要起双面" in note and "1–0 页" not in note,"无单面前页时的印制范围错误")
        self.result(case,"专门虚构条款要求从中文摘要开始，全篇双面。","PDF 首页为摘要 I，两类报告无倒置单面页码。",d,data)

    def extras(self):
        case=self.new("09 存档整页","doctor","archive","博士虚构原稿.docx")
        self.run("meta",case,"--file",self.src/"博士确认信息.json")
        self.run("add",case,self.src/"声明测试整页.png","--role","declaration")
        self.run("add",case,self.src/"授权测试整页.pdf","--role","authorization")
        d,a,docx,pdf=self.build(case)
        expect(len(load(d/"evidence/proof.json")["signed"])==2,"整页图像导入失败")
        expect(any(r["code"]=="purpose.archive" for r in a["checks"]),"缺存档说明")
        expect(a["pages"][4]["images"] and a["pages"][5]["images"],"指定整页缺失")
        self.result(case,"按类型导入虚构 PNG 与单页 PDF。","两张无签名测试整页按指定位置呈现，未验证真实签章。",d,a)
        case=self.new("10 单元格和脚注","master","layout","单元格与脚注引文.docx")
        d,a,docx,pdf=self.build(case)
        expect([i["display"] for i in a["bindings"] if i["kind"]=="reference"]==["[1]","[2]","[3]。"],"跨正文、表内、脚注首引次序错误")
        with ZipFile(docx) as z:
            expect("文献[1]" in plain(ET.fromstring(z.read("word/footnotes.xml"))),"脚注内引文未更新")
        self.result(case,"先脚注 [9]，再表格 [3]，最后正文句后 [2]。","显示为脚注 [1]、单元格 [2]、正文句前 [3]。",d,a)

    def controls(self,d,sample):
        faults=self.out/"12 负向对照"
        for path,expected in make_controls(sample,faults):
            check=self.run("verify",d,"--docx",path,allowed=(1,))
            save(path.with_suffix(".json"),check)
            codes=sorted({i["code"] for i in check["checks"] if i["status"]=="fail" and i["code"] not in ("external","fingerprint")})
            expect(check["failed"] and expected in codes,f"{path.name} 缺特定报警 {expected}，实得 {codes}")
            self.record(path.stem,"应由 "+expected+" 检出，不能仅靠文件指纹。","、".join(codes),control=True)
        bogus=faults/"失配目检.json"
        save(bogus,dict(edition="another-build",reviewer="AI",pages=[dict(n=1,status="pass",note="不属于本版")]))
        reject=self.run("review",d,"--file",bogus,allowed=(1,))
        expect("不属于本轮" in reject["error"],"错误导入旧版目检")
        expect(not self.run("verify",d)["failed"],"干净基线回读失败")
        self.record("跨版复核隔离","拒绝导入其他版本观察。","拒绝后清洁成品仍能复核。",control=True)

    def main(self):
        self.prepare()
        main,sample=self.masters()
        self.doctorate()
        self.choices()
        self.multi()
        self.privacy()
        self.extras()
        self.no_cover()
        self.controls(main,sample)
        expect(sha(self.bridge)==BRIDGE_SHA,"外部纸桥原稿发生改变")
        expect({f.name:sha(f) for f in self.src.iterdir()}==self.raw_hash,"任一测试材料发生改变")
        self.record("原稿保护","全部输入 SHA-256 保持原值。",f"外部原稿与 {len(self.raw_hash)} 份本地测试材料前后指纹一致。")
        self.summary["completed"]=True
        self.summary["finished"]=datetime.datetime.now().astimezone().isoformat()
        self.stamp()


def main():
    parser=argparse.ArgumentParser()
    parser.add_argument("--tool",type=Path,help="完整解压目录中的 crsri.exe，缺省用本项目源码")
    parser.add_argument("--bridge",required=True,type=Path,help="指定交接版本纸桥虚构长稿")
    parser.add_argument("--out",required=True,type=Path,help="全新初验目录")
    args=parser.parse_args()
    suite=Suite(args.tool,args.out,args.bridge)
    try:
        suite.main()
    except BaseException:
        suite.summary["interrupted"]=suite.shorten(traceback.format_exc())
        suite.stamp()
        raise


if __name__=="__main__":
    main()
