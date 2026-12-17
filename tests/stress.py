"""Local destructive controls on disposable copies and real end-to-end Word tests.

Run with a new output directory. All automatic checks are deliberately separate
from actual visual review. No positive page observation is created here.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import subprocess
import sys
import time
import traceback
import unicodedata
from pathlib import Path
from zipfile import ZipFile

from lxml import etree as ET
import pypdfium2 as pdfium
from pypdf import PdfReader
from tests.fixtures import W,M,NS,plain,rewrite
from tests.stress_inputs import long_book,merged_book,long_fields,rich_book,math_book,anonymous_book
from tests.stress_matrix import matrix_book
from tests.stress_faults import controls

ROOT=Path(__file__).resolve().parents[1]
TABLES=("grouped","wide","compact","wrapped","huge")
ANON=("anon-clean","anon-metadata","anon-body","anon-pixels")
NAMES=("rich","math","large",*TABLES,"huge-keep","title",*ANON,"matrix","长稿")


def require(condition,detail):
    if not condition:
        raise AssertionError(detail)


def read(path):
    return json.loads(path.read_text("utf-8-sig"))


def save(path,data):
    path.write_text(json.dumps(data,ensure_ascii=False,indent=2),encoding="utf-8")


def sha(path):
    with path.open("rb") as stream:
        return hashlib.file_digest(stream,"sha256").hexdigest()


def simple(s):
    return re.sub(r"\s+","",unicodedata.normalize("NFKC",s)).replace("−","-").replace("‐","-")


def make_inputs(folder):
    folder.mkdir(exist_ok=False,parents=True)
    for name in TABLES:
        merged_book(folder/name,name)
    long_fields(folder/"title")
    rich_book(folder/"rich")
    math_book(folder/"math")
    math_book(folder/"large",True)
    for name in ANON:
        anonymous_book(folder/name,name[5:])
    matrix_book(folder/"matrix")
    long_book(folder/"长稿")


def pdf_pages(path,*,keep_lines=False):
    with pdfium.PdfDocument(path) as document:
        result=[]
        for page in document:
            tp=page.get_textpage()
            try:
                w,h=page.get_size()
                body=tp.get_text_bounded(0,66,w,h-66)
                result.append("\n".join(map(simple,body.splitlines())) if keep_lines else simple(body))
            finally:
                tp.close()
                page.close()
        return result


def word_body(path):
    with ZipFile(path) as z:
        require(not z.testzip(),"无法回读 Word")
        return ET.fromstring(z.read("word/document.xml")).find(W+"body")


def cells(tbl):
    return [[plain(c) for c in r.findall(W+"tc")] for r in tbl.findall(W+"tr")]


def check_output(name,folder,source):
    """Use source-time fixtures and output XML directly, without the engine's ledger."""
    report=read(folder/"audit.json")
    expected=read(source/"预期.json")
    path=folder/report["files"]["docx"]
    pdf=folder/report["files"]["pdf"]
    body=word_body(path)
    tables=[cells(t) for t in body.findall(W+"tbl")]
    paras=body.findall(W+"p")
    lines=[plain(p) for p in paras]
    with ZipFile(path) as archive:
        hashes=[hashlib.sha256(archive.read(n)).hexdigest() for n in archive.namelist() if n.startswith("word/media/")]
    require(all(key in hashes for key in expected.get("pictures",[])),"原图字节不一致")
    pages=pdf_pages(pdf)
    require(len(pages)==len(report["pages"])==report["word"]["pages"],"页面数不一致")
    with PdfReader(pdf) as reader:
        require(len(reader.pages)==len(pages) and reader.outline,"另一 PDF 解析器未读到完整页面和书签")
    with ZipFile(folder/report["files"]["rebuild"]) as archive:
        require(not archive.testzip(),"私有包损坏")
        require(any(hashlib.sha256(archive.read(n)).hexdigest()==expected["original_sha256"] for n in archive.namelist()),
                "私有包未包含未改动原件")
    result=dict(pages=len(pages),pictures=len(expected.get("pictures",[])))
    visible="".join(pages)
    if name in TABLES or name=="huge-keep":
        segments=[rows for rows in tables if rows and rows[0][0]=="分组"]
        require(segments and all(rows[:2]==segments[0][:2] for rows in segments),"两层表头不同")
        records=[row[1:] for rows in segments for row in rows[2:]]
        require(records==expected["records"],"合并表读数、顺序、单位或行数有变化")
        require(visible.count("表1.1(续)")==len(segments)-1,"续表次数不符")
        require("以上记录全部为虚构数据" in visible,"表注缺失")
        for row in records:
            require(simple(row[0]) in visible,"PDF 中缺记录 "+row[0])
        boundaries=[len(rows)-2 for rows in segments]
        if expected["group"]==5:
            require(all(n%5==0 for n in boundaries),"分组被腰斩")
        if name=="huge":
            require(len(segments)>=2 and all(rows[2][0]=="G1" for rows in segments),"续表没有重列获准组名")
        if name=="huge-keep":
            require(len(segments)==1 and sum(r[0]=="G1" for r in segments[0])==1,"未获准重列组名时破坏了原组")
        result.update(records=len(records),segments=boundaries)
    if name=="长稿":
        original=word_body(source/"原稿.docx")
        sections=[simple(plain(p)) for p in original.findall(W+"p")
                  if p.find('w:pPr/w:pStyle[@w:val="Heading2"]',NS) is not None]
        actual=[simple(line) for line in lines if re.fullmatch(r"\d+\.\d+\s+[\u4e00-\u9fff]+",line)]
        toc=[simple(plain(p)) for p in paras if p.find('w:pPr/w:pStyle[@w:val="TOC2"]',NS) is not None]
        require(len(sections)==expected["headings"] and sections==actual,"二级标题遗漏或顺序不符")
        require(len(toc)==len(sections) and all(re.fullmatch(re.escape(s)+r"\d+",t) for s,t in zip(sections,toc)),
                "目录二级标题与原稿或页码不匹配")
        data=[p for p in paras if re.match(r"^D\d{2}S\d{2}P\d{2}",plain(p))]
        require([plain(p) for p in data]==expected["paragraphs"],"长正文逐字比对失败")
        require(all(p.find('.//w:vertAlign[@w:val="superscript"]',NS) is not None for p in data),"面积单位丢上标")
        records=[row for rows in tables for row in rows if re.fullmatch(r"C\d{2}G\d{2}|Z\d{5}",row[0])]
        require(records==expected["records"],"短表或长表与生成时独立记录不一致")
        per_page=[re.findall(r"Z\d{5}",page) for page in pages if re.search(r"Z\d{5}",page)]
        require([key for row in per_page for key in row]==[r[0] for r in records if r[0].startswith("Z")],
                "PDF 附录数据跨页遗漏、重复或错序")
        require(all(len(part)>=20 for part in per_page[1:-1]),"连续的等高数据行之间有近乎空白的续表页")
        ordered=re.findall(r"D\d{2}S\d{2}P\d{2}",visible)
        require(ordered==[p[:9] for p in expected["paragraphs"]],"PDF 段首定位丢失或错序")
        require(all(simple(line) in visible for line in expected["paragraphs"]),"PDF 原句、读数或段尾码缺失")
        pattern=r"[+\-]\d+\.\d{4}mm"
        amounts=re.findall(pattern,simple("".join(expected["paragraphs"])))
        seen=re.findall(pattern,"\n".join(pdf_pages(pdf,keep_lines=True)))
        require(len(amounts)==len(data) and seen==amounts,"正负号、数值或单位分行，或读数次序不符")
        result.update(signed_values=len(amounts),negative_values=sum(x.startswith("-") for x in amounts))
        result.update(paragraphs=len(data),characters=sum(map(len,expected["paragraphs"])),records=len(records),
                      sections=len(actual),toc_sections=len(toc),superscript=len(data),appendix_rows=list(map(len,per_page)))
    if name=="matrix":
        records=[p for p in paras if re.match(r"^R\d{4}｜",plain(p))]
        require([plain(p) for p in records]==expected["lines"],"多层域、字符或受控段落变化")
        require([t for t in tables if t and t[0][0].startswith("T")]==expected["tables"],"包装行遗漏或顺序变化")
        require(report["statistics"]["data_rows"]==list(map(len,expected["tables"])),"将首条数据误计为表头")
        require(not any(t.findall("w:tr/w:trPr/w:tblHeader",NS) for t in body.findall(W+"tbl")
                        if plain(t).startswith("T")),"将无表头记录设为重复标题行")
        indices=[plain(n.getparent().getparent()) for p in records for n in p.iter(W+"vertAlign") if n.get(W+"val")=="subscript"]
        require(indices==expected["indices"],"继承的下标不完整")
        require(sum(p.find("w:pPr/w:numPr",NS) is not None for p in records)==expected["lists"],"编号定义缺失")
        require(all(simple(s) in visible for s in expected["lines"]),"PDF 混排正文内容缺失")
        result.update(paragraphs=len(records),records=sum(len(t) for t in expected["tables"]),
                      indices=len(indices),lists=expected["lists"])
    if name=="title":
        require(simple(expected["title"]) in pages[0] and simple(expected["title"]) in pages[1],"封面或书脊题名缺失")
        require(simple(expected["title_en"]) in pages[2] and simple(expected["title_en"]) in pages[3],"英文长题名漏排")
        require("答辩委员会成员" in pages[2] and "Wuhan" in pages[3],"中英文题名页溢出")
        require(any(r["code"]=="title" and r["blocking"] for r in report["checks"]),"题名超长缺提醒")
    if "equations" in expected:
        require(len(list(body.iter(M+"oMath")))==expected["equations"],"可编辑数学对象数量变化")
        require(len(body.findall(".//m:oMathPara/m:oMath",NS))==expected["equations"],"独立数学段落变成行内表达式")
        require(sum("SEQ CREq" in (n.text or "") for n in body.iter(W+"instrText"))==expected["equations"],
                "可更新的独立公式编号缺失")
        result["equations"]=expected["equations"]
        if name=="math":
            require(all(next(body.iter(M+tag),None) is not None for tag in ("rad","m","f","nary","sSubSup")),"数学运算结构被扁平化")
        if name in ("math","large"):
            with pdfium.PdfDocument(pdf) as doc:
                edge=""
                for pg in doc:
                    tp=pg.get_textpage()
                    edge+=simple(tp.get_text_bounded(485,66,530,775))
                    tp.close()
                    pg.close()
            require(all(f"(1.{i})" in edge for i in range(1,5)),"数学编号没有落在右侧")
    if "refs" in expected:
        refs=[int(m[1]) for line in lines if (m:=re.match(r"^\[\d+\].*虚构档案集 R(\d{4})",line))]
        require(refs==expected["refs"],"按原标签读取的实际文献首引次序不符")
        result["refs"]=len(refs)
    if name=="rich":
        require(any("仪表 8.50 mm、读数代表 8.5%，区间 [4,5]，数组 a[5]。" in s for s in lines),"普通数字被改写")
        require(any("第 1.1 节" in s for s in lines),"节号没有随章节更新")
        note=next(p for p in paras if "折行终点" in plain(p))
        require(all(note.find(".//w:"+tag,NS) is not None for tag in ("tab","br","footnoteReference")),"同 run 的尾部对象丢失")
        require(all(t in visible for t in ("脚注列表项甲","脚注列表项乙","二次记录","折行终点")),"脚注或列表未在 PDF 中出现")
        with ZipFile(path) as archive:
            require(b"example.invalid/records" in archive.read("word/_rels/document.xml.rels"),"外部链接丢失")
    if name in ANON:
        require(report["blocked"] and "不得送审" in report["status"] and
                all("不得送审" in report["files"][k] for k in ("docx","pdf")),"未完成 AI 匿名检查的预览缺少标识")
        if name=="anon-clean":
            require(any(r["code"]=="demo" and not r["blocking"] for r in report["checks"])
                    and all("仅供演示" in (folder/("核查报告."+ext)).read_text("utf8") for ext in ("md","html")),
                    "测试用途说明缺失")
            require("顾云岑" not in visible and "BTEST2026008" not in visible and
                    "顾云岑" not in ET.tostring(body,encoding="unicode"),"匿名清洁对照残留身份")
    return result


class Trial:
    def __init__(self,out,tool,fixtures):
        self.out=out.resolve()
        require(not self.out.exists() or not any(self.out.iterdir()),"输出目录必须全新")
        self.out.mkdir(parents=True,exist_ok=True)
        self.inputs=fixtures.resolve() if fixtures else self.out/"输入"
        if not fixtures:
            make_inputs(self.inputs)
        self.cmd=[str(tool.resolve())] if tool else [sys.executable,"-B","-X","utf8","-m","crsri"]
        self.env=dict(os.environ,PYTHONNOUSERSITE="1")
        self.env.pop("PYTHONHOME",None)
        if tool:
            self.env.pop("PYTHONPATH",None)
        else:
            self.env["PYTHONPATH"]=str(ROOT)
        self.outputs={}
        self.results=dict(completed=False,cases=[],controls=[],calls=[],errors=[])
        self.record=self.out/"暴测实录.json"

    def call(self,*args,allowed=(0,)):
        start=time.monotonic()
        call=subprocess.run([*self.cmd,"--json",*map(str,args)],cwd=self.out,env=self.env,
                            stdout=subprocess.PIPE,stderr=subprocess.PIPE,text=True,encoding="utf8")
        self.results["calls"].append(dict(cmd=args[0],rc=call.returncode,seconds=round(time.monotonic()-start,2)))
        require(call.returncode in allowed,(args[0],call.returncode,call.stdout[:900],call.stderr[-500:]))
        return json.loads(call.stdout)

    def handle(self,name):
        case=self.out/name
        source=self.inputs/("huge" if name=="huge-keep" else name)
        manifest=read(source/"预期.json")
        require(sha(source/"原稿.docx")==manifest["original_sha256"],"输入与独立预期不符")
        self.call("init",case,"--degree","doctor","--purpose","anonymous" if name in ANON else "layout")
        self.call("add",case,source/"原稿.docx")
        self.call("meta",case,"--file",source/"资料.json")
        if name in ANON:
            reg=self.call("add",case,source/"匿名试验依据.txt","--role","policy")
            policy=dict(source=reg["sources"][-1]["id"],confirmed=True,basis="内部虚构测试依据全文",
                        omit=["cover","titlepages","identity","committee","signatures","acknowledgments","results","back"],
                        terms=["顾云岑","BTEST2026008","江砚秋","沈溪禾"])
            save(case/"匿名范围.json",policy)
            self.call("policy",case,case/"匿名范围.json")
        brief=self.call("brief",case)
        answers=[]
        if name in ("huge","huge-keep","rich"):
            questions=[r for r in brief["required"] if r.get("key")]
            require(len(questions)==(2 if name=="rich" else 1),f"选择题数不符 {questions}")
            for item in questions:
                if name=="rich":
                    require("literal" in item["options"] and item["code"]=="ambiguous","区间与数组未询问")
                    value="literal"
                else:
                    require(item["code"]=="table.group","整组合并应询问")
                    value="repeat" if name=="huge" else "keep"
                self.call("answer",case,item["key"],value)
                answers.append(value)
            brief=self.call("brief",case)
        require(not brief["hold"] and not any(r.get("key") for r in brief["required"]),"仍有未处理的前置选择")
        built=self.call("build",case,allowed=(0,1))
        require(built.get("build") and "docx" in built.get("files",{}) and "pdf" in built["files"],str(built)[:480])
        folder=Path(built["build"])
        report=read(folder/"audit.json")
        codes=[item["code"] for item in report["checks"] if item["status"]=="fail"]
        expected={"anon-metadata":["anonymous.docx"],"anon-body":["anonymous.docx","privacy.body"],
                  "huge-keep":["table.merge","continuation"],"anon-pixels":["privacy.ocr"]}.get(name)
        if expected:
            require(set(expected)==set(codes) and built["failed"],f"预设故障应为 {expected}，实际为 {codes}")
        else:
            require(not codes and not built["failed"],f"出现意外错误 {built.get('issues')}")
        require(not report["visual"]["seen"] and not report["visual"]["complete"] and report["blocked"],
                "未目检的页面被当作完成")
        require(built["pending_count"]>0,"未目检时仍应有待完成项")
        review=self.call("review",case)
        require(not review["review_complete"] and "ready" not in review and len(review["pending"])==len(report["pages"]),
                "缺少 AI 逐页核验或复核进度给出了交付结论")
        check=self.call("verify",case,allowed=(0,1,2))
        require(not check["ready"] and check["blocked"] and check["files"]==built["files"],"交付状态或链接错误")
        require(not any(r["code"]=="fingerprint" and r["status"]=="fail" for r in check["checks"]),"基线文件不完整")
        if not expected:
            require(not check["failed"],"独立复测异常")
        details=check_output(name,folder,source)
        require(sha(source/"原稿.docx")==manifest["original_sha256"],"未保护输入")
        for path,code in report["fingerprints"].items():
            require(sha(folder/path)==code,"输出校验失败 "+path)
        self.outputs[name]={k:folder/v for k,v in report["files"].items()}
        result=dict(name=name,build=folder.relative_to(self.out).as_posix(),source_sha256=manifest["original_sha256"],
                    decisions=answers,expected_block=expected,detected=codes,iterations=len(report["iterations"]),
                    **details)
        self.results["cases"].append(result)
        print(name,details,"预期阻断" if expected else "自动对照通过",flush=True)

    def run(self,names):
        self.results["version"]=self.call("guide")["version"]
        for name in names:
            try:
                self.handle(name)
            except Exception:
                msg=traceback.format_exc()
                self.results["errors"].append(dict(name=name,detail=msg))
                print(name,msg[-550:],flush=True)
            save(self.record,self.results)
        if all(n in self.outputs for n in ("rich","huge","anon-clean")):
            for name,copy,expected in controls(self.outputs,self.out/"故障对照"):
                result=self.call("verify",self.out/name,"--"+copy.suffix[1:],copy,allowed=(0,1,2))
                failed=[r["code"] for r in result["checks"] if r["status"]=="fail"]
                ok=expected in failed and not result["ready"]
                self.results["controls"].append(dict(name=copy.name,expected=expected,codes=failed,ok=ok))
                if not ok:
                    self.results["errors"].append(dict(name=copy.name,detail="未定位到 "+expected))
                save(self.record,self.results)
            for name in ("rich","huge","anon-clean"):
                require(not self.call("verify",self.out/name,allowed=(0,2))["failed"],"故障副本干扰了基线")
        self.results["total_pages"]=sum(item["pages"] for item in self.results["cases"])
        self.results["completed"]=not self.results["errors"] and len(names)==len(self.results["cases"])
        save(self.record,self.results)
        print("实测",len(self.results["cases"]),"篇",self.results["total_pages"],"页，",
              len(self.results["controls"]),"份故障对照，",len(self.results["errors"]),"项异常",flush=True)
        require(self.results["completed"],"存在异常，见暴测实录.json")


if __name__=="__main__":
    parser=argparse.ArgumentParser()
    parser.add_argument("--tool",type=Path)
    parser.add_argument("--out",required=True,type=Path)
    parser.add_argument("--fixtures",type=Path)
    parser.add_argument("--only",choices=NAMES,nargs="+")
    options=parser.parse_args()
    Trial(options.out,options.tool,options.fixtures).run(options.only or NAMES)
