"""Run Microsoft Word in a separate process. Only formatted, inert DOCX copies reach COM."""
from __future__ import annotations

import argparse
import bisect
from copy import deepcopy
from zipfile import ZipFile, ZIP_DEFLATED
import gc
import importlib.metadata as md
import importlib.util
import json
import os
import platform
import re
import subprocess
import sys
import tempfile
import time
import traceback
from pathlib import Path

from .common import DATA, ProjectError, inside, read_json, save_json
from .ooxml import W, M, NS, dump, local, math_signature, relationships, safe_zip, xml
from .rules import institute


def guard(path):
    """Deny live content in the disposable package before starting Office."""
    files=safe_zip(path)
    if not path.name.endswith(".docx") or "word/document.xml" not in files:
        raise ProjectError("Word 后端仅接受本工具生成的 DOCX。")
    for name,data in files.items():
        if any(bad in name.lower() for bad in ("vbaproject","/activex/","/embeddings/","attachedtemplate")):
            raise ProjectError("生成文件中出现了未授权的活动部件。")
        if name.endswith(".rels"):
            for rel in xml(data):
                if rel.get("TargetMode")=="External":
                    if (not rel.get("Type","").endswith("/hyperlink") or
                            not re.match(r"^(?:https?://|mailto:)",rel.get("Target",""),re.I)):
                        raise ProjectError("不向 Word 传递活动外部链接。")
        elif name.startswith("word/") and name.endswith(".xml"):
            node=xml(data)
            for el in node.iter():
                if el.tag in (W+"altChunk",W+"object",W+"fldSimple",W+"subDoc",W+"attachedTemplate"):
                    raise ProjectError("副本含有不受支持的活动对象。")
                if el.tag==W+"instrText" and not re.match(r"^\s*(?:TOC|REF|PAGE|PAGEREF|SEQ|HYPERLINK)\b",el.text or "",re.I):
                    raise ProjectError("生成文件含有未经许可的域。")


def restore_expressions(before,after):
    """Keep Word's populated field results, restoring each author OMML subtree.

    Word 2024 stores a math U+2212 as ASCII hyphen on SaveAs. Pair only like
    expressions in document order. If Word changed the structure, stop and report.
    """
    a=safe_zip(before)
    b=safe_zip(after)
    restored=0
    for part in ("word/document.xml","word/footnotes.xml"):
        if part not in a:
            continue
        if part not in b:
            raise ProjectError("Word 另存丢失部件 "+part)
        old,new=xml(a[part]),xml(b[part])
        m1=list(old.iter(M+"oMath"))
        m2=list(new.iter(M+"oMath"))
        if len(m1)!=len(m2):
            raise ProjectError("Word 另存前后数学对象数量不一致。")
        for i,(src,dst) in enumerate(zip(m1,m2),1):
            before_sig,after_sig=math_signature(src),math_signature(dst)
            if before_sig.replace("−","-")!=after_sig.replace("−","-"):
                raise ProjectError(f"Word 另存后 {part} 第 {i} 个公式结构变化，无法按原位还原。")
            if before_sig!=after_sig:
                restored+=1
            dst.getparent().replace(dst,deepcopy(src))
        if m1:
            b[part]=dump(new)
    for part in ("docProps/core.xml","docProps/app.xml"):
        if part not in b:
            continue
        root=xml(b[part])
        for node in root:
            if local(node) in ("creator","lastModifiedBy","Company","Manager","Template","keywords","title","subject","description"):
                node.text=""
        b[part]=dump(root)
    tmp=after.with_suffix(".restored")
    with ZipFile(tmp,"x",ZIP_DEFLATED) as z:
        for name,data in b.items():
            z.writestr(name,data)
    os.replace(tmp,after)
    return restored


def locate(doc,meta,keys):
    # Read physical and section-relative page boundaries once. Asking Word to
    # repaginate for each marker scales poorly on long manuscripts.
    pages=[]
    for i in range(1,meta["pages"]+1):
        r=doc.GoTo(1,1,i)
        start=int(r.Start)
        if (not pages or start>pages[-1][0]) and int(r.Information(3))==i:
            pages.append((start,i,int(r.Information(1))))
    starts=[p[0] for p in pages]
    meta["page_index"]=pages
    meta["locations"]={}
    if not pages:
        raise ProjectError("Word 未返回可用的起始页。")
    # GoTo can return the *first* cell of a multi-page vertical merge for
    # multiple consecutive pages. Query individual ranges only inside such gaps.
    gaps={p[1] for p,n in zip(pages,pages[1:]) if n[1]>p[1]+1}
    if pages[-1][1]<meta["pages"]:
        gaps.add(pages[-1][1])
    confirmed={}
    def actual(offset):
        point=doc.Range(offset,offset)
        physical=int(point.Information(3))
        relative=int(point.Information(1))
        existing=confirmed.get(physical)
        if existing is None or offset<existing[0]:
            confirmed[physical]=(offset,physical,relative)
        return (offset,physical,relative)
    marks=doc.Bookmarks
    for key in keys:
        try:
            rg=marks.Item(key).Range
        except Exception:
            if not marks.Exists(key):
                continue
            raise
        left,right=int(rg.Start),int(rg.End)
        a=pages[max(0,bisect.bisect_right(starts,left)-1)]
        b=pages[max(0,bisect.bisect_right(starts,max(left,right-1))-1)]
        if a[1] in gaps:
            a=actual(left)
        if b[1] in gaps:
            b=actual(max(left,right-1)) if right>left+1 else a
        meta["locations"][key]=[a[1],a[2],b[1]]
    known={p[1] for p in pages}
    meta["page_index"]=sorted(pages+[v for k,v in confirmed.items() if k not in known])


def _word_job(config):
    import pythoncom
    from win32com.client import DispatchEx
    import win32process
    pythoncom.CoInitialize()
    word=doc=None
    source=Path(config["src"])
    meta={}
    try:
        word=DispatchEx("Word.Application")
        word.Visible=False
        word.ScreenUpdating=False
        word.DisplayAlerts=0
        word.AutomationSecurity=3
        meta.update(version=word.Version,build=word.Build)
        try:
            meta["pid"]=win32process.GetWindowThreadProcessId(word.Hwnd)[1]
        except Exception:
            pass
        save_json(Path(config["log"]),dict(stage="启动",**meta))
        # Documents.Open(FileName, ConfirmConversions, ReadOnly, AddToRecentFiles)
        doc=word.Documents.Open(str(source),False,False,False)
        doc.TrackRevisions=False
        doc.ShowRevisions=False
        if doc.ReadOnly and config.get("save"):
            raise ProjectError("Word 以只读方式打开了构建副本，请检查是否被占用。")
        if config.get("save"):
            doc.RemovePersonalInformation=True
            doc.RemoveDateAndTime=True
            doc.EmbedTrueTypeFonts=False
        save_json(Path(config["log"]),dict(stage="打开",**meta))
        if config.get("update",True):
            doc.Repaginate()
            for _ in range(2):
                field_status=doc.Fields.Update()
                if doc.Footnotes.Count:
                    doc.StoryRanges.Item(2).Fields.Update()
                if field_status:
                    meta.setdefault("field_warnings",[]).append(int(field_status))
                for i in range(1,doc.TablesOfContents.Count+1):
                    doc.TablesOfContents.Item(i).Update()
                for i in range(1,doc.TablesOfFigures.Count+1):
                    doc.TablesOfFigures.Item(i).Update()
                doc.Repaginate()
            for i in range(1,doc.TablesOfContents.Count+1):
                doc.TablesOfContents.Item(i).UpdatePageNumbers()
            for i in range(1,doc.TablesOfFigures.Count+1):
                doc.TablesOfFigures.Item(i).UpdatePageNumbers()
            doc.Repaginate()
        meta.update(pages=int(doc.ComputeStatistics(2)),sections=int(doc.Sections.Count),
                    fields=int(doc.Fields.Count),tocs=int(doc.TablesOfContents.Count),
                    lists=int(doc.TablesOfFigures.Count),tables=int(doc.Tables.Count),
                    notes=int(doc.Footnotes.Count),math=int(doc.OMaths.Count),
                    comments=int(doc.Comments.Count),revisions=int(doc.Revisions.Count))
        if config.get("save"):
            # SaveAs2 to a new file. Do not add this private job to the recent files list.
            doc.SaveAs2(str(config["save"]),16,False,"",False)
            doc.Close(0)
            doc=None
            out=Path(config["save"])
            meta["math_restored"]=restore_expressions(source,out)
            doc=word.Documents.Open(str(out),False,True,False)
            doc.Repaginate()
            meta["reopened"]=True
            meta["pages"]=int(doc.ComputeStatistics(2))
        locate(doc,meta,config.get("marks",[]))
        save_json(Path(config["log"]),dict(stage="分页",**meta))
        if config.get("pdf"):
            doc.ExportAsFixedFormat(str(config["pdf"]),17,False,0,0,1,1,0,False,False,1,True,True,False)
        save_json(Path(config["log"]),dict(stage="完成",**meta))
    finally:
        try:
            if doc is not None:
                doc.Close(0)
        finally:
            if word is not None:
                word.Quit(0)
            doc=word=None
            gc.collect()
            pythoncom.CoUninitialize()


def render(src, target, pdf, marks=(), *, update=True, timeout=240, log=None):
    if sys.platform!="win32" or importlib.util.find_spec("win32com") is None:
        raise ProjectError("完整更新 Word 域及导出 PDF 需要 Windows、Microsoft Word 桌面版与 pywin32。")
    src=Path(src).resolve()
    guard(src)
    base=src.parent
    if target and (Path(target).exists() or Path(target).resolve()==src):
        raise ProjectError("Word 目标必须是本次新建文件。")
    if pdf and Path(pdf).exists():
        raise ProjectError("PDF 目标已存在，请另建一次构建。")
    log=Path(log).resolve() if log else base/"word.json"
    job=log.with_suffix(".job.json")
    config=dict(src=str(src),save=str(Path(target).resolve()) if target else None,
                pdf=str(Path(pdf).resolve()) if pdf else None,update=update,log=str(log),marks=list(dict.fromkeys(marks)))
    save_json(job,config)
    if getattr(sys,"frozen",False):
        # The frozen AI backend uses its own executable in a hidden subprocess.
        worker=Path(sys.executable).with_name("crsri.exe")
        if not worker.is_file():
            raise ProjectError("本地引擎缺少 crsri.exe。AI 需从可信包恢复完整后端。")
        command=[str(worker),"--word-worker",str(job)]
    else:
        command=[sys.executable,"-X","utf8","-m","crsri.word",str(job)]
    try:
        result=subprocess.run(command,stdin=subprocess.DEVNULL,stdout=subprocess.PIPE,stderr=subprocess.STDOUT,
                              encoding="utf-8",errors="replace",timeout=timeout,
                              creationflags=getattr(subprocess,"CREATE_NO_WINDOW",0))
    except subprocess.TimeoutExpired as exc:
        last=read_json(log) if log.exists() else {}
        raise ProjectError(f"Word 在 {timeout} 秒内未完成，最后阶段 {last.get('stage','启动前')}。请检查 Office 提示。已保留构建副本和日志。") from exc
    finally:
        if job.exists():
            job.unlink()
    if result.returncode or not log.exists():
        err=result.stdout.strip() or "无 Word 日志"
        log.with_suffix(".error.txt").write_text(err,encoding="utf8")
        raise ProjectError("Word 后端未完成。"+err.splitlines()[-1][:550])
    data=read_json(log)
    if data["stage"]!="完成" or any(x and not Path(x).is_file() for x in (target,pdf)):
        raise ProjectError("Word 未生成全部文件，请检查构建日志。")
    data.pop("pid",None)
    save_json(log,data)
    return data


def doctor(word=False):
    result=dict(python=platform.python_version(),platform=platform.platform(),packages={},checks={})
    checks=result["checks"]
    for name in ["python-docx","lxml","pypdf","pypdfium2","Pillow"]+(["pywin32"] if sys.platform=="win32" else []):
        try:
            result["packages"][name]=md.version(name)
        except md.PackageNotFoundError:
            result["packages"][name]="未安装"
    try:
        checks["学院资源"]="通过" if institute() else "未找到"
    except ProjectError as exc:
        checks["学院资源"]=str(exc)
    fonts=Path(os.environ.get("WINDIR","C:/Windows"))/"Fonts"
    missing=[s for s in ("simsun.ttc","simhei.ttf","simkai.ttf","times.ttf","cambria.ttc","seguisym.ttf") if not (fonts/s).exists()]
    checks["字体"]="未找到 "+", ".join(missing) if missing else "通过"
    checks["Word 导出"]="未执行，请加 --word" if not word else "未执行"
    with tempfile.TemporaryDirectory(prefix="crsri-check-") as tmp:
        from .layout import baseline, field
        from docx import Document
        p=Path(tmp)
        doc=baseline()
        line=doc.add_paragraph("长江科学院自检 2026 ")
        field(line,"PAGE","1")
        doc.save(p/"probe.docx")
        checks["读写 DOCX"]="通过" if Document(p/"probe.docx").paragraphs[0].text.startswith("长江科学院") else "失败"
        if word:
            try:
                info=render(p/"probe.docx",p/"saved.docx",p/"probe.pdf",timeout=100)
                result["word"]=info
                from pypdf import PdfReader
                from pypdfium2 import PdfDocument
                read=PdfReader(p/"probe.pdf")
                ok=len(read.pages)==1 and "长江科学院" in read.pages[0].extract_text().replace(" ","")
                read.close()
                with PdfDocument(p/"probe.pdf") as pdf:
                    page=pdf[0]
                    ok=ok and page.render(scale=0.8).to_pil().width>300
                    page.close()
                checks["Word 导出"]="通过" if ok else "PDF 回读或渲染异常"
            except Exception as exc:
                checks["Word 导出"]=str(exc)
    return result


def worker(config_path):
    # The frozen worker bypasses cli.main and inherits the local ANSI code page.
    # Its parent reads UTF-8 even when Word itself fails before starting.
    if sys.stderr is not None and hasattr(sys.stderr,"reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8",errors="replace")
    try:
        job=Path(config_path).resolve()
        cfg=read_json(job)
        src=Path(cfg["src"]).resolve()
        if job.suffixes[-2:]!=[".job",".json"] or src.parent!=job.parent or not src.is_file():
            raise ProjectError("Word 任务和待排副本必须在同一个构建目录。")
        for k,suffix in (("log",".json"),("save",".docx"),("pdf",".pdf")):
            if not cfg.get(k):
                continue
            path=Path(cfg[k]).resolve()
            if path.parent!=job.parent or path.suffix.lower()!=suffix or path.exists():
                raise ProjectError("Word 任务不得在构建目录外写入或覆盖已有文件。")
        guard(src)
        _word_job(cfg)
        return 0
    except Exception:
        traceback.print_exc()
        return 1


if __name__=="__main__":
    sys.exit(worker(sys.argv[1]))
