"""Production and repeatable checks. Each build owns a brand-new output directory."""
from __future__ import annotations

import json
import hashlib
import re
import shutil
import stat
import tempfile
import traceback
from pathlib import Path
from zipfile import ZipFile,ZIP_DEFLATED

from . import VERSION
from .common import (Audit, DEGREES, PURPOSES, ProjectError, atomic, clean_value, digest, inside, now, read_json,
                     save_json, sha, stable)
from .compose import Book
from .assist import write_brief,prepare_pages,apply_review_status,may_track
from .mapping import prepare
from .pdfcheck import finalize_pdf, verify_pdf, measured_sign_wraps
from .ooxml import safe_zip
from .project import (LEGACY_VERSION,RETIRED,STATE,STALE,build_dir,case_lock,load,commit,
                      validate_state)
from .report import write_reports
from .rules import SOURCES, RULES
from .tables import adjust_splits, plan_continuations
from .verify import verify_docx
from .word import render

CHECKSUMS="SHA256SUMS.json"
ARCHIVE_LIMIT=1536*1024*1024


def _strict_json(data):
    def unique(pairs):
        result={}
        for key,value in pairs:
            if key in result:
                raise ProjectError("私有重建材料存在重复字段，不能确定唯一的材料和决定。")
            result[key]=value
        return result
    return json.loads(data.decode("utf-8-sig"),object_pairs_hook=unique)


def identity_terms(plan):
    if not plan.anon:
        return []
    terms=[t.strip() for t in plan.policy.get("terms",[]) if t.strip()]
    history=[item["details"].get(direction,{}) for item in plan.state.get("history",[])
             if item["action"]=="作者提供字段" for direction in ("before","after")]
    title=(r"(?:Professor\s+of\s+Engineering|(?:Senior|Chief|Principal)\s+Engineer|"
           r"(?:Associate|Assistant|Adjunct|Full)\s+Professor|(?:Senior\s+)?Research\s+Fellow|"
           r"Professor|Engineer|Lecturer|Researcher|Prof\.?|Dr\.?|Ph\.?\s*D\.?|"
           r"教授级高级工程师|正高级工程师|高级工程师|副教授|教授|副研究员|研究员|正高|副高|工程师|博士生导师|博导)")
    for k in ("author","author_en","student_id","supervisor","supervisor_en","chair","committee","unit","unit_en","supervisor_unit"):
        # Historical spellings are risk indicators only. They never become printed values.
        raw="\n".join([plan.fields.get(k,""),*(v["value"] for v in plan.evidence.get(k,[])),
                      *(v.get(k) or "" for v in history)])
        institution=k in ("unit","unit_en","supervisor_unit")
        for word in re.split(r"[;；\n]+" if institution else r"[、,;；，\n]+",raw):
            word=word.strip()
            options={word}
            if not institution and k!="student_id":
                if re.fullmatch(title,word,re.I):
                    continue
                stripped=re.sub(r"^(?:"+title+r"\s*)+|(?:\s*"+title+r")+$","",word,flags=re.I).strip()
                options.add(stripped)
                if k in ("author_en","supervisor_en") and len(stripped.split())==2:
                    options.add(" ".join(reversed(stripped.split())))
            for term in options:
                if (len(term)>=2 and any(c.isalnum() for c in clean_value(term))
                        and term not in ("长江科学院","Changjiang River Scientific Research Institute")):
                    terms.append(term)
    return sorted(set(terms))


def inspect(root):
    root=Path(root).resolve()
    state=load(root)
    plan=prepare(root,state)
    if not plan.hold:
        plan_continuations(plan)
    fingerprint=stable(state)
    for row in plan.audit.rows:
        if row.key:
            row.case_fingerprint=fingerprint
    for event in reversed(state["history"]):
        note=event["details"].get("migration_note")
        if note:
            plan.audit.add("migration","notice","私有任务恢复",note)
            break
    for event in state["history"][-2:]:
        if event["action"]==RETIRED:
            plan.audit.add("decision","notice","关联决定",event["details"]["reason"])
    with case_lock(root):
        if stable(load(root,check=False))!=fingerprint:
            raise ProjectError(STALE)
        save_json(inside(root,"inventory.json"),plan.plain())
        write_brief(plan)
    return plan


def private_source(root,state,path):
    # An offline rebuild needs copies, not developer machine paths or external references.
    portable=json.loads(json.dumps(state,ensure_ascii=False))
    portable["tool"]=VERSION
    for info in portable["inputs"]:
        info["origin"]=info["name"]
    validate_state(root,portable,check=False)
    checks={}
    with ZipFile(path,"x",ZIP_DEFLATED) as z:
        def save_member(name,content):
            z.writestr(name,content)
            checks[name]=digest(content)
        save_member(STATE,json.dumps(portable,ensure_ascii=False,indent=2).encode("utf8"))
        save_member("重建说明.txt",(
            f"私有重建材料 · 工具版本 {VERSION}\r\n"
            "包含本任务的原稿、备选版本、附件和作者决定，可能含身份与签字。请勿作为论文提交或公开分发。\r\n"
            "需要继续时，在获准的对话中将此包交给 AI，并说明需要续排。AI 负责解包、读取决定和重建。\r\n"
            "具体版式受 Word、字体及打印环境影响，重建后需由 AI 重新核查报告与分页。\r\n").encode("utf-8-sig"))
        save_member("rules.json",json.dumps(dict(sources=SOURCES,rules=RULES),ensure_ascii=False,indent=2).encode())
        for i in state["inputs"]:
            p=inside(root,i["path"])
            checks[i["path"]]=i["sha256"]
            z.write(p,i["path"])
        z.writestr(CHECKSUMS,json.dumps(checks,ensure_ascii=False,indent=2).encode())
    with ZipFile(path) as check:
        if (len(check.infolist())>16000 or sum(i.file_size for i in check.infolist())>ARCHIVE_LIMIT
                or _strict_json(check.read(CHECKSUMS))!=checks):
            raise ProjectError("重建材料回读失败。")
        for name,value in checks.items():
            with check.open(name) as stream:
                if hashlib.file_digest(stream,"sha256").hexdigest()!=value:
                    raise ProjectError("重建材料回读指纹不符，未交付。"+name)


def resume(root,archive):
    """AI-only continuation from a trusted case archive. Never unzip arbitrary filenames."""
    root=Path(root).resolve()
    if root.exists() and (not root.is_dir() or any(root.iterdir())):
        raise ProjectError("目标已有其他资料，需另建空目录续排。")
    archive=Path(archive).resolve()
    original=sha(archive)
    files=safe_zip(archive,max_unpacked=ARCHIVE_LIMIT)
    with ZipFile(archive) as z:
        if any(i.is_dir() or stat.S_ISLNK(i.external_attr>>16) or i.orig_filename!=i.filename
               for i in z.infolist()):
            raise ProjectError("私有包包含异常成员或链接，未恢复。")
    if sha(archive)!=original:
        raise ProjectError("读取期间私有包发生变化，未恢复。")
    if not {STATE,"rules.json","重建说明.txt"}<=files.keys():
        raise ProjectError("此包缺少可用的任务、规则或重建说明，不能按私有任务导入。")
    try:
        state=_strict_json(files[STATE])
        policy=_strict_json(files["rules.json"])
        validate_state(root,state,check=False)
        manifest=_strict_json(files[CHECKSUMS]) if CHECKSUMS in files else None
    except (TypeError,KeyError,ValueError,AttributeError,RecursionError) as exc:
        raise ProjectError("无法读取完整的私有任务结构，未恢复任何文件。") from exc
    prior=state["tool"]
    if prior not in (LEGACY_VERSION,VERSION) or policy!=dict(sources=SOURCES,rules=RULES):
        raise ProjectError("版本或依据不同，需先由 AI 核对原排版环境，禁止静默改变规则。")
    expected={STATE,"rules.json","重建说明.txt"}|{i["path"] for i in state["inputs"]}
    if prior!=LEGACY_VERSION:
        if CHECKSUMS not in files or manifest!={name:digest(data) for name,data in files.items() if name!=CHECKSUMS}:
            raise ProjectError("私有包清单、决定或成员指纹不符，未恢复。")
        expected.add(CHECKSUMS)
    if set(files)!=expected:
        raise ProjectError("重建包内的成员与来源清单不一致。")
    for item in state["inputs"]:
        if (len(files[item["path"]])!=item["size"] or digest(files[item["path"]])!=item["sha256"]
                or item["origin"]!=item["name"]):
            raise ProjectError("重建材料指纹不符。"+item["name"])
        item["origin"]=item["name"]
    details=dict(archive=archive.name,sha256=original,source_version=prior,target_version=VERSION)
    if prior!=VERSION:
        details["migration_note"]=(f"已核对同版规则与材料指纹，从 {prior} 升级到 {VERSION}。"
            "保留可追溯的原稿与作者决定。旧版没有全包校验清单，须核实来源。"
            "请重新制作并复核全部页面及适用的匿名范围，不沿用旧目检或送审结论。")
    root.parent.mkdir(parents=True,exist_ok=True)
    # Only publish a fully re-opened case. A failed write never blocks a clean retry.
    with tempfile.TemporaryDirectory(dir=root.parent,prefix=".resume-") as temp:
        stage=Path(temp)
        (stage/"inputs").mkdir()
        for item in state["inputs"]:
            with inside(stage,item["path"]).open("xb") as stream:
                stream.write(files[item["path"]])
        commit(stage,state,"AI 从私有重建包恢复",details)
        load(stage)
        if not root.exists():
            stage.rename(root)
        else:
            if not root.is_dir() or any(root.iterdir()):
                raise ProjectError("目标目录已有其他资料，未覆盖。")
            with case_lock(root):
                if any(p.name!=".case.lock" for p in root.iterdir()):
                    raise ProjectError("目标目录已有其他资料，未覆盖。")
                (stage/"inputs").rename(root/"inputs")
                try:
                    (stage/STATE).rename(root/STATE)
                except BaseException:
                    (root/"inputs").rename(stage/"inputs")
                    raise
    return load(root)


def record_error(folder,exc):
    with (folder/"error.log").open("a",encoding="utf-8") as stream:
        stream.write(now()+"\n")
        traceback.print_exception(type(exc),exc,exc.__traceback__,file=stream)
    return str(exc)[:550] or type(exc).__name__


def publish_pointer(root,item,*,writer=save_json):
    """Keep a counterpart with the builds so a restored old index cannot revive a release."""
    latest=inside(root,"latest.json")
    witness=inside(root,"builds/current.json")
    prior=witness.read_bytes() if witness.exists() else None
    writer(witness,item)
    try:
        writer(latest,item)
    except BaseException:
        if prior is None:
            witness.unlink(missing_ok=True)
        else:
            atomic(witness,prior)
        raise


def build(root,*,docx_only=False,emit=lambda line:None,max_passes=8):
    root=Path(root).resolve()
    if type(max_passes) is not int or max_passes<1:
        raise ProjectError("至少需要执行一轮制作。")
    emit("清点材料、比对来源与作者决定")
    plan=inspect(root)
    state=plan.state
    latest=inside(root,"latest.json")
    previous=sha(latest) if latest.is_file() else None
    folder=build_dir(root)
    work=folder/"evidence"
    work.mkdir()
    audit=plan.audit
    terms=identity_terms(plan)
    if plan.anon and plan.policy and not terms:
        audit.add("privacy.terms","question","匿名范围","没有可核对的身份词。需按适用要求确认作者、导师等身份检查范围，不能据空清单判为匿名。")
    meta={}
    proof={}
    pages=[]
    docx=pdf=None
    iterations=[]
    reflow=set()
    if plan.hold:
        audit.add("production","skip","制作","主稿、版本、顺序或修订待定。已完成可独立进行的清点。确认后重新生成。")
    else:
        try:
            for n in range(1,max_passes+1):
                emit(f"生成 Word 副本，第 {n} 轮")
                # A failure in this iteration cannot deliver an earlier intermediate file.
                docx=pdf=None
                proof={}
                meta={}
                round_dir=work/f"round-{n}"
                round_dir.mkdir()
                book=Book(plan,sign_reflow=reflow)
                stage=round_dir/"editable.docx"
                proof=book.save(stage)
                docx=stage
                meta={}
                pdf=None
                if docx_only:
                    audit.add("word","skip","Word 排版","按本次选择仅制作 DOCX。未更新域，目录、页码、续表及 PDF 均待复核。")
                    break
                try:
                    emit("Word 正在更新目录、交叉引用和实际页码")
                    output=round_dir/"saved.docx"
                    raw=round_dir/"export.pdf"
                    meta=render(stage,output,raw,book.marks,log=round_dir/"word.json",
                                timeout=max(240,min(1800,len(book.marks)//3+180)))
                    docx=output
                    iterations.append(dict(round=n,pages=meta.get("pages"),tables=[
                        {"id":b.uid,"breaks":list(b.split)} for s in plan.sections for b in s.blocks if b.role=="table" and b.split]))
                    if n<max_passes:
                        split=adjust_splits(plan,proof,meta["locations"])
                        # Reflow only uniquely matched paragraphs. Keep all source
                        # characters, including the original sign, exactly as typed.
                        wraps=measured_sign_wraps(raw,proof,meta)
                        affected={row["id"] for rows in wraps.values() for row in rows if row["id"]}
                        new={b.uid for s in plan.sections for b in s.blocks if b.uid in affected
                             and b.uid not in reflow and b.uid not in state.get("adjustments",{}) and may_track(b)}
                        if new:
                            iterations[-1]["sign_reflow"]=sorted(new)
                            reflow.update(new)
                            emit(f"按实际页面重新排版 {len(new)} 段，保持符号与数值同行")
                        if split:
                            emit("发现跨页片段，按实际行位置调整续表")
                        if new or split:
                            continue
                    if reflow:
                        audit.add("adjust.sign","notice","正负号断行",
                                  f"根据 Word 实际断行，将 {len(reflow)} 段的字距放宽 0.4 磅。"
                                  "未替换符号、数字或单位。请核查本轮实际版面。")
                    audit.check("word","Word",meta.get("reopened") is True,
                                f"Word {meta['build']} 已另存并重新打开最终副本。{meta['fields']} 个域，{meta['pages']} 页。","未能重新打开最终副本。")
                    if meta.get("math_restored"):
                        audit.add("restore","pass","公式",f"Word 另存规范化了 {meta['math_restored']} 处表达式。已恢复原始数学节点并重新打开出图。")
                    if meta.get("field_warnings"):
                        audit.add("word.fields","notice","Word 域",f"更新过程返回域索引 {meta['field_warnings']}。以最终逐域核查为准。")
                    finished=round_dir/"thesis.pdf"
                    finalize_pdf(raw,finished,proof,meta)
                    pdf=finished
                    break
                except Exception as exc:
                    audit.add("word","fail","Word 或 PDF",record_error(work,exc))
                    break
        except Exception as exc:
            audit.add("production","fail","文档制作",record_error(work,exc))
        if docx:
            try:
                emit("核对原文、表格行、公式、题注与引用目标")
                verify_docx(docx,proof,meta,audit,terms)
            except Exception as exc:
                audit.add("verify.docx","fail","Word 结构核查",record_error(work,exc))
        else:
            audit.add("verify.docx","skip","Word","未产生可复核的文档。")
        if pdf:
            try:
                emit("逐页渲染 PDF 并核对书签、链接、正文与页眉页脚")
                pages=verify_pdf(pdf,proof,meta,audit,terms,folder/"pages")
            except Exception as exc:
                audit.add("verify.pdf","fail","PDF 核查",record_error(work,exc))
        else:
            audit.add("verify.pdf","skip","PDF","尚无可验收 PDF。AI 需在可用的 Windows 和 Word 环境复测后重新制作。")
    try:
        for i in state["inputs"]:
            if sha(inside(root,i["path"]))!=i["sha256"]:
                raise ProjectError(f"存档 {i['name']} 在本轮发生变化。")
        audit.add("source","pass","来源","重新计算所有入档文件 SHA-256，与接收记录一致。")
        if stable(load(root))!=stable(state):
            audit.add("state","fail","作者决定","构建期间决定发生变化，请按最新决定重建。")
    except Exception as exc:
        audit.add("source","fail","来源",record_error(work,exc))
    source_file=None
    if not plan.hold:
        try:
            emit("保存可复测材料及独立核查清单")
            source_file=folder/"重建材料-私有.zip"
            private_source(root,state,source_file)
        except Exception as exc:
            audit.add("rebuild","fail","重建材料",record_error(work,exc))
            source_file=None
    unsafe=plan.anon and (not plan.policy or not terms or audit.failed)
    if not docx:
        status="制作未完成" if audit.failed else "等待材料决定"
    elif unsafe:
        status="匿名风险未排除 · 内部预览 · 不得送审"
    elif audit.failed:
        status="核查异常 · 仅预览"
    elif audit.blocked and all(not item.blocking or item.code=="privacy.visual" for item in audit.rows):
        status="自动核查通过 · 待 AI 逐页及匿名复核"
    elif audit.blocked:
        status="待确认 · 仅预览"
    else:
        status="自动核查通过 · 待 AI 逐页复核"
    file_map={}
    if docx:
        # Every build starts as a preview. Actual review determines the deliverable names.
        output=folder/("内部核对-不得送审" if plan.anon else "预览")
        output.mkdir()
        stem=("身份风险待核-不得送审" if plan.anon else plan.degree+"学位论文")+"预览"
        for kind,original in (("docx",docx),("pdf",pdf)):
            if original:
                dest=output/(stem+"."+kind)
                shutil.copyfile(original,dest)
                file_map[kind]=dest.relative_to(folder).as_posix()
                if sha(dest)!=sha(original):
                    raise ProjectError("成品副本未通过字节核对。")
    if source_file:
        file_map["rebuild"]=source_file.name
    proof.update(terms=terms,run=meta,passes=iterations)
    save_json(work/"proof.json",proof)
    save_json(work/"mapping.json",plan.plain())
    data=dict(version=VERSION,created=now(),status=status,degree=plan.degree,
              purpose=PURPOSES[plan.purpose],mode=plan.purpose,files=file_map,
              sources=SOURCES,inputs=[{k:v for k,v in i.items() if k!="origin"} for i in state["inputs"]],
              fields=plan.fields,statistics=plan.stats,questions=[r for r in audit.dump() if r["key"]],
              checks=audit.dump(),bindings=plan.bindings,objects=[t.record() for t in plan.targets],
              moves=plan.moves,pages=pages,word={k:v for k,v in meta.items() if k not in ("locations","page_index")},
              revisions=state["history"],iterations=iterations,blocked=audit.blocked,failed=audit.failed)
    data["automatic_status"]=status
    data["automatic_blocked"]=any(item.blocking and item.code!="privacy.visual" for item in audit.rows)
    data["status_note"]="automatic_status 和 automatic_blocked 仅记录制作时自动核查。交付必须复验当前文件，以 verify 的 ready 结果为准。"
    data["review_labels"]=bool(docx and pdf and not unsafe)
    data["private_preview"]=plan.anon
    data["case_fingerprint"]=stable(state)
    data["build_id"]=folder.name
    data["fingerprints"]={rel:sha(folder/rel) for rel in [*file_map.values(),"evidence/proof.json","evidence/mapping.json"]}
    prepare_pages(folder,data,proof)
    if data.get("visual"):
        apply_review_status(data)
    elif plan.anon and docx and "不得送审" not in data["status"]:
        data["status"]+=" · 不得送审"
    with case_lock(root):
        current=sha(latest) if latest.is_file() else None
        conflict=(current!=previous or stable(load(root,check=False))!=data["case_fingerprint"])
        if conflict:
            audit.add("state","fail","版本","制作期间任务已变化或另一轮已完成，本轮不作为当前成品。请核对最新任务。")
            data.update(status="历史版本 · 不得交付",checks=audit.dump(),failed=True,blocked=True,files={},
                        review_labels=False,automatic_status="历史版本 · 不得交付",automatic_blocked=True)
        write_reports(folder,data)
        save_json(folder/"audit.json",data)
        if not conflict:
            publish_pointer(root,{"build":folder.relative_to(root).as_posix(),"status":data["status"],"time":data["created"],
                                  "audit_sha256":sha(folder/"audit.json")})
    emit(data["status"])
    return folder,data


def resolve_build(path):
    path=Path(path).resolve()
    if (path/"latest.json").is_file():
        pointer=read_json(inside(path,"latest.json"))
        rel=pointer.get("build") if isinstance(pointer,dict) else None
        if not isinstance(rel,str) or not re.fullmatch(r"builds/[A-Za-z0-9_-]+",rel):
            raise ProjectError("任务的当前构建记录无效。请核实对应记录或重新制作。")
        target=inside(path,rel)
        if target!=path/rel:
            raise ProjectError("构建记录指向其他目录，请重新核实。")
        path=target
    if not (path/"audit.json").is_file():
        raise ProjectError("请指定含 audit.json 的构建目录，或已完成制作的任务目录。")
    return path


def current_build_status(folder,report):
    """An archived build is useful for comparison but never a substitute for the current case."""
    folder=Path(folder).resolve()
    case=folder.parent.parent
    if folder.parent.name!="builds" or not (case/STATE).is_file() or not (case/"latest.json").is_file():
        return "找不到当前任务与本轮制作的对应记录，仅可作历史比对。"
    if resolve_build(case)!=folder:
        return "此轮已经由其他版本替代，仅可作历史比对。请使用当前任务核实最新成品。"
    witness=inside(case,"builds/current.json")
    pointer=read_json(inside(case,"latest.json"))
    if not witness.is_file() or read_json(witness)!=pointer:
        return "任务索引与最新制作或复核记录不一致，可能还原了旧版。请按当前材料重新制作。"
    state=load(case)
    if stable(state)!=report.get("case_fingerprint"):
        return "任务已变更，上次结果只保留为历史版本。AI 需按当前材料与决定重新制作。"
    if (report.get("version")!=VERSION or report.get("build_id")!=folder.name
            or report.get("degree")!=DEGREES[state["degree"]] or report.get("mode")!=state["purpose"]):
        return "工具版本、学位、用途或轮次不匹配，需重新制作和复核。"
    ledger=inside(folder,"audit.json")
    if (pointer.get("audit_sha256")!=sha(ledger)
            or stable(report)!=stable(read_json(ledger))):
        return "本轮核查记录已变化，无法确认与成品对应。请重新核实或重新制作。"
    return ""


def read_report(folder):
    report=read_json(inside(folder,"audit.json"))
    invalid="本轮核查记录缺失或损坏，不能据此交付。请重新制作。"
    if (not isinstance(report,dict) or not isinstance(report.get("files"),dict)
            or not isinstance(report.get("fingerprints"),dict) or not isinstance(report.get("checks"),list)
            or not all(isinstance(r,dict) and {"code","blocking","status"}<=r.keys() for r in report["checks"])
            or not isinstance(report.get("pages"),list)
            or any(not isinstance(p,dict) or p.get("n")!=i for i,p in enumerate(report["pages"],1))
            or not all(isinstance(p,str) for p in report["files"].values())
            or not all(isinstance(p,str) for p in report["fingerprints"])
            or not all(k in report for k in ("status","failed","blocked"))):
        raise ProjectError(invalid)
    if "visual" in report:
        v=report["visual"]
        if (not isinstance(v,dict) or not isinstance(v.get("current"),dict)
                or not all(isinstance(t,dict) for t in v["current"].values())
                or not all(type(v.get(k)) is int for k in ("revision","issues","seen","remaining"))
                or not isinstance(v.get("complete"),bool) or not isinstance(v.get("edition"),str)
                or not isinstance(v.get("history"),list) or not isinstance(v.get("final") or {},dict)
                or not isinstance(v.get("privacy_history",[]),list)
                or any(not isinstance(e,dict) for e in v.get("privacy_history",[]))):
            raise ProjectError(invalid)
    return report


def check_fingerprints(folder,report,audit):
    """Check bytes and reject another write during a potentially long reread."""
    stamps={}
    for rel,original in report["fingerprints"].items():
        try:
            path=inside(folder,rel)
            before=path.stat()
            if path.is_file() and sha(path)==original:
                stamps[rel]=(path,before)
                continue
        except OSError:
            pass
        audit.add("fingerprint","fail",rel,"文件缺失、无法读取或与构建时的校验指纹不符。")
    for rel,(path,before) in stamps.items():
        try:
            now=path.stat()
            if ((before.st_dev,before.st_ino,before.st_size,before.st_mtime_ns)==
                    (now.st_dev,now.st_ino,now.st_size,now.st_mtime_ns)):
                continue
        except OSError:
            pass
        audit.add("fingerprint","fail",rel,"文件在本次回读期间发生了变化，请重新核对。")


def recheck(folder,docx=None,pdf=None,*,render_dir=None):
    """Compare a supplied or archived output against the original, independent ledger."""
    current=Path(folder).resolve()
    folder=resolve_build(folder)
    report=read_report(folder)
    audit=Audit()
    # The command must return links from this snapshot even if a second build finishes.
    audit.folder=folder
    audit.report=report
    stale=current_build_status(folder,report)
    if stale:
        audit.add("state","fail" if current!=folder else "notice","作者决定",stale,blocking=True)
    if report.get("visual",{}).get("issues"):
        audit.add("visual","question","逐页复核","本版仍有已登记的页面问题，查看核查报告后再制作。")
    check_fingerprints(folder,report,audit)
    required={"evidence/proof.json","evidence/mapping.json","核查报告.html","核查报告.md",*report["files"].values()}
    if not required<=report["fingerprints"].keys():
        audit.add("fingerprint","fail","证据","本轮成品或核查依据缺少指纹，不能交付。")
    try:
        proof=read_json(inside(folder,"evidence/proof.json"))
    except (OSError,ValueError,ProjectError):
        audit.add("fingerprint","fail","复核依据","本轮复核依据已损坏或缺失，无法继续核对。")
        return audit
    if not isinstance(proof,dict) or not {"run","terms"}<=proof.keys():
        raise ProjectError("本轮核查依据缺失或损坏，请重新制作。")
    if "blocks" not in proof:
        audit.add("verify","skip","档案","本轮尚无成稿。")
        return audit
    meta=proof["run"]
    terms=proof["terms"]
    for kind,provided in (("docx",docx),("pdf",pdf)):
        rel=report["files"].get(kind)
        if not rel:
            audit.add("verify."+kind,"skip",kind.upper(),"未生成该类型成品。")
            continue
        path=Path(provided).resolve() if provided else inside(folder,rel)
        try:
            if provided and sha(path)!=report["fingerprints"][rel]:
                audit.add("external","fail",kind.upper(),"指定的复核副本与原构建文件不同，继续定位具体差异。")
            if kind=="docx":
                verify_docx(path,proof,meta,audit,terms)
            else:
                verify_pdf(path,proof,meta,audit,terms,render_dir)
        except Exception as exc:
            audit.add("verify."+kind,"fail",kind.upper(),str(exc))
    # A document or report may have been edited while the PDF was being read.
    # Revalidate the same snapshot before exposing its files as deliverable.
    check_fingerprints(folder,report,audit)
    if not stale:
        changed=current_build_status(folder,report)
        if changed:
            audit.add("state","fail","复测期间版本变更",changed)
    if not audit.failed:
        audit.add("fingerprint","pass","复测","核验前后均已回读，入档成品及证据的 SHA-256 与生成时一致。")
    return audit
