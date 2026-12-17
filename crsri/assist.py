"""Offline interface for a supervising AI or reviewer. This module never invokes a model."""
from __future__ import annotations

from contextlib import contextmanager
from dataclasses import asdict
import os
import re
from pathlib import Path

from .common import ProjectError,PURPOSES,STATUS,atomic,inside,now,read_json,save_json,sha,stable
from .project import case_lock,commit,load

REVIEW_STATES={"pass":"已目检","issue":"需修复","uncertain":"待核实"}
ADJUSTMENTS={"new-page":"从新页开始","keep-next":"与下段同页","keep-lines":"段中不分页",
             "tighten":"段内字距收紧 0.4 磅","slight":"段内字距收紧 0.2 磅",
             "loosen":"段内字距放宽 0.2 磅","spread":"段内字距放宽 0.4 磅","auto":"恢复自动排版"}
TRACKING={"tighten":-8,"slight":-4,"loosen":4,"spread":8}
REVIEW_FILE="逐页复核清单.json"


def may_track(block):
    return block.role=="reference" or (block.role=="p" and block.owner and
           block.owner.kind in ("chapter","appendix","abstract","abstract_en","acknowledgments","results"))


def excerpt(plan,uid,radius=2):
    if not 0<=radius<=15:
        raise ProjectError("上下文范围为 0–15 个对象。")
    aux=next((child for child in plan.aux.values() if child.uid==uid),None)
    core=uid
    if aux:
        core=next((b.uid for b in plan.blocks if uid.startswith(b.uid+"_") and b.sid==aux.sid),uid)
    at=next((i for i,v in enumerate(plan.blocks) if v.uid==core),None)
    if at is None:
        raise ProjectError("找不到此来源对象。请先核实任务、采用版本及对象标识。")
    subject=plan.blocks[at]
    body=[]
    for b in plan.blocks[max(0,at-radius):at+radius+1]:
        if b.sid==subject.sid:
            body.append({**b.record(),"text":b.raw,"focus":b is subject})
    return dict(id=uid,context=body,nested=aux.raw if aux else None,
                bindings=[r for r in plan.bindings if r["id"]==uid])


def brief(plan):
    """Relevant choices and nearby text only. Unselected manuscript contents stay separate."""
    needs=[]
    objects={b.uid:b for b in [*plan.blocks,*plan.aux.values()]}
    for r in plan.audit.rows:
        if not r.blocking:
            continue
        item=asdict(r)
        if r.key and r.code in ("revision","comment"):
            target=r.key.split(".")[-1]
            label="修订" if r.code=="revision" else "批注"
            entries=[flag for inv in plan.inventory if inv["id"]==target for flag in inv.get("flags",[]) if flag["type"].startswith(label)]
            item["evidence"]=entries[:12]
            item["more"]=max(0,len(entries)-12)
        # A display name and paragraph number can be identical across ordered parts.
        keys=set((r.key or "").split("."))
        exact=keys & objects.keys()
        uid=next(iter(exact)) if len(exact)==1 else None
        if not exact:
            matches=[b for b in objects.values() if r.where==b.where or r.where.startswith(b.where+" · ")]
            if matches:
                longest=max(len(b.where) for b in matches)
                matches=[b for b in matches if len(b.where)==longest]
                if len(matches)==1:
                    uid=matches[0].uid
        if uid:
            item["object"]=uid
            item["source_id"]=objects[uid].sid
            if uid not in (b.uid for b in plan.blocks):
                item["nested"]=objects[uid].raw[:240]
            try:
                item["context"]=[dict(id=c["id"],text=c["text"][:160]) for c in excerpt(plan,uid,1)["context"]]
            except ProjectError:
                item["context"]=[]
        needs.append(item)
    return dict(degree=plan.degree,purpose=PURPOSES[plan.purpose],hold=plan.hold,
                selected=[i["name"] for i in plan.selected],selected_ids=[i["id"] for i in plan.selected],
                parsed=[i.name for i in plan.sources],blocked=plan.audit.blocked,pending_count=len(needs),
                status=("等待前置决定或兼容稿" if plan.hold else "可生成预览，仍有待办" if needs else "可制作，待输出复核"),
                sources=[{k:i[k] for k in ("id","name","role","sha256")} for i in plan.state["inputs"]],
                statistics=plan.stats,confirmed=plan.state["fields"],recognized=plan.fields,
                decisions=plan.state["decisions"],adjustments=plan.state.get("adjustments",{}),
                required=sorted(needs,key=lambda r:0 if r["code"] in ("version","order") else 1 if r["code"] in ("revision","comment") else 2),
                review=[dict(where=r.where,reason=r.message) for r in plan.audit.rows
                        if not r.blocking and r.status=="notice" and r.code not in ("length","summary")],
                detail="inventory.json",case_fingerprint=stable(plan.state))


def write_brief(plan):
    data=brief(plan)
    save_json(inside(plan.root,"AI制作工作单.json"),data)
    return data


def adjust(root,plan,uid,action,reason):
    """A bounded formatting change can only act on a known paragraph in the chosen version."""
    if action not in ADJUSTMENTS or not reason.strip() or len(reason)>500:
        raise ProjectError("请填写具体排版原因，最多 500 字。")
    state=load(root)
    if stable(state)!=stable(plan.state):
        raise ProjectError("任务内容已变更，请先重新清点。")
    found=next((b for s in plan.sections for b in s.blocks if b.uid==uid),None)
    if not found or found.role not in ("p","note","heading","picture","equation","reference","tabcap","keywords","keywords_en"):
        raise ProjectError("请选择原稿段落、标题、图本身、表题、公式或文献，不能改写文字或直接操作表行。")
    if action in TRACKING and not may_track(found):
        raise ProjectError("只允许在实测有断行问题的摘要、正文、附录、致谢、成果段落或题录中微调字距。")
    settings=state.setdefault("adjustments",{})
    before=settings.get(uid)
    if action=="auto":
        settings.pop(uid,None)
    else:
        settings[uid]=dict(action=action,reason=reason)
    commit(root,state,"版面调整",dict(id=uid,where=found.where,before=before,action=action,reason=reason))


def prepare_pages(folder,data,proof):
    if not data["pages"]:
        return
    loc=proof["run"]["locations"]
    refs={p["n"]:[] for p in data["pages"]}
    marks=[(b["mark"],b["id"],b["role"]) for b in proof["blocks"]]
    marks.extend((p["mark"],t["id"],"table") for t in proof["tables"] for p in t["parts"])
    for mark,uid,role in marks:
        if mark not in loc:
            continue
        for n in range(loc[mark][0],loc[mark][2]+1):
            if n in refs:
                refs[n].append(dict(id=uid,role=role))
    queue=[]
    for p in data["pages"]:
        n=p["n"]
        path=f"pages/{n:03d}.jpg"
        key=sha(inside(folder,path))
        data["fingerprints"][path]=key
        queue.append(dict(n=n,image=path,sha256=key,kind=p["kind"],title=p["title"],label=p["label"],
                          issues=p["issues"],hints=p.get("hints",[]),objects=refs[n],status="",note=""))
    key=stable([data["fingerprints"],folder.name,data["created"]])
    save_json(folder/REVIEW_FILE,dict(edition=key,revision=0,reviewer="",pages=queue,
              instruction="本文件是只读初始清单。分批登记前用 review 查询最新 revision，另存本批真实观察。"))
    data["fingerprints"][REVIEW_FILE]=sha(folder/REVIEW_FILE)
    data["visual"]=dict(edition=key,revision=0,history=[],current={},complete=False,issues=0,seen=0,remaining=len(queue),
                        final_required=True,final=None,final_history=[])


def signed_off(data):
    """Validate the evidence for this edition, independently of cached summary flags."""
    v=data.get("visual") or {}
    pages=data.get("pages") or []
    current=v.get("current") or {}
    final=v.get("final") or {}
    if (not v.get("edition") or not v.get("complete") or not pages or v.get("issues")!=0
            or v.get("remaining")!=0 or v.get("seen")!=len(pages) or len(current)!=len(pages)
            or not isinstance(final,dict) or final.get("status")!="pass" or final.get("reviewer")!="AI"
            or final.get("edition")!=v["edition"] or not valid_final_notes(final)):
        return False
    if data.get("mode")=="anonymous":
        history=v.get("privacy_history") or []
        check=next((r for r in data["checks"] if r["code"]=="privacy.visual"),{})
        if (not history or history[-1].get("reviewer")!="AI" or history[-1].get("status")!="pass"
                or history[-1].get("edition")!=v["edition"] or not concrete(history[-1].get("note"))
                or check.get("status")!="pass" or check.get("blocking",True)):
            return False
    notes=set()
    for n,page in enumerate(pages,1):
        event=current.get(str(n)) or {}
        key=data.get("fingerprints",{}).get(f"pages/{n:03d}.jpg")
        if (page.get("n")!=n or event.get("n")!=n or not key or event.get("sha256")!=key
                or event.get("status")!="pass" or event.get("reviewer")!="AI" or not concrete(event.get("note"))):
            return False
        notes.add(note_key(event["note"]))
    return len(notes)==len(pages)


def note_key(note):
    # A changed page prefix or punctuation alone is not a different observation.
    value=re.sub(r"^\s*(?:第\s*)?\d+\s*页\s*|^\s*(?:page|p\.?)\s*\d+\b","",note,flags=re.I)
    return re.sub(r"[\W_]+","",value).casefold()


def concrete(note):
    if not isinstance(note,str) or not 8<=len(note.strip())<=1000:
        return False
    value=re.sub(r"[\d\W_]+","",note,flags=re.U)
    generic=r"本页|此页|第页|已|经|逐页|仔细|认真|完成|全部|均|检查|核查|核对|目检|复核|核验|确认|看过|查看|版面|排版|页面|格式|内容|和|及|没有问题|无问题|没问题|未见问题|未见异常|没有异常|无异常|正常|良好|正确|通过|合格|符合要求|符合规范|无误"
    return len(set(value))>=4 and value!="具体观察" and bool(re.sub(generic,"",value))


def valid_final_notes(final):
    return (concrete(final.get("source")) and concrete(final.get("layout"))
            and note_key(final["source"])!=note_key(final["layout"]))


def apply_review_status(report):
    """A clean automatic run is still pending until the actual edition has been inspected."""
    v=report["visual"]
    unresolved=any(r["blocking"] for r in report["checks"])
    final_pending=not signed_off(report)
    report["blocked"]=bool(unresolved or report["failed"] or not v["complete"] or final_pending)
    if report["failed"] or "不得送审" in report.get("automatic_status",""):
        report["status"]=report["automatic_status"]
    elif v["issues"]:
        report["status"]="页面待处理 · 仅预览"
    elif any(r["blocking"] and r["code"]!="privacy.visual" for r in report["checks"]):
        report["status"]="待确认 · 仅预览"
    elif not v["complete"]:
        report["status"]="待 AI 逐页复核 · 仅预览"
    elif unresolved:
        report["status"]="待 AI 匿名复核 · 仅预览"
    elif final_pending:
        verdict=(v.get("final") or {}).get("status")
        report["status"]={"issue":"AI 终核发现问题，待修复 · 仅预览",
                          "uncertain":"AI 终核仍有待核实事项 · 仅预览"}.get(verdict,"待 AI 对照原稿终核 · 仅预览")
    else:
        report["status"]="排版、逐页复核与 AI 终核通过"
        if any(r["code"]=="demo" for r in report["checks"]):
            report["status"]+=" · 仅供演示，不得正式提交"
    if report.get("mode")=="anonymous" and report["blocked"] and "不得送审" not in report["status"]:
        report["status"]+=" · 不得送审"
    if "private_preview" in report:
        report["private_preview"]=bool(report["mode"]=="anonymous" and report["blocked"])


@contextmanager
def review_labels(folder,report):
    """Only relabel the two generated documents. Never overwrite an existing path."""
    if not report.get("review_labels"):
        yield
        return
    stem="匿名" if report["mode"]=="anonymous" else report["degree"]+"学位论文"
    if stem not in ("匿名","硕士学位论文","博士学位论文"):
        raise ProjectError("本轮学位与文件名不匹配。")
    target="预览" if report["blocked"] else "排版稿"
    moves=[]
    for kind in ("docx","pdf"):
        old=report["files"][kind]
        options={tag:f"{tag}/{stem}{tag}.{kind}" for tag in ("预览","排版稿")}
        if "private_preview" in report and report["mode"]=="anonymous":
            options["预览"]=f"内部核对-不得送审/身份风险待核-不得送审预览.{kind}"
            options["终核前"]=f"内部核对-不得送审/匿名稿待终核-不得送审预览.{kind}"
        checked=any(item.get("code")=="privacy.visual" and item.get("status")=="pass"
                    and not item.get("blocking",True) for item in report.get("checks",()))
        new=options["终核前"] if target=="预览" and checked and "终核前" in options else options[target]
        if old==new:
            continue
        if old not in options.values() or old not in report["fingerprints"]:
            raise ProjectError("此轮输出名称或指纹不完整，不能变更稿件状态。")
        src,dest=inside(folder,old),inside(folder,new)
        if (folder/old!=src or folder/new!=dest or os.path.lexists(dest)
                or sha(src)!=report["fingerprints"][old]):
            raise ProjectError("输出路径已被占用或发生变化，未覆盖。请在新的构建目录复测。")
        moves.append((kind,old,new,src,dest))
    moved=[]
    try:
        for kind,old,new,src,dest in moves:
            dest.parent.mkdir(exist_ok=True)
            src.rename(dest)
            moved.append((kind,old,new,src,dest))
            report["files"][kind]=new
            report["fingerprints"][new]=report["fingerprints"].pop(old)
        yield
    except BaseException:
        for kind,old,new,src,dest in reversed(moved):
            if not os.path.lexists(src):
                dest.rename(src)
                report["files"][kind]=old
                report["fingerprints"][old]=report["fingerprints"].pop(new)
        raise


def register_review(folder,source):
    """Append reviewed pages to this build only. Never turn automated checks into a visual pass."""
    from .workflow import resolve_build
    folder=resolve_build(folder)
    case=folder.parent.parent
    if (folder.parent.name!="builds" or not (case/"case.json").is_file()
            or not (case/"latest.json").is_file()):
        raise ProjectError("缺少当前任务或构建记录，不能为历史副本登记目检。")
    with case_lock(case):
        return _register_review(case,folder,source)


def _register_review(case,folder,source):
    from .workflow import current_build_status,resolve_build,publish_pointer,read_report
    from .report import write_reports
    report=read_json(inside(folder,"audit.json"))
    if not isinstance(report,dict):
        raise ProjectError("核查记录已损坏，不能登记复核。")
    if report.get("case_fingerprint") and stable(load(case,check=False))!=report["case_fingerprint"]:
        raise ProjectError("任务已变更，AI 需重新制作后复核。不可把旧版观察登记为当前版本。")
    if resolve_build(case)!=folder:
        raise ProjectError("只能为当前构建登记目检，之前的版本保留供查阅。")
    problem=current_build_status(folder,report)
    if problem:
        raise ProjectError(problem)
    report=read_report(folder)
    review=report.get("visual")
    if not review:
        raise ProjectError("本轮尚无逐页图像或不是支持复核记录的版本。")
    if not isinstance(source,dict) or source.get("edition")!=review["edition"]:
        raise ProjectError("复核记录不属于本轮输出，请重新查看当前成品和逐页清单。")
    if type(source.get("revision")) is not int or source["revision"]!=review["revision"]:
        raise ProjectError("缺少有效批次或本轮已有新的复核记录，未覆盖现有意见。请先查看最新的 review 结果，重新核实后按当前 revision 登记。")
    who=source.get("reviewer")
    if who not in ("AI","人工"):
        raise ProjectError("请准确标注查看者 reviewer 为 AI 或人工。")
    for rel,original in report["fingerprints"].items():
        path=inside(folder,rel)
        if not path.exists() or sha(path)!=original:
            raise ProjectError("复核依据已变化。请先复核成品或重新制作。"+rel)
    records=source.get("pages")
    if not isinstance(records,list):
        raise ProjectError("pages 应为逐页记录列表。")
    seen=set()
    events=[]
    timestamp=now()
    for item in records:
        if not isinstance(item,dict):
            raise ProjectError("缺少逐页记录。")
        num=item.get("n")
        status=item.get("status")
        note=item.get("note","")
        if not status and not note:
            continue
        if type(num) is not int or not 1<=num<=len(report["pages"]) or num in seen:
            raise ProjectError("页号重复或不在本版 PDF 范围内。")
        seen.add(num)
        if not isinstance(status,str) or status not in REVIEW_STATES or not isinstance(note,str) or not (2<=len(note.strip())<=1000):
            raise ProjectError(f"第 {num} 页需要状态 pass / issue / uncertain 以及实际观察。")
        if status=="pass" and not concrete(note):
            raise ProjectError(f"第 {num} 页缺少可复核的具体观察，请实际查看图像后记录该页对象或位置。")
        fingerprint=report["fingerprints"][f"pages/{num:03d}.jpg"]
        if "sha256" in item and item["sha256"]!=fingerprint:
            raise ProjectError(f"第 {num} 页图像不属于本轮。")
        events.append(dict(n=num,reviewer=who,status=status,note=note.strip(),time=timestamp,sha256=fingerprint))
    privacy=source.get("privacy")
    final=source.get("final")
    if not events and not privacy and not final:
        raise ProjectError("未登记任何已查看的页面。未查看的页面应保持空白。")
    if events or privacy is not None:
        review["final"]=None
    review["history"].extend(events)
    current=review["current"]
    for item in events:
        current[str(item["n"])]=item
    notes=set()
    for event in current.values():
        if event["status"]!="pass":
            continue
        value=note_key(event["note"])
        if value in notes:
            raise ProjectError("多页使用完全相同的通过记录。请逐页核实，并记录该页的具体内容或位置。")
        notes.add(value)
    count=sum(item["reviewer"]=="AI" for item in current.values())
    review.update(seen=count,remaining=len(report["pages"])-count,
                  issues=sum(r["status"]!="pass" for r in current.values()))
    review["complete"]=not (review["remaining"] or review["issues"])
    # A page-layout pass alone does not clear image and indirect-identity risks.
    check=next((r for r in report["checks"] if r["code"]=="privacy.visual"),None)
    if check and (not review["complete"] or events):
        check.update(status="skip",blocking=True,message="待 AI 复核图像、题录、课题名称及其他间接身份线索。")
    if privacy is not None:
        if (who!="AI" or not check or not isinstance(privacy,dict) or not isinstance(privacy.get("status"),str)
                or privacy["status"] not in REVIEW_STATES or not concrete(privacy.get("note"))):
            raise ProjectError("匿名复核需记录实际核对范围、观察和状态。")
        if privacy["status"]=="pass" and (not review["complete"] or report["failed"]
                or not any(r["code"]=="privacy" and r["status"]=="notice" for r in report["checks"])
                or any(r["code"]=="privacy.terms" for r in report["checks"])):
            raise ProjectError("缺少匿名依据、身份范围、完整目检或自动检查存在异常，不能将匿名复核登记为通过。")
        review.setdefault("privacy_history",[]).append(dict(edition=review["edition"],reviewer=who,time=timestamp,
                                                             status=privacy["status"],note=privacy["note"]))
        passed=privacy["status"]=="pass"
        check.update(status="pass" if passed else "question",blocking=not passed,
                     message=who+" 匿名复核 · "+privacy["note"].strip().rstrip("。.!！")+"。仅适用于本轮及已给范围，不代表正式送审资格。")
    if final is not None:
        if (who!="AI" or not isinstance(final,dict) or not isinstance(final.get("status"),str)
                or final["status"] not in REVIEW_STATES or not valid_final_notes(final)):
            raise ProjectError("请分别记录本轮原稿及作者决定的对照结果、实际成品版面和引用核查结果。")
        if final["status"]=="pass" and (not review["complete"] or report["failed"] or
                any(row["blocking"] for row in report["checks"])):
            raise ProjectError("须先解决阻断项，由 AI 完成本轮全部页面和适用的匿名复核，才能登记终核通过。")
        annotation=dict(edition=review["edition"],time=timestamp,reviewer=who,status=final["status"],
                        source=final["source"].strip(),layout=final["layout"].strip())
        review["final"]=annotation
        review.setdefault("final_history",[]).append(annotation)
    review["revision"]=review.get("revision",0)+1
    apply_review_status(report)
    latest=inside(case,"latest.json")
    item=read_json(latest)
    paths=[inside(folder,name) for name in ("audit.json","核查报告.html","核查报告.md")]
    backup={p:p.read_bytes() if p.exists() else None for p in paths}
    with review_labels(folder,report):
        try:
            write_reports(folder,report)
            save_json(paths[0],report)
            item["status"]=report["status"]
            item["audit_sha256"]=sha(paths[0])
            publish_pointer(case,item,writer=save_json)
        except BaseException:
            # If publication fails, restore both report formats together with the labels.
            for path,data in backup.items():
                if data is None:
                    path.unlink(missing_ok=True)
                elif not path.is_file() or path.read_bytes()!=data:
                    atomic(path,data)
            raise
    return {key:review[key] for key in ("edition","revision","seen","remaining","issues","complete")}


def status_line(data):
    v=data.get("visual")
    if not v:
        return "本轮未获得可登记的 PDF 页面。"
    final=v.get("final") or {}
    verdict={"pass":"通过","issue":"需修复","uncertain":"待核实"}.get(final.get("status"),"未完成")
    return (f"AI 目检已登记 {v['seen']} / {len(data['pages'])} 页，"
            f"其中 {v['issues']} 页需处理或核实，尚有 {v['remaining']} 页待看。AI 对照原稿终核{verdict}。")
