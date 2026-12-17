"""Private case directory, immutable inputs, versioned decisions and separate builds."""
from __future__ import annotations

import datetime
import os
import re
import shutil
import tempfile
from contextlib import contextmanager
from copy import deepcopy
from pathlib import Path

from . import VERSION
from .common import (DEGREES, PURPOSES, Audit, ProjectError, clean_value, inside, now,
                     read_json, save_json, sha, stable)

ROLES = {
    "candidate": "候选主稿", "part": "有序分稿", "attachment": "待核对附件",
    "policy": "匿名要求原件", "declaration": "独创性签署整页", "authorization": "授权签署整页",
    "reference": "只供比对，不并入",
}
FIELDS = {
    "title": "中文题名", "subtitle": "中文副题名", "title_en": "英文题名", "subtitle_en": "英文副题名",
    "author": "作者姓名", "student_id": "学号", "degree_type": "硕士学位类别", "major": "专业名称",
    "direction": "研究方向", "supervisor": "指导教师姓名及职称", "supervisor_unit": "指导教师单位",
    "cover_date": "封面年月", "classification": "题名页分类号", "udc": "题名页 UDC",
    "school_code": "学校代码", "secret": "密级", "unit": "培养单位", "language": "论文语种",
    "abstract_language": "摘要语种", "page_count": "登记页数", "word_count": "登记字数（万）",
    "chair": "答辩委员会主席", "committee": "答辩委员会成员",
    "submitted": "提交日期", "defended": "答辩日期", "awarded": "授予日期",
    "degree_en": "英文学位全称", "author_en": "作者英文姓名", "unit_en": "培养单位英文名",
    "supervisor_en": "导师英文姓名及职称", "cover_date_en": "英文页年月",
    "release": "公布时点", "declass_year": "解密年份", "copy": "能否复印",
    "partial_year": "部分复印起始年份", "partial_percent": "复印比例（%）", "full_year": "全文复印起始年份",
}
ENUMS = {"degree_type": ("学术学位", "专业学位"), "release": ("即时", "一年", "两年"), "copy": ("是", "否")}
MASKS = {"identity", "signatures", "acknowledgments", "results", "biography", "committee", "cover", "titlepages", "back"}
STATE = "case.json"
LEGACY_VERSION = "0.9.0"
STALE = "任务已变更，未覆盖其他对话保存的材料和决定。请按最新任务重新清点。"
RETIRED = "依据变化，撤回关联决定"
COPY_DETAILS = ("partial_year","partial_percent","full_year")
STRUCTURE = {
    "auto":"恢复自动识别","p":"正文段落（保留全文）","chapter":"一级章题",
    "h2":"二级标题","h3":"三级标题","h4":"四级标题","h5":"五级标题",
    "appendix":"附录标题","abstract":"中文摘要标题","abstract_en":"英文摘要标题",
    "references":"参考文献标题","acknowledgments":"致谢标题","results":"成果标题",
    "symbols":"符号表标题","preface":"前言标题","title":"封面正题名","title_en":"封面英文题名",
    "layout":"旧封面、目录或签字栏的版式文字",
}


def check_fields(data):
    if not isinstance(data, dict):
        raise ProjectError("字段文件应是 JSON 对象。")
    for k, v in data.items():
        if k not in FIELDS or not isinstance(v, str):
            raise ProjectError(f"字段名或值类型不支持 {k!r}，请用 fields 查看键名，值须为文本。")
        if re.search(r"[\x00-\x08\x0b-\x1f]", v) or len(v) > 3000:
            raise ProjectError(f"请检查{FIELDS[k]}中的控制字符或异常长度。")
        if not v:
            continue
        if k in ENUMS and v not in ENUMS[k]:
            raise ProjectError(f"{FIELDS[k]}请填写 {' / '.join(ENUMS[k])}。")
        if k.endswith("_year") and not re.fullmatch(r"\d{4}", v):
            raise ProjectError(f"{FIELDS[k]}请填写四位年份。")
        if k == "partial_percent" and not (re.fullmatch(r"\d{1,3}(?:\.\d+)?", v) and 0 <= float(v) <= 100):
            raise ProjectError("复印比例请以 0–100 的数字填写，省略百分号。")


def init(root: Path, degree: str, purpose: str):
    if degree not in DEGREES or purpose not in PURPOSES:
        raise ProjectError("须由作者明确学位和用途。")
    root = root.resolve()
    if root.exists() and (not root.is_dir() or any(root.iterdir())):
        raise ProjectError("请指定空目录。续做已有任务直接读取其 case.json。")
    root.mkdir(exist_ok=True, parents=True)
    state = dict(version=1, tool=VERSION, created=now(), degree=degree, purpose=purpose,
                 inputs=[], decisions={}, fields={}, history=[], anonymous={})
    commit(root, state, "新建", {"degree": degree, "purpose": purpose})
    return state


def load(root: Path, *, check=True):
    path = root / STATE
    if not path.is_file():
        raise ProjectError(f"{root} 中没有 case.json，请先新建任务。")
    state=validate_state(root,read_json(path),check=check)
    if state["tool"]!=VERSION:
        # Loading a local old case must not change its files. Persist only on the next edit.
        _retire_changed(root,state,state["updated"])
    return state


def _extension(name):
    suffix=Path(name).suffix
    return suffix.lower() if re.fullmatch(r"\.[a-zA-Z0-9]{1,10}",suffix) else ".bin"


def _check_role(role,ext):
    if role not in ROLES:
        raise ProjectError(f"未知材料角色 {role}。")
    if role in ("candidate","part") and ext!=".docx":
        raise ProjectError("主稿及分稿必须是 DOCX。其他文件可按附件登记。")
    if role in ("declaration","authorization") and ext not in (".pdf",".png",".jpg",".jpeg"):
        raise ProjectError("签署页只接收作者指定的单页 PDF、PNG 或 JPEG。")


def _dependencies(state,key,value):
    """An object keeps its source id after a revision switch. Its text need not survive."""
    if key.startswith(("order.","candidate.","declaration.","authorization.","revision.","comment.")):
        return None
    decisions=state["decisions"]
    objects=set(re.findall(r"s[0-9a-f]{12}_[^.\s,]+",key+" "+value))
    revisions={uid:decisions.get("revision."+uid.split("_")[0]) for uid in objects}
    predecessor=None
    if key.startswith("heading.") and value=="continue":
        audit=Audit()
        docs,_=select(state,audit)
        ids=[i["id"] for i in docs]
        sid=key.split(".",1)[1].split("_")[0]
        if sid in ids and not any(r.code=="order" or r.where==ROLES["candidate"] for r in audit.rows):
            preceding=ids[:ids.index(sid)]
            # A preceding part can itself be a continuation. Include the whole chain.
            related={k:v for k,v in decisions.items() if k.startswith(("heading.","structure.","revision."))
                     and k.split(".",1)[1].split("_")[0] in preceding}
            predecessor=stable([preceding,related])
    return revisions,predecessor


def _history(state):
    """Replay the recorded author actions. File hashes alone cannot validate permissions."""
    expected=dict(inputs=[],decisions={},fields={},anonymous={},adjustments={},picture_links={},
                  purpose=state["purpose"])
    by_id={}
    dependencies={}
    withdrawn_copy=set()
    def remember(group,key,value):
        expected[group][key]=value
        token=value if isinstance(value,str) else value.get("caption","")
        context=_dependencies(expected,key,token)
        if context:
            dependencies[group,key]=context
    def require(ok):
        if not ok:
            raise ProjectError("任务清单与材料、作者决定或权限记录不一致，不能继续使用。")
    require(state["history"] and state["updated"]==state["history"][-1]["time"])
    for index,event in enumerate(state["history"]):
        action,d=event["action"],event["details"]
        require(isinstance(event["time"],str) and isinstance(d,dict))
        require((index==0)==(action=="新建"))
        if action=="新建":
            require(d["degree"]==state["degree"] and d["purpose"]==state["purpose"])
        elif action=="材料入档":
            item=state["inputs"][len(by_id)]
            require(all(d[k]==item[k] for k in ("id","sha256")))
            require(all(d[k]==item[k] for k in ("name","size","path") if k in d))
            record=dict(item,role=d["role"])
            by_id[item["id"]]=record
            expected["inputs"].append(record)
        elif action=="更改材料用途":
            sid=d["id"]
            require(by_id[sid]["role"]==d["before"])
            by_id[sid]["role"]=d["after"]
            if d["after"]!="policy" and expected["anonymous"].get("source")==sid:
                expected["anonymous"]={}
            if d["after"]!="attachment":
                expected["picture_links"].pop(sid,None)
        elif action=="作者提供字段":
            check_fields(d["after"])
            require(d["before"]=={k:expected["fields"].get(k) for k in d["after"]})
            if d["after"].get("copy") in ("否",""):
                withdrawn_copy.update(k for k in COPY_DETAILS if expected["fields"].get(k))
            # A value provided explicitly in this turn must remain visible for conflict
            # checks. Only retire details carried over from a revoked earlier grant.
            withdrawn_copy.difference_update(d["after"])
            expected["fields"].update(d["after"])
        elif action=="确认匿名依据及范围":
            validate_policy(expected,d)
            expected["anonymous"]=d
        elif action in ("回答制作问题","作者指定栏目"):
            require(isinstance(d["key"],str) and isinstance(d["value"],str))
            if action=="作者指定栏目":
                require(d["key"].startswith("structure.") and d["value"] in STRUCTURE)
            remember("decisions",d["key"],d["value"])
        elif action=="撤回决定":
            require(expected["decisions"].pop(d["key"],None)==d["old"])
        elif action=="版面调整":
            require(expected["adjustments"].get(d["id"])==d["before"])
            if d["action"]=="auto":
                expected["adjustments"].pop(d["id"],None)
            else:
                remember("adjustments",d["id"],dict(action=d["action"],reason=d["reason"]))
        elif action=="按明确依据补入原图":
            require(by_id[d["id"]]["role"]=="attachment")
            remember("picture_links",d["id"],dict(caption=d["caption"],reason=d["reason"]))
        elif action=="撤回图件对应":
            require(expected["picture_links"].pop(d["id"])==d["previous"])
        elif action==RETIRED:
            for group,values in d["retired"].items():
                require(group in ("decisions","picture_links","adjustments","fields"))
                for key,old in values.items():
                    if group=="fields":
                        require(key in withdrawn_copy)
                        withdrawn_copy.remove(key)
                    require(expected[group].pop(key)==old)
        elif action=="AI 从私有重建包恢复":
            require(isinstance(d["archive"],str) and re.fullmatch(r"[a-f0-9]{64}",d["sha256"]))
        else:
            raise ProjectError("无法识别此任务中的操作记录，不能核实作者决定。")
    for group,items in expected.items():
        require(items==state.get(group,{}))
    return dependencies,withdrawn_copy


def _retire_changed(root,state,stamp):
    """Retire only decisions whose material or the preceding section actually changed."""
    from .ooxml import Source, revisions
    dependencies,withdrawn_copy=_history(state)
    changed={}
    def affected(uid):
        sid=uid.split("_")[0]
        if sid not in changed:
            item=next(i for i in state["inputs"] if i["id"]==sid)
            src=Source(inside(root,item["path"]),item)
            changed[sid]={sid+"_"+loc.replace(".","_") for n,loc in src.locations.items()
                          if revisions(n)}
        return any(uid==obj or uid.startswith(obj+"_") for obj in changed[sid]) or "脚注" in uid
    retired={}
    if withdrawn_copy:
        retired["fields"]={k:state["fields"].pop(k) for k in sorted(withdrawn_copy)}
    # A newer selection can contradict an older one even when the material set later
    # shrinks back to its original size. Do not resurrect that older preference.
    latest={}
    for event in reversed(state["history"]):
        if event["action"]!="回答制作问题":
            continue
        d=event["details"]
        key=d["key"]
        kind=key.split(".",1)[0]
        if kind not in ("order","candidate","declaration","authorization"):
            continue
        newest=latest.setdefault(kind,key)
        if newest==key or key not in state["decisions"] or newest not in state["decisions"]:
            continue
        before=state["decisions"][key]
        after=state["decisions"][newest]
        if kind=="order":
            left,right=before.split(","),after.split(",")
            if [x for x in left if x in right]==[x for x in right if x in left]:
                continue
        if before!=after:
            retired.setdefault("decisions",{})[key]=state["decisions"].pop(key)
    for (group,key),(initial,pred) in dependencies.items():
        if key not in state.get(group,{}):
            continue
        value=state[group][key]
        token=value if isinstance(value,str) else value.get("caption","")
        current,prior=_dependencies(state,key,token)
        stale=prior is not None and pred!=prior
        if not stale:
            stale=any(old in ("accept","reject") and current[uid] in ("accept","reject")
                      and old!=current[uid] and affected(uid) for uid,old in initial.items())
        if stale:
            retired.setdefault(group,{})[key]=state[group].pop(key)
    if retired:
        reasons=[]
        if withdrawn_copy:
            reasons.append("旧复印许可已撤回，原复印年份及比例只留在历史中，再次授权时需重新确认。")
        if retired.keys()-{"fields"}:
            reasons.append("版本、修订或分稿续接关系已变化，原决定仍存档，请重新核对受影响的对象。")
        state["history"].append(dict(time=stamp,action=RETIRED,details=dict(retired=retired,
            reason="".join(reasons))))
        state["updated"]=stamp


def validate_state(root,state,*,check=True):
    try:
        return _validate_state(root,state,check=check)
    except (KeyError,TypeError,IndexError,AttributeError,ValueError) as exc:
        raise ProjectError("任务字段、来源或决定记录不完整，不能使用此任务。") from exc


def _validate_state(root,state,*,check=True):
    if (not isinstance(state,dict) or not isinstance(state.get("decisions"),dict)
            or not isinstance(state.get("inputs"),list) or not isinstance(state.get("history"),list)):
        raise ProjectError("档案结构不完整。")
    if (type(state.get("version")) is not int or state["version"]!=1
            or state.get("tool") not in (VERSION,LEGACY_VERSION)
            or state.get("degree") not in DEGREES or state.get("purpose") not in PURPOSES):
        raise ProjectError("不支持的档案版本、学位或用途。")
    if not isinstance(state.get("created"),str) or not isinstance(state.get("anonymous"),dict):
        raise ProjectError("缺少任务创建记录或匿名决定。")
    if set(state)-{"version","tool","created","updated","degree","purpose","inputs","decisions",
                   "fields","history","anonymous","adjustments","picture_links"}:
        raise ProjectError("任务清单含不支持的字段。目检与送审结论不能随任务导入。")
    check_fields(state["fields"])
    ids = set()
    for info in state["inputs"]:
        if (info["role"] not in ROLES or not re.fullmatch(r"s[0-9a-f]{12}", info["id"])
                or info["id"] in ids or info["id"] != "s"+info["sha256"][:12]):
            raise ProjectError("来源标识或角色无效，请恢复本项目原始清单。")
        ids.add(info["id"])
        if not re.fullmatch(r"inputs/"+info["id"]+r"\.[a-zA-Z0-9]{1,10}",info["path"]):
            raise ProjectError("来源路径与登记的材料标识不符。")
        if (not re.fullmatch(r"[a-f0-9]{64}",info["sha256"]) or not isinstance(info["name"],str)
                or not info["name"].strip() or re.search(r"[\x00-\x1f:/\\]",info["name"])
                or info["name"] in (".","..") or not isinstance(info["origin"],str)
                or type(info["size"]) is not int or info["size"]<0):
            raise ProjectError("来源名称或完整 SHA-256 无效。")
        ext=_extension(info["name"])
        _check_role(info["role"],ext)
        if Path(info["path"]).suffix!=ext:
            raise ProjectError("来源名称与存档格式不一致。")
        p = inside(root, info["path"])
        if check and (not p.is_file() or p.stat().st_size!=info["size"] or sha(p) != info["sha256"]):
            raise ProjectError(f"{info['name']} 的存档副本缺失或指纹变化。为防版本串用，停止制作，请恢复副本或作为新版本另行加入。")
    if state.get("anonymous"):
        validate_policy(state,state["anonymous"])
    _history(state)
    return state


@contextmanager
def case_lock(root):
    """Serialize publication, not the long Word run. OS locks are released on process exit."""
    with inside(root,".case.lock").open("a+b") as stream:
        try:
            if os.name=="nt":
                import msvcrt
                stream.seek(0)
                msvcrt.locking(stream.fileno(),msvcrt.LK_LOCK,1)
            else:
                import fcntl
                fcntl.flock(stream,fcntl.LOCK_EX)
        except OSError as exc:
            raise ProjectError("另一操作正在保存本任务，未覆盖其结果。请稍后重新清点。") from exc
        yield


def _assert_current(root,state):
    if (root/STATE).exists():
        existing=load(root,check=False)
        if existing["history"]!=state["history"]:
            raise ProjectError(STALE)
    elif state["history"]:
        raise ProjectError(STALE)


def _save_events(root,state,events):
    saved=deepcopy(state)
    stamp=now()
    saved["updated"]=stamp
    saved["tool"]=VERSION
    restoring=events[0][0]=="AI 从私有重建包恢复"
    if restoring:
        # Keep the migration record last so the supervising AI sees its warning.
        saved["updated"]=state["updated"]
        _retire_changed(root,saved,stamp)
        saved["updated"]=stamp
    for action,details in events:
        saved["history"].append(dict(time=stamp,action=action,details=deepcopy(details)))
    if not restoring:
        _retire_changed(root,saved,stamp)
    validate_state(root,saved,check=False)
    save_json(root/STATE,saved)
    state.clear()
    state.update(saved)


def commit(root: Path, state, action, details):
    with case_lock(root):
        if action=="AI 从私有重建包恢复":
            if (root/STATE).exists():
                raise ProjectError("恢复目录已有任务，未覆盖。")
        else:
            _assert_current(root,state)
        _save_events(root,state,[(action,details)])


def register(root: Path, state, paths, role):
    if role not in ROLES:
        raise ProjectError(f"未知材料角色 {role}。")
    # Validate the complete batch before any writes. One failed add must not silently
    # select the first of several candidate versions or leave a half-ordered manuscript.
    added=[]
    known={i["id"]:i for i in state["inputs"]}
    pending=[]
    for input_path in paths:
        p = Path(input_path).expanduser().resolve()
        if not p.is_file():
            raise ProjectError(f"材料不存在 {p}。")
        ext=_extension(p.name)
        _check_role(role,ext)
        key = sha(p)
        sid = "s"+key[:12]
        prev = known.get(sid)
        if prev:
            if prev["sha256"]!=key:
                raise ProjectError("两份不同材料的短标识相同，未替换或合并。请核实完整指纹。")
            if prev["role"] != role:
                raise ProjectError(f"{p.name} 已登记为{ROLES[prev['role']]}，请用 role 更改用途，避免重复并入。")
            added.append(prev["id"])
            continue
        rel = f"inputs/{sid}{ext}"
        info = dict(id=sid, name=p.name, origin=str(p), sha256=key, path=rel, role=role, size=p.stat().st_size)
        known[sid]=info
        pending.append(info)
        added.append(sid)
    with case_lock(root):
        _assert_current(root,state)
        if not pending:
            return added
        created=[]
        try:
            for item in pending:
                out=inside(root,item["path"])
                out.parent.mkdir(exist_ok=True,parents=True)
                if not out.exists():
                    with Path(item["origin"]).open("rb") as src,out.open("xb") as dst:
                        created.append(out)
                        shutil.copyfileobj(src,dst)
                if out.stat().st_size!=item["size"] or sha(out)!=item["sha256"]:
                    raise ProjectError(f"复制 {item['name']} 期间内容变化。请确认实际版本。")
            updated=dict(state,inputs=[*state["inputs"],*pending])
            _save_events(root,updated,[("材料入档",{k:v for k,v in item.items() if k!="origin"}) for item in pending])
        except Exception:
            for path in created:
                path.unlink(missing_ok=True)
            raise
        state.update(updated)
    return added


def assign_role(root, state, sid, role):
    src = next((x for x in state["inputs"] if x["id"] == sid), None)
    if not src or role not in ROLES:
        raise ProjectError("无效的材料标识或角色。")
    _check_role(role,Path(src["path"]).suffix)
    if src["role"]==role:
        _assert_current(root,state)
        return
    old, src["role"] = src["role"], role
    if old=="policy" and role!="policy" and state.get("anonymous",{}).get("source")==sid:
        state["anonymous"]={}
    if old=="attachment" and role!="attachment":
        state.get("picture_links",{}).pop(sid,None)
    commit(root, state, "更改材料用途", {"id":sid, "before":old, "after":role})


def pair_picture(root,state,plan,sid,uid,reason):
    from .intake import CAP
    if stable(state)!=stable(plan.state):
        raise ProjectError(STALE)
    if not reason.strip() or len(reason)>500:
        raise ProjectError("请记录作者指定的图号、文件或明确的对应依据。")
    info=next((i for i in state["inputs"] if i["id"]==sid and i["role"]=="attachment"),None)
    if not info or Path(info["path"]).suffix.lower() not in (".jpg",".jpeg",".png"):
        raise ProjectError("补入图件仅接受已登记的 PNG 或 JPEG 图片附件。")
    pairs=state.get("picture_links",{})
    if uid=="undo":
        if sid not in pairs:
            raise ProjectError("此图片尚无对应关系。")
        previous=pairs.pop(sid)
        commit(root,state,"撤回图件对应",dict(id=sid,previous=previous,reason=reason))
        return
    target=next((b for b in plan.blocks if b.uid==uid),None)
    m=CAP.match(target.raw) if target else None
    if not m or m[2]!="图" or target.linked or not target.owner or target.role!="p":
        raise ProjectError("仅允许补入原稿明确图题且相邻处没有图片的缺图位置。不能覆盖已有图件。")
    if sid in pairs or any(item["caption"]==uid for item in pairs.values()):
        raise ProjectError("图件或目标已有对应关系，不能重复插入。")
    pairs[sid]=dict(caption=uid,reason=reason)
    state["picture_links"]=pairs
    commit(root,state,"按明确依据补入原图",dict(id=sid,where=target.where,caption=uid,reason=reason))


def set_fields(root, state, data):
    check_fields(data)
    before = {k: state["fields"].get(k) for k in data}
    revoke=data.get("copy") in ("否","") and any(state["fields"].get(k) and k not in data for k in COPY_DETAILS)
    if before==data and not revoke:
        _assert_current(root,state)
        return
    state["fields"].update(data)
    commit(root, state, "作者提供字段", {"before":before, "after":data})


def validate_policy(state, policy):
    if state["purpose"] != "anonymous":
        raise ProjectError("仅匿名送审任务可应用匿名范围。")
    if not isinstance(policy, dict) or not any(x["id"] == policy.get("source") and x["role"] == "policy"
                                               and x["size"]>0 for x in state["inputs"]):
        raise ProjectError("请先用 policy 角色登记正式依据，并在 source 指明其来源标识。")
    if not isinstance(policy.get("omit"),list) or not all(isinstance(x,str) and x in MASKS for x in policy["omit"]):
        raise ProjectError("omit 范围无效。支持 " + "、".join(sorted(MASKS)))
    def meaningful(value):
        return isinstance(value,str) and any(c.isalnum() for c in clean_value(value))
    if not isinstance(policy.get("terms"), list) or not all(meaningful(x) for x in policy["terms"]):
        raise ProjectError("terms 须填写需检查的身份关键词列表。")
    if not meaningful(policy.get("basis")) or policy.get("confirmed") is not True:
        raise ProjectError("须记录正式要求的位置、适用范围及作者明确确认。")


def set_policy(root, state, policy):
    validate_policy(state,policy)
    if state["anonymous"]==policy:
        _assert_current(root,state)
        return
    state["anonymous"] = deepcopy(policy)
    commit(root, state, "确认匿名依据及范围", policy)


def set_structure(root,state,plan,uid,role):
    if stable(state)!=stable(plan.state):
        raise ProjectError(STALE)
    block=next((b for b in plan.blocks if b.uid==uid),None)
    if block is None or role not in STRUCTURE:
        raise ProjectError("该原文位置或指定层级当前不可用，先重新清点。")
    if role not in block.allowed:
        raise ProjectError("该位置含表格、公式、脚注或其他对象，不能把它改作纯文字标题。")
    key="structure."+uid
    if state["decisions"].get(key,"auto")==role:
        _assert_current(root,state)
        return
    if role=="auto":
        old=state["decisions"].pop(key,None)
        commit(root,state,"撤回决定",dict(key=key,old=old))
    else:
        state["decisions"][key]=role
        commit(root,state,"作者指定栏目",dict(key=key,value=role,where=block.where,action=STRUCTURE[role]))


def decide(root, state, result, key, value):
    row = next((x for x in result if x.key == key and key), None)
    if row is None:
        raise ProjectError("此问题当前不适用。请先运行 inspect 查看待确认项。")
    if getattr(row,"case_fingerprint",None) and row.case_fingerprint!=stable(state):
        raise ProjectError(STALE)
    if key.startswith("order."):
        items = [i.strip() for i in value.split(",")]
        if sorted(items) != sorted(row.options):
            raise ProjectError("排序须列出全部选定的来源标识，英文逗号分隔，不能重复。")
        value = ",".join(items)
    elif value not in row.options:
        raise ProjectError(f"允许的选项为 {'、'.join(row.options)}。")
    if key.startswith("heading.") and value=="continue" and _dependencies(state,key,value)[1] is None:
        raise ProjectError("请先核定所用版本和分稿先后，避免将本段接入错误的章节。")
    state["decisions"][key] = value
    commit(root, state, "回答制作问题", dict(key=key, value=value, where=row.where, question=row.message))


def scope_key(kind, infos):
    return kind+"."+stable(sorted(i["id"] for i in infos))[:12]


def select(state, audit: Audit):
    chosen = []
    for role in ("candidate", "part", "declaration", "authorization"):
        if (role in ("declaration","authorization") and state.get("purpose")=="anonymous"
                and "signatures" in state.get("anonymous",{}).get("omit",[])):
            continue
        group = [i for i in state["inputs"] if i["role"] == role]
        if role == "part":
            chosen.extend(group)
            continue
        if len(group) > 1:
            key = scope_key(role, group)
            opts = {i["id"]: i["name"]+" · "+i["sha256"][:12] for i in group}
            answer = state["decisions"].get(key)
            if answer not in opts:
                audit.add("version","question",ROLES[role],"同一位置存在多个版本。请选择使用哪一份，其余仅保留在档案中。",key=key,options=opts)
                continue
            group = [i for i in group if i["id"] == answer]
        chosen.extend(group)
    docs = [i for i in chosen if i["role"] in ("candidate","part")]
    if not docs and not any(x.code=="version" for x in audit.rows):
        audit.add("input","question","主稿","请提交可编辑 DOCX，扫描件或附件不能自动替代主稿。")
    if len(docs) > 1 and not any(r.code == "version" and r.where == ROLES["candidate"] for r in audit.rows):
        key = scope_key("order", docs)
        order = state["decisions"].get(key,"").split(",")
        index = {i["id"]:i for i in docs}
        if sorted(order) != sorted(index):
            audit.add("order","question","多份材料","请说明各篇稿件的先后顺序。未确认前不合并正文。", key=key,
                      options={i["id"]: i["name"]+" · "+i["sha256"][:12] for i in docs})
        else:
            docs = [index[k] for k in order]
    return docs, {i["role"]:i for i in chosen if i["role"] in ("declaration","authorization")}


def build_dir(root):
    parent = inside(root, "builds")
    parent.mkdir(exist_ok=True)
    return Path(tempfile.mkdtemp(prefix=datetime.datetime.now().strftime("%Y%m%d-%H%M%S-"), dir=parent))
