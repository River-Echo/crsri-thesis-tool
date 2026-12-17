"""Private UTF-8 backend for an AI-operated workflow. Never prompts an author in a terminal."""
from __future__ import annotations

import argparse
import json
import os
import sys
import traceback
from pathlib import Path

from . import VERSION
from .assist import ADJUSTMENTS,adjust,brief,excerpt,register_review,status_line,signed_off
from .common import DEGREES,PURPOSES,STATUS,ProjectError,read_json,save_json,stable,inside,sha
from .project import (ENUMS,FIELDS,ROLES,STATE,STRUCTURE,assign_role,commit,decide,init,load,register,pair_picture,
                      set_fields,set_policy,set_structure)
from .rules import RULES,SOURCES,import_template
from .word import doctor
from .workflow import build,inspect,recheck,resolve_build,resume

WELCOME="""我可以按长江科学院 2026 年模板和指定国标制作学位论文，核对排版和原稿完整性。
请告诉我是硕士还是博士，用于普通排版、匿名送审、毕业答辩还是最终存档。
直接把已有稿件和附件发给我即可，可以分批提供。我来处理制作和复核，不改写论文内容。
完成后我会交付可编辑 Word、配套 PDF、核查报告和私有重建材料。"""


def field_list():
    data={k:{"label":v,"options":list(ENUMS.get(k,()))} for k,v in FIELDS.items()}
    data["secret"]["note"]="作者明确答复无密级时填“无”或“无密级”。未定密或没有回答时不得按无密级处理。"
    return data


def parser():
    root=argparse.ArgumentParser(prog="crsri",description="长江科学院学位论文制作工具 · 本地版")
    root.add_argument("--version",action="version",version=VERSION)
    root.add_argument("--json",action="store_true",help="输出机器可读 JSON，放在子命令前")
    sub=root.add_subparsers(dest="cmd",title="可用命令")
    def action(name,desc,case=False):
        cmd=sub.add_parser(name,help=desc,description=desc)
        if case:
            cmd.add_argument("case",type=Path,help="任务目录")
        return cmd
    action("guide","显示首次引导和支持范围")
    action("doctor","检查依赖、字体、读写和渲染").add_argument("--word",action="store_true",help="实际启动独立 Word，更新域、导出并回读一页 PDF")
    action("rules","列出规则、依据和冲突选择")
    action("fields","列出可登记的字段键和枚举")
    action("import-template","由指定的学院原件提取本地资源").add_argument("template",type=Path)
    for name,desc in (("init","新建任务，学位与用途不可推断"),("start","引导新建、接收主稿并制作预览")):
        cmd=action(name,desc,True)
        cmd.add_argument("--degree",choices=DEGREES)
        cmd.add_argument("--purpose",choices=PURPOSES)
        if name=="start":
            cmd.add_argument("--input",type=Path,help="现有 DOCX 主稿")
            cmd.add_argument("--meta",type=Path)
            cmd.add_argument("--docx-only",action="store_true")
    cmd=action("add","登记材料副本，可多次使用",True)
    cmd.add_argument("files",nargs="+",type=Path)
    cmd.add_argument("--role",choices=ROLES,default="candidate")
    action("resume","从私有重建 ZIP 校验并恢复到新的任务目录",True).add_argument("archive",type=Path)
    cmd=action("role","调整已登记材料的用途",True)
    cmd.add_argument("source")
    cmd.add_argument("role",choices=ROLES)
    cmd=action("picture","按作者指定将原图附件补到缺图的原题注前",True)
    cmd.add_argument("source")
    cmd.add_argument("caption")
    cmd.add_argument("--reason",required=True)
    action("inspect","清点、识别问题并核对当前决定",True)
    action("brief","获取精简的 AI 制作工作单，列出待办、选项和上下文",True)
    cmd=action("excerpt","查看指定原稿对象及临近原文",True)
    cmd.add_argument("uid")
    cmd.add_argument("--radius",type=int,default=2)
    cmd=action("adjust","根据实测版面调整分页，不修改内容",True)
    cmd.add_argument("uid")
    cmd.add_argument("action",choices=ADJUSTMENTS)
    cmd.add_argument("--reason",required=True)
    cmd=action("review","查看目检进度或导入实际查看的逐页记录")
    cmd.add_argument("folder",type=Path)
    cmd.add_argument("--file",type=Path)
    cmd=action("structure","按清点的对象标识更正栏目或恢复自动识别",True)
    cmd.add_argument("uid")
    cmd.add_argument("role",choices=STRUCTURE)
    cmd=action("answer","按问题键记录作者决定",True)
    cmd.add_argument("key")
    cmd.add_argument("value")
    cmd=action("amend","撤回一条决定，保留历史",True)
    cmd.add_argument("key")
    cmd=action("meta","登记作者已确认的题名与印制字段",True)
    cmd.add_argument("--file",type=Path,help="UTF-8 JSON 对象")
    cmd.add_argument("--set",action="append",default=[],metavar="键=值",help="可重复，支持多字段")
    cmd=action("policy","登记已确认的匿名依据、范围及核查词",True)
    cmd.add_argument("policy",type=Path)
    cmd=action("build","生成新一轮成品和报告，不覆盖旧输出",True)
    cmd.add_argument("--docx-only",action="store_true",help="仅生成未更新域的可编辑预览")
    cmd=action("verify","复核指定构建或任务最近一轮")
    cmd.add_argument("folder",type=Path)
    cmd.add_argument("--docx",type=Path,help="替换待检 Word 副本，仅用于比对")
    cmd.add_argument("--pdf",type=Path,help="替换待检 PDF 副本，仅用于比对")
    return root


def human_inspect(plan):
    print(plan.degree+" · "+PURPOSES[plan.purpose]+"　"+str(plan.root))
    for i in plan.inventory:
        msg=f"{i['id']}　{ROLES[i['role']]}　{i['name']}"
        if "blocks" in i:
            msg+=f"　{i['blocks']} 个对象，{i['revisions']} 处修订，{i['comments']} 条批注"
        if "error" in i:
            msg+="　"+i["error"]
        print(msg)
    if plan.stats:
        from .report import STAT_NAMES
        print("　".join(f"{v} {plan.stats[k]}" for k,v in STAT_NAMES if k in plan.stats))
    for row in plan.audit.rows:
        if row.status in ("fail","question","skip"):
            print(f"\n【{STATUS[row.status]}】{row.where}　{row.message}")
            if row.key:
                print("  "+row.key)
                for k,v in row.options.items():
                    print(f"    {k}　{v}")
    print("\n已保存清点清单 inventory.json。"+("请先处理前置问题。" if plan.hold else "可生成排版预览。"))


def print_json(data):
    print(json.dumps(data,ensure_ascii=False,indent=2))


def run(args):
    cmd=args.cmd
    if cmd in (None,"guide"):
        if args.json:
            print_json(dict(guide=WELCOME,degree=DEGREES,purpose=PURPOSES,version=VERSION,
                            interaction="AI 对话",author_actions=["在对话中提供材料","回答必要的制作问题"],
                            operator="由 AI 自主安装、自检、执行、查看成品、修复复测。不得将软件操作交给作者。"))
        else:
            print(WELCOME)
        return 0
    if cmd=="doctor":
        data=doctor(args.word)
        if args.json:
            print_json(data)
        else:
            print("长江科学院学位论文制作工具 "+VERSION+"　Python "+data["python"]+"　"+data["platform"])
            print("　".join(k+" "+v for k,v in data["packages"].items()))
            for k,v in data["checks"].items():
                print(k+"　"+v)
            print("AI 附件访问需在当前客户端核实。本自检只测本地运行能力。")
        return 1 if any(v!="通过" and not (not args.word and k=="Word 导出") for k,v in data["checks"].items()) else 0
    if cmd=="import-template":
        import_template(args.template)
        print_json({"imported":True}) if args.json else print("已核对模板指纹并提取本地资源。")
        return 0
    if cmd=="rules":
        print_json(dict(sources=SOURCES,rules=RULES))
        return 0
    if cmd=="fields":
        if args.json:
            print_json(field_list())
        else:
            for k,v in FIELDS.items():
                print(k.ljust(21)+v+"　"+" / ".join(ENUMS.get(k,())))
        return 0
    if cmd=="verify":
        a=recheck(args.folder,args.docx,args.pdf)
        original=a.report
        stale=[r.message for r in a.rows if r.code=="state" and r.blocking]
        damaged=any(r.code=="fingerprint" and r.blocking for r in a.rows)
        signoff=signed_off(original)
        # A past release is not the verdict on a failed comparison copy.
        invalid=bool(stale or damaged or (not original["blocked"] and
                     (a.blocked or a.failed or original["failed"] or not signoff)))
        state=("历史版本，需重新制作" if stale else "文件或依据不完整，需重新制作" if damaged
               else "本次复验未通过，不得交付" if invalid else original["status"])
        progress="旧记录不能作为本次交付依据。" if invalid else status_line(original)
        pending=sum(r["blocking"] for r in original["checks"])+sum(r.blocking for r in a.rows)
        if not signoff and not (stale or damaged) and original.get("visual"):
            pending+=1
        if args.json:
            print_json(dict(build_status=state,
                            history_note="；".join(stale),files={} if invalid else original["files"],blocked=bool(invalid or original["blocked"] or a.blocked),
                            build_blocked=original["blocked"],build_failed=original["failed"],
                            pending_count=pending,
                            visual=progress,failed=a.failed,verification_blocked=a.blocked,
                            ready=not (a.blocked or original["blocked"] or original["failed"] or a.failed)
                                  and signoff,checks=a.dump()))
        else:
            print(a.folder)
            print("核验状态　"+state+"　"+progress)
            for r in a.rows:
                print(f"【{STATUS[r.status]}】{r.code}　{r.message}")
        return 1 if a.failed else 2 if any(r.status=="skip" for r in a.rows) else 0
    if cmd=="review":
        from .workflow import current_build_status,read_report
        dest=resolve_build(args.folder)
        if args.file:
            register_review(args.folder,read_json(args.file))
        data=read_report(dest)
        v=data.get("visual",{})
        obj={k:v[k] for k in ("edition","revision","seen","remaining","issues","complete","final","final_required") if k in v}
        obj["pending"]=[p["n"] for p in data["pages"] if v.get("current",{}).get(str(p["n"]),{}).get("reviewer")!="AI"]
        obj["needs_attention"]=[p["n"] for p in data["pages"] if
                                v.get("current",{}).get(str(p["n"]),{}).get("status") in ("issue","uncertain")]
        # 'review' displays progress only. 'verify' reopens Word and PDF before releasing either.
        obj["review_complete"]=signed_off(data) and not data["blocked"] and not data["failed"]
        obj["next_check"]="verify"
        obj["status"]=data["status"]
        obj["blocked"]=data["blocked"]
        obj["files"]=data["files"]
        obj["privacy"]=next((r for r in data["checks"] if r["code"]=="privacy.visual"),None)
        stale=current_build_status(dest,data)
        if not stale:
            required={*data["files"].values(),"核查报告.html","核查报告.md","evidence/proof.json","evidence/mapping.json"}
            if not required<=data["fingerprints"].keys() or any(not inside(dest,path).is_file() or sha(inside(dest,path))!=key
                                                            for path,key in data["fingerprints"].items()):
                stale="成品或复核依据已变化，无法确认文件完整。请重新制作。"
        if stale:
            obj.update(status="历史版本，需重新制作",blocked=True,review_complete=False,files={},complete=False,
                       history_note=stale,pending=[],needs_attention=[],privacy=None,final=None)
        if args.json:
            print_json(obj)
        elif stale:
            print(obj["status"]+"　"+stale)
        else:
            print(status_line(data))
            print(data["status"])
            if v:
                print(dest/"逐页复核清单.json")
        return 0 if v and not stale else 2
    root=args.case.expanduser().resolve()
    if cmd=="resume":
        state=resume(root,args.archive)
        inspect(root)
    elif cmd in ("start","init"):
        if cmd=="start" and (root/STATE).is_file():
            state=load(root)
            if (args.degree and state["degree"]!=args.degree) or (args.purpose and state["purpose"]!=args.purpose):
                raise ProjectError("既有任务的学位或用途不同，请另建目录。")
        else:
            if not args.degree or not args.purpose:
                raise ProjectError("需要作者确认 --degree master 或 doctor，以及 --purpose layout、anonymous、defense 或 archive。")
            state=init(root,args.degree,args.purpose)
        if cmd=="start":
            if args.meta:
                set_fields(root,state,read_json(args.meta))
            if args.input:
                register(root,state,[args.input],"candidate")
    else:
        state=load(root)
    if cmd=="add":
        ids=register(root,state,args.files,args.role)
    elif cmd in ("brief","excerpt"):
        plan=inspect(root)
        print_json(brief(plan) if cmd=="brief" else excerpt(plan,args.uid,args.radius))
        return 1 if plan.audit.failed else 2 if plan.hold else 0
    elif cmd=="adjust":
        adjust(root,inspect(root),args.uid,args.action,args.reason)
        state=load(root)
    elif cmd=="role":
        assign_role(root,state,args.source,args.role)
    elif cmd=="picture":
        pair_picture(root,state,inspect(root),args.source,args.caption,args.reason)
    elif cmd=="answer":
        plan=inspect(root)
        decide(root,state,plan.audit.rows,args.key,args.value)
    elif cmd=="structure":
        set_structure(root,state,inspect(root),args.uid,args.role)
    elif cmd=="amend":
        if args.key not in state["decisions"]:
            raise ProjectError("无此有效决定。")
        old=state["decisions"].pop(args.key)
        commit(root,state,"撤回决定",dict(key=args.key,old=old))
    elif cmd=="meta":
        data=read_json(args.file) if args.file else {}
        if not isinstance(data,dict):
            raise ProjectError("字段文件应为 JSON 对象。")
        for pair in args.set:
            k,sep,v=pair.partition("=")
            if not sep:
                raise ProjectError("请用 --set 键=值 指定字段。")
            data[k]=v
        if not data:
            raise ProjectError("请提供 --file 或 --set。")
        set_fields(root,state,data)
    elif cmd=="policy":
        set_policy(root,state,read_json(args.policy))
    if cmd in ("build","start") and state["inputs"]:
        folder,data=build(root,docx_only=args.docx_only,emit=(lambda line:None) if args.json else lambda line:print(line,flush=True))
        if args.json:
            print_json(dict(build=str(folder),status=data["status"],files=data["files"],failed=data["failed"],
                            blocked=data["blocked"],questions=data["questions"],statistics=data["statistics"],
                            pending_count=sum(r["blocking"] for r in data["checks"])+int(bool(data.get("visual"))),
                            pending=[r for r in data["checks"] if r["blocking"] and not r["key"]],
                            review=status_line(data),
                            issues=[r for r in data["checks"] if r["status"] in ("fail","skip")]))
        else:
            print(folder/"核查报告.html")
            for v in data["files"].values():
                print(folder/v)
            for r in data["checks"]:
                if r["status"]=="fail" or r["key"]:
                    print(f"【{STATUS[r['status']]}】{r['where']}　{r['message']}")
        return 1 if data["failed"] else 2 if "docx" not in data["files"] else 0
    if cmd=="build":
        raise ProjectError("任务尚未加入主稿，请先 add。")
    if cmd=="inspect":
        plan=inspect(root)
        if args.json:
            print_json(plan.plain())
        else:
            human_inspect(plan)
        return 1 if plan.audit.failed else 2 if plan.hold else 0
    result=dict(case=str(root),degree=state["degree"],purpose=state["purpose"],
                sources=[{k:i[k] for k in ("id","name","role")} for i in state["inputs"]])
    if cmd=="resume" and state.get("history"):
        note=state["history"][-1].get("details",{}).get("migration_note")
        if note:
            result["migration_note"]=note
    if args.json:
        print_json(result)
    else:
        print(f"已保存　{DEGREES[state['degree']]} · {PURPOSES[state['purpose']]}　{root}")
        if result.get("migration_note"):
            print(result["migration_note"])
        for i in result["sources"]:
            print(i["id"]+"　"+ROLES[i["role"]]+"　"+i["name"])
    return 0


def main(argv=None):
    for stream in (sys.stdout,sys.stderr):
        if stream and hasattr(stream,"reconfigure"):
            stream.reconfigure(encoding="utf-8",errors="replace")
    args=parser().parse_args(argv)
    try:
        return run(args)
    except (ProjectError,OSError,ValueError,EOFError,KeyboardInterrupt) as exc:
        message=str(exc) or "操作已中断，原稿和既有输出保留。"
        if args.json:
            print_json({"error":message})
        else:
            print("未完成　"+message,file=sys.stderr)
        return 1


if __name__=="__main__":
    raise SystemExit(main())
