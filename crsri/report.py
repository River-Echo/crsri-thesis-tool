"""Private, readable HTML and Markdown review reports. Everything opens offline."""
from __future__ import annotations

from collections import Counter
from html import escape
from pathlib import Path
from urllib.parse import quote

from .common import STATUS as BASE_STATUS, DATA, sha
from .assist import REVIEW_STATES,status_line
from .rules import PRINT, RULES

STAT_NAMES=(("chapters","正文各章"),("appendices","附录"),("figures","带题插图"),("tables","来源表"),
            ("numbered_tables","带题表"),("equations","独立公式"),("inline","行内公式"),
            ("footnotes","脚注"),("references","文献"),("bindings","引用位置"))
CHECK_ORDER=("fail","question","skip","notice","pass")
STATUS={**BASE_STATUS,"question":"待核实"}
SCOPE="仅检查制作、格式和迁移完整性。未评判研究、数据或表达。篇幅统计只计正文段落汉字，排除数字、标点、标题、图表和公式。"
WARNING="本报告及重建材料可能含身份信息、备选版本或签署材料。请留在本机，勿随匿名稿交出。"


def esc(x):
    return escape(str(x),quote=True)


def decision_text(details):
    if details.get("reason"):
        return details["reason"]
    value=details.get("value","")
    if details.get("key","").startswith("repeat."):
        return {"repeat":"允许续页重列同一组名，记录只列一次","keep":"保留原合并，不重列组名"}.get(value,value)
    if details.get("key","").startswith("header."):
        return {"data":"第一行是数据，续页不重复","header":"第一行是栏目，续页重复表头"}.get(value,value)
    if details.get("key","").startswith("usage.") and value=="literal":
        return "按普通文字保留原有标记"
    return value


def md(x):
    return str(x).replace("&","&amp;").replace("<","&lt;").replace(">","&gt;").replace("[","\\[").replace("|","\\|").replace("\r"," ").replace("\n"," ")


def link(target,label,extra=""):
    return f'<a {extra} href="{quote(target, safe="/.")}">{esc(label)}</a>'


def html_table(heads,rows):
    return '<div class="scroll"><table><thead><tr>'+''.join(f'<th>{esc(h)}</th>' for h in heads)+'</tr></thead><tbody>'+''.join(
        '<tr>'+''.join('<td>'+str(v)+'</td>' for v in row)+'</tr>' for row in rows)+'</tbody></table></div>'


def print_note(data):
    numbered=next((p["n"] for p in data["pages"] if p["kind"]=="abstract"),None)
    body=next((p["n"] for p in data["pages"] if p["mode"]=="body"),None)
    pad=[p["n"] for p in data["pages"] if p["kind"]=="pad"]
    if numbered and body:
        if numbered==1:
            front="当前 PDF 从第 1 页中文摘要起双面打印，无单面前页。"
        else:
            first="第 1 页" if numbered==2 else f"第 1–{numbered-1} 页"
            front=f"当前 PDF {first}单面，中文摘要从第 {numbered} 页另起一叠双面打印。"
        return (front+f"正文第 1 页位于 PDF 第 {body} 页。"
                +("第 "+"、".join(map(str,pad))+" 页是双面装订所需的空白背面。" if pad else ""))
    return "当前版本尚未定位中文摘要和正文的完整分页，未确定单双面分界。"


def print_scope(data):
    if data.get("mode")=="anonymous":
        return ("匿名副本的栏目和是否印制以适用的匿名要求为准。不能按普通装订说明补回身份页、署名或签署材料。"
                "下列要求仅适用于完整装订本。"+PRINT)
    return PRINT


def write_reports(folder: Path,data):
    stats=data["statistics"]
    checks=data["checks"]
    groups={k:[c for c in checks if c["status"]==k] for k in CHECK_ORDER}
    counts={k:len(v) for k,v in groups.items()}
    pending=sum(1 for c in checks if c["blocking"])
    pending_line=f"核查清单中尚有 {pending} 项阻止交付。"
    labels={"docx":"可编辑 Word","pdf":"配套 PDF","rebuild":"重建材料（私有）"}
    if data.get("mode")=="anonymous" and data["blocked"]:
        labels.update(docx="内部 Word 预览",pdf="内部 PDF 预览")
    doclinks=[link(v,labels[k],'class="file"') for k,v in data["files"].items()]
    title=data["degree"]+"学位论文 · "+data["purpose"]
    status=data["status"]
    demo=next((c["message"] for c in checks if c["code"] in ("fixture","demo")),"")
    proc=data["word"]
    note=print_note(data)
    scope=print_scope(data)
    signature="签署原件、保密手续及装订实物需由有权人员线下核实。"
    head=data["fields"].get("title","") or "题名未确认"
    summary="　".join(f"{v} {stats[k]}" for k,v in STAT_NAMES if k in stats)
    by_uid={b["id"]:b for b in data["objects"]}
    edition=f"制作轮次 {data['build_id']}，复核批次 {data.get('visual',{}).get('revision',0)}。结论仅适用于这份副本，交付前由 AI 复验当前版本。"
    lines=[f"# {title}核查记录","",f"**{status}**　{md(head)}","",data["created"]+"　·　版本 "+data["version"],"",edition,"",
           "　".join(f"[{labels[k]}]({quote(v)})" for k,v in data["files"].items()),"",WARNING,"",SCOPE,"",summary,"",
           "　".join(f"{STATUS[k]} {counts[k]}" for k in CHECK_ORDER),"",
           pending_line if pending else "",status_line(data),"自动检查与填写者登记的页面观察分开记录。详情见 [可交互报告](核查报告.html)。",""]
    if demo:
        lines[4:4]=["**"+md(demo)+"**",""]
    final=data.get("visual",{}).get("final")
    if final:
        lines+=["## AI 终核","",md(final["source"]),"",md(final["layout"]),""]
    for status_key in CHECK_ORDER:
        if groups[status_key]:
            lines.extend(["## "+STATUS[status_key],""])
            for c in groups[status_key]:
                lines.append("- **"+md(c["where"])+"**　"+("阻止交付　" if c["blocking"] else "")+md(c["message"]))
                if c["key"]:
                    lines.append("  - "+md(" / ".join(c["options"].values())))
            lines.append("")
    lines+=["## 打印与签署","",note,"",scope,"",signature,"",
            "## 依据与复测","", "、".join(data["sources"]),"",
            "原始输入与输出指纹在 [audit.json](audit.json)。原段落、位置与编号映射见 [mapping.json](evidence/mapping.json)，验收清单见 [proof.json](evidence/proof.json)。",
            "","本地核查只覆盖已列明范围。复杂对象、图片内文字和实际印刷效果需按原件复核。"]
    (folder/"核查报告.md").write_text("\n".join(lines)+"\n",encoding="utf8")
    css=(DATA/"report.css").read_text("utf8")
    out=[f'''<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src 'self' data: file:; style-src 'unsafe-inline'">
<title>{esc(title)}核查报告</title><style>{css}</style></head><body>
<header><div class="bar"><strong><i></i>长江科学院<span>学位论文制作工具</span></strong>
<nav><a href="#review">核查</a><a href="#pages">逐页</a><a href="#map">引用</a><a href="#rules">依据</a></nav></div></header>
<main><article class="hero"><div class="kicker">本地核查　/　{esc(title)}</div>
<h1>{esc(head)}</h1><div class="state {'bad' if data['failed'] else 'pending' if data['blocked'] else 'good'}">{esc(status)}</div>
{('<p><strong>'+esc(demo)+'</strong></p>') if demo else ''}
<p>{esc(summary)}</p><p>{esc(pending_line) if pending else ''}{esc(status_line(data))}</p><div class="files">{''.join(doclinks)}</div>
<small>{esc(edition)}<br>{esc(WARNING)}</small></article><div class="numbers">''']
    for k in CHECK_ORDER:
        target=k if groups[k] else "review"
        out.append(f'<a class="num {k}" href="#{target}"><strong>{counts[k]}</strong><span>{STATUS[k]}</span></a>')
    out.append(f'''</div><section id="review"><h2>核查结果</h2><p>{esc(SCOPE)}</p>
<p class="muted">生成于 {esc(data['created'])}　·　工具 {esc(data["version"])}　·　Word {esc(proc.get("build","未运行"))}　·　PDF {len(data["pages"])} 页</p>''')
    for k in CHECK_ORDER:
        if not groups[k]:
            continue
        open_=" open" if k in ("fail","question","skip") or any(c["blocking"] for c in groups[k]) else ""
        out.append(f'<details id="{k}"{open_}><summary><b class="chip {k}">{STATUS[k]}</b> {counts[k]} 项</summary>')
        for r in groups[k]:
            opts=""
            if r["key"]:
                opts='<div class="answers">可在对话中说明选择<ul>'+''.join(
                    f'<li>{esc(v)}</li>' for v in r["options"].values())+'</ul></div>'
            tag='<b class="chip question">阻止交付</b> ' if r["blocking"] else ""
            out.append(f'<div class="item"><strong>{esc(r["where"])}</strong><div>{tag}{esc(r["message"])}{opts}</div></div>')
        out.append("</details>")
    out.append(f'</section><section><h2>打印与签署</h2><p>{esc(note)}</p><p>{esc(scope)}</p><p>{esc(signature)}</p></section>')
    out.append('<section id="pages"><h2>逐页核对</h2>')
    if final:
        out.append('<h3>AI 对照原稿终核</h3><p>'+esc(final["source"])+'</p><p>'+esc(final["layout"])+'</p>')
    if data["pages"]:
        v=data.get("visual",{})
        out.append('<p><strong>'+esc(status_line(data))+'</strong></p>')
        if v:
            out.append('<p class="muted">自动渲染和目检分别记录。以下由查看者登记，仅适用于本轮。'+link("逐页复核清单.json","查看本轮清单")+'</p>')
            current=v["current"]
            if current:
                out.append('<details'+(' open' if v["issues"] else '')+'><summary>逐页观察与问题</summary>')
                out.append(html_table(["物理页","查看者","结果","观察记录"],[
                    [link(f"pages/{r['n']:03d}.jpg",str(r["n"])),esc(r["reviewer"]),esc(REVIEW_STATES[r["status"]]),esc(r["note"])]
                    for r in sorted(current.values(),key=lambda i:i["n"])]))
                out.append('</details>')
        out.append('<p>页序按 PDF 物理页计。缩略图链接到本轮页面图。实际印刷与签字另行核验。</p><div class="gallery">')
        for p in data["pages"]:
            n=p["n"]
            tag="装订留白" if p["kind"]=="pad" else p["title"]
            file=f"pages/{n:03d}.jpg"
            cls="warn" if p["issues"] or any(p[k] for k in ("missing","outside","overlap")) else ""
            seen=v.get("current",{}).get(str(n))
            state=(seen["reviewer"]+" · "+REVIEW_STATES[seen["status"]]) if seen else "未登记目检"
            if p.get("hints"):
                state+=" · 断行提示 "+str(len(p["hints"]))+" 处"
            if seen and seen["status"]!="pass":
                cls="warn"
            out.append(f'<a class="view {cls}" href="{file}"><img loading="lazy" src="{file}" alt="第 {n} 页"><div><b>{n:02d}</b>　{esc(tag)}<em>{esc(p["label"])}</em></div><small>{esc(state)}</small></a>')
        out.append("</div>")
    else:
        out.append("<p>未获得可核对的 PDF 页面。</p>")
    out.append('</section><section id="map"><h2>来源与编号</h2>')
    out.append(html_table(["原始文件","角色","来源标识","SHA-256 前 16 位"],
                          [[esc(i["name"]),esc(i["role"]),esc(i["id"]),esc(i["sha256"][:16])] for i in data["inputs"]]))
    out.append('<details><summary>编号对象及原位置</summary>')
    out.append(html_table(["文件及对象位置","类别","原号","新号","标题"],
        [[esc(b["source"]+" · "+b["location"]),esc(b["role"]),esc(b["original"]),esc(b["number"]),esc(b["title"])]
         for b in data["objects"]]))
    out.append('</details><details><summary>交叉引用和引文逐处追踪</summary>')
    rows=[]
    for b in data["bindings"]:
        targets=[by_uid[k] for k in b["targets"] if k in by_uid]
        rows.append([esc(b["source"]+" · "+b["location"]+" / "+str(b["offset"]+1)),esc(b["original"]),esc(b["display"]),
                     "<br>".join(esc(t["source"]+" · "+t["location"]+"　"+t["title"][:55]) for t in targets)])
    out.append(html_table(["文件 · 对象 / 字符","原文","输出","实际目标"],rows))
    out.append('</details><details><summary>位置调整记录</summary>')
    out.append(html_table(["来源标识","相邻位置","操作"],[[esc(m["id"]),esc(m["to"]),esc(m["reason"])] for m in data["moves"]]))
    out.append('</details>')
    out.append('<details><summary>作者决定与版面调整记录</summary>')
    out.append(html_table(["时间","动作","依据或位置"],[
        [esc(r["time"][:19].replace("T"," ")),esc(r["action"]),esc(r["details"].get("where",r["details"].get("id","")))+" "+
         esc(decision_text(r["details"]))] for r in data["revisions"]]))
    out.append('</details></section><section id="rules"><h2>执行依据与分歧处理</h2>')
    out.append('<p>'+esc("　·　".join(data["sources"]))+'</p>')
    out.append('<details><summary>展开规范与检查方法</summary>')
    out.append(html_table(["范围","条文或批注","适用方式","执行口径","检查方法"],[
        [esc(r["scope"]),esc(r["source"]),esc(r["strength"]),esc(r["rule"]),esc(r["check"])] for r in RULES.values()]))
    out.append('</details><p class="muted">C 编号对应 2026 学院 Word 的原始批注 ID。保留局部差异，待有新正式文件后核对。</p>')
    out.append('<div class="files">'+link("audit.json","完整清单")+link("evidence/proof.json","复核证据")+link("evidence/mapping.json","映射记录")+link("核查报告.md","文本报告")+'</div></section></main>')
    out.append('<footer>本地处理　·　禁止将含身份或签字的材料随匿名论文分发</footer></body></html>')
    (folder/"核查报告.html").write_text("".join(out),encoding="utf8")
    for name in ("核查报告.html","核查报告.md"):
        data.setdefault("fingerprints",{})[name]=sha(folder/name)
