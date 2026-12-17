"""Intake, structural recovery, metadata evidence and dependency-ordered questions."""
from __future__ import annotations

import re
from copy import deepcopy
from collections import Counter, defaultdict
from dataclasses import dataclass, field

from .common import DEGREES, PLACEHOLDER, Audit, ProjectError, clean_value, compact, inside, stable
from .ooxml import M, NS, W, Source, paragraph_blocks, revision_filter, style, text, val
from .prelim import COMMITTEE, IDENTITY
from .project import ENUMS, FIELDS, STRUCTURE, select
from .rules import LIMITS

FRONT = {"abstract","abstract_en","preface","toc","figlist","tablist","symbols","glossary"}
PRESERVE = {"abstract","abstract_en","preface","symbols","glossary","chapter","appendix","references",
            "acknowledgments","results","biography","index","afterword","other"}
ALIASES = {
    "摘要":"abstract","中文摘要":"abstract","abstract":"abstract_en","英文摘要":"abstract_en",
    "目录":"toc","目次":"toc","contents":"toc","tableofcontents":"toc",
    "插图清单":"figlist","插图目录":"figlist","图目录":"figlist","图清单":"figlist",
    "附表清单":"tablist","表目录":"tablist","表清单":"tablist","表格目录":"tablist",
    "图表清单":"figlist","图表目录":"figlist","主要符号表":"symbols","符号表":"symbols",
    "符号说明":"symbols","主要符号说明":"symbols","缩略语表":"symbols","缩略词表":"symbols",
    "符号和缩略语说明":"symbols","术语表":"glossary","前言":"preface","序言":"preface",
    "参考文献":"references","references":"references","致谢":"acknowledgments",
    "鸣谢":"acknowledgments","谢辞":"acknowledgments","acknowledgements":"acknowledgments","acknowledgments":"acknowledgments",
    "作者简历":"biography","个人简历":"biography","索引":"index","后记":"afterword",
    "独创性声明":"sign","原创性声明":"sign","学位论文独创性声明":"sign","学位论文原创性声明":"sign",
    "学位论文使用授权说明":"sign","使用授权说明":"sign","学位论文版权使用授权书":"sign",
    "封面":"meta","封面信息":"meta","书脊信息":"meta","中文题名页信息":"meta",
    "答辩委员会信息":"meta","英文题名页信息":"meta","题名页":"meta","中文题名页":"meta",
    "英文题名页":"meta","封底信息":"back","封底式样":"back","封底":"back",
    "引言":"chapter","绪论":"chapter","绪言":"chapter","结论":"chapter",
    "结论与展望":"chapter","结论和展望":"chapter","结语":"chapter","总结与展望":"chapter",
    "研究成果":"results","科研成果":"results","攻读学位期间的研究成果":"results",
}
MAIN_HEADING = re.compile(r"^第\s*([〇零一二三四五六七八九十百\d]+)\s*章\s*[:：、.．]?\s*(.*)$")
APP_HEADING = re.compile(r"^附\s*录(?:\s*([A-ZＡ-Ｚ]|\d{1,2})(?![a-zA-ZＡ-Ｚａ-ｚ\d.．]))?(?:\s*[：:、\-—]?\s*)(.*)$")
LEVEL_HEADING = re.compile(r"^((?:\d++|[A-ZＡ-Ｚ])(?:[.．]\d++){1,8}+)(?:[.．、:：]\s*|\s+|(?=[^\d.．\s]))(\S.*)$")
NUMBER_HEADING = re.compile(r"^([1-9１-９]\d?)(?:[\s、]+|[.．](?!\d)\s*)([^\s].*)$")
REF_ITEM = re.compile(r"^\s*[\[［]\s*(\d{1,5})\s*[\]］]\s*(.+)$",re.S)
KEYS = re.compile(r"^(关\s*键\s*[词字]|Key\s*words?)\s*[:：]\s*(.*)$",re.I|re.S)
NUM_SEP = r"[-.．－–—‐‑−]"
NUM_PART = r"(?:[A-Za-zＡ-Ｚａ-ｚ]|\d+)(?:\s*"+NUM_SEP+r"\s*\d+)?"
CAP = re.compile(r"^(续\s*)?(图|表)\s*("+NUM_PART+r")"
                 r"(?![A-Za-zＡ-Ｚａ-ｚ\d]|\s*"+NUM_SEP+r"\s*\d)(?:\s*[：:、]\s*|\s*)(.*)$",re.S)
SUFFIX = re.compile(r"[（(]\s*续(?:表)?\s*[）)]")
EQ_LABEL = re.compile(r"[\s#]*[（(]\s*("+NUM_PART+r")\s*[）)]\s*$")
TOC_PAGE = re.compile(r"(?:[.．·…]{2,}|\t)\s*(?:\d+|[IVXLCDM]+|[Ⅰ-Ⅻⅰ-ⅻ]+)\s*$",re.I)
MEASUREMENT = re.compile(r"^(?:[kcmμµn]?m(?:[²³23]|/s)?|[kmg]?g|[kmμ]?L|[kM]?N|[kM]?Hz|[kMG]?Pa|"
                         r"[mμ]?s|min|h|d|[km]?W|[km]?V|[k]?J|[k]?mol|℃|°C|[%％‰])(?=$|[^A-Za-z])",re.I)
LABELS = {
    "论文中文题名":"title","论文正题名":"title","中文题名":"title","论文题目":"title","中文题目":"title","题名":"title",
    "论文中文副题名":"subtitle","论文副题名":"subtitle","中文副题名":"subtitle","副题名":"subtitle",
    "论文英文题名":"title_en","论文外文题名":"title_en","英文题名":"title_en","英文题目":"title_en","论文英文副题名":"subtitle_en",
    "论文作者姓名":"author","作者姓名":"author","研究生姓名":"author","姓名":"author","学号":"student_id",
    "学位类别":"degree_type","研究方向":"direction","专业":"major","专业名称":"major",
    "指导教师":"supervisor","指导教师姓名":"supervisor","导师":"supervisor","导师姓名":"supervisor",
    "指导教师单位":"supervisor_unit","导师单位":"supervisor_unit","分类号":"classification","中图分类号":"classification",
    "UDC":"udc","密级":"secret","学校代码":"school_code","培养单位":"unit","学校名称":"unit",
    "论文语种":"language","语种":"language","论文摘要语种":"abstract_language","摘要语种":"abstract_language",
    "论文页数":"page_count","论文字数":"word_count","答辩委员会主席":"chair","答辩委员会成员":"committee",
    "论文提交日期":"submitted","论文答辩日期":"defended","学位授予日期":"awarded","论文授予日期":"awarded",
    "提交日期":"submitted","答辩日期":"defended","授予日期":"awarded","封面年月":"cover_date",
    "英文学位名称":"degree_en","英文学位":"degree_en","作者英文名":"author_en","培养单位英文名":"unit_en",
    "导师英文名":"supervisor_en","英文页年月":"cover_date_en",
}
META_RE = re.compile(r"(?:^|[\s\t])("+ "|".join(re.escape(k) for k in sorted(LABELS,key=len,reverse=True)) +r")\s*[:：]\s*")
KINDS = {"abstract":"摘要","abstract_en":"ABSTRACT","toc":"目录","figlist":"插图清单","tablist":"附表清单",
         "symbols":"主要符号表","references":"参考文献","acknowledgments":"致谢","results":"科研成果",
         "preface":"前言","glossary":"术语表","biography":"作者简历","index":"索引","afterword":"后记"}


def norm_id(s):
    # Normalize identifiers only. Values and titles retain the author's spelling.
    parts=re.sub(NUM_SEP,".",compact(s))
    return "".join(chr(ord(c)-0xfee0) if "０"<=c<="９" or "Ａ"<=c<="Ｚ" or "ａ"<=c<="ｚ" else c for c in parts).upper()


def tokens(s,english=False):
    if not s:
        return []
    sep = r"[;；]" if re.search(r"[;；]",s) else r"[,，、]"
    return [i.strip().rstrip("。，,;；") for i in re.split(sep,s) if i.strip().rstrip("。，,;；")]


@dataclass(eq=False)
class Block:
    src: Source
    loc: str
    node: object
    raw: str
    role: str="p"
    title: str=""
    old: str=""
    new: str=""
    level: int=0
    linked: object=None
    owner: object=None
    spans: list=field(default_factory=list)
    aliases: list=field(default_factory=list)
    more: list=field(default_factory=list)
    split: list=field(default_factory=list)
    children: list=field(default_factory=list)
    label_span: tuple|None=None

    @property
    def sid(self):
        return self.src.id

    @property
    def uid(self):
        return self.sid+"_"+self.loc.replace(".","_")

    @property
    def where(self):
        return self.src.where(self.loc)

    @property
    def mark(self):
        return "CR"+stable(self.uid)[:14]

    @property
    def allowed(self):
        if self.node.tag==W+"tbl" or hasattr(self,"attachment"):
            return ("auto",)
        if (not self.raw or any(n.tag in (W+"drawing",W+"pict",W+"object",W+"sym",W+"footnoteReference",M+"oMath")
                                for n in self.node.iter())):
            return ("auto","p")
        return tuple(STRUCTURE)

    def record(self):
        return dict(id=self.uid, source=self.src.name, location=self.loc, role=self.role,
                    original=self.old, number=self.new, title=self.title, bookmark=self.mark)


@dataclass(eq=False)
class Section:
    kind: str
    head: Block|None
    title: str
    blocks: list=field(default_factory=list)
    prefix: str=""
    original: str=""

    def add(self,b):
        b.owner=self
        self.blocks.append(b)


class Plan:
    def __init__(self,root,state):
        self.root=root
        self.state=state
        self.degree=DEGREES[state["degree"]]
        self.purpose=state["purpose"]
        self.anon=self.purpose=="anonymous"
        self.policy=state.get("anonymous",{}) if self.anon else {}
        if self.policy and not any(i["role"]=="policy" and i["id"]==self.policy.get("source") for i in state["inputs"]):
            self.policy={}
        self.omit=set(self.policy.get("omit",[]))
        self.audit=Audit()
        self.inventory=[]
        self.sources=[]
        self.selected=[]
        self.blocks=[]
        self.aux={}
        self.fields={}
        self.evidence=defaultdict(list)
        self.sections=[]
        self.skipped=[]
        self.moves=[]
        self.bindings=[]
        self.targets=[]
        self.pending_figures=set()
        self.stats={}
        self.signs={}
        self.original_order=[]
        self.keywords=[]
        self.keywords_en=[]
        self.hold=False

    def question(self, code, where, message, key, options):
        answer=self.state["decisions"].get(key)
        if answer in options:
            return answer
        self.audit.add(code,"question",where,message,key=key,options=options)
        return None

    def skip(self,b,reason):
        self.skipped.append(dict(id=b.uid, location=b.where, role=reason, source_text=b.raw))

    def add_evidence(self,k,value,b):
        value=clean_value(value)
        if value and not re.fullmatch(r"[_\s·]+",value):
            item=dict(value=value,where=b.where,uid=b.uid)
            if item not in self.evidence[k]:
                self.evidence[k].append(item)

    def plain(self):
        return dict(inventory=self.inventory,selected=self.selected,fields=self.fields,evidence=dict(self.evidence),
                    structure=self.structure(),
                    sections=[dict(kind=s.kind,title=s.title,blocks=len(s.blocks),prefix=s.prefix,
                                   source=s.head.uid if s.head else None) for s in self.sections],
                    statistics=self.stats,objects=[t.record() for t in self.targets],
                    bindings=self.bindings,moves=self.moves,excluded=self.skipped,
                    checks=self.audit.dump(),hold=self.hold,blocked=self.audit.blocked,
                    pending_count=sum(r.blocking for r in self.audit.rows))

    def structure(self):
        skipped={k["id"]:k["role"] for k in self.skipped}
        return [dict(id=b.uid,source=b.src.name,location=b.loc,text=b.raw,role=b.role,level=b.level,
                     disposition=skipped.get(b.uid,"保留"),override=self.state["decisions"].get("structure."+b.uid,"auto"),
                     options={k:STRUCTURE[k] for k in b.allowed}) for b in self.blocks]


def _inventory(src):
    inv=src.inventory()
    if not inv["revisions"]:
        # A candidate and an attachment get the same read-only checks. With tracked
        # changes, the working view must wait until the text version is selected.
        inv["flags"].extend(src.prepare_view())
        inv["headings"]=[[loc,level,text(n,breaks=True)[:120]] for loc,n in paragraph_blocks(src.body)
                         if n.tag==W+"p" and not src.toc_entry(n) and (level:=src.para_level(n) or src.hints.get(n))]
        by_loc={loc:node for node,loc in src.locations.items()}
        for rec in inv["tables"]:
            rec["rows"]=len(by_loc[rec["loc"]].findall(W+"tr"))
    return inv


def inspect_source(plan,info,selected):
    try:
        src=Source(inside(plan.root,info["path"]),info)
        inv=_inventory(src)
    except (ProjectError,ValueError,KeyError) as exc:
        plan.inventory.append(dict(id=info["id"],name=info["name"],error=str(exc),role=info["role"]))
        if selected:
            plan.audit.add("source","fail",info["name"],str(exc))
            plan.hold=True
        return None
    plan.inventory.append(inv)
    if not selected:
        return None
    audit=plan.audit
    waiting=False
    if inv["revisions"]:
        locs=", ".join(dict.fromkeys(str(f["location"]) for f in inv["flags"] if f["type"].startswith("修订")))[:100]
        contexts=list(dict.fromkeys((flag["before"],flag["after"]) for flag in inv["flags"] if "after" in flag))
        sample=(" 首处所在段修改前“"+contexts[0][0][:80]+"”，修改后“"+contexts[0][1][:80]+"”。") if contexts else ""
        choice=plan.question("revision",src.name+" · "+locs,f"检测到 {inv['revisions']} 处修订，请决定工作副本采用哪个文本版本。"+sample,
                             "revision."+src.id,{"accept":"采用修订后文字","reject":"采用修订前文字","hold":"暂缓处理，保留两个版本"})
        if choice in ("accept","reject"):
            try:
                for _,obj in src.all_parts():
                    revision_filter(obj,choice)
            except ProjectError as exc:
                audit.add("revision","question",src.name,str(exc))
                waiting=True
        else:
            if choice=="hold":
                audit.add("revision","question",src.name,"已选择暂缓处理修订，原件保留，后续可以在对话中决定版本。")
            waiting=True
    if inv["comments"]:
        anchors=", ".join(str(f["location"]) for f in inv["flags"] if f["type"].startswith("批注 "))[:100]
        first=next(f for f in inv["flags"] if f["type"].startswith("批注 "))
        sample=" 首条关联“"+(first["anchor"] or first["context"])[:55]+"”，批注“"+first["text"][:100]+"”。"
        choice=plan.question("comment",src.name+" · "+anchors,f"检测到 {inv['comments']} 条批注。批注原文保留在原件，是否在排版副本去除？"+sample,
                             "comment."+src.id,{"omit":"副本去批注，档案保留原稿","hold":"暂缓处理，保留原批注"})
        if choice!="omit":
            if choice=="hold":
                audit.add("comment","question",src.name,"已选择暂不去批注，后续可以在对话中说明处理意见。")
            waiting=True
    if not waiting and inv["revisions"]:
        try:
            inv["flags"].extend(src.prepare_view())
        except (ProjectError,ValueError,KeyError) as exc:
            audit.add("source","fail",src.name,"无法核对工作副本。"+str(exc))
            waiting=True
    simple={"合并单元格","外部超链接","符号字体","静态内容控件"}
    for flag in inv["flags"]:
        k=flag["type"]
        if k.startswith(("批注 ","修订 ")):
            continue
        critical=flag.get("hold") or k not in simple
        msg={"合并单元格":"保留合并结构，核对跨行关系。","外部超链接":"保留常规网址，不访问目标。",
             "浮动图形":"可识别的内嵌图片按原比例转行内，AI 需核实位置。","失效关系":"缺少链接目标，需要对应原件。",
             "外部链接":"不下载外部资源，需要相应的原图或对象附件。","疑似扫描稿":"若有可编辑原件可在对话中提供，AI 需逐页核实图片。",
             "外部或活动域":"原始指令不会执行。AI 需核对缓存文本。","尾注":"当前仅原生迁移脚注，需要确认尾注处理方式。",
             "静态内容控件":"按可见结果清点，原有控件保留在原件。"}
        audit.add("object","question" if critical else "notice",src.name+" · "+str(flag["location"]),
                  k+"。"+flag.get("detail",msg.get(k,"保留原件，需由 AI 逐项复核或核实是否另有兼容材料。")))
        if flag.get("hold") or k in ("嵌入对象","活动或嵌入部件","外部内容","失效关系","尾注","文本框",
                                     "旧式图形","外部链接","嵌套表格","兼容分支","子文档","拼音指南","关联内容"):
            waiting=True
    if inv["fields"]:
        audit.add("fields","notice",src.name,"原稿域采用可见结果。目录和已绑定编号重新建域，第三方引文库等链接功能留在原稿。")
    if waiting:
        plan.hold=True
        return None
    return src


def inspect_aux(plan,info):
    path=inside(plan.root,info["path"])
    ext=path.suffix.lower()
    item=dict(id=info["id"],name=info["name"],role=info["role"],sha256=info["sha256"],size=info["size"])
    try:
        if ext==".pdf":
            from pypdf import PdfReader
            pdf=PdfReader(path)
            item["pages"]=len(pdf.pages)
            item["image_pages"]=[i for i,p in enumerate(pdf.pages,1) if not compact(p.extract_text())]
            if item["image_pages"]:
                plan.audit.add("scans","notice",info["name"],f"可能为扫描件的页面 {item['image_pages'][:30]}，未自动识别或重建文字。")
            if info["role"] in ("authorization","declaration") and item["pages"]!=1:
                raise ProjectError("签署材料须由作者明确指定单页文件。")
        elif ext in (".jpeg",".jpg",".png",".tiff",".tif"):
            from PIL import Image
            with Image.open(path) as im:
                item["pixels"]=list(im.size)
                im.verify()
        elif ext==".docx":
            item.update(_inventory(Source(path,info)))
    except Exception as exc:
        item["error"]=str(exc)
        role=info["role"]
        signed=role in ("authorization","declaration")
        if signed and ("signatures" in plan.omit or plan.signs.get(role,{}).get("id")!=info["id"]):
            plan.audit.add("attachment","notice",info["name"],"本轮未使用此签署材料，原件已归档。读取失败。"+str(exc))
        elif role!="reference":
            plan.audit.add("attachment","fail",info["name"],"附件读取失败。"+str(exc))
            if signed:
                plan.hold=True
    if info["role"]=="attachment" and info["id"] not in plan.state.get("picture_links",{}):
        plan.audit.add("attachment","question",info["name"],"附件已登记。请说明是分稿、签署整页、匿名依据还是只供比对。涉及插入的材料还需说明对应位置。")
    plan.inventory.append(item)


def structure_hint(src,node,t,prev_kind):
    """Use explicit labels first, then numbered headings, paired bookmarks and styles."""
    if src.toc_entry(node) or any(re.match(r"^(?:caption|题注)",name,re.I) for name in src.style_names(node)):
        return None
    # A coherent, nested outline spans whole sections. A damaged Heading 3
    # style on a top-level section must not override that independent evidence.
    depth=src.hints.get(node,0)
    h=src.para_level(node)
    nested=depth and len(src.hints)>=3 and any(level>1 for level in src.hints.values())
    if nested:
        h=depth
    label=compact(t).lower().strip("：:")
    if label in ALIASES:
        kind=ALIASES[label]
        if h>1 and kind in ("chapter","results","index","afterword","biography","references","acknowledgments"):
            return "heading",h,"",t
        return kind,1, "",KINDS.get(kind,t)
    if re.fullmatch(r"攻读.{0,12}(?:期间|阶段).{0,10}(?:成果|论文|情况)",label) or re.fullmatch(r"在读期间.{0,15}成果",label):
        return "results",1,"",t
    is_short=0<len(t)<=100 and not re.search(r"[。！？；;]$",t)
    if not t or not is_short and not h:
        return None
    m=MAIN_HEADING.match(t)
    if m and (h or depth or not re.search(r"[，,。；：:]|^(?:中|的|所示|介绍了|主要|已|为|给出)",m[2])):
        return "chapter",1,norm_id(m[1]),m[2].strip()
    m=APP_HEADING.match(t)
    if m and (h or depth or (not m[2] or m[1] and re.match(r"^附\s*录\s*(?:[A-ZＡ-Ｚ]|\d{1,2})(?:\s|[:：]|$)",t)
                                 and not re.match(r"^(?:中|的|所示|主要|已|为|给出)",m[2]))):
        return "appendix",1,norm_id(m[1] or ""),m[2].strip()
    if h>1 and re.fullmatch(r"(?:\d+|[A-ZＡ-Ｚ])(?:[.．]\d+){1,8}",t):
        return "heading",h,norm_id(t),""
    m=LEVEL_HEADING.match(t)
    if m and (h or depth or (re.match(r"^[\dA-Z.．]+[\s、]",t) and len(t)<55
                                and not re.search(r"[，,。]",t) and not MEASUREMENT.match(m[2]))):
        orig=norm_id(m[1])
        return "heading",orig.count(".")+1,orig,m[2].strip()
    m=NUMBER_HEADING.match(t)
    if m and (h==1 or depth==1 or (not h and len(t)<=35 and not re.search(r"[，,。％%]",t)
             and not MEASUREMENT.match(m[2]) and node.find("w:pPr/w:numPr",NS) is None)):
        return "chapter",1,norm_id(m[1]),m[2].strip()
    if re.match(r"^(?:图|表|续表)\s*[\dA-Z]|^注[：:]|^\[",t) or KEYS.match(t):
        return None
    lev=h or depth
    if lev==1:
        return "chapter",1,"",t
    if lev>1:
        return "heading",lev,"",t
    return None


def parse_labels(plan,b):
    def labeled_values(line):
        hits=list(META_RE.finditer(line))
        for i,hit in enumerate(hits):
            value=line[hit.end():hits[i+1].start() if i+1<len(hits) else None].strip()
            if value and len(value)<250 and not re.search(r"(和|与|、).{0,7}日期[:：]",value):
                plan.add_evidence(LABELS[hit[1]],value,b)
        return bool(hits)
    if b.node.tag==W+"tbl":
        recognized=False
        complete=True
        for row in b.node.findall("w:tr",NS):
            # Never concatenate adjacent table cells into a single candidate value.
            entries=[text(c,breaks=True).strip() for c in row.findall("w:tc",NS)]
            covered=set()
            for i,entry in enumerate(entries):
                if labeled_values(entry):
                    recognized=True
                    covered.add(i)
            for i,s in enumerate(entries[:-1]):
                key=LABELS.get(compact(s).strip(":："))
                if key:
                    recognized=True
                    covered.add(i)
                    v=entries[i+1].strip(":： ")
                    if compact(v).strip(":：") in LABELS or META_RE.match(v):
                        continue
                    plan.add_evidence(key,v,b)
                    covered.add(i+1)
            if any(value and i not in covered for i,value in enumerate(entries)):
                complete=False
        return recognized and complete
    t=text(b.node,breaks=True).strip()
    recognized=labeled_values(t)
    if re.match(r"^By\s+\S",t,re.I):
        plan.add_evidence("author_en",re.sub(r"^By\s+","",t,flags=re.I),b)
        return True
    if re.match(r"^(?:Dissertation |Thesis )?Supervisor\b",t,re.I):
        plan.add_evidence("supervisor_en",re.sub(r"^.*?Supervisor\s*[:：]?\s*","",t,flags=re.I),b)
        return True
    if re.match(r"^(?:Doctor|Master) of [A-Za-z]",t,re.I):
        plan.add_evidence("degree_en",t,b)
        return True
    if re.match(r"^申请学位(?:级别)?\s*[:：]",t):
        if ("博士" in t and plan.degree=="硕士") or ("硕士" in t and plan.degree=="博士"):
            plan.audit.add("degree","notice",b.where,"旧封面学位与本轮确认不同。按作者本轮选择联动，旧字段保留在清单。")
    return recognized


def display_paragraph(table):
    """Recognize only the intact three-cell layout generated by this tool.

    A changed panel falls back to normal table intake. Do not discard additions
    or infer a label by column position in an arbitrary author table.
    """
    if table.tag!=W+"tbl" or val(table,"w:tblPr/w:tblCaption")!="CRDisplayEquation":
        return table
    rows=table.findall(W+"tr")
    if len(rows)!=1 or len(rows[0].findall(W+"tc"))!=3:
        return table
    cells=rows[0].findall(W+"tc")
    if any(len(c.findall(W+"p"))!=1 for c in cells) or len(list(table.iter(W+"p")))!=3:
        return table
    left,center,right=(c.find(W+"p") for c in cells)
    if (text(left,breaks=True).strip() or text(center,math=False).strip() or
            not EQ_LABEL.fullmatch(text(right).strip()) or center.find("m:oMathPara/m:oMath",NS) is None
            or any(n.tag in (W+"sym",W+"drawing",W+"pict",W+"footnoteReference",W+"object",W+"numPr")
                   for n in table.iter()) or any(n.tag==M+"oMath" for n in (*left.iter(),*right.iter()))):
        return table
    paragraph=deepcopy(center)
    paragraph.extend(deepcopy(n) for n in right if n.tag!=W+"pPr")
    return paragraph if text(paragraph)==text(table) else table


def read_blocks(src):
    blocks=[]
    for loc,n in paragraph_blocks(src.body):
        ref=src.locations.get(n,loc)
        n=display_paragraph(n)
        raw=text(n,breaks=True).strip()
        if not raw and n.tag!=W+"tbl" and not any(n.find(".//"+p, NS) is not None for p in
            ("w:drawing","m:oMath","w:footnoteReference","w:sym","w:pict","w:object")):
            continue
        blocks.append(Block(src,ref,n,raw))
    return blocks


def parse_doc(plan,src):
    blocks=read_blocks(src)
    plan.blocks.extend(blocks)
    # Leaders/tabs are structural separators. In the Word XML, they are not w:t text.
    # Only normalize the classification copy; prose itself comes from the original runs.
    labels=[re.sub(r"[\t\r\n]+"," ",b.raw) for b in blocks]
    markers=[structure_hint(src,b.node,t,None) if b.node.tag==W+"p" else None for b,t in zip(blocks,labels)]
    # A title on a cover can be Heading 1. Use neighboring metadata, never the degree printed there.
    front_i=next((i for i,m in enumerate(markers) if m and m[0] in ("abstract","abstract_en","meta","sign","toc","symbols")),None)
    title_hint=False
    if blocks:
        tt=labels[0]
        ts=src.styles.get(style(blocks[0].node),style(blocks[0].node)).lower()
        title_hint=not src.toc_entry(blocks[0].node) and (ts in ("title","标题","论文题目") or (front_i is not None and 0<front_i and len(tt)<70
                    and not (markers[0] and markers[0][0] in ("abstract","abstract_en","preface","meta","sign","back"))
                    and not MAIN_HEADING.match(tt) and ALIASES.get(compact(tt))!="chapter" and not re.search(r"[。！？；]$",tt))
                    or (any(META_RE.search(b.raw) for b in blocks[1:6]) and len(tt)<90 and not markers[0]))
    sec=None
    last_kind="meta" if title_hint or (front_i is not None and front_i<=1) else ""
    start_chapter=False
    for j,b in enumerate(blocks):
        node,t=b.node,labels[j]
        hint=markers[j]
        style_id=style(node)
        override=plan.state["decisions"].get("structure."+b.uid,"auto")
        if override not in b.allowed:
            raise ProjectError(b.where+" 的栏目决定与当前内容不兼容，请撤回后重试。")
        if override in ("title","title_en","layout"):
            if override!="layout":
                plan.add_evidence(override,t,b)
            plan.skip(b,"作者指定 "+STRUCTURE[override])
            if not sec:
                last_kind="meta"
            continue
        if override!="auto":
            if override=="p":
                hint=None
                if last_kind in ("toc","figlist","tablist","sign","back","meta"):
                    last_kind=""
            elif override.startswith("h") and override[1:].isdigit():
                m=LEVEL_HEADING.match(t)
                hint=("heading",int(override[1:]),m[1] if m else "",m[2] if m else t)
            elif override in ("chapter","appendix"):
                m=(MAIN_HEADING.match(t) or NUMBER_HEADING.match(t)) if override=="chapter" else APP_HEADING.match(t)
                hint=(override,1,(m[1] or "") if m else "",m[2] if m else t)
            else:
                hint=(override,1,"",KINDS.get(override,t))
        elif j==0 and title_hint and "title" in b.allowed and len(t)<=150 and not META_RE.search(t):
            plan.add_evidence("title",t,b)
            plan.skip(b,"封面题名")
            if ts not in ("title","标题","论文题目") and not any(META_RE.search(other.raw) for other in blocks[1:6]):
                plan.audit.add("title","question",b.where,"依据前置栏目位置暂作题名。请确认此处是题名、正文还是章题。")
            last_kind="meta"
            continue
        if override=="auto" and j==1 and title_hint and not hint and "title_en" in b.allowed and re.fullmatch(r"[A-Za-z][ -~–—’‘“”é]+",t) and len(t)>10 and not META_RE.search(t):
            plan.add_evidence("title_en",t,b)
            plan.skip(b,"英文题名")
            continue
        if override=="auto" and node.tag==W+"p":
            in_toc=last_kind in ("toc","figlist","tablist")
            page_tail=TOC_PAGE.search(b.raw)
            entry=src.toc_entry(node)
            manual=page_tail and (entry or in_toc and (hint or not page_tail[0].startswith("\t")))
            if node in src.toc_nodes or manual or (entry and re.search(r"(?:\s|^)\d+$",t)):
                if "layout" in b.allowed:
                    plan.skip(b,"重建目录条目")
                    continue
                plan.audit.add("structure","question",b.where,"疑似目录条目含特殊对象，保留原始段落，请核对目录边界。")
            elif entry and not in_toc:
                plan.audit.add("structure","question",b.where,"目录样式缺少可识别页码或目录域，不能按旧版式删除，保留原文。")
        if override=="auto" and hint and hint[0]=="heading" and last_kind in ("results","acknowledgments","biography","references"):
            hint=None
        if override=="auto" and hint and hint[0]=="chapter" and last_kind in ("results","references") and not hint[2] and not MAIN_HEADING.match(t):
            hint=None
        if hint and "chapter" not in b.allowed:
            hint=None
            plan.audit.add("heading","question",b.where,"疑似标题含数学、脚注或图形，保留完整正文对象，需确认栏目。")
        if hint and override=="auto" and hint[0] in ("chapter","heading") and not src.para_level(node) and not src.hints.get(node) and not MAIN_HEADING.match(t) and compact(t) not in ALIASES:
            plan.audit.add("heading","question",b.where,"仅从编号推断为标题。请确认此处的标题层级或是否为正文，避免把数字段落误作标题。")
        if hint and hint[0]!="heading":
            k,level,old,body=hint
            if k=="chapter":
                start_chapter=True
                if not body:
                    plan.audit.add("heading","question",b.where,"本段只有章号，未自动拼接下一段。请核对章题范围。")
            if k in ("meta","sign","back","toc","figlist","tablist"):
                plan.skip(b,"原栏目 "+k)
                sec=None
                last_kind=k
                continue
            if k=="results":
                body="攻读"+plan.degree+"学位期间所取得的研究成果"
            elif k=="appendix":
                body=body or ""
            elif k in ("symbols","glossary","preface","afterword","biography"):
                body=t
            b.role=k
            b.title=body
            b.old=old
            b.level=1
            sec=Section(k,b,body,original=old)
            b.owner=sec
            plan.sections.append(sec)
            last_kind=k
            continue
        if last_kind in ("meta","sign","back","toc","figlist","tablist") and not hint:
            suspect=False
            if last_kind=="meta":
                recognized=parse_labels(plan,b)
                known=(PLACEHOLDER.search(t) or re.match(r"^(?:原稿用途|单位|学位授予单位|申请学位|长江科学院.{0,6}学位论文|Changjiang River Scientific Research Institute|Wuhan,|中国.{0,3}武汉)",t,re.I)
                       or any(t==e["value"] for vals in plan.evidence.values() for e in vals))
                suspect=not recognized and (node.tag==W+"tbl" or not known)
            if last_kind=="sign" and (node.find(".//w:drawing",NS) is not None or
                (len(t)>25 and not re.search(r"模板生成|测试|本人郑重声明|如有不实之处|对论文的|本人完全了解|长江科学院|本授权说明|本人同意|_{3,}",t))):
                plan.audit.add("sign","question",b.where,"原稿签署页可能已有签名或专用文本。仅用作者指定的整页材料替换院版空栏。")
            if last_kind=="sign" and len(t)<=25:
                suspect=not re.search(r"署名|签字|签名|日期|年月日|年\s*月\s*日|声明|授权|签署|模板|_{3,}",t)
            if last_kind in ("toc","figlist","tablist"):
                # Only discard narrow, self-contained instructions for automatic
                # navigation. Ordinary sentences under a TOC stay accounted for.
                suspect=not re.fullmatch(
                    r"[〔【（(]?(?:(?:本|此)?(?:栏目|目录|图表?清单|插图清单|附表清单))?"
                    r"(?:由(?:排版)?模板|由系统)?"
                    r"(?:根据(?:全文标题(?:层级)?(?:和页码)?|(?:正文|全文)(?:与附录)?(?:中)?(?:的)?(?:带题)?(?:插图|表格|图表)))?"
                    r"(?:自动生成|生成|更新域)(?:[；，]含附录(?:插图|表格|图表))?[。]?[〕】）)]?",compact(t))
            if last_kind=="back":
                suspect=not (PLACEHOLDER.search(t) or re.match(r"^(?:论文密级|至\s*\d*年|是\s*否|如复印|从\s*\d*年|封底填|编制说明|学位论文封底)",t))
            rich=any(n.tag in (M+"oMath",W+"footnoteReference",W+"sym",W+"drawing") for n in node.iter())
            if suspect or rich:
                plan.audit.add("structure","question",b.where,"重制栏目发现未明确归类的原文或对象。请核实它是章题、正文还是旧版式。"+t[:50])
            if (suspect or rich) and (last_kind in ("toc","figlist","tablist") or
                                       last_kind=="meta" and node.tag==W+"tbl"):
                # A directory label is not evidence that every unknown block up to
                # the next recognized heading is disposable front matter.
                sec=Section("other",None,"")
                plan.sections.append(sec)
                last_kind="other"
            else:
                plan.skip(b,"重制 "+last_kind)
                continue
        if override=="auto" and sec is None and not hint and not start_chapter and (META_RE.search(t) or last_kind==""):
            if parse_labels(plan,b):
                plan.skip(b,"封面字段")
                continue
        if sec is None:
            # Preserve the unclassified text, but never guess a whole chapter name.
            options={}
            if "chapter" in b.allowed and override=="auto":
                options["chapter"]="本段为章题"
            if plan.sections:
                options["continue"]="延续上一份稿件的章节"
            if not options:
                plan.audit.add("heading","question",b.where,"未找到可用的一级标题，请说明新章从哪一段开始。")
                answer=None
            else:
                answer=plan.question("heading",b.where,"未找到这一部分的一级标题。请确定本段 '"+t[:35]+"' 的位置。",
                                     "heading."+b.uid,options)
            if answer=="continue" and plan.sections:
                sec=plan.sections[-1]
                last_kind=sec.kind
            elif answer=="chapter" and node.tag==W+"p" and t:
                b.role,b.title,b.level="chapter",t,1
                sec=Section("chapter",b,t)
                b.owner=sec
                last_kind="chapter"
                plan.sections.append(sec)
                continue
            else:
                if answer:
                    plan.audit.add("heading","question",b.where,"此处没有可延续的章节或可用的章题，请核实主稿起点。")
                sec=Section("other",None,"")
                last_kind="other"
                plan.sections.append(sec)
        m=KEYS.match(t)
        if override=="p":
            b.role="p"
        elif m and node.tag==W+"p" and last_kind in ("abstract","abstract_en"):
            en=last_kind=="abstract_en"
            b.role="keywords_en" if en else "keywords"
            words=tokens(m[2],en)
            if en:
                plan.keywords_en.extend(words)
            else:
                plan.keywords.extend(words)
            b.title=(", " if en else "，").join(words)
        elif hint:
            b.role="heading"
            _,b.level,b.old,b.title=hint
            if not b.title:
                plan.audit.add("heading","question",b.where,"本段只有节号，下一段仍保留原位。请核对标题范围。")
        elif node.tag==W+"tbl":
            b.role="table"
        elif last_kind=="references" and (item:=REF_ITEM.match(t)):
            b.role="reference"
            b.old=str(int(item[1]))
            b.title=item[2].strip()
        elif last_kind=="references" and val(node,"w:pPr/w:numPr/w:numId") not in ("","0"):
            b.role="reference"
            b.old=str(1+sum(x.role=="reference" for x in sec.blocks))
            b.title=t
            plan.audit.add("references","question",b.where,"题录使用 Word 自动列表，暂按文献区出现次序定位。请核对原列表是否从 1 连续编号。")
        elif node.find(".//m:oMathPara",NS) is not None or (node.find(".//m:oMath",NS) is not None and
                (not text(node,math=False).strip() or EQ_LABEL.fullmatch(text(node,math=False).strip()))):
            extra=text(node,math=False).strip()
            if (extra and not EQ_LABEL.fullmatch(extra)) or any(n.tag in (
                  W+"drawing",W+"footnoteReference",W+"sym") for n in node.iter()):
                plan.audit.add("math","question",b.where,"公式段另含文字、脚注或图形。原段完整保留，请核对独立公式边界。")
                sec.add(b)
                continue
            b.role="equation"
            raw=text(node)
            label=EQ_LABEL.search(raw)
            if label and not extra and not ("#" in label[0] or
                    re.match(r"^[\u2001\u2003\u3000]{2,}",label[0]) and "." in norm_id(label[1])):
                # Spacing alone cannot distinguish f (2) from an equation number.
                answer=plan.question("math.label",b.where,"公式末尾的 "+label[0]+" 位于原生数学对象内。它属于运算还是原公式编号？未确认时保留原式。",
                                     "equation."+b.uid,{"math":"属于表达式，完整保留","number":"原公式编号，按章重排"})
                if answer!="number":
                    label=None
            if extra and (not label or not raw.rstrip().endswith(extra)):
                plan.audit.add("math","question",b.where,"公式数字不在表达式末尾，保留原始段落，不自动移除表达式中的字符。")
                b.role="p"
                sec.add(b)
                continue
            if label:
                b.old=norm_id(label[1])
                b.label_span=label.span()
            b.title=raw[:label.start()].strip() if label else t
        elif node.find(".//w:drawing",NS) is not None and not t:
            b.role="picture"
        elif re.match(r"^注\s*(?:[：:]|\d+[)）])",t):
            b.role="note"
        elif CAP.match(t) and (len(t)<=160 and not re.search(r"[；。！？!?]$",t) or "caption" in style_id.lower()):
            m=CAP.match(t)
            if not m[1] and re.match(r"^(?:中(?:的|有|显示)|所示|表明|显示|给出|说明了|列出|可知)",m[4]):
                sec.add(b)
                continue
            b.role=("figcap" if m[2]=="图" else "tabcap")
            if (m[1] or SUFFIX.search(t)) and m[2]=="表":
                b.role="continuation"
            b.old=norm_id(m[3])
            b.title=SUFFIX.sub("",m[4]).strip()
        sec.add(b)


def omitted_front_fields(plan):
    """Only fields absent from every retained leaf under the confirmed anonymous scope.

    A choice that is irrelevant for this output may matter on the next one.
    Keep the evidence for identity scanning and never exempt secrecy or rights.
    """
    if not plan.anon or plan.policy.get("confirmed") is not True:
        return set()
    hidden=set()
    if "identity" in plan.omit:
        hidden.update(IDENTITY)
    if "committee" in plan.omit:
        hidden.update(COMMITTEE)
    if "titlepages" in plan.omit:
        hidden.update(("classification","udc","school_code","unit","unit_en","language","abstract_language","page_count",
                       "word_count","chair","committee","submitted","defended","awarded","degree_en","author_en",
                       "supervisor_en","supervisor_unit","cover_date_en","title_en","subtitle_en"))
    if "cover" in plan.omit:
        hidden.update(("cover_date","degree_type"))
    if {"cover","titlepages"}<=plan.omit:
        hidden.update(("title","subtitle","author","student_id","supervisor","major","direction"))
    return hidden


def finalize_meta(plan):
    audit=plan.audit
    hidden=omitted_front_fields(plan)
    for k,cands in plan.evidence.items():
        choices={}
        for item in cands:
            choices.setdefault(item["value"],item)
        if k in plan.state["fields"]:
            continue
        if len(choices)==1:
            plan.fields[k]=next(iter(choices))
        elif choices:
            # Multiple conflicting values can be found in distinct cells of one table.
            # Never let a duplicate object id collapse the author's alternatives.
            counts=Counter(v["uid"] for v in choices.values())
            by_id={v["uid"]+("_"+str(i) if counts[v["uid"]]>1 else ""):v
                   for i,v in enumerate(choices.values(),1)}
            opts={uid:v["where"]+"  "+v["value"] for uid,v in by_id.items()}
            key="meta."+k+"."+stable(opts)[:12]
            if k in hidden and plan.state["decisions"].get(key) not in opts:
                audit.add("metadata","notice",FIELDS[k],
                          f"原稿有 {len(opts)} 个候选值。本轮按确认的匿名范围不展示该字段，全部候选仍保留在私有清单。")
                continue
            answer=plan.question("metadata",FIELDS[k],"原稿中出现多个候选值，请选定版本或单独提供此字段。",
                                 key,opts)
            if answer:
                plan.fields[k]=by_id[answer]["value"]
    plan.fields.update(plan.state["fields"])
    f=plan.fields
    # Apply the template spelling to an explicit answer only. Keep the
    # author's literal words in case history and in the rebuild archive.
    answer=plan.state["fields"].get("secret","").strip()
    if answer in ("无","无密级") and f.get("secret")!="无":
        f["secret"]="无"
        audit.add("classification","notice","密级","作者已确认无密级，按模板填“无”。原答复保存在任务记录中。")
    if f.get("secret")=="无" and not answer:
        audit.add("classification","question","密级","材料中写有密级“无”，请向作者确认本版确实无密级。")
    if f.get("secret")=="无" and f.get("declass_year"):
        audit.add("classification","question","密级","无密级与已登记的解密年份不一致，请核实该年份是否仍适用。")
    missing=[]
    optional={"subtitle","subtitle_en"}|hidden
    if plan.degree=="博士":
        optional.add("degree_type")
    if f.get("secret")=="无":
        optional.add("declass_year")
    if f.get("copy")=="否":
        optional.update(("partial_year","partial_percent","full_year"))
    if "back" in plan.omit:
        optional.update(("declass_year","copy","partial_year","partial_percent","full_year"))
    if "signatures" in plan.omit:
        optional.add("release")
    for k,label in FIELDS.items():
        if k not in optional and not clean_value(f.get(k,"")):
            missing.append(label)
    if missing:
        audit.add("metadata","question","题名、签署与封底","以下信息未确认，预览留空。"+"、".join(missing)+"。")
    for k,values in ENUMS.items():
        if f.get(k) and f[k] not in values and k not in optional:
            audit.add("metadata","question",FIELDS[k],"原稿值不在模板选项中，请明确选择。")
    if f.get("degree_en") and re.search("Master" if plan.degree=="博士" else "Doctor|Ph\\.?\\s*D\\b", f["degree_en"], re.I):
        if "degree_en" in hidden:
            audit.add("degree","notice","英文题名页","旧英文学位与已选层次不同，本轮按确认范围去除英文题名页，不使用旧称。")
        else:
            audit.add("degree","question","英文题名页","英文学位与已选层次不匹配，暂留空，请提供正式全称。")
        f["degree_en"]=""
    if f.get("supervisor") and "supervisor" not in optional:
        mentors=[v.strip() for v in re.split(r"[\n、;；]+",f["supervisor"]) if v.strip()]
        for j,name in enumerate(mentors,1):
            if not re.search(r"教授|研究员|工程师|正高|副高|讲师|高级|研究馆员|职称",name):
                audit.add("metadata","question","指导教师",f"第 {j} 位未能确认职称。请按材料逐位列出导师及相应职称。")
    if f.get("supervisor") and f.get("supervisor_en") and len(re.split(r"[\n、;；]+",f["supervisor"]))!=len(re.split(r"[\n;；]+",f["supervisor_en"])):
        if "supervisor_en" in hidden:
            audit.add("metadata","notice","指导教师","中英文导师条目数不一致，本轮不列英文导师，原有写法均纳入身份核查。")
        else:
            audit.add("metadata","question","指导教师","中英文导师条目数不一致。请提供对应的作者确认信息。")
    if f.get("secret") and f["secret"]!="无":
        audit.add("confidential","question","密级","按来源保留密级。尚未明确无密级，须核实涉密手续、版本标识、保密期与可用环境。")
    if f.get("copy")=="否" and any(f.get(k) for k in ("partial_year","partial_percent","full_year")):
        audit.add("permissions","question","封底","不可复印与另列的复印时点同时存在，请确认适用时间和权限。")
    length=len(compact(f.get("title","")))
    if length>25:
        audit.add("title","question" if length>30 and "title" not in hidden else "notice","封面",
                  f"正题名计 {length} 个非空字符。院内上限 30，国标一般不宜超过 25。"
                  +("本轮按确认范围去除封面和题名页，原题名留在私有清单。" if "title" in hidden else "原题名保留。"))
    if not {"declaration","authorization"}<=plan.signs.keys() and "signatures" not in plan.omit:
        audit.add("sign","question","签字页","缺少作者提供的完整签署材料。仅生成院版空签字栏，不能据此认定已签署或已授权。")
    if plan.anon:
        if not plan.policy:
            audit.add("privacy","question","匿名依据","未提供经确认的正式匿名要求。仅可出具内部排版预览，不能送审。需要规则来源、适用栏目及身份词范围。")
        else:
            audit.add("privacy","notice","匿名依据","采用已确认的适用范围。"+plan.policy["basis"])
        audit.add("privacy.visual","skip","图像和间接标识","待 AI 按适用要求复核图像、题录、课题名称及其他间接身份线索。")
    if plan.purpose in ("defense","archive"):
        audit.add("purpose","notice","用途","仅按现有院内规范排版，未推定额外答辩或存档要求。请核对签字、委员会、最终页数、权限和线下印制。")
    if plan.purpose=="defense":
        audit.add("purpose.defense","notice","答辩前复核","重点核对本次采用的版本、委员会、答辩日期、目录跳转及图表可读性。尚无正式授予日期时保持空栏。")
    if plan.purpose=="archive":
        audit.add("purpose.archive","notice","存档前复核","逐项核定登记页数、字数、提交及授予日期。授权时点和封底复印权限分开查验，另核签署原件、封皮和装订实物。")


def statistics(plan):
    audit=plan.audit
    counts=Counter(s.kind for s in plan.sections)
    blocks=[b for s in plan.sections for b in s.blocks]
    chapters=[s for s in plan.sections if s.kind=="chapter"]
    def length(secs):
        return sum(len(re.findall(r"[\u3400-\u9fff]", text(b.node,math=False))) for s in secs for b in s.blocks if b.role=="p")
    a=length(s for s in plan.sections if s.kind=="abstract")
    intro=length(s for s in chapters if re.search("引言|绪论|绪言",s.title))
    body=length(chapters)
    aa,ii,lo,hi=LIMITS[plan.state["degree"]]
    for name,n,target,ok in (("中文摘要",a,f"一般不少于 {aa}",a>=aa),("引言",intro,f"一般不少于 {ii}",intro>=ii),
                             ("正文",body,f"一般 {lo}–{hi}",lo<=body<=hi)):
        audit.add("length","pass" if ok else "notice",name,f"正文段落汉字约 {n} 字，{plan.degree}{target} 字。仅为形式提醒。")
    if (plan.fields.get("language") in ("外文","英文","英语") and a<5000):
        audit.add("length","notice","外文稿","GB/T 7713.1 §5.2.9 建议中文摘要不少于 5000 字且排在外文摘要后。请按院内适用要求复核。")
    for s in chapters:
        if not re.search("引言|绪论|绪言",s.title) and not any(re.search("小结|本章总结",b.raw) for b in s.blocks):
            audit.add("summary","notice",s.head.where,"未识别到小结栏目，原稿保留，不补写。")
    required=["abstract","abstract_en","references","acknowledgments","results"]
    for k in required:
        if not counts[k] and k not in plan.omit:
            audit.add("section","question",KINDS[k],"未找到该栏目，请核实是否另附或不适用。")
    if not chapters or not any(re.search("引言|绪论|绪言",s.title) for s in chapters):
        audit.add("section","question","正文","未识别到引言或绪论，请核对章节起点。")
    if not any(re.search("结论|结语|总结",s.title) for s in chapters):
        audit.add("section","question","正文","未识别到结论章，若以讨论代替，请核实栏目。")
    if not chapters:
        plan.hold=True
    for en,words in ((False,plan.keywords),(True,plan.keywords_en)):
        if not words:
            audit.add("keywords","question","英文摘要" if en else "中文摘要","未识别到关键词，不自动翻译或补词。")
        elif not en and not 3<=len(words)<=5:
            audit.add("keywords","notice" if 3<=len(words)<=8 else "question","中文摘要",
                      f"共 {len(words)} 个。院摘要批注建议 3–5 个，信息页和国标要求 3–8 个。原词全部保留。")
    if len(plan.keywords)!=len(plan.keywords_en):
        audit.add("keywords","notice","中英文摘要","两种语言关键词数不同，仅提示栏目差异。")
    plan.stats.update(chapters=len(chapters),appendices=counts["appendix"],abstract_chars=a,intro_chars=intro,body_chars=body,
                      keywords=len(plan.keywords),keywords_en=len(plan.keywords_en),
                      references=sum(b.role=="reference" for b in blocks),
                      inline=sum(len(list(b.node.iter(M+"oMath"))) for b in blocks if b.role!="equation"),
                      equations=sum(b.role=="equation" for b in blocks),
                      footnotes=sum(len(list(b.node.iter(W+"footnoteReference"))) for b in blocks),
                      images=sum(len(list(b.node.iter(W+"drawing"))) for b in blocks))


def intake(root,state):
    plan=Plan(root,state)
    docs,plan.signs=select(state,plan.audit)
    plan.selected=[{k:i[k] for k in ("id","name","role")} for i in docs]
    plan.hold=any(r.code in ("version","order","input") and r.blocking for r in plan.audit.rows)
    selected={i["id"] for i in docs}
    sources={}
    for info in state["inputs"]:
        if info["role"] in ("candidate","part"):
            src=inspect_source(plan,info,info["id"] in selected)
            if src:
                sources[src.id]=src
        else:
            inspect_aux(plan,info)
    plan.sources=[sources[i["id"]] for i in docs if i["id"] in sources]
    for src in plan.sources:
        parse_doc(plan,src)
    if plan.sources and not plan.hold:
        finalize_meta(plan)
    return plan
