"""Bind old identities before reflow. All original numbers are scoped to a source."""
from __future__ import annotations

import re
from collections import Counter,defaultdict
from copy import deepcopy
from dataclasses import dataclass
from pathlib import Path
from types import SimpleNamespace

from .common import PLACEHOLDER, compact, number_chinese, stable
from .intake import Block, Section, NUM_SEP, intake, norm_id, statistics
from .ooxml import M, NS, W, is_on, local, prop, row_fingerprint, text, x

# Consume the WHOLE old identifier. Backtracking from e.g. 7.50.3 to 7.5
# can silently turn a data value or an unsupported label into a different REF.
LETTER=r"[A-Za-zＡ-Ｚａ-ｚ]"
OBJECT_ID=rf"(?>(?:{LETTER}|\d++)\s*{NUM_SEP}\s*\d++|\d++)"
SECTION_ID=rf"(?>(?:\d++|{LETTER})(?:\s*[.．]\s*\d++){{1,8}})"
CHAPTER_NO=r"[零〇一二三四五六七八九十百\d]++"
RANGE=r"[\-–—－‐‑−~～至到]"
CHAPTER_PART=re.compile(rf"(?P<pre>第\s*)?(?P<num>{CHAPTER_NO})(?P<post>\s*章)?")
CHAPTERS={number_chinese(i):str(i) for i in range(1,100)}
APP_ID=rf"(?:{LETTER}|\d++)(?!{LETTER}|\d|[.．]\d)"
SERIES_JOIN=rf"(?:{RANGE}|[、和及与])"
EN_OBJECT=r"(?<![A-Za-z0-9_])(?i:fig(?:ure)?s?\.?|tables?|eq(?:uation)?s?\.?)"
XREF = re.compile(
    rf"(?P<object>图|表|公式|式|{EN_OBJECT})\s*+(?P<open>[（(]?)\s*+(?P<id>{OBJECT_ID})(?P<close>[）)]?)"
    rf"|(?P<apps>附\s*录\s*{APP_ID}(?:\s*{SERIES_JOIN}\s*(?:附\s*录\s*)?{APP_ID})+)"
    rf"|(?P<app>附\s*录|(?<![A-Za-z0-9_])(?i:appendix))\s*(?P<letter>{APP_ID})"
    rf"|(?P<chapters>第\s*{CHAPTER_NO}(?:(?:\s*章)?\s*{SERIES_JOIN}\s*(?:第\s*)?{CHAPTER_NO})+\s*章)"
    rf"|(?P<chapter>第\s*(?P<ch>{CHAPTER_NO})\s*章)"
    rf"|(?P<sections>(?:第\s*|(?<![\d.．])){SECTION_ID}(?:(?:\s*节)?\s*{SERIES_JOIN}\s*(?:第\s*)?{SECTION_ID})+\s*节)"
    rf"|(?P<section>(?:第\s*|(?<![\d.．]))(?P<sec>{SECTION_ID})\s*节)"
    rf"|(?P<en_sec>(?<![A-Za-z0-9_])(?i:section|sec\.)\s*(?P<sec_no>{SECTION_ID}))(?![a-zA-Z0-9]|[.．]\d)"
)
OBJ_RANGE=rf"(?:{RANGE}|(?i:to)\b)"
LIST_SEP=r"[,，、;；]"
CITE_ATOM=rf"[\[［]\s*\d{{1,5}}(?:\s*(?:{LIST_SEP}|{RANGE})\s*\d{{1,5}})*\s*[\]］]"
CITE=re.compile(r"(?:。(?=\s*[\[［])\s*)?"+CITE_ATOM+
                rf"(?:\s*+(?:(?:[,，、]|{RANGE})\s*)?"+CITE_ATOM+r")*")
ROLE_LABEL={"figcap":"图","tabcap":"表","equation":"式","chapter":"章","heading":"节","appendix":"附录","reference":"文献"}
TITLE_SPANS={"chapter","appendix","heading","figcap","tabcap"}
OBJ_LABEL=rf"(?:图|表|公式|式|{EN_OBJECT})"
TAIL=re.compile(rf"\s*+(?P<join>{OBJ_RANGE}|[、，,及和与]|(?i:and)\b)\s*+"
                rf"(?P<object>{OBJ_LABEL})?\s*+(?P<open>[（(]?)\s*+(?P<id>{OBJECT_ID})(?P<close>[）)]?)")
# A character at the end of a word is not an object label. Unit and operator
# guards are also needed when an ordinary reading happens to equal a caption ID.
NON_LABEL=re.compile(r"(?:仪表|代表|报表|量表|计量表|手表|面积表|图表|发表|填表|外表|地表|水表|电表|"
                     r"地图|绘图|作图|视图|构图|制图|企图|试图|"
                     r"表达式|格式|形式|模式|方式|样式|型号|等式|多项式|函数式|显式|隐式|制式|阵式|范式)$")
UNIT_OR_OPERATOR=re.compile(r"^\s*(?:[%％°℃℉‰±×÷=＝^≤≥<>≈≠*/]|(?:[+\-−]\s*\d)|"
                            r"(?i:(?:[kcmμµn]?m(?:m|[²³23])?|[mk]?g|[km]?pa|[mk]?n|[km]?w|[mk]?v|[mk]?hz|"
                            r"[mμµ]?s|[mμµ]?l|h|min|mol|db|rpm))(?![A-Za-z])|"
                            r"毫米|厘米|千米|毫升|秒钟|小时|分钟|千克|公斤|摄氏度|"
                            r"[个件组种项条份次张台米秒吨克年岁户人天日月])")
DATA_CITE=re.compile(r"(?:区间|范围|上下限|矩阵|数组|坐标|向量|张量|下标|索引值|序号|样本号|编号|端点|边界|"
                     r"值域|取值|定义域|集合|置信限|分位数|箱线图|四分位|截断值|栅格|概率|阈值|界限|定义于|"
                     r"(?i:\b(?:ci|range|array|index|interval|matrix|vector|bounds?)))"
                     r"\s*(?:为|是|在|取|从|至|等于|[：:=＝∈]|is|of)?\s*$")
EXPLICIT_CITE=re.compile(r"(?:(?:文献|引文|题录|参考文献)(?:编号|序号|号)?|参阅|参见|见|引用|资料|据|参考|(?i:\brefs?\.?))\s*$")
BIB_TYPES = re.compile(r"\[(M|C|G|N|J|D|R|S|P|DB|CP|EB|A|CM|DS|Z)(?:/(OL|CD|DK|MT))?\]", re.I)
ORDER = ["abstract","abstract_en","preface","toc","figlist","tablist","symbols","glossary",
         "chapter","other","appendix","references","acknowledgments","results","biography","index","afterword"]


@dataclass
class Replacement:
    start: int
    end: int
    kind: str
    targets: list[Block]
    original: str
    prefix: str=""
    suffix: str=""
    endpoints: tuple[int,int]|None=None

    @property
    def value(self):
        return self.prefix+(",".join(t.new for t in self.targets))+self.suffix

    def record(self,b):
        return dict(id=b.uid,source=b.src.name,location=b.loc,offset=self.start,kind=self.kind,
                    original=self.original,display=self.value,targets=[t.uid for t in self.targets],
                    bookmarks=[t.mark for t in self.targets])


def display_title(b):
    """Title spans are relative to the title, not its old label or new prefix."""
    line=b.title
    for span in reversed(b.spans):
        line=line[:span.start]+span.value+line[span.end:]
    return line


def _cite_entries(raw):
    """Retain separate offsets for homonyms and expand both [2–4] and [2]–[4]."""
    result=[]
    end=0
    last_range=False
    for hit in re.finditer(r"\d+",raw):
        if len(hit[0])>5:
            return []
        hi=int(hit[0])
        if hi<1:
            return []
        interval=bool(re.search(RANGE,raw[end:hit.start()]))
        if interval:
            if last_range or not result:
                return []
            lo=int(result[-1][0])
            if hi<lo or hi-lo>500:
                return []
            result.extend((str(n),hit.start()) for n in range(lo+1,hi+1))
        else:
            result.append((str(hi),hit.start()))
        if len(result)>2000:
            return []
        last_range=interval
        end=hit.end()
    return result


def parse_cites(raw):
    if not CITE.fullmatch(raw):
        return []
    return [n for n,_ in _cite_entries(raw)]


def format_bibliography(b,plan):
    """Normalize unambiguous separators, not factual metadata or internal title punctuation."""
    line=b.title
    hit=BIB_TYPES.search(line)
    issues=[]
    if not hit:
        issues.append("未识别到文献类型，纸质文献类型为可选项")
    else:
        prefix=line[:hit.end()]
        # Endpoints and query strings must never be punctuation-normalized.
        suffix=line[hit.end():]
        parts=re.split(r"((?:https?://|doi:|10\.\d{4,9}/)\S+)",suffix,flags=re.I)
        for i in range(0,len(parts),2):
            parts[i]=parts[i].translate(str.maketrans("。，：；（）",".,:;()"))
            parts[i]=re.sub(r"(?<=\d)[–—](?=\d)","-",parts[i])
        line=prefix+"".join(parts)
        k=hit[1].upper()
        if not re.search(r"\d{4}",suffix):
            issues.append("年份")
        if k=="J" and not re.search(r"[:：]\s*[A-Za-z]?\d",suffix):
            issues.append("页码或文章号")
        if k in ("D","M","S") and not hit[2] and not re.search(r"[:：]",suffix):
            issues.append("出版地和出版者分隔")
        if k=="P" and not re.search(r"\d{4}-\d\d-\d\d",suffix):
            issues.append("专利日期")
        if hit[2] and hit[2].upper()=="OL":
            if not re.search(r"\[\d{4}-\d\d-\d\d\]",suffix):
                issues.append("引用日期")
            if not re.search(r"https?://|doi:",suffix,re.I):
                issues.append("访问路径")
        ends_with_address=len(parts)>1 and not parts[-1].strip()
        if not ends_with_address and not line.endswith((".","。")):
            line+="."
    if issues:
        plan.audit.add("references","notice" if not hit else "question",b.where,"题录请核实"+"、".join(issues)+"。不推定缺失内容。")
    if line!=b.title and any(n.tag in (W+"vertAlign",W+"hyperlink") for n in b.node.iter()):
        # Replacing a formatted title with a newly synthesized string would
        # flatten chemical indices, exponents or a hyperlink destination.
        plan.audit.add("references","question",b.where,
                       "题录含上下标或链接。按原文保留其格式和标点，需核实分隔符。")
    else:
        b.title=line


def supply_figures(plan):
    """Insert explicitly paired original rasters. Never overwrite an embedded figure."""
    active={item["id"] for item in plan.selected}
    for sid,pair in plan.state.get("picture_links",{}).items():
        cap=next((b for b in plan.blocks if b.uid==pair["caption"]),None)
        info=next((i for i in plan.state["inputs"] if i["id"]==sid and i["role"]=="attachment"),None)
        source=pair["caption"].partition("_")[0]
        if info and source not in active and any(i["id"]==source for i in plan.state["inputs"]):
            plan.audit.add("picture","notice",info["name"],"补图属于另一份未选用的稿件。本轮不插入，保留原对应关系。")
            continue
        if not info or not cap or cap.role!="figcap" or not cap.owner or Path(info["path"]).suffix not in (".png",".jpg",".jpeg"):
            plan.audit.add("picture","question",info["name"] if info else sid,"原图对应位置在当前版本不可用，已保留来源文件。")
            continue
        sec=cap.owner
        pos=sec.blocks.index(cap)
        if any(b.role=="picture" for b in sec.blocks[max(0,pos-1):pos+2]):
            plan.audit.add("picture","question",cap.where,"图题旁已有图片，未覆盖。需核实版本或对应关系。")
            continue
        node=x("w:p")
        prop(prop(node,"w:r"),"w:drawing")
        src=SimpleNamespace(id=sid,name=info["name"],where=lambda loc,name=info["name"]:name+" · 原始图片附件")
        picture=Block(src,"figure",node,"","picture")
        picture.attachment=info
        picture.owner=sec
        sec.blocks.insert(pos,picture)
        plan.blocks.insert(plan.blocks.index(cap),picture)
        plan.moves.append(dict(id=picture.uid,to=cap.uid,reason="按已有图题和明确附件关系补入原图"))
        plan.audit.add("picture","notice",cap.where,"已按记录将 "+info["name"]+" 置于原图题前。"+pair["reason"])


def _plain_header(row):
    """Text equality cannot authorize dropping notes, symbols or formatted quantities."""
    special={"footnoteReference","endnoteReference","drawing","pict","object","sym","oMath",
             "fldChar","fldSimple","instrText","hyperlink","sdt","tab","br","cr","softHyphen",
             "noBreakHyphen","vertAlign","position","numPr","strike","dstrike","vanish",
             "rStyle","ruby","ptab","subDoc","txbxContent","delText","altChunk"}
    return all(local(n) not in special for n in row.iter())


def _same_headers(previous,following,n):
    if not n:
        # Empty prefixes always compare equal. That is no evidence that two
        # standalone sets of observations form one table.
        return False
    old=previous.node.findall(W+"tr")
    rows=following.node.findall(W+"tr")
    return (len(old)>n and len(rows)>n and table_headers(following)==n
            and all(_plain_header(a) and _plain_header(b) and row_fingerprint(a)==row_fingerprint(b)
                    for a,b in zip(old[:n],rows[:n])))


def _same_caption(prev,cap):
    return (prev is not None and prev.role=="tabcap" and prev.sid==cap.sid and prev.old
            and prev.old==cap.old and (not cap.title or compact(prev.title)==compact(cap.title)))


def _caption_pairs(plan,items):
    """Match each alternating run as a whole, before swapping any objects.

    Table A / caption A / table B / caption B has one full matching. Locally
    preferring the table below a caption would incorrectly label table B as A.
    With an odd count there are multiple equally complete matchings.
    """
    wants={"figcap":"picture","tabcap":"table","continuation":"table"}
    def adjacent(a,b):
        cap,obj=(a,b) if a.role in wants else (b,a)
        if wants.get(cap.role)!=obj.role:
            return False
        if hasattr(obj,"attachment"):
            return plan.state["picture_links"][obj.sid]["caption"]==cap.uid
        return cap.sid==obj.sid
    pairs={}
    undecided=set()
    i=0
    while i<len(items):
        j=i+1
        while j<len(items) and adjacent(items[j-1],items[j]):
            j+=1
        chain=items[i:j]
        i=j
        if len(chain)==1:
            continue
        if len(chain)%2:
            choices={b.uid:f"{b.where} · {b.raw[:60] or '图片'} 单独保留，其余就近配对" for b in chain[::2]}
            choice=plan.question("caption",chain[0].where,
                                 "这组相邻题注与图表数量不等。请确认哪一项单独保留，避免图题或表题错位。",
                                 f"caption.{chain[0].uid}."+stable([b.uid for b in chain])[:12],choices)
            if not choice:
                undecided.update(chain)
                continue
            chain=[b for b in chain if b.uid!=choice]
        for a,b in zip(chain[::2],chain[1::2]):
            cap,obj=(a,b) if a.role in wants else (b,a)
            pairs[cap]=obj
    return pairs,undecided


def classify_caption_pairs(plan,sec):
    items=sec.blocks
    for i,cap in enumerate(items):
        if (cap.role=="continuation" and i+2<len(items) and _same_caption(items[i+1],cap)
                and items[i+2].role=="table" and items[i+2].sid==cap.sid):
            plan.audit.add("continuation","notice",cap.where,"重复的旧续表标记已登记，按真实分页重建。")
            plan.skip(cap,"冗余续表标记")
            cap.role="skip"
    pairs,undecided=_caption_pairs(plan,items)
    for i,cap in enumerate(items):
        if cap.role not in ("figcap","tabcap","continuation"):
            continue
        want="picture" if cap.role=="figcap" else "table"
        obj=pairs.get(cap)
        if obj is None:
            if cap in undecided:
                plan.pending_targets.add((cap.sid,cap.role,cap.old))
                cap.role="p"
                continue
            if cap.role!="continuation":
                orphan=cap.title and not re.match(r"^(?:中|的|和|与|及|[，,。]|所示|给出|列出|显示|为)",cap.title)
                if orphan and want=="table":
                    plan.pending_targets.add((cap.sid,cap.role,cap.old))
                    plan.audit.add("caption","question",cap.where,
                                   "疑似表题未找到相邻表格，原文保留。请核对是否缺表或属于正文。")
                cap.role="p"
                if want=="picture" and orphan:
                    plan.pending_figures.add((cap.sid,cap.old))
                    plan.audit.add("picture","question",cap.where,"疑似图题未找到原图。请确认此处是否有对应原图附件，预览保留原文。")
            else:
                plan.audit.add("continuation","question",cap.where,"旧续表标题附近无可配对表格，原文字保留。")
            continue
        obj.linked=cap
        cap.linked=obj
        if cap.role=="figcap":
            descr=[n.get("descr","") for n in obj.node.findall(".//wp:docPr",NS)]
            for d in descr:
                alt=re.match(r"^图\s*([A-Z0-9]+(?:[.．\-]\d+)?)\s*(.*)",d)
                if alt and compact(alt[2])==compact(cap.title) and norm_id(alt[1])!=cap.old:
                    cap.aliases.append(norm_id(alt[1]))
                    plan.audit.add("alt","notice",cap.where,"题注与同名图片的替代文字编号不同，同时保留两个原始索引备查。")
        if not cap.title and cap.role!="continuation":
            plan.audit.add("caption","question",cap.where,"编号对应对象缺题名，未代填。")
    previous=None
    last_piece=None
    for i,b in enumerate(items):
        if b.role=="table":
            resolve_headers(plan,b)
            cap=b.linked
            is_cont=cap is not None and cap.role=="continuation"
            if is_cont:
                # Never carry a header or relationship ID across a source boundary.
                adjacent=(i>=2 and items[i-1] is cap and items[i-2] is last_piece)
                if (previous is not None and adjacent and previous.sid==b.sid==cap.sid
                        and _same_caption(previous.linked,cap)
                        and _same_headers(previous,b,headers:=table_headers(previous))):
                    rows=b.node.findall(W+"tr")
                    for r in rows[headers:]:
                        previous.node.append(deepcopy(r))
                    previous.more.append((b,headers))
                    plan.skip(cap,"原续表标记，分页后重建")
                    plan.skip(b,f"并入 {previous.uid}，仅去重表头 {headers} 行")
                    plan.moves.append(dict(id=b.uid,to=previous.uid,reason="同来源续表，逐格核对重复表头",
                                           rows=len(rows)-headers))
                    b.role=cap.role="skip"
                    last_piece=b
                    continue
                # A non-numbered continuation is not a usable bookmark target.
                b.linked=cap.linked=None
                plan.audit.add("continuation","question",cap.where,
                               "续表与前表的来源、位置、编号、题名或表头不能安全匹配，可能含脚注、图片或上下标。"
                               "保留全部表头和数据。请核对是独立表还是同一表的续页。")
            if not cap and sec.kind!="symbols" and b not in undecided:
                plan.audit.add("caption","question",b.where,"表格旁未定位到表题。保留表格，未虚构题名。")
            previous=b
            last_piece=b
        elif b.role=="picture" and b.linked is None and b not in undecided:
            plan.audit.add("caption","question",b.where,"未定位到图题。图片保留，需确认是否为插图、扫描件或截图公式。")
    items[:]=[b for b in items if b.role!="skip"]
    for cap in list(items):
        if cap.role not in ("figcap","tabcap") or cap.linked is None:
            continue
        obj=cap.linked
        if (items.index(cap)<items.index(obj))==(cap.role=="figcap"):
            k=min(items.index(cap),items.index(obj))
            items[k:k+2]=[obj,cap] if cap.role=="figcap" else [cap,obj]
            plan.moves.append(dict(id=cap.uid,to=obj.uid,reason="图题下置或表题上置"))


_READING=re.compile(r"[<>≤≥≈~±]?[+＋\-−－]?(?:\d+(?:[.．]\d*)?|[.．]\d+)"
                    r"(?:[eE][+\-−]?\d+)?(?:[%％‰℃°]|[a-zA-Zµμ]{1,4}[²³]?)?")
_CALENDAR=re.compile(r"(?:\d{4}(?:年(?:\d{1,2}月(?:\d{1,2}日)?)?|[./\-]\d{1,2}(?:[./\-]\d{1,2})?)?"
                     r"|\d{1,2}月(?:\d{1,2}日)?)")


def _header_profile(table):
    """Respect declared headers and keep likely observations out of repeat rows.

    A missing repeat flag is common on real one-row headings. Look for
    quantities and changing record identifiers before applying that convention.
    Ambiguous numeric column labels require a choice before any repetition.
    """
    rows=table.findall(W+"tr")
    n=0
    for r in rows:
        if not is_on(r.find("w:trPr/w:tblHeader",NS)):
            break
        n+=1
    if n:
        return n,"declared"
    if len(rows)<2:
        return 0,"single"
    first,second=([compact(text(c)) for c in row.findall(W+"tc")] for row in rows[:2])
    # An unlabeled year/month axis can be entirely numeric. A date changing
    # vertically in one column is different from dates across the first row.
    dates=[i for i,v in enumerate(first) if _CALENDAR.fullmatch(v)]
    if len(dates)>1 or any(i>=len(second) or not _CALENDAR.fullmatch(second[i]) for i in dates):
        return 0,"uncertain"
    numbers=[i for i,v in enumerate(first) if _READING.fullmatch(v)]
    series=any(a!=b and re.search(r"\d",a) and not _READING.fullmatch(a)
               and re.sub(r"\d+","#",a)==re.sub(r"\d+","#",b) for a,b in zip(first,second))
    if not numbers and not series:
        return 1,"label"
    same_grid=len(first)==len(second)
    if (len(first)>1 and all(v.isdecimal() for v in first)
            and any(not v.isdecimal() for v in second)):
        return 0,"uncertain"
    if same_grid and (series or len(numbers)==len(first)) and all(
            _READING.fullmatch(second[i]) for i in numbers):
        return 0,"records"
    return 0,"uncertain"


def header_count(table):
    return _header_profile(table)[0]


def table_headers(b):
    return b._header_rows if hasattr(b,"_header_rows") else header_count(b.node)


def resolve_headers(plan,b):
    """Resolve once per source table, before any continuation modifies it."""
    n,kind=_header_profile(b.node)
    if kind=="uncertain":
        row=b.node.find(W+"tr")
        label="、".join(text(c).strip() for c in row.findall(W+"tc"))[:100]
        key=f"header.{b.uid}."+row_fingerprint(row)[:12]
        result=plan.question("table.header",b.where,
            f"首行“{label}”可能是数据，也可能是栏目。请核实它是否需要作为表头在续页重复。确认前均按数据保留。",
            key,{"data":"首行为数据，所有记录各保留一次","header":"首行为栏目，续页重复该行"})
        n=int(result=="header")
        if result:
            plan.audit.add("table.header","notice",b.where,
                "已确认第一行为表头。" if n else "已确认首行为数据，不重复该行。")
    elif not n:
        reason="仅有一行且未声明表头" if kind=="single" else "未声明表头且首行为数值或连续记录"
        plan.audit.add("table.header","notice",b.where,reason+"，按数据保留全部行，续页不重复首条。")
    b._header_rows=n


def assign_headings(plan):
    i=j=0
    chapters=[s.head for s in plan.sections if s.kind=="chapter"]
    # An intact, single-source hierarchy from introduction through conclusion
    # establishes the original order even when Word did not cache list labels.
    ordered=(len(chapters)>1 and len(plan.selected)==1 and all(not b.old and b.src.hints.get(b.node)==1
             and not plan.state["decisions"].get("structure."+b.uid) for b in chapters)
             and compact(chapters[0].title) in ("引言","绪论","绪言","前言")
             and re.match(r"^(?:结论|总结|结语)",compact(chapters[-1].title))
             and any(level>1 for level in chapters[0].src.hints.values()))
    for s in plan.sections:
        if s.kind not in ("chapter","appendix"):
            for child in s.blocks:
                if child.role=="heading":
                    child.new=child.old
            continue
        b=s.head
        if s.kind=="chapter":
            i+=1
            s.prefix=str(i)
            b.new="第"+number_chinese(i)+"章"
            # An unnumbered chapter has a new number, but no proven old identity.
            if b.old.isdecimal() and len(b.old)<100:
                b.aliases=[number_chinese(int(b.old)),str(int(b.old))]
            elif b.old in CHAPTERS:
                b.aliases=[CHAPTERS[b.old]]
            elif ordered:
                b.aliases=[number_chinese(i),str(i)]
                if i==1:
                    plan.audit.add("heading.order","notice",b.where,
                        "单一来源未带显式章号，依照从引言类章节到结论类章节的完整嵌套书签顺序定位原章次。")
            s.title=b.new+"　"+b.title
        else:
            j+=1
            s.prefix=_appendix_label(j)
            if j>26:
                plan.audit.add("heading","question",b.where,"附录超过 26 个。预览暂用双字母，需核对超出部分的适用编号规则。")
            b.new=s.prefix
            s.title="附录 "+b.new+("　"+b.title if b.title else "")
        sub=[]
        for child in s.blocks:
            if child.role!="heading":
                continue
            d=child.level-1
            if d<1 or d>len(sub)+1:
                plan.audit.add("heading","question",child.where,"标题跨级，缺少父标题。原有编号暂保留，"
                               "请核对本段层级或上级标题的位置。")
                child.new=child.old
                continue
            sub=(sub+[0]*d)[:d]
            sub[-1]+=1
            child.new=".".join([s.prefix]+list(map(str,sub)))


def _appendix_label(i):
    label=""
    while i:
        i,r=divmod(i-1,26)
        label=chr(65+r)+label
    return label


def _key(kind,ident):
    if kind=="reference":
        return ident
    value=norm_id(ident)
    if kind=="chapter" and value.isdecimal():
        return str(int(value)) if len(value)<100 else value
    return value


def old_targets(plan):
    index=defaultdict(list)
    result=[]
    for s in plan.sections:
        members=([s.head] if s.head else [])+s.blocks
        for b in members:
            if b.role not in ROLE_LABEL or (b.role=="heading" and not b.new):
                continue
            result.append(b)
            for ident in {_key(b.role,x) for x in [b.old,*b.aliases]}:
                if ident:
                    index[(b.sid,b.role,ident)].append(b)
    return index,result


def lookup(plan,index,b,kind,ident,offset,raw,*,anchor=None):
    ident=_key(kind,ident)
    if ((kind=="figcap" and (b.sid,ident) in plan.pending_figures) or
            (b.sid,kind,ident) in plan.pending_targets):
        # A missing illustration can share an old number with a valid target.
        # Resolve the illustration first, including when the caption itself reads like a reference.
        return None
    opts=index.get((b.sid,kind,ident),[])
    # The number cached by Word can be stale, even when it happens to be a
    # perfectly valid number for a different object. Inspect only inert XML.
    position=offset if anchor is None else anchor
    fields=[f for f in getattr(b,"original_refs",()) if f.start<=position<f.end]
    for f in fields:
        f.matched=True
    named=list(dict.fromkeys(t for f in fields for t in f.targets))
    conflict=bool(fields) and not (len(named)==1 and named[0] in opts)
    # An unnumbered target or a target in a different document needs explicit confirmation.
    if len(opts)==1 and not conflict:
        return opts[0]
    offered=opts or [t for t in plan.targets if t.role==kind and
                     (t.sid==b.sid or _key(kind,t.old)==ident or ident in t.aliases)]
    if not offered:
        offered=[t for t in plan.targets if t.role==kind]
    if conflict:
        offered=list(dict.fromkeys([*offered,*(t for t in named if t.role==kind)]))
    options={t.uid:f"{t.where} · {t.owner.title[:42]} · 原 {ROLE_LABEL[kind]} {t.old} {t.title[:55]}" for t in offered}
    for t in named:
        if t.uid in options:
            options[t.uid]+="（原书签指向此处）"
    options["literal"]="确认这是普通文字，保留原样且不作为引用"
    key=f"bind.{b.uid}.{offset}.{kind}.{ident}."+stable(sorted(options))[:10]
    reason="与原书签指向不一致或书签失效" if conflict else ("的原目标重复" if opts else "的原目标未唯一定位")
    choice=plan.question("ambiguous",b.where+f" · 字符 {offset+1}",
                         f"“{raw}”中{ROLE_LABEL[kind]}号 {ident} {reason}。请指定对应对象或保留原文。未确定前原位保留。",
                         key,options)
    if choice=="literal":
        return False
    return next((t for t in offered if t.uid==choice),None)


@dataclass
class _CachedRef:
    start: int
    end: int
    targets: list
    matched: bool=False


def _original_refs(node,sid,marks,shift):
    """Read REF result coordinates. Never carry field instructions into a copy."""
    stack=[]
    position=-shift
    for n in node.iter():
        if n.tag in (W+"t",M+"t"):
            position+=len(n.text or "")
            continue
        if n.tag==W+"fldSimple":
            code=n.get(W+"instr","")
            start=position
            end=start+len(text(n))
        elif n.tag==W+"instrText" and stack:
            stack[-1][0].append(n.text or "")
            continue
        elif n.tag==W+"fldChar":
            kind=n.get(W+"fldCharType")
            if kind=="begin":
                stack.append([[],None])
                continue
            if kind=="separate" and stack:
                stack[-1][1]=position
                continue
            if kind!="end" or not stack:
                continue
            chunks,start=stack.pop()
            code="".join(chunks)
            end=position
        else:
            continue
        ref=re.match(r'^\s*REF\s+"?([^\s"\\]+)',code,re.I)
        if ref and start is not None and 0<=start<end:
            yield _CachedRef(start,end,marks.get((sid,ref[1].casefold()),[]))


def protected_ranges(node):
    result=[]
    pos=0
    for el in node.iter():
        if el.tag in (W+"t",M+"t"):
            end=pos+len(el.text or "")
            if el.tag==M+"t" or any(a.tag==M+"oMath" for a in el.iterancestors()):
                result.append((pos,end,"math"))
            elif any(a.tag in (W+"hyperlink",W+"drawing") for a in el.iterancestors()):
                result.append((pos,end,"link"))
            pos=end
        elif el.tag in (W+"tab",W+"br",W+"cr",W+"footnoteReference",W+"drawing",W+"sym",
                         W+"noBreakHyphen",W+"softHyphen"):
            # The plain text function omits these nodes. Never collapse a label
            # across a break, note or other zero-length object.
            result.append((pos,pos,"anchor"))
    return result


def discover_nested(plan):
    """Associate table paragraphs and footnotes with their own local source, before binding."""
    def collect_notes(b):
        pos=0
        for n in b.node.iter():
            if n.tag in (W+"t",M+"t"):
                pos+=len(n.text or "")
            if n.tag!=W+"footnoteReference":
                continue
            ident=n.get(W+"id")
            note=next((el for el in b.src.notes if el.get(W+"id")==ident),None)
            if note is None:
                plan.audit.add("footnote","fail",b.where,"脚注 "+str(ident)+" 的来源正文缺失，请恢复原件。")
                plan.hold=True
                continue
            for idx,p in enumerate(note.iter(W+"p")):
                code=("note",b.sid,ident,idx)
                if code in plan.aux:
                    continue
                child=Block(b.src,b.loc+".脚注"+str(ident)+"."+str(idx+1),p,text(p),"footnote")
                child.owner=b.owner
                plan.aux[code]=child
                b.children.append((pos,child))
    for s in plan.sections:
        for b in s.blocks:
            if b.role=="table":
                rows=b.node.findall(W+"tr")
                # The output table combines data rows; decisions and excerpts
                # must still name the actual source fragment and its local row.
                appended=[(part.loc,n) for part,headers in b.more
                          for n in range(headers+1,len(part.node.findall(W+"tr"))+1)]
                originals=len(rows)-len(appended)
                for j,row in enumerate(rows):
                    loc,number=(b.loc,j+1) if j<originals else appended[j-originals]
                    for k,cell in enumerate(row.findall(W+"tc")):
                        for m,p in enumerate(cell.findall(W+"p")):
                            raw=text(p)
                            if not (CITE.search(raw) or XREF.search(raw) or any(
                                    n.tag in (W+"footnoteReference",W+"instrText",W+"fldSimple") for n in p.iter())):
                                continue
                            child=Block(b.src,loc+f".行{number}.列{k+1}.段{m+1}",p,raw,"cell")
                            child.owner=s
                            plan.aux["cell",b.uid,j,k,m]=child
                            b.children.append((0,child))
                            collect_notes(child)
            elif b.role in ("p","note","picture"):
                collect_notes(b)
            elif any(n.tag in (M+"oMath",W+"footnoteReference",W+"drawing",W+"sym") for n in b.node.iter()) and b.role!="equation":
                plan.audit.add("object","question",b.where,"题注、题录或栏目含特殊对象，不能作为纯文字重排。需核对该段是否属于正文。")
                plan.hold=True


def all_spans(b):
    # A zero-width note at the very start of a citation precedes its first
    # visible character. Stable sort keeps notes at the same position in order.
    events=b.children+[(r.start,r) for r in b.spans]
    for _,value in sorted(events,key=lambda item:item[0]):
        if isinstance(value,Block):
            yield from all_spans(value)
        else:
            yield b,value


def _protected(plan,b,ranges,start,end):
    for left,right,kind in ranges:
        if start<right and end>left:
            if kind not in ("math","address") or not (left<=start and end<=right):
                plan.audit.add("fields","question",b.where+f" · 字符 {start+1}",
                               "疑似引用与超链接、公式、脚注或换行重叠。已保留原文，需核实原标记及指向。")
            return True
    return False


def _literal_or_bind(plan,b,offset,label,reason):
    key=f"usage.{b.uid}.{offset}."+stable([label,reason])[:12]
    return plan.question("ambiguous",b.where+f" · 字符 {offset+1}",
                         f"“{label}”{reason}。请确认用途。未确认前按原文保留。",
                         key,{"literal":"这是数据、序号或普通文字，保留原样","bind":"这是引用，按原稿目标绑定并重排编号"})


def _citation(plan,index,b,m,raw,ranges):
    if _protected(plan,b,ranges,*m.span()):
        return
    before="" if m[0].startswith("。") else raw[max(0,m.start()-60):m.start()].rstrip()
    after=raw[m.end():m.end()+35]
    # A bibliography, list index, access date or interval is not evidence of a
    # citation. Do not promote it merely because the same number is in scope.
    if re.fullmatch(r"[\[［]\d{4}[\-－/]\d\d?[\-－/]\d\d?[\]］]",m[0]):
        return
    if b.owner.kind=="results" and not before and not m[0].startswith("。"):
        return
    entries=_cite_entries(m[0])
    word=re.search(r"[a-zA-Z_][a-zA-Z_0-9]*$",before)
    attached=bool(word and m.start()>0 and not raw[m.start()-1].isspace() and
                  (len(word[0])==1 or not word[0].istitle() or re.search(r"[_\d]",word[0])))
    pair=bool(re.fullmatch(r"[\[［]\s*\d+\s*[,，]\s*\d+\s*[\]］]",m[0]))
    possible_data=(DATA_CITE.search(before) or attached or re.search(r"[=＝∈≤≥＋×÷<>±*/α-ωΑ-Ω]$",before)
                   or (pair and (re.search(r"(?:为|在|介于|落在|取|等于|\bfrom|\bto)$",before,re.I)
                                 or re.match(r"\s*(?:之间|内|以外|个)",after) or UNIT_OR_OPERATOR.match(after)))
                   or re.match(r"\s*[=＝∈≤≥×÷±*/]",after)
                   or re.match(r"\s*[+\-−]\s*\d",after)
                   or (not before and not m[0].startswith("。") and
                       (b.role=="cell" or re.search(r"[,，、]",m[0]) or re.match(r"\s+\w",after))))
    bibliography_context=(re.search(r"(?:文献|引用|参考|题录).{0,8}编号$",before)
                          and re.match(r"\s*(?:的)?(?:著录|文献|题录)",after))
    if possible_data and not EXPLICIT_CITE.search(before) and not bibliography_context:
        if not entries:  # e.g. [0, 1] cannot be a valid reference range.
            return
        answer=_literal_or_bind(plan,b,m.start(),m[0],"可能是数值、下标或文献号")
        if answer!="bind":
            return
    if not entries:
        plan.audit.add("citation","question",b.where+f" · 字符 {m.start()+1}",
                       "引文范围异常，保留 "+m[0]+"。请核对起止编号，或确认它是普通数值。")
        return
    # Give repeated ambiguous labels their own decisions. The first instance
    # keeps the legacy key for previously confirmed independent citations.
    seen=set()
    targets=[]
    for ident,pos in entries:
        offset=m.start()+(pos if ident in seen else 0)
        seen.add(ident)
        target=lookup(plan,index,b,"reference",ident,offset,m[0],anchor=m.start()+pos)
        if target is False:
            return
        targets.append(target)
    if not all(targets):
        return
    if len(set(targets))!=len(targets):
        plan.audit.add("citation","notice",b.where,"同一组重复引文按原出现次数保留。")
    b.spans.append(Replacement(m.start(),m.end(),"reference",targets,m[0],"[",
                               "]"+("。" if m[0].startswith("。") else "")))


def _object_kind(label):
    if label=="表" or label.lower().startswith("table"):
        return "tabcap"
    if label=="图" or label.lower().startswith("fig"):
        return "figcap"
    return "equation"


def _range_ids(a,z):
    left,_,lo=norm_id(a).rpartition(".")
    right,_,hi=norm_id(z).rpartition(".")
    if left==right=="" and re.fullmatch("[A-Z]",lo) and re.fullmatch("[A-Z]",hi) and lo<hi:
        return [chr(n) for n in range(ord(lo),ord(hi)+1)]
    if left!=right or not lo.isdecimal() or not hi.isdecimal() or max(len(lo),len(hi))>6:
        return []
    if int(lo)<1 or not 0<int(hi)-int(lo)<=500:
        return []
    head=left+"." if left else ""
    return [head+str(n) for n in range(int(lo),int(hi)+1)]


def _unresolved_range(plan,b,raw,start,end):
    label=raw[start:end]
    key=f"range.{b.uid}.{start}."+stable(label)[:12]
    plan.question("range",b.where+f" · 字符 {start+1}",
                  f"“{label}”的编号范围或写法不能唯一解析。请核对原标识、起止对象或确认按普通文字保留。",
                  key,{"literal":"这是普通文字，完整保留，不建立自动引用"})


def _chapter_group(plan,index,b,m,raw):
    parts=list(CHAPTER_PART.finditer(raw,*m.span()))
    explicit=all(p["pre"] and p["post"] for p in parts)
    interval=bool(re.search(RANGE,m[0]))
    if interval:
        labels=[CHAPTERS.get(p["num"],p["num"]) for p in parts]
        ids=_range_ids(*labels) if len(parts)==2 else []
        if not ids:
            _unresolved_range(plan,b,raw,*m.span())
            return
    else:
        ids=[p["num"] for p in parts]
    if not explicit:
        # Word bookmarks contain the complete chapter label. Expanding a
        # shared prefix needs an explicit editorial choice, not a guessed form.
        key=f"chapters.{b.uid}.{m.start()}."+stable(m[0])[:12]
        answer=plan.question("range",b.where+f" · 字符 {m.start()+1}",
                             f"“{m[0]}”共用章号前后缀。请确认能否为每章分别列出完整章号。",
                             key,{"expand":"逐章列出完整编号并绑定","literal":"普通文字，完整保留"})
        if answer!="expand":
            return
    targets=[]
    for i,ident in enumerate(ids):
        part=parts[i] if not interval or i==0 else parts[-1] if i==len(ids)-1 else None
        anchor=part.start("num") if part else -1
        targets.append(lookup(plan,index,b,"chapter",ident,part.start() if part else m.start(),m[0],anchor=anchor))
    if not all(targets):
        return
    if explicit and not interval:
        for p,target in zip(parts,targets):
            b.spans.append(Replacement(*p.span(),"chapter",[target],p[0]))
    else:
        endpoints=(parts[0].end(),parts[-1].start()) if explicit else None
        b.spans.append(Replacement(*m.span(),"chapter",targets,m[0],endpoints=endpoints))


def _qualified_group(plan,index,b,m):
    """Section/appendix lists can share one prefix, e.g. 第6.1、6.2节 or 附录B、C."""
    kind,pattern=("appendix",APP_ID) if m["apps"] else ("heading",SECTION_ID)
    parts=list(re.finditer(pattern,m[0]))
    ids=[norm_id(part[0]) for part in parts]
    interval=bool(re.search(RANGE,m[0]))
    if interval:
        ids=_range_ids(*ids) if len(ids)==2 else []
        if not ids:
            _unresolved_range(plan,b,m.string,*m.span())
            return
    targets=[]
    for i,ident in enumerate(ids):
        part=parts[i] if not interval or i==0 else parts[-1] if i==len(ids)-1 else None
        pos=m.start()+part.start() if part else m.start()
        targets.append(lookup(plan,index,b,kind,ident,pos,m[0],anchor=pos if part else -1))
    if not all(targets):
        return
    if not interval:
        for p,t in zip(parts,targets):
            b.spans.append(Replacement(m.start()+p.start(),m.start()+p.end(),kind,[t],p[0]))
        return
    lo,hi=m.start()+parts[0].start(),m.start()+parts[-1].end()
    endpoints=(m.start()+parts[0].end(),m.start()+parts[-1].start())
    b.spans.append(Replacement(lo,hi,kind,targets,m.string[lo:hi],endpoints=endpoints))


def _object(plan,index,b,m,raw,ranges):
    """Handle a qualified object or a list sharing one label as an atomic unit."""
    kind=_object_kind(m["object"])
    if NON_LABEL.search(raw[max(0,m.start()-8):m.end("object")]):
        return m.end()
    if not m["open"] and UNIT_OR_OPERATOR.match(raw[m.end():]):
        # A qualified pair such as 1.1–1.3 is an exception to the minus guard.
        if not re.match(r"\s*[-−]\s*\d+[.．]\d+",raw[m.end():]):
            return m.end()
    if re.match(r"[A-Za-z0-9_]",raw[m.end():]) and not m["close"]:
        return m.end()
    matches=[m]
    end=m.end()
    while tail:=TAIL.match(raw,end):
        if tail["object"] and _object_kind(tail["object"])!=kind:
            break
        if tail["object"] and not re.fullmatch(OBJ_RANGE,tail["join"]):
            break  # independently labelled object, handled on its own
        if (not tail["open"] and UNIT_OR_OPERATOR.match(raw[tail.end():])) or re.match(r"[A-Za-z0-9_]",raw[tail.end():]):
            break
        # Don't absorb a measurement after a comma just because it is numeric.
        if tail["join"] in ",，" and (b.sid,kind,norm_id(tail["id"])) not in index:
            break
        matches.append(tail)
        end=tail.end()
    if _protected(plan,b,ranges,m.start(),end):
        return end
    extra=re.match(r"(?:[.．]\s*\d+)+",raw[end:])
    if extra:
        end+=extra.end()
        _unresolved_range(plan,b,raw,m.start(),end)
        return end
    if kind=="equation" and any(bool(t["open"])!=bool(t["close"]) for t in matches):
        # Allow one pair of brackets around the entire list.
        if not (len(matches)>1 and matches[0]["open"] and matches[-1]["close"]):
            _unresolved_range(plan,b,raw,m.start(),end)
            return end
    # “图1-3” can denote one chapter-qualified identifier or figures 1 through 3.
    simple_range=None
    if len(matches)==1 and (split:=re.fullmatch(r"(\d+)\s*[\-－–—‐‑−]\s*(\d+)",m["id"])):
        values=_range_ids(*split.groups())
        if values and all((b.sid,kind,k) in index for k in (values[0],values[-1])):
            key=f"dash.{b.uid}.{m.start()}."+stable(m[0])[:12]
            answer=plan.question("ambiguous",b.where+f" · 字符 {m.start()+1}",
                                 f"“{m[0]}”可表示单一编号或连续范围。请确认原意。",
                                 key,{"single":"一个带章号的对象","range":"起止号之间的全部对象，逐项列号",
                                      "literal":"普通文字，原样保留"})
            if answer=="range":
                simple_range=values
            elif answer!="single":
                return end
    spans=[]
    i=0
    while i<len(matches):
        item=matches[i]
        lo,hi=item.span("id")
        ids=simple_range or [norm_id(item["id"])]
        endpoints=None
        if i+1<len(matches) and re.fullmatch(OBJ_RANGE,matches[i+1]["join"]):
            following=matches[i+1]
            # Ranges cannot be interpreted by changing their two ends alone.
            ids=_range_ids(item["id"],following["id"])
            if (not ids or (i+2<len(matches) and re.fullmatch(OBJ_RANGE,matches[i+2]["join"]))):
                _unresolved_range(plan,b,raw,m.start(),end)
                return end
            if following["object"] or following["join"].lower() in ("至","到","to") or following["open"]:
                endpoints=(hi,following.start("id"))
            hi=following.end("id")
            i+=1
        if any(len(k)>32 for k in ids):
            _unresolved_range(plan,b,raw,m.start(),end)
            return end
        targets=[lookup(plan,index,b,kind,k,lo,raw[m.start():end],
                        anchor=lo if j==0 else matches[i].start("id") if j==len(ids)-1 else -1)
                 for j,k in enumerate(ids)]
        if all(targets):
            spans.append(Replacement(lo,hi,kind,targets,raw[lo:hi],endpoints=endpoints))
        else:
            spans.append(None)
        i+=1
    if all(spans):
        b.spans.extend(spans)
    return end


def _bind_block(plan,index,b,marks):
    if b.role not in {"p","note","footnote","cell"}|TITLE_SPANS:
        return
    if b.owner.kind=="references":
        return
    raw=text(b.node)
    ranges=protected_ranges(b.node)
    start=0
    if b.role in TITLE_SPANS:
        start=raw.rfind(b.title)
        if start<0 and ranges:
            plan.audit.add("fields","question",b.where,"题名与原有对象位置不一致，请核实引用和原题名。")
            return
        raw=b.title
        ranges=[(i-start,j-start,kind) for i,j,kind in ranges]
    b.original_refs=list(_original_refs(b.node,b.sid,marks,max(0,start)))
    ranges.extend((m.start(),m.end(),"address") for m in
                  re.finditer(r"(?i)(?:https?://|doi:|10\.\d{4,9}/)[^\s，。；]+",raw))
    cursor=0
    for m in XREF.finditer(raw):
        if m.start()<cursor:
            continue
        if m["object"]:
            cursor=_object(plan,index,b,m,raw,ranges)
            continue
        if _protected(plan,b,ranges,*m.span()):
            continue
        if m["chapters"]:
            _chapter_group(plan,index,b,m,raw)
            continue
        if m["apps"] or m["sections"]:
            _qualified_group(plan,index,b,m)
            continue
        if m["app"]:
            kind,ident="appendix",m["letter"]
            lo,hi=m.span("letter")
        elif m["chapter"]:
            kind,ident="chapter",m["ch"]
            lo,hi=m.span()
        else:
            kind,ident="heading",m["sec"] or m["sec_no"]
            lo,hi=m.span("sec" if m["sec"] else "sec_no")
        target=lookup(plan,index,b,kind,ident,lo,m[0],anchor=m.start("ch") if m["chapter"] else lo)
        if target:
            b.spans.append(Replacement(lo,hi,kind,[target],raw[lo:hi]))
    for m in CITE.finditer(raw):
        _citation(plan,index,b,m,raw,ranges)
    for ref in b.original_refs:
        if ref.matched:
            continue
        label=raw[ref.start:ref.end]
        if not re.search(r"\d",label):
            continue
        # A bare number may be the entire result of an existing REF. No label
        # in the surrounding prose is needed when its original target agrees.
        if len(ref.targets)==1 and re.fullmatch(OBJECT_ID,label):
            target=ref.targets[0]
            if (target.role in ("figcap","tabcap","equation","heading") and
                    norm_id(label)==norm_id(target.old) and
                    len(index.get((b.sid,target.role,norm_id(label)),()))==1 and
                    not any(ref.start<r and ref.end>l for l,r,_ in ranges) and
                    not any(ref.start<r.end and ref.end>r.start for r in b.spans)):
                b.spans.append(Replacement(ref.start,ref.end,target.role,[target],label))
                continue
        plan.audit.add("fields","question",b.where+f" · 字符 {ref.start+1}",
                       f"原交叉引用“{label[:60]}”的书签或显示格式不能安全重建。保留原文，请核对指向或用途。")
    b.spans.sort(key=lambda x:x.start)


def bind(plan,index):
    marks=defaultdict(list)
    for target in plan.targets:
        for mark in target.node.iter(W+"bookmarkStart"):
            name=mark.get(W+"name")
            if name:
                marks[(target.sid,name.casefold())].append(target)
    for s in plan.sections:
        if s.head:
            _bind_block(plan,index,s.head,marks)
        for b in s.blocks:
            _bind_block(plan,index,b,marks)
    for b in plan.aux.values():
        _bind_block(plan,index,b,marks)


def reflow(plan):
    """Only move a complete captioned group, never a paragraph of author prose."""
    first={}
    for s in plan.sections:
        for b in s.blocks:
            for span in b.spans:
                if span.endpoints:
                    continue  # defer a group that might need an expansion decision
                for t in span.targets:
                    first.setdefault(t,b)
    for s in plan.sections:
        items=s.blocks
        inserted={}
        for cap in list(items):
            if cap.role not in ("figcap","tabcap") or not cap.linked:
                continue
            mention=first.get(cap)
            if mention is None:
                plan.audit.add("mention","notice",cap.where,"未定位到正文中明确的首次提及。保持原位，不增写引用。")
                continue
            if mention not in items:
                plan.audit.add("mention","notice",cap.where,"首次提及在其他章节，维持原章归属。请结合 "+mention.where+" 核查位置。")
                continue
            if mention.role!="p":
                plan.audit.add("mention","notice",cap.where,"首次提及位于题注、标题或附注中，保持图表组原位。")
                continue
            start=min(items.index(cap),items.index(cap.linked))
            end=start+2
            while end<len(items) and items[end].role=="note":
                end+=1
            if mention in items[start:end]:
                plan.audit.add("mention","notice",cap.where,"首次提及为图表自身附注，保持原位。")
                continue
            # Moving a table after another may re-order numbers. Binding precedes this operation.
            if items.index(mention)>=end:
                group=items[start:end]
                del items[start:end]
                pos=items.index(inserted.get(mention,mention))+1
                items[pos:pos]=group
                inserted[mention]=group[-1]
                plan.moves.append(dict(id=cap.uid,to=mention.uid,reason="图表组移至本章首次提及段之后"))


def _resolve_ranges(plan,b):
    """Keep explicit connector words when the new endpoints still mean the same set."""
    for _,child in b.children:
        _resolve_ranges(plan,child)
    result=[]
    for r in b.spans:
        if not r.endpoints:
            result.append(r)
            continue
        first,last=r.targets[0],r.targets[-1]
        values=[t.owner.prefix if r.kind=="chapter" else t.new for t in r.targets]
        if values==_range_ids(values[0],values[-1]):
            mid,tail=r.endpoints
            result.append(Replacement(r.start,mid,r.kind,[first],r.original[:mid-r.start]))
            result.append(Replacement(tail,r.end,r.kind,[last],r.original[tail-r.start:]))
            continue
        key=f"expand.{b.uid}.{r.start}."+stable([(t.uid,t.new) for t in r.targets])[:12]
        decision=plan.question("range",b.where+f" · 字符 {r.start+1}",
                               f"“{r.original}”重排后已不连续。只替换起止编号会改变范围。"
                               f"请确认是否按原顺序逐项列为 {r.value}。",
                               key,{"expand":"按原指向逐项列号","literal":"这是普通文字，按原文保留"})
        if decision=="expand":
            result.append(r)
    b.spans=result


def _reference_groups(plan,s):
    """Sort complete entries, never strand a continuation under a different author."""
    groups=defaultdict(list)
    slots=[]
    previous=None
    pending=False
    for b in s.blocks:
        if b.role=="reference":
            previous=b
            slots.append(b)
            format_bibliography(b,plan)
            continue
        if previous is not None and previous.sid==b.sid:
            key=f"bibliography.{b.uid}.{previous.uid}"
            choice=plan.question("references",b.where,
                                 f"“{b.raw[:60]}”是否是上一条题录 [{previous.old}] 的续段？"
                                 "未确认前所有题录保持原顺序，以免网址或题名归到另一条。",
                                 key,{"previous":"随上一条题录一起重排","separate":"独立段，保留在当前条目位置之后"})
            if choice=="previous":
                groups[previous].append(b)
                continue
            if not choice:
                pending=True
        elif b.role in ("p","note"):
            plan.audit.add("references","question",b.where,
                           "文献区此段没有可识别的原始编号。保留原文，请核对其归属和题录起点。")
            pending=True
        previous=None
        slots.append(b)
    return slots,groups,pending


def number_objects(plan):
    refs={}
    bibliography=None
    counters=defaultdict(Counter)
    for s in plan.sections:
        if s.kind=="references":
            bibliography=s
        for b in ([s.head] if s.head else [])+s.blocks:
            if b.role in ("figcap","tabcap","equation"):
                counters[s.prefix][b.role]+=1
                b.new=(s.prefix+"." if s.prefix else "")+str(counters[s.prefix][b.role])
            for _,r in all_spans(b):
                if r.kind=="reference":
                    refs.update(dict.fromkeys(r.targets))
    if bibliography:
        slots,groups,pending=_reference_groups(plan,bibliography)
        originals=[b for b in slots if b.role=="reference"]
        for b in originals:
            if b not in refs:
                plan.audit.add("uncited","question",b.where,"正文未定位到此条题录的引文。保留在文献区，不删除。")
                refs[b]=None
        ordered=originals if pending else list(refs)
        for j,ref in enumerate(ordered,1):
            ref.new=str(j)
        it=iter(ordered)
        bibliography.blocks=[]
        for slot in slots:
            ref=next(it) if slot.role=="reference" else slot
            bibliography.blocks.append(ref)
            bibliography.blocks.extend(groups[ref])
    for s in plan.sections:
        for b in ([s.head] if s.head else [])+s.blocks:
            _resolve_ranges(plan,b)
            for holder,r in all_spans(b):
                if r.kind=="reference":
                    r.targets.sort(key=lambda t:int(t.new))
                plan.bindings.append(r.record(holder))
        if s.head and s.kind in ("chapter","appendix"):
            label=s.head.new if s.kind=="chapter" else "附录 "+s.head.new
            s.title=label+("　"+display_title(s.head) if s.head.title else "")


def format_sections(plan):
    sections=[]
    shared={}
    for s in plan.sections:
        if s.kind in plan.omit:
            for b in [s.head,*s.blocks]:
                if b:
                    plan.skip(b,"按已确认匿名范围移除 "+s.kind)
            continue
        if s.kind in ("references","results","acknowledgments","symbols") and s.kind in shared:
            existing=shared[s.kind]
            plan.skip(s.head,"合并同类栏目标题，内容保留")
            for b in s.blocks:
                existing.add(b)
            continue
        if s.kind in ("abstract","abstract_en") and s.kind in shared:
            plan.audit.add("abstract","question",s.head.where,"同一语种存在多份摘要。全部保留预览，请确认使用范围，不拼写或改写。")
        shared[s.kind]=s
        sections.append(s)
    sections.append(Section("toc",None,"目录"))
    for role,name,heading in (("figcap","figlist","插图清单"),("tabcap","tablist","附表清单")):
        if any(b.role==role for s in sections for b in s.blocks):
            sections.append(Section(name,None,heading))
    key=lambda s:ORDER.index(s.kind) if s.kind in ORDER else len(ORDER)
    sections.sort(key=key)
    plan.sections=sections


def prepare(root,state):
    plan=intake(root,state)
    if plan.hold or not plan.sections:
        if not plan.sections and not plan.hold:
            plan.audit.add("structure","question","全文","没有识别到可编排的章节，请提供正文起点或带标题的可编辑稿。")
            plan.hold=True
        return plan
    supply_figures(plan)
    plan.pending_targets=set()
    for s in plan.sections:
        classify_caption_pairs(plan,s)
    format_sections(plan)
    assign_headings(plan)
    index,plan.targets=old_targets(plan)
    discover_nested(plan)
    bind(plan,index)
    reflow(plan)
    number_objects(plan)
    statistics(plan)
    blocks=[b for s in plan.sections for b in s.blocks]
    mapped={b.uid for b in blocks}|{s.head.uid for s in plan.sections if s.head}
    excluded={x["id"] for x in plan.skipped}
    unaccounted=({b.uid for b in plan.blocks}-(mapped|excluded))|(mapped&excluded)
    if unaccounted:
        plan.audit.add("ledger","fail","逐项去向","原文清点与输出计划不一致。"+"、".join(sorted(unaccounted)[:6]))
        plan.hold=True
    else:
        plan.audit.add("ledger","pass","逐项去向",f"{len(plan.blocks)} 个非空来源对象中，{len(mapped)} 个纳入正文或表格，{len(excluded)} 个按栏目重制、合并或按已确认范围处理。详见原稿结构清单。")
    for b in blocks:
        if PLACEHOLDER.search(b.raw):
            plan.audit.add("placeholder","question",b.where,"原稿含未解决的占位内容，原样保留在预览中。")
    if any(re.search("虚构示例|验收用虚构|虚构排版|排版测试|示例作者|示例题录|example\\.invalid",b.raw) for b in blocks):
        plan.audit.add("fixture","notice","输入材料","检测到来自原稿的虚构测试内容，不能作为正式论文提交。",blocking=True)
    elif any(re.search(r"虚构的?(?:排版|匿名|测试|演示)|仅供(?:内部)?(?:模拟|测试|演示)|"
                       r"\bfictional\s+(?:manuscript|thesis|dissertation)\b|\bfor\s+testing\s+only\b",b.raw,re.I)
             for s in plan.sections if s.kind in ("abstract","abstract_en") for b in s.blocks):
        plan.audit.add("demo","notice","使用范围","摘要中有虚构或测试用途说明。仅供演示，排版核验通过也不能作为正式论文送审或存档。")
    tables=[b for b in blocks if b.role=="table"]
    plan.stats.update(tables=len(tables),numbered_tables=sum(b.role=="tabcap" for b in blocks),
                      figures=sum(b.role=="figcap" for b in blocks),bindings=len(plan.bindings),
                      table_rows=[len(b.node.findall("w:tr",NS)) for b in tables],
                      data_rows=[max(0,len(b.node.findall("w:tr",NS))-table_headers(b)) for b in tables])
    return plan
