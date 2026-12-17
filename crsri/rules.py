"""One registry for precedence, implementation choices and inspection criteria."""
from __future__ import annotations

import re
from pathlib import Path
from zipfile import ZipFile
from lxml import etree as ET

from .common import DATA, ProjectError, digest, read_json, save_json, sha

TEMPLATE_HASH = "dba9fd8a8322e94751cb5acde420a15132d99552e07fc9c1f0da0486a8ad9c0a"
SOURCES = {
    "长江科学院学位论文模板（2026）": TEMPLATE_HASH,
    "GB/T 7713.1—2025": "20b6980a523603733a2e3188b0aa637bab93393897d99668497f56a2b52f22de",
    "GB/T 7714—2015": "8ececb6c7c9473be8c4a9067fadd93e232087006100a5f8950c19d1098fcf1b3",
}
# name, source (C = zero-based Word comment id), location, strength, decision with exceptions, test
ROWS = [
    ("cover", "院模板两个封面表及 C0–8，7713 §5.2.1、§5.2.3", "封面", "院内",
     "仅保留作者确认的学位。分类号和 UDC 留空。学位名二号黑体，题名一号楷体 1.25 倍，作者区三号宋体。硕士另列学位类别。密级无也须确认。", "检查封面文本、字段、学位行、图片及版面。"),
    ("title", "C4，7713 §5.2.3 f", "中英文题名", "院内上限和国标建议",
     "院内不超过 30 字，国标一般不宜超过 25 字。只报长度，同名位置从同一个字段生成。", "主标题按非空字符计，检查封面及题名页能否完整显示。"),
    ("spine", "C9，院印制要求第 4 条，7713 §6.11", "书脊", "院内",
     "正题名、作者、长江科学院，四号宋体，单独呈现。", "页面与封面对读，实际宽度交装订方按纸厚调整。"),
    ("info", "C10，中文题名页及委员会栏，7713 §5.2.3、附录 A", "信息页", "院内和国标补项",
     "四号宋体 1.5 倍。按原件字段，另留学校代码。三日期和签字日期各自独立，不自动填入页数或字数。", "逐项比对材料和空缺清单。"),
    ("english", "C11–13，7713 §5.2.4", "英文页", "院内",
     "题名二号 Times New Roman 粗体 1.2 倍，授予说明小三 1.5 倍，作者区四号 1.5 倍。英文名、英文职称、英文学位名须有依据。", "检查文本、换行和硕博混用。"),
    ("sign", "院独创性声明、授权说明，7713 §5.2.6–7", "签字页", "院内",
     "仅输出院内空签字表或作者明确指定的整页材料，公布时点不默认选择。", "比对模板段落或所给页面文件指纹，签章真伪由线下确认。"),
    ("page", "C14、C20、C28，院印制要求，7713 §5.3.1、§6.6、§6.10", "页面和打印", "院内优先",
     "A4 四边 25 mm。摘要前单面无页眉页码，摘要起双面，距边 18 mm。奇页章节名，偶页院名及学位，五号。前置罗马，正文从 1 到文末连续。正文右页起印。", "查分节尺寸、PDF 实际页码和眉题。按打印分段单独补背面。"),
    ("binding", "院印制要求第 1–5 条、封底填写说明", "封皮内末页及线下", "院内",
     "白色 120 克铜版纸封面，胶装。保密稿五行，非保密只填后三行。复印许可、起始年份、比例、全文年份互相独立。", "核对最后一页和授权数据，实物线下验收。"),
    ("abstract", "C15–18、C21，7713 §5.2.9", "摘要", "局部优先",
     "中文标题小二黑体居中，摘要小四宋体 1.5 倍，关键词前空一行、标签加粗。ABSTRACT 小二粗体另页。", "检查标题样式和中英文栏。"),
    ("keywords", "中文信息页、摘要示例及 C19，英文栏，7713 §5.2.9", "关键词", "分版暂行",
     "信息页 3–8 个用分号。摘要示例为分号，局部批注 3–5 个用逗号，暂采批注，末尾不加标点。英文用英文逗号。保留所有词，6–8 个只提示局部差异。", "分词后逐个比对顺序和个数。"),
    ("contents", "C22–23，7713 §5.2.11–13、附录 A、E", "目录及清单", "院内与国标",
     "目录小二宋体居中粗体，条目小四宋体 1.2 倍，至多三级。图表有题即分别列清单，符号表随后。", "查 Word 目录域、链接、生成页码和 PDF 目标页。"),
    ("heading", "C24–27，7713 §6.5", "正文", "院内优先",
     "章标题三号黑体居中另页，章前后空一行。二级四号、三级小四黑体，前后半行。正文小四宋体，拉丁文和数字 Times New Roman，1.2 倍，首行两字。", "查样式、分节、段落和页首。"),
    ("length", "院摘要、引言、正文示例及 C25，7713 §5.2.9", "篇幅、小结", "一般要求",
     "硕博按院内各档提醒。国标中文稿摘要一般 300–1000 字，外文稿中文摘要宜不少于 5000 字。除引言外检查各章是否有小结。", "按正文汉字数估计，数字、标点、图表、公式和标题不计，不评价内容。"),
    ("figure", "院正文与图表示例及 C29，7713 §5.3.2–3", "图、表和附注", "院内与国标",
     "按章点分编号，图题下、表题上，五号黑体，前后半行。表内五号宋体，优先三线表。续页重复表号、（续）和表头，表注置末。", "先按文档与旧号绑定。查首次提及、题注邻接、图像哈希、合并关系和数据行。"),
    ("math", "C30，院正文，7713 §5.3.4、§5.3.6", "公式及脚注", "院内与国标",
     "独立公式居中，圆括号编号末行右齐，五号。保留原生 OMML、行内公式及脚注。", "查数学结构、符号、编号、公式和脚注数量。"),
    ("conclusion", "院目录及 C31，7713 §5.3.7、附录 A、E", "结论", "暂行",
     "院正文示例仅显示一级标题，目录按章，暂按有编号的章处理。原稿仅有讨论或缺栏目时提示，不补写。", "核对目录、章题、正文来源。"),
    ("order", "C32–36，院页面顺序，7713 §5.2.8、§5.4–5、§6.8、附录 A、E", "后置页", "院内优先",
     "国标示例先文献后附录，致谢可在摘要前或后记。按院版依次为附录、文献、致谢、成果、封底。多附录按字母分列编号和标题。", "核目录和实际顺序，缺失不代写。"),
    ("result", "C36–39，7713 §5.7", "成果", "院内",
     "按学位联动一级标题。对科研成果、参与项目、获奖信息只检查栏目及格式。", "检查标题、正文、目录、书签。"),
    ("citation", "院正文、C33–34，7713 §5.3.5，7714 §9.1、§10.1", "文内标注", "院内优先",
     "采用顺序编码。引用用句号前方括号上标，同处按院示例升序列出。用首次引文次序重排并保留重复引用的指向。", "逐个比较原稿来源、引用书签、文献条目及次序。"),
    ("references", "C34，院参考文献示例，7714 §4–8、附录 A–B", "题录", "院内和国标补项",
     "小四宋体、数字及英文 Times New Roman、英文标点，保留题名内标点与原语。院例外文姓保留大小写，国标大写，身份分界不明不强拆。", "识别文献类型和缺项。检查 URL、页码、年份等迁移。不查询或补造题录。"),
    ("privacy", "三份材料均无完整匿名专规", "匿名送审", "须另有依据",
     "仅按另行指定的规则制作独立副本。缺依据不给出可送审结论。", "检查封面、签字页、致谢、成果、属性、修订、文件名、文本和 PDF 元数据。AI 另行复核图像和间接标识。"),
]
RULES = {k: dict(source=s, scope=a, strength=l, rule=r, check=c) for k,s,a,l,r,c in ROWS}
LIMITS = {"master": [500, 5000, 30000, 50000], "doctor": [1000, 10000, 60000, 100000]}
PRINT = "摘要前单面，中文摘要起双面。正文从右页开始，必要时单独补空白背面。A4 白纸，封面用 120 克白色铜版纸，书脊列题名、作者、长江科学院。封底在封皮内最后页，统一胶装。"


def import_template(path: Path, target=DATA):
    """Read-only curated extraction. Never silently use a changed template."""
    if sha(path) != TEMPLATE_HASH:
        raise ProjectError("模板与 2026 已核实版本的指纹不符。请先对比批注、声明和授权条款。")
    with ZipFile(path) as z:
        body = ET.fromstring(z.read("word/document.xml")).find("{*}body")
        logo = z.read("word/media/image1.jpeg")
        def text(i):
            return "".join(t.text or "" for t in body[i].findall(".//{*}t"))
        data = {
            "source": TEMPLATE_HASH, "logo_sha256": digest(logo),
            "declaration": [text(i) for i in (55, 58, 59)],
            "license": [text(i) for i in (69, 72, 73, 74, 75, 76, 77)]
        }
        if "声明" not in data["declaration"][0] or "即时" not in data["license"][-2]:
            raise ProjectError("未能定位学院声明与授权条款。")
    target.mkdir(parents=True, exist_ok=True)
    (target / "emblem.jpeg").write_bytes(logo)
    save_json(target / "institute.json", data)


def institute():
    form, logo = DATA/"institute.json", DATA/"emblem.jpeg"
    recovery = "请由 AI 从可信的同版项目恢复资源并重新自检。"
    if not form.is_file() or not logo.is_file():
        raise ProjectError("缺少内置院版资源。" + recovery)
    if sha(form) != "a758d6b05d0f569d8bc8140af5ae7555c5bafff6e805241492940cbf99268679":
        raise ProjectError("院版表单校验未通过。" + recovery)
    data = read_json(form)
    if data["source"] != TEMPLATE_HASH or data["logo_sha256"] != sha(logo):
        raise ProjectError("院版来源或院徽校验未通过。" + recovery)
    return data
