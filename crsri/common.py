"""Small file, identity and audit primitives. No external service or global state."""
from __future__ import annotations

import datetime as dt
import hashlib
import json
import os
import re
import tempfile
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any

DEGREES = {"master": "硕士", "doctor": "博士"}
PURPOSES = {"layout": "普通排版", "anonymous": "匿名送审", "defense": "毕业答辩", "archive": "最终存档"}
STATUS = {"pass": "通过", "question": "待作者确认", "notice": "提示", "skip": "未执行", "fail": "失败"}
DATA = Path(__file__).resolve().parent / "resources"
PLACEHOLDER = re.compile(
    r"〔(?:待[^〕]*|测试[^〕]*|示例[^〕]*|虚构[^〕]*占位|据定稿[^〕]*|根据最终[^〕]*|Test [^〕]*|Month Year)〕"
    r"|[【\[（(<](?:待填[^】\]）)>]*|姓名|学号|学科类别|Discipline|TODO|导师姓名|Name|此处填写[^】\]）)>]*)[】\]）)>]"
    r"|(?<![a-zA-Z])(?:X{3,}|x{3,}|TODO|TBD|Lorem ipsum)(?![a-zA-Z])|张三三|李某某|张某某"
    r"|室内台灯布置|桌面照度分布|Effects of Desk Lamp|Author Name|Master of XXXX|论 文 题 目|"
    r"待(?:填写|确认|补充|完善|提供|补入)|此处填写|占位符?|示例专业|请输入(?:姓名|学号|题目)|×{3,}|某某某"
)


class ProjectError(Exception):
    """A recoverable input, state, or renderer problem with an actionable message."""


def digest(x: bytes) -> str:
    return hashlib.sha256(x).hexdigest()


def sha(path: Path) -> str:
    with path.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


def stable(x: Any) -> str:
    return digest(json.dumps(x, sort_keys=True, ensure_ascii=False, separators=(",", ":")).encode())


def now() -> str:
    return dt.datetime.now().astimezone().isoformat(timespec="seconds")


def read_json(path: Path):
    try:
        return json.loads(path.read_text(encoding="utf-8-sig"))
    except (OSError, ValueError) as exc:
        raise ProjectError(f"无法读取 {path}。请检查位置及 JSON 格式。{exc}") from exc


def atomic(path: Path, data: bytes):
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = None
    try:
        with tempfile.NamedTemporaryFile(dir=path.parent, delete=False) as f:
            tmp = Path(f.name)
            f.write(data)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp, path)
    finally:
        if tmp and tmp.exists():
            tmp.unlink()


def save_json(path: Path, obj):
    atomic(path, (json.dumps(obj, ensure_ascii=False, indent=2) + "\n").encode("utf-8"))


def compact(s: str) -> str:
    return re.sub(r"[\s\u200b\u00ad\ufeff]+", "", s)


def inside(base: Path, child: str) -> Path:
    target = (base / child).resolve()
    if not target.is_relative_to(base.resolve()) or target == base.resolve():
        raise ProjectError(f"路径超出了任务目录，请检查清单中的相对路径 {child!r}。")
    return target


def clean_value(x: str) -> str:
    return x.strip() if x and x.strip() not in ("〔无〕", "无副题名") and not PLACEHOLDER.search(x) else ""


def number_chinese(i: int) -> str:
    if not 1 <= i <= 99:
        return str(i)
    digits = "零一二三四五六七八九"
    tens, ones = divmod(i, 10)
    return (("" if tens == 1 else digits[tens]) + "十" if tens else "") + (digits[ones] if ones else "")


def roman(n: int) -> str:
    text = ""
    for val, sym in ((1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"),
                     (90, "XC"), (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")):
        count, n = divmod(n, val)
        text += sym * count
    return text


@dataclass
class Finding:
    code: str
    status: str
    where: str
    message: str
    key: str = ""
    options: dict[str, str] = field(default_factory=dict)
    blocking: bool = False


class Audit:
    def __init__(self):
        self.rows: list[Finding] = []

    def add(self, code, status, where, message, *, key="", options=None, blocking=None):
        if status not in STATUS:
            raise ValueError(status)
        row = Finding(code, status, where, message, key, options or {},
                      status in ("question", "fail", "skip") if blocking is None else blocking)
        if row not in self.rows:
            self.rows.append(row)
        return row

    def check(self, code, where, success, good, bad):
        return self.add(code, "pass" if success else "fail", where, good if success else bad)

    @property
    def failed(self):
        return any(r.status == "fail" for r in self.rows)

    @property
    def blocked(self):
        return any(r.blocking for r in self.rows)

    def dump(self):
        return [asdict(r) for r in self.rows]
