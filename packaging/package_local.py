"""Assemble private, offline AI distributions from an allowlist. No network or publishing."""
from __future__ import annotations

import argparse
import hashlib
import json
import shutil
import sys
import tomllib
from pathlib import Path
from zipfile import ZIP_DEFLATED,ZipFile

ROOT=Path(__file__).resolve().parents[1]
VERSION=tomllib.loads((ROOT/"pyproject.toml").read_text("utf8"))["project"]["version"]
SKILL=".agents/skills/crsri-thesis"
DOCS=["README.md","AGENTS.md","初验说明.md",
      SKILL+"/SKILL.md",SKILL+"/agents/openai.yaml",SKILL+"/references/operations.md",SKILL+"/references/review.md"]
SOURCE=["pyproject.toml","install_local.py",".gitignore",
        "packaging/entrypoint.py","packaging/windows.spec","packaging/package_local.py",
        "tests/__init__.py","tests/test_core.py","tests/fixtures.py","tests/faults.py","tests/acceptance.py",
        "tests/stress_inputs.py","tests/test_stress_intake.py","tests/test_stress_mapping.py",
        "tests/test_stress_state.py","tests/test_stress_privacy.py","tests/test_stress_layout.py",
        "tests/stress.py","tests/stress_matrix.py","tests/stress_faults.py",
        "crsri/resources/report.css","crsri/resources/institute.json","crsri/resources/emblem.jpeg"]
MODULES=["__init__","__main__","assist","cli","common","compose","content","intake","layout","mapping",
         "ocr","ooxml","pdfcheck","prelim","project","report","rules","tables","verify","word","workflow"]
SOURCE.extend("crsri/"+x+".py" for x in MODULES)


def digest(path):
    with path.open("rb") as stream:
        return hashlib.file_digest(stream,"sha256").hexdigest()


def json_save(path,value):
    path.write_text(json.dumps(value,ensure_ascii=False,sort_keys=True,indent=2)+"\n",encoding="utf8")


def files(folder):
    return [p for p in sorted(folder.rglob("*")) if p.is_file()]


def copy(base,relative,dest):
    source=base/relative
    if source.is_symlink() or not source.resolve().is_relative_to(base.resolve()):
        raise RuntimeError("Invalid packaging member "+str(relative))
    target=dest/relative
    target.parent.mkdir(exist_ok=True,parents=True)
    if target.exists():
        raise FileExistsError(target)
    shutil.copyfile(source,target)


def pack(folder,archive,top=False):
    manifest=folder/"SHA256SUMS.json"
    data={}
    for file in files(folder):
        rel=file.relative_to(folder).as_posix()
        if file.is_symlink() or any(x in rel.lower().split("/") for x in ("work","inputs","builds","cases","__pycache__",".venv","acceptance",".git")):
            raise ValueError("不打包非白名单成员 "+rel)
        if file.suffix.lower() in (".pdf",".log",".docm") or (file.suffix.lower()==".docx" and file.name!="default.docx"):
            raise ValueError("不打包来源文档、临时文件或测试产物 "+rel)
        if file.name.lower() in ("case.json","inventory.json","audit.json","latest.json","direct_url.json"):
            raise ValueError("不打包私有状态 "+rel)
        if file.suffix.lower() in (".json",".md",".txt",".html",".yaml",".py",".spec",".toml",".css"):
            raw=file.read_bytes().lower()
            local_strings=[s.lower().encode() for p in (Path.home(),ROOT.parent) for s in (str(p),p.as_posix(),str(p).replace("\\","\\\\"))]
            if any(x in raw for x in local_strings if len(x)>6):
                raise ValueError("检测到本机路径 "+rel)
        data[rel]=digest(file)
    json_save(manifest,data)
    prefix=folder.name+"/" if top else ""
    with ZipFile(archive,"x",ZIP_DEFLATED,compresslevel=6) as z:
        for p in files(folder):
            z.write(p,prefix+p.relative_to(folder).as_posix())
    with ZipFile(archive) as z:
        if z.testzip() or len(z.namelist())!=len(data)+1:
            raise ValueError("无法验证离线包 "+str(archive))
        for name,h in data.items():
            if hashlib.sha256(z.read(prefix+name)).hexdigest()!=h:
                raise ValueError("回读文件指纹不符 "+name)
    return dict(filename=archive.name,bytes=archive.stat().st_size,sha256=digest(archive),members=len(data)+1)


def create(dest,engine=None,wheels=None,buildtools=None):
    actual={p.stem for p in (ROOT/"crsri").glob("*.py")}
    if actual!=set(MODULES):
        raise ValueError("源码模块与打包清单不一致 "+str(actual^set(MODULES)))
    dest=dest.resolve()
    if dest.exists() and any(dest.iterdir()):
        raise FileExistsError("打包目录必须为空。")
    dest.mkdir(parents=True,exist_ok=True)
    label="长江科学院论文制作Skill-"+VERSION
    report=[]
    source=dest/"源码及依赖"
    source.mkdir()
    for f in [*DOCS,*SOURCE]:
        copy(ROOT,f,source)
    for origin,rel,log in ((wheels,"wheelhouse","wheels.json"),(buildtools,"build-wheels","build-wheels.json")):
        if not origin:
            raise FileNotFoundError("明确指定离线依赖目录")
        hashes={}
        for p in sorted(origin.glob("*.whl")):
            copy(origin,p.name,source/rel)
            hashes[p.name]=digest(p)
        if not hashes:
            raise FileNotFoundError("缺离线安装包 "+str(origin))
        json_save(source/log,hashes)
    source_zip=dest/("离线源码-"+VERSION+".zip")
    report.append(pack(source,source_zip))
    if engine:
        if not (engine/"crsri.exe").is_file() or not (engine/"_internal").is_dir():
            raise RuntimeError("缺少已构建的 Windows 后端。")
        package=dest/label
        package.mkdir()
        for f in DOCS:
            copy(ROOT,f,package)
        for src in files(engine):
            rel=src.relative_to(engine)
            if rel.parts[0]!="_internal" and rel.as_posix()!="crsri.exe":
                raise ValueError("非交付后端 "+str(rel))
            copy(engine,rel,package/"engine")
        copy(dest,source_zip.name,package/"工程文件")
        lic=Path(sys.base_prefix)/"LICENSE.txt"
        if lic.exists():
            shutil.copyfile(lic,package/"工程文件/Python许可.txt")
        archive=dest/(label+"-本地暴测版.zip")
        report.append(pack(package,archive,True))
    json_save(dest/"包校验.json",report)
    print(json.dumps(report,ensure_ascii=False,indent=2))


if __name__=="__main__":
    parser=argparse.ArgumentParser()
    parser.add_argument("--dest",required=True,type=Path)
    parser.add_argument("--engine",type=Path)
    parser.add_argument("--wheels",type=Path,default=ROOT/"work/wheels")
    parser.add_argument("--build-tools",type=Path,default=ROOT/"work/build-tools")
    p=parser.parse_args()
    create(p.dest,p.engine,p.wheels,p.build_tools)
