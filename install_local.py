"""Install from the trusted project-local 3.12 wheelhouse, without touching system packages."""
import argparse
import hashlib
import json
import os
import struct
import subprocess
import sys
import venv
from pathlib import Path

ROOT=Path(__file__).resolve().parent


def install():
    ap=argparse.ArgumentParser(description="在 runtime 目录中离线安装本地源码版")
    ap.add_argument("--word",action="store_true",help="安装完成后实际测试 Word 和 PDF")
    args=ap.parse_args()
    if sys.platform!="win32" or sys.version_info[:2]!=(3,12) or struct.calcsize("P")!=8:
        raise RuntimeError("离线源码包需要 Windows x64 和 Python 3.12 x64。也可直接使用免安装版。")
    wheels=ROOT/"wheelhouse"
    manifest=ROOT/"wheels.json"
    if not wheels.is_dir() or not manifest.is_file():
        raise RuntimeError("未找到随源码包提供的 wheelhouse 及校验清单。请完整解压离线源码包。")
    wanted=json.loads(manifest.read_text(encoding="utf-8"))
    actual={}
    for f in wheels.glob("*.whl"):
        with f.open("rb") as stream:
            actual[f.name]=hashlib.file_digest(stream,"sha256").hexdigest()
    if not wanted or wanted!=actual:
        raise RuntimeError("安装依赖缺失、多出文件或指纹不符。请重新解压完整可信包。")
    dest=ROOT/"runtime"
    marker=dest/".crsri-local-python"
    if dest.is_symlink() or dest.resolve()!=dest:
        raise RuntimeError("runtime 必须是安装目录内的独立文件夹。")
    if dest.exists() and any(dest.iterdir()) and not marker.is_file():
        raise RuntimeError("已有其他 runtime 目录，未作修改。请解压到新的空目录。")
    dest.mkdir(exist_ok=True)
    if not marker.exists():
        marker.write_text("CRSRI Python 3.12 local runtime\n",encoding="utf8")
    python=dest/"Scripts/python.exe"
    if not python.exists():
        venv.EnvBuilder(with_pip=True,clear=False).create(dest)
    command=[str(python),"-X","utf8"]
    clean={k:v for k,v in os.environ.items() if k.upper() not in ("PYTHONPATH","PYTHONHOME")}
    clean.update(PIP_NO_INDEX="1",PIP_DISABLE_PIP_VERSION_CHECK="1",PIP_CONFIG_FILE=os.devnull,PYTHONNOUSERSITE="1")
    def run(*parts):
        subprocess.run(command+list(parts),cwd=ROOT.parent,env=clean,check=True)
    run("-m","pip","install","--no-index","--no-cache-dir","--find-links",str(wheels),
        "--force-reinstall",str(ROOT))
    run("-m","pip","check")
    run("-m","crsri","doctor",*(["--word"] if args.word else []))
    print("本地安装完成，运行入口位于",dest/"Scripts/crsri.exe")


if __name__=="__main__":
    try:
        install()
    except (RuntimeError,OSError,subprocess.CalledProcessError,ValueError) as exc:
        print("安装或自检未完成。",exc,file=sys.stderr)
        sys.exit(1)
