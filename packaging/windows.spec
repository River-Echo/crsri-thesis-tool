# PyInstaller --onedir. Run from the source root with a new --distpath.
from pathlib import Path
from PyInstaller.utils.hooks import collect_data_files, collect_dynamic_libs, copy_metadata

root = Path(SPECPATH).parent
datas = [(str(root/"crsri"/"resources"),"crsri/resources")]
for pkg in ("docx","pypdfium2","pypdfium2_raw"):
    datas += collect_data_files(pkg)
for dist in ("python-docx","lxml","pypdf","pypdfium2","Pillow","pywin32"):
    datas += copy_metadata(dist)
a = Analysis([str(root/"packaging"/"entrypoint.py")],pathex=[str(root)],
    binaries=collect_dynamic_libs("pypdfium2_raw"),datas=datas,
    hiddenimports=["pythoncom","pywintypes","win32process","win32com.client",
                   "pypdfium2_raw.bindings","pypdfium2_raw.version"],
    hookspath=[],runtime_hooks=[],excludes=["pytest","IPython","numpy","matplotlib","setuptools","pip","tkinter","PIL.ImageTk"],
    noarchive=False,optimize=0)
pyz = PYZ(a.pure)
command=EXE(pyz,a.scripts,[],exclude_binaries=True,name="crsri",debug=False,
        bootloader_ignore_signals=False,strip=False,upx=False,console=True)
bundle=COLLECT(command,a.binaries,a.datas,strip=False,upx=False,name="CRSRI")
