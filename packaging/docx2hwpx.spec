# -*- mode: python ; coding: utf-8 -*-
# 사용: pyinstaller packaging/docx2hwpx.spec  (build.ps1 이 대신 실행한다)
import os
from PyInstaller.utils.hooks import collect_data_files, collect_submodules, collect_dynamic_libs

HERE = os.path.dirname(os.path.abspath(SPEC))
ROOT = os.path.dirname(HERE)

datas, binaries, hiddenimports = [], [], []
for pkg in ("hwpx", "docx", "lxml", "tkinterdnd2"):
    try:
        datas += collect_data_files(pkg)
        hiddenimports += collect_submodules(pkg)
    except Exception as e:  # 없는 패키지는 건너뜀
        print("collect skip", pkg, e)
binaries += collect_dynamic_libs("tkinterdnd2")
hiddenimports += collect_submodules("docx2hwpx") + collect_submodules("PIL")
datas += [(os.path.join(HERE, "app.ico"), ".")]

a = Analysis(
    [os.path.join(HERE, "entry.py")],
    pathex=[os.path.join(ROOT, "src")],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    excludes=["pytest", "numpy", "matplotlib", "IPython", "unittest", "pydoc_data"],
    noarchive=False,
)
pyz = PYZ(a.pure)
common = dict(
    console=False,
    icon=os.path.join(HERE, "app.ico"),
    version=os.path.join(HERE, "version_info.txt"),
    upx=False,
)
if os.environ.get("DOCX2HWPX_ONEDIR") == "1":
    # 스토어(MSIX)용: 폴더째로 만든다. 꾸러미 안에서는 임시 폴더에 풀지 않아 바로 켜진다.
    # 꾸러미 안의 실행 파일 이름은 영문으로 둔다(보이는 이름은 매니페스트가 정한다).
    exe = EXE(pyz, a.scripts, [], exclude_binaries=True, name="docx2hwpx", **common)
    coll = COLLECT(exe, a.binaries, a.datas, name="docx2hwpx", upx=False)
else:
    exe = EXE(
        pyz, a.scripts, a.binaries, a.datas, [],
        name="워드한글변환기",
        runtime_tmpdir=None,
        **common,
    )
