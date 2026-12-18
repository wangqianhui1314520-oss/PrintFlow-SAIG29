"""Build PrintFlow from a clean Windows x64 Python 3.12 environment.

This command never invokes pip, pulls resources, copies sample artwork, or
starts the desktop UI. See BUILD.md for the one-time environment setup.
"""
from __future__ import annotations

import hashlib
import importlib.metadata as metadata
import os
from pathlib import Path
import shutil
import stat
import subprocess
import sys
import tempfile
import zipfile

ROOT = Path(__file__).resolve().parent
PYTHON = Path(sys.base_prefix)
CSC = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Microsoft.NET/Framework64/v4.0.30319"
WORKER = ("worker.py", "engine.py", "audit.py", "packing.py", "report.py")
APP = ("PrintFlow.cs", "Naming.cs", "Advice.cs", "DeepSeek.cs")
PACKAGES = {
    "charset-normalizer": {"charset_normalizer"},
    "et-xmlfile": {"et_xmlfile"},
    "openpyxl": {"openpyxl"},
    "Pillow": {"PIL"},
    "pypdf": {"pypdf"},
    "pypdfium2": {"pypdfium2", "pypdfium2_raw", "pypdfium2_cfg"},
    "reportlab": {"reportlab"},
}
REFERENCES = (
    "System", "System.Core", "System.Net.Http", "System.IO.Compression",
    "System.Security", "System.Xaml", "System.Drawing", "System.Web.Extensions",
    "System.Windows.Forms", "System.Xml", "WPF/PresentationFramework",
    "WPF/WindowsBase", "WPF/PresentationCore",
)
OMIT = {
    "test", "tests", "__pycache__", "site-packages", "ensurepip", "idlelib",
    "turtledemo", "tkinter", "venv", "lib2to3", "dist-packages",
}


def plain(path: Path) -> None:
    if path.lstat().st_file_attributes & stat.FILE_ATTRIBUTE_REPARSE_POINT:
        raise RuntimeError(f"Build inputs must be regular files and folders: {path.name}")


def copy(src: Path, dst: Path) -> None:
    plain(src)
    dst.parent.mkdir(parents=True, exist_ok=True)
    with src.open("rb") as inp, dst.open("xb") as out:
        shutil.copyfileobj(inp, out)


def python_runtime(runtime: Path) -> list[Path]:
    for filename in (
        "python.exe", "python312.dll", "python3.dll", "vcruntime140.dll",
        "vcruntime140_1.dll", "LICENSE.txt",
    ):
        copy(PYTHON / filename, runtime / filename)
    # Only the interpreter's native modules; no test, Tk or installer files.
    native = {
        "_asyncio", "_bz2", "_ctypes", "_decimal", "_elementtree", "_hashlib",
        "_lzma", "_multiprocessing", "_overlapped", "_queue", "_socket",
        "_sqlite3", "_ssl", "_uuid", "_wmi", "_zoneinfo", "pyexpat",
        "select", "unicodedata", "winsound",
    }
    for f in sorted((PYTHON / "DLLs").iterdir()):
        if ((f.suffix == ".pyd" and f.stem in native)
                or (f.suffix == ".dll" and f.stem.startswith(
                    ("libcrypto-", "libffi-", "libssl-", "sqlite3")))):
            copy(f, runtime / f.name)
    # Python stdlib sources, not the global site-packages or local customization.
    lib = PYTHON / "Lib"
    with zipfile.ZipFile(runtime / "lib.zip", "x") as z:
        for here, dirs, files in os.walk(lib, followlinks=False):
            dirs[:] = sorted(set(dirs) - OMIT)
            here = Path(here)
            for d in dirs:
                plain(here / d)
            for name in sorted(files):
                if not name.endswith(".py") or name in ("sitecustomize.py", "usercustomize.py"):
                    continue
                source = here / name
                plain(source)
                item = zipfile.ZipInfo(source.relative_to(lib).as_posix())
                z.writestr(item, source.read_bytes(), zipfile.ZIP_DEFLATED, compresslevel=5)
    (runtime / "python312._pth").write_bytes(b"lib.zip\n.\npackages\n..\n")
    return [runtime / "LICENSE.txt"]


def dependencies(runtime: Path) -> list[Path]:
    reqs = (ROOT / "requirements.txt").read_text(encoding="utf-8-sig").splitlines()
    pinned = dict(row.strip().split("==", 1) for row in reqs if row.strip() and not row.startswith("#"))
    if set(pinned) != set(PACKAGES):
        raise RuntimeError("requirements.txt must match PACKAGES in build.py")
    notices = []
    for name, roots in PACKAGES.items():
        dist = metadata.distribution(name)
        if dist.version != pinned[name]:
            raise RuntimeError(f"Please install {name}=={pinned[name]} before building.")
        base = Path(dist.locate_file("")).resolve()
        prior = len(notices)
        # Rely on wheel manifests, not a recursive site-packages copy. Never
        # include direct_url.json, RECORD, launchers, user settings or bytecode.
        for member in sorted(dist.files or (), key=str):
            rel = Path(member)
            if rel.is_absolute() or rel.drive or ".." in rel.parts or OMIT.intersection(rel.parts):
                continue
            top = rel.parts[0]
            info = top.endswith(".dist-info")
            if info:
                notice = ("licenses" in rel.parts or
                          rel.name.upper().startswith(("LICENSE", "LICENCE", "COPYING", "AUTHORS", "NOTICE")))
                if not notice and rel.name != "METADATA":
                    continue
            else:
                if top not in roots or rel.suffix not in (".py", ".pyd", ".json", ".dll"):
                    continue
            src = base / rel
            if not src.resolve().is_relative_to(base):
                raise RuntimeError(f"Unexpected external dependency: {rel}")
            dst = runtime / "packages" / rel
            copy(src, dst)
            if info and notice:
                notices.append(dst)
        if len(notices) == prior:
            raise RuntimeError(f"License files missing for {name}")
    return notices


def notices_file(runtime: Path, files: list[Path], output: Path) -> None:
    with output.open("x", encoding="utf-8", newline="\n") as out:
        print("PrintFlow | Third-party notices", file=out)
        print("Bundled interpreter: CPython " + sys.version.split()[0], file=out)
        print("Third-party components retain their respective licenses.", file=out)
        print("Windows, .NET Framework and Microsoft YaHei are not included.", file=out)
        for path in files:
            print("\n----", path.relative_to(runtime).as_posix(), "----\n", file=out)
            data = path.read_bytes()
            try:
                print(data.decode("utf-8-sig"), file=out)
            except UnicodeDecodeError:
                print(data.decode("latin-1"), file=out)


def build(tmp: Path) -> None:
    comp = tmp / "components"
    runtime = comp / "runtime"
    for name in WORKER:
        copy(ROOT / "components" / name, comp / name)
    for name in ("prepare.py", "Loader.cs.in"):
        copy(ROOT / "portable" / name, tmp / "portable" / name)
    notices = python_runtime(runtime) + dependencies(runtime)
    out = tmp / "release"
    out.mkdir()
    notices_file(runtime, notices, out / "THIRD_PARTY_NOTICES.txt")
    # Standalone import/codec check with only staged interpreter and libraries.
    probe = (
        "import worker, packing, audit, engine, report, pypdfium2; "
        "from PIL import Image; import io; "
        "Image.new('RGB',(3,3)).save(io.BytesIO(),'JPEG'); "
        "print('Worker import check: OK')"
    )
    subprocess.run([str(runtime / "python.exe"), "-B", "-X", "utf8", "-c", probe],
                   cwd=comp, check=True)
    subprocess.run([sys.executable, "-I", "-B", "portable/prepare.py", "components"],
                   cwd=tmp, check=True)
    exe = out / "PrintFlow.exe"
    compiler = [
        str(CSC / "csc.exe"), "/nologo", "/target:winexe", "/codepage:65001",
        "/optimize+", "/platform:x64", "/win32icon:PrintFlow.ico",
        *(f"/reference:{CSC / (asm + '.dll')}" for asm in REFERENCES),
        f"/out:{exe}", f"/resource:{tmp / 'portable/runtime.zip'},PrintFlow.Runtime.zip",
        *APP, str(tmp / "portable/Embed.cs"),
    ]
    subprocess.run(compiler, cwd=ROOT, check=True)
    print("SHA256", hashlib.sha256(exe.read_bytes()).hexdigest())
    out.rename(ROOT / "dist")


if __name__ == "__main__":
    if sys.platform != "win32" or sys.version_info[:2] != (3, 12) or sys.maxsize < 2**32:
        raise SystemExit("Use Windows x64 with CPython 3.12 x64.")
    if not (CSC / "csc.exe").is_file():
        raise SystemExit("Install Microsoft .NET Framework 4.8 with WPF and csc.exe.")
    if os.path.lexists(ROOT / "dist"):
        raise SystemExit("dist already exists. Use a fresh checkout or move it before rebuilding.")
    with tempfile.TemporaryDirectory(prefix=".pf-", dir=ROOT) as folder:
        build(Path(folder))
    print("Built dist/PrintFlow.exe and dist/THIRD_PARTY_NOTICES.txt")
