"""Build the private runtime resource and its C# 5 loader: python prepare.py components"""
from pathlib import Path
from hashlib import sha256
from zipfile import ZipFile, ZIP_DEFLATED, ZipInfo
import sys
import stat

out = Path(__file__).resolve().parent
if len(sys.argv) != 2:
    raise SystemExit("Usage: python prepare.py path/to/component-root")
src = Path(sys.argv[1]).resolve(strict=True)
if not src.is_dir() or src in out.parents or src == out:
    raise SystemExit("Expected a separate components directory")
for required in ("worker.py", "runtime/python.exe"):
    if not (src/required).is_file():
        raise SystemExit("Missing: "+required)
files = []
seen = {"__printflow_index.tsv"}
for path in sorted(src.rglob("*")):
    if (path.is_symlink() or getattr(path.lstat(), "st_file_attributes", 0) & stat.FILE_ATTRIBUTE_REPARSE_POINT):
        raise SystemExit("Runtime cannot contain links: "+str(path))
    if not path.is_file() or "__pycache__" in path.relative_to(src).parts:
        continue
    name = path.relative_to(src).as_posix()
    if name.casefold() in seen or any(c in name for c in "\\:\t\r\n"):
        raise SystemExit("Invalid runtime member: "+name)
    seen.add(name.casefold())
    files.append((name,path))

def add(z, name, data):
    member = ZipInfo(name, date_time=(2000,1,1,0,0,0))
    member.create_system = 0
    member.external_attr = 32
    z.writestr(member, data, compress_type=ZIP_DEFLATED, compresslevel=6)

target = out/"runtime.zip"
manifest=[]
with ZipFile(target, "w") as z:
    for name,path in files:
        data = path.read_bytes()
        manifest.append("{}\t{}\t{}\n".format(sha256(data).hexdigest(),len(data),name))
        add(z,name,data)
    add(z,"__printflow_index.tsv","".join(manifest).encode("utf8"))
digest = sha256(target.read_bytes()).hexdigest()
code = (out/"Loader.cs.in").read_text(encoding="utf8")
if code.count("__RUNTIME_SHA256__") != 1:
    raise SystemExit("Invalid loader template")
(out/"Embed.cs").write_text(code.replace("__RUNTIME_SHA256__",digest),encoding="utf8")
print("Embedded runtime: {} files, {} bytes; SHA256 {}".format(len(files),target.stat().st_size,digest))
