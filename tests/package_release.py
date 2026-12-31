"""Local-only reproducible packaging, no directory recursion or publishing."""
import hashlib
from pathlib import Path
import re
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo
ROOT = Path(__file__).resolve().parents[1]
DIST = ROOT.parent / "dist"
FILES = ("README.md", "VERSION", "install.cmd", "uninstall.cmd", "configure.cmd", "setup_kit.py",
         "config/settings.example.json", "rules/AGENTS.md", "skills/study-assistant/SKILL.md",
         "skills/ppt-visual/SKILL.md", "skills/ppt-visual/scripts/visuals.py",
         "skills/ppt-visual/scripts/check_pptx.py", "tests/acceptance.md", "tests/test_kit.py",
         "tests/native.mjs", "tests/package_release.py")
version = (ROOT / "VERSION").read_text().strip()
if not re.fullmatch(r"\d+\.\d+\.\d+",version):
    raise ValueError("invalid version")
label = f"dh-student-kit-{version}-win-x64"
DIST.mkdir(exist_ok=True)
archive = DIST / (label+".zip")
unwanted = re.compile(rb"(?i)(?:/users/[a-z0-9_.\-\x80-\xff]+/|[A-Z]:[\\/]Users[\\/]|sk-[a-z0-9_-]{20,}|gh[pousr]_[a-z0-9]{20,}|github_pat_[a-z0-9_]{16,}|-----BEGIN [A-Z ]*PRIVATE KEY-----|bearer [a-z0-9_-]{20,})")
def payload(name):
    p = ROOT / name
    if not p.is_file() or p.resolve() != p:
        raise ValueError("not a regular file: "+name)
    data = p.read_bytes().replace(b"\r\n",b"\n")
    if unwanted.search(data) or b"\x00" in data:
        raise ValueError("check package content: "+name)
    if p.suffix==".cmd":
        data = data.replace(b"\n",b"\r\n")
    return data

entries={label+"/"+name:payload(name) for name in FILES}
with ZipFile(archive,"w") as z:
    for path,data in entries.items():
        spec=ZipInfo(path,(2026,12,31,0,0,0))
        spec.create_system=3
        spec.external_attr=0o100644<<16
        z.writestr(spec,data,compress_type=ZIP_DEFLATED,compresslevel=9)
with ZipFile(archive) as z:
    if z.testzip() or set(z.namelist())!=set(entries) or any(z.read(k)!=v for k,v in entries.items()):
        raise ValueError("archive verification failed")
digest=hashlib.sha256(archive.read_bytes()).hexdigest()
archive.with_suffix(".sha256").write_text(f"{digest}  {archive.name}\n",encoding="ascii")
print(archive.name,len(entries),archive.stat().st_size,digest)
