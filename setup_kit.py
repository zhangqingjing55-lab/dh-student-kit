"""Install a scoped set of DH files. No pip, global environment or profile edits."""
import ctypes
from decimal import Decimal
import getpass
import hashlib
import json
import os
from pathlib import Path
import sys
import tempfile

BASE = Path(__file__).resolve().parent
DH_VERSION = "0.4.0-rc.2"
NAMES = ("ppt-visual", "study-assistant")
FILES = ("ppt-visual/SKILL.md", "ppt-visual/scripts/visuals.py",
         "ppt-visual/scripts/check_pptx.py", "study-assistant/SKILL.md")
START = b"<!-- dh-student-kit begin -->"
END = b"<!-- dh-student-kit end -->"


def check(condition, message):
    if not condition:
        raise ValueError(message)


def load(path):
    return json.loads(path.read_text(encoding="utf-8-sig"))


def checksum(blob):
    return hashlib.sha256(blob).hexdigest()


def atomic(path, data):
    with tempfile.NamedTemporaryFile(dir=path.parent, delete=False) as f:
        f.write(data)
        f.flush()
        os.fsync(f.fileno())
    try:
        os.replace(f.name, path)
    finally:
        Path(f.name).unlink(missing_ok=True)


def save(path, obj):
    atomic(path, json.dumps(obj, ensure_ascii=False, indent=2).encode())


def probe():
    check(sys.platform == "win32", "请在 Windows x64 上运行安装包。")
    runtime = Path(sys.executable).resolve().parents[2]
    meta = load(runtime / "runtime.json")
    check(meta["platform"] == "win32" and meta["arch"] == "x64" and sys.maxsize > 2**32,
          "该测试版仅适配 Windows x64 桌面版。")
    check(meta["desktopVersion"] == DH_VERSION, f"当前仅适配 DH {DH_VERSION}，未修改配置。")
    check((runtime.parents[2] / "DeepSeek Harness.exe").is_file(), "未找到官方桌面程序。")
    from importlib import import_module
    for module in ("pptx", "PIL.Image", "docx", "pypdf", "openpyxl", "ssl"):
        import_module(module)
    print("DH", DH_VERSION, "Windows x64", runtime.parents[2])
    env = os.environ.get("DSH_HOME", "")
    home = Path(env).expanduser() if env.strip() else Path.home()/".dsh"
    check(home.is_absolute(), "请先将 DSH_HOME 设为绝对路径，避免写入错误目录。")
    return home.resolve()


def safe(home):
    paths = ["AGENTS.md", "skills", "student-kit", "student-kit-backups",
             "student-kit/manifest.json", "student-kit/settings.json", "student-kit/ark.dpapi",
             "skills/ppt-visual/scripts", *("skills/"+p for p in (*NAMES,*FILES))]
    for name in paths:
        f = home / name
        check(not f.is_symlink() and not f.is_junction(), "目标含链接，停止以保护现有文件。")


def existing(path):
    return path.read_bytes() if path.exists() else None


def verify(home, manifest, check_settings=True):
    for name in FILES:
        f = home/"skills"/name
        check(f.is_file() and checksum(f.read_bytes()) == manifest["files"][name],
              f"{name} 缺失或已被修改，保留现状。")
    rules = (home/"AGENTS.md").read_bytes()
    check(rules.count(START) == rules.count(END) == 1 and manifest["block"].encode() in rules,
          "规则块已发生变化，保留原件。")
    if not check_settings:
        return
    settings = load(home/"student-kit/settings.json")
    check(type(settings["budget_fen"]) is int and settings["budget_fen"] >= 0 and
          type(settings["unit_fen"]) is int and settings["unit_fen"] >= 12 and
          type(settings["enabled"]) is bool, "生图配置错误。")
    if settings["enabled"]:
        check((home/"student-kit/ark.dpapi").is_file(), "缺少本账户的专用生图凭据。")


def install(home):
    home.mkdir(parents=True, exist_ok=True)
    safe(home)
    cfg, rules = home/"student-kit", home/"AGENTS.md"
    if (cfg/"manifest.json").exists():
        verify(home, load(cfg/"manifest.json"))
        print("已安装并校验，同名内容不会重复写入。")
        return
    check(not cfg.exists() and not any((home/"skills"/n).exists() for n in NAMES),
          "同名目录已有内容，未覆盖。请先核对来源。")
    before = existing(rules)
    if before is not None:
        check(rules.stat().st_nlink == 1, "目标是硬链接，停止以保护现有规则。")
    initial = before or b""
    initial.decode("utf-8-sig")
    check(START not in initial and END not in initial and b"\0" not in initial, "规则文件已包含标记或编码不支持。")
    block = START + b"\n" + (BASE/"rules/AGENTS.md").read_bytes().strip() + b"\n" + END
    added = (b"\n\n" if initial else b"") + block + b"\n"
    after = initial + added
    check(len(after) < 64000, "原规则接近 DH 指令长度上限，停止以避免截断。")
    source = {name:(BASE/"skills"/name).read_bytes() for name in FILES}
    for name, data in source.items():
        if name.endswith(".py"):
            compile(data, name, "exec")
        else:
            check(("name: "+name.split("/")[0]) in data.decode(), "技能名称不符。")
    settings = load(BASE/"config/settings.example.json")
    settings["enabled"] = False
    backup_root = home/"student-kit-backups"
    backup_root.mkdir(exist_ok=True)
    backup = Path(tempfile.mkdtemp(prefix="install-", dir=backup_root))
    if before is not None:
        (backup/"AGENTS.md.bak").write_bytes(before)
        check((backup/"AGENTS.md.bak").read_bytes() == before, "备份校验失败。")
    manifest = {"kit":(BASE/"VERSION").read_text().strip(), "backup":backup.name,
                "block":block.decode(), "added":added.decode(), "had_rules":before is not None,
                "initial_hash":checksum(initial), "installed_hash":checksum(after),
                "files":{k:checksum(v) for k,v in source.items()}}
    (home/"skills").mkdir(exist_ok=True)
    moved, changed = [], False
    with tempfile.TemporaryDirectory(dir=home, prefix="kit-stage-") as stage:
        staged = Path(stage)
        for name, blob in source.items():
            dest = staged/"skills"/name
            dest.parent.mkdir(parents=True, exist_ok=True)
            dest.write_bytes(blob)
        (staged/"student-kit").mkdir()
        save(staged/"student-kit/settings.json",settings)
        save(staged/"student-kit/manifest.json",manifest)
        (staged/"AGENTS.md").write_bytes(after)
        verify(staged, manifest)
        try:
            for part in ("skills/ppt-visual","skills/study-assistant","student-kit"):
                check(not (home/part).exists(), "安装目标被占用。")
                (staged/part).rename(home/part)
                moved.append(part)
            check(existing(rules) == before, "检测到规则文件被并发修改。")
            atomic(rules, after)
            changed = True
            verify(home,load(cfg/"manifest.json"))
        except BaseException:
            if changed and existing(rules) == after:
                if before is None:
                    rules.unlink()
                else:
                    atomic(rules,before)
            for part in reversed(moved):
                (home/part).rename(staged/part)
            raise
    print("安装完成。新建标准会话使用。若没刷新，请从托盘退出并重开 DH。")
    print("备份位置",backup)
    print("付费生图尚未开启。部署人员可运行 configure.cmd 配置本机专用凭据和预算。")


def uninstall(home):
    safe(home)
    cfg, rules = home/"student-kit", home/"AGENTS.md"
    if not (cfg/"manifest.json").is_file():
        print("未检测到本包的安装记录，没有改动。")
        return
    m = load(cfg/"manifest.json")
    verify(home,m,check_settings=False)
    old = rules.read_bytes()
    block, added = m["block"].encode(), m["added"].encode()
    check(block.startswith(START) and block.endswith(END) and added.strip() == block,
          "安装记录有误。")
    if checksum(old) == m["installed_hash"]:
        restored = old.removesuffix(added)
        check(checksum(restored) == m["initial_hash"], "还原校验失败。")
        remove = not m["had_rules"]
    else:
        # Preserve adjacent user edits including the newline separating them.
        restored, remove = old.replace(block,b"",1), False
    backups = home/"student-kit-backups"
    backups.mkdir(exist_ok=True)
    backup = Path(tempfile.mkdtemp(prefix="uninstall-",dir=backups))
    (backup/"AGENTS.md.bak").write_bytes(old)
    check((backup/"AGENTS.md.bak").read_bytes() == old, "卸载备份失败。")
    moved = []
    try:
        for path in (home/"skills"/NAMES[0],home/"skills"/NAMES[1],cfg):
            path.rename(backup/path.name)
            moved.append(path)
        check(existing(rules) == old, "检测到并发修改，已停止。")
        if remove:
            rules.unlink()
        else:
            atomic(rules,restored)
    except BaseException:
        for path in reversed(moved):
            (backup/path.name).rename(path)
        raise
    (backup/"student-kit/ark.dpapi").unlink(missing_ok=True)
    print("已卸载。其他文件和新增规则均保留。备份位置",backup)


def protect(data):
    from ctypes import wintypes as wt
    class Blob(ctypes.Structure):
        _fields_ = [("size", wt.DWORD), ("data", ctypes.c_void_p)]
    buf = ctypes.create_string_buffer(data)
    src, dest = Blob(len(data), ctypes.addressof(buf)), Blob()
    try:
        check(ctypes.windll.crypt32.CryptProtectData(
            ctypes.byref(src), None, None, None, None, 1, ctypes.byref(dest)), "凭据加密失败。")
        return ctypes.string_at(dest.data, dest.size)
    finally:
        ctypes.memset(buf,0,len(data))
        if dest.data:
            ctypes.windll.kernel32.LocalFree(ctypes.c_void_p(dest.data))


def configure(home):
    safe(home)
    cfg = home/"student-kit"
    verify(home,load(cfg/"manifest.json"),check_settings=False)
    check(sys.stdin.isatty(), "凭据只能在本地交互式终端配置。")
    options = load(cfg/"settings.json")
    print("仅用于已获授权的 Seedream 5.0 Flash。每次请求预留",options["unit_fen"],"分。")
    raw = input("每个 PPT 允许的最高金额（元，回车沿用当前金额，0 关闭）: ").strip()
    fen = Decimal(raw)*100 if raw else Decimal(options["budget_fen"])
    check(fen.is_finite() and fen >= 0 and fen == int(fen), "预算最多精确到分。")
    if fen:
        key = getpass.getpass("请输入本账户专用方舟 Key（不回显，留空沿用已保存凭据）: ").strip()
        if key:
            check(key.isascii() and key.isprintable() and " " not in key, "凭据包含非法字符。")
            protected = protect(key.encode())
            atomic(cfg/"ark.dpapi", protected)
        check((cfg/"ark.dpapi").is_file(), "未设置凭据，保持原配置。")
    options.update(budget_fen=int(fen), enabled=bool(fen))
    save(cfg/"settings.json", options)
    print("设置已保存。未发起网络请求。")


if __name__ == "__main__":
    try:
        home = probe()
        {"install":install, "uninstall":uninstall, "configure":configure}[sys.argv[1]](home)
    except Exception as e:
        print("操作未完成。", type(e).__name__, str(e) if isinstance(e,(ValueError,OSError)) else "请检查安装包和原生运行时。")
        sys.exit(1)
