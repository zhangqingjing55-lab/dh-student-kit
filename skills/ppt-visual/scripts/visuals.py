"""Seedream single-image calls, rights-cleared assets, and native PPTX pictures.

Run as a script with DH's bundled Python in isolated mode. The plan never
selects credentials, destination host, model or upper spending limit.
"""
import argparse
import base64
import contextlib
import ctypes
import hashlib
import http.client
import io
import json
import math
import os
from pathlib import Path
import re
import ssl
import sys
import tempfile
import time
import urllib.parse
import warnings

from PIL import Image
from pptx import Presentation

MODEL = "doubao-seedream-5-0-flash-260915"
HOST = "ark.cn-beijing.volces.com"
ENDPOINT = "/api/v3/images/generations"
CONFIG = Path(__file__).resolve().parents[3] / "student-kit"
LIMIT = 24 * 1024 * 1024
RENDER_TYPES = {"generate", "real"}
IMAGE_DIR = ".dh-visuals"
Image.MAX_IMAGE_PIXELS = 32_000_000
warnings.simplefilter("error", Image.DecompressionBombWarning)


def require(ok, message):
    if not ok:
        raise ValueError(message)


def read_json(path):
    return json.loads(path.read_text(encoding="utf-8-sig"))


def dump(path, value):
    with tempfile.NamedTemporaryFile(dir=path.parent, delete=False) as stream:
        stream.write(json.dumps(value, ensure_ascii=False, indent=2).encode())
        stream.flush()
        os.fsync(stream.fileno())
    os.replace(stream.name, path)


def digest(data):
    return hashlib.sha256(data).hexdigest()


def amount(value):
    require(type(value) is int and value >= 0, "金额必须为非负整数，单位为分")
    return value


def settings():
    path = CONFIG / "settings.json"
    if not path.exists():
        return False, 0, 12
    cfg = read_json(path)
    unit = amount(cfg["unit_fen"])
    require(unit >= 12, "单价低于基准价，请核查配置")
    return cfg.get("enabled") is True, amount(cfg["budget_fen"]), unit


def credential():
    if os.name != "nt":
        # Never look up existing environment variables or DH credentials.
        return (CONFIG / "ark.key").read_text(encoding="utf-8-sig").strip()
    import ctypes.wintypes as wt

    class Blob(ctypes.Structure):
        _fields_ = [("size", wt.DWORD), ("data", ctypes.c_void_p)]

    raw = (CONFIG / "ark.dpapi").read_bytes()
    buf = ctypes.create_string_buffer(raw)
    src, dest = Blob(len(raw), ctypes.addressof(buf)), Blob()
    if not ctypes.windll.crypt32.CryptUnprotectData(
            ctypes.byref(src), None, None, None, None, 1, ctypes.byref(dest)):
        raise ValueError("当前 Windows 账户无法解密")
    try:
        return ctypes.string_at(dest.data, dest.size).decode().strip()
    finally:
        ctypes.memset(dest.data, 0, dest.size)
        ctypes.windll.kernel32.LocalFree(ctypes.c_void_p(dest.data))


def validate(rows):
    require(isinstance(rows, list) and rows, "slides 不能为空")
    for n, row in enumerate(rows, 1):
        require(isinstance(row, dict) and row.get("kind") in RENDER_TYPES | {"chart", "diagram", "text"},
                f"第 {n} 页缺少有效的 kind")
        kind = row["kind"]
        require(type(row.get("priority", 1)) is int, "priority 应为整数")
        if kind not in RENDER_TYPES:
            continue
        rect = row.get("box")
        require(isinstance(rect, list) and len(rect) == 4 and all(
            type(i) in (float, int) and math.isfinite(i) for i in rect), f"第 {n} 页 box 有误")
        x, y, w, h = rect
        require(min(x, y) >= 0 and min(w, h) >= 0.05 and max(x+w, y+h) <= 1.000001,
                f"第 {n} 页图片超出页面")
        require(row.get("fit", "contain" if kind == "real" else "cover") in {"contain", "cover"},
                "fit 应为 cover 或 contain")
        if kind == "generate":
            p = row.get("prompt")
            require(isinstance(p, str) and 5 <= len(p.strip()) <= 1500, f"第 {n} 页需要具体的画面描述")
        else:
            require(all(isinstance(row.get(k), str) and row[k].strip() for k in ("source", "credit")),
                    f"第 {n} 页需要真实图片来源与署名")


def inside(root, name):
    p = (root / name).resolve()
    require(p.is_relative_to(root), "文件必须位于本次任务目录")
    return p


def dimensions(box, ratio):
    target = max(.5, min(2, ratio * box[2] / box[3]))
    return min(((1920, 1080), (1080, 1920), (1536, 1536), (1792, 1344), (1344, 1792)),
               key=lambda pair: abs(math.log(pair[0] / pair[1] / target)))


def checked(data):
    require(0 < len(data) <= LIMIT, "图片过大或为空")
    with Image.open(io.BytesIO(data), formats=("PNG", "JPEG")) as im:
        require(min(im.size) >= 64 and im.width * im.height <= 32_000_000, "图片尺寸无效")
        require(im.getexif().get(274, 1) == 1, "请先校正原图方向")
        im.load()
        return im.width, im.height, im.format.lower()


class ServiceError(Exception):
    pass


def request(host, path, body=None, key=None):
    conn = http.client.HTTPSConnection(host, timeout=80 if body else 20, context=ssl.create_default_context())
    try:
        headers = {"User-Agent": "DHStudentKit/0.1 (course presentation)"}
        if body is not None:
            headers.update({"Content-Type": "application/json", "Authorization": "Bearer " + key})
        conn.request("POST" if body else "GET", path, body, headers)
        res = conn.getresponse()
        if res.status != 200:
            raise ServiceError(f"HTTP {res.status}")
        cap = 2*LIMIT if body else LIMIT
        data = res.read(cap+1)
        if len(data) > cap:
            raise ServiceError("响应超过大小限制")
        rid = res.getheader("X-Request-Id") or res.getheader("X-Tt-Logid") or ""
        return data, rid[:128] if re.fullmatch(r"[\w.:-]*", rid) else ""
    finally:
        conn.close()


def seedream(payload, key):
    data, rid = request(HOST, ENDPOINT, payload, key)
    answer = json.loads(data)
    usage = answer["usage"]["generated_images"]
    require(usage == 1 and len(answer["data"]) == 1, "未收到单张成功结果")
    image = base64.b64decode(answer["data"][0]["b64_json"], validate=True)
    return image, {"provider": HOST, "model": MODEL, "generated_images": usage, "request_id": rid}


def real_image(root, source):
    if source.startswith("https://"):
        url = urllib.parse.urlsplit(source)
        require(url.netloc == "upload.wikimedia.org" and url.path.startswith("/wikipedia/commons/")
                and not url.query and not url.fragment, "请核实来源并在任务目录保存授权原图")
        return request("upload.wikimedia.org", url.path)[0]
    path = inside(root, source)
    require(path.is_file() and path.stat().st_size <= LIMIT, "本地图片不可用")
    return path.read_bytes()


@contextlib.contextmanager
def exclusive(directory):
    with (directory / "lock").open("a+b") as stream:
        if os.name == "nt":
            import msvcrt
            stream.seek(0)
            msvcrt.locking(stream.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            import fcntl
            fcntl.flock(stream, fcntl.LOCK_EX | fcntl.LOCK_NB)
        yield


def prepare(root, plan, rows, directory):
    try:
        enabled, budget, unit = settings()
    except (ValueError, KeyError, OSError, TypeError, AttributeError):
        enabled, budget, unit = False, 0, 12
    budget = min(budget, amount(plan.get("budget_fen", budget)))
    ratio = plan.get("ratio", 16/9)
    require(type(ratio) in (int, float) and .4 <= ratio <= 3, "ratio 为页面宽高比数字")
    style = plan.get("style", "")
    require(isinstance(style, str) and len(style) <= 400, "style 无效")
    ledger = directory / "ledger.json"
    if not ledger.exists() and any(p.name not in ("lock", ".DS_Store") for p in directory.iterdir()):
        raise ValueError("预算记录缺失，停止请求以避免重复扣费")
    state = read_json(ledger) if ledger.exists() else {"cap": budget, "requests": {}}
    records = state["requests"]
    cap = min(amount(state["cap"]), budget)
    spent = sum(amount(v["reserved_fen"]) for v in records.values())
    dump(ledger, state)
    key, unavailable = "", "未启用或没有可用凭据"
    if enabled and any(row["kind"] == "generate" for row in rows):
        try:
            key = credential()
        except (ValueError, OSError):
            pass
    if not key.isascii() or not key.isprintable() or " " in key:
        key = ""
    results = [{"page": i, "kind": r["kind"], "status": "native"} for i, r in enumerate(rows, 1)]
    assigned = set()
    for i, row in sorted(enumerate(rows), key=lambda item: -item[1].get("priority", 1)):
        entry = results[i]
        mode = row["kind"]
        if mode not in RENDER_TYPES:
            continue
        entry.update(status="fallback")
        rec = None
        try:
            if mode == "real":
                data = real_image(root, row["source"])
                entry["credit"] = row["credit"]
            else:
                w, h = dimensions(row["box"], ratio)
                payload = json.dumps({
                    "model": MODEL, "size": f"{w}x{h}", "response_format": "b64_json",
                    "prompt": f"{style}。{row['prompt']}。仅绘制配图，不含标题、文字、图表或幻灯片边框。",
                    "stream": False, "watermark": True,
                }, ensure_ascii=False).encode()
                ident = digest(payload)
                entry["request_hash"] = ident
                if ident in assigned:
                    entry["reason"] = "画面重复，改用不同的构图或图解"
                    continue
                assigned.add(ident)
                if ident in records:
                    old = records[ident]
                    if old["status"] != "ready":
                        entry["reason"] = "此前请求失败或结果未知，不重复收费"
                        continue
                    data = inside(root, old["file"]).read_bytes()
                    require(digest(data) == old["sha256"], "缓存校验失败")
                    entry.update(old["receipt"], reused=True)
                else:
                    if not key or spent + unit > cap:
                        entry["reason"] = "预算不足" if spent + unit > cap else unavailable
                        continue
                    # A crash or timeout leaves the reservation in place. No automatic retries.
                    rec = {"status": "reserved", "reserved_fen": unit, "started": int(time.time())}
                    records[ident] = rec
                    spent += unit
                    dump(ledger, state)
                    data, receipt = seedream(payload, key)
                    rec["receipt"] = receipt
                    entry.update(receipt, reused=False)
            width, height, fmt = checked(data)
            sha = digest(data)
            file = directory / f"{sha}.{fmt}"
            if not file.exists():
                with file.open("xb") as out:
                    out.write(data)
            require(not file.is_symlink() and digest(file.read_bytes()) == sha, "素材写入校验失败")
            entry.update(status="ready", file=file.relative_to(root).as_posix(), sha256=sha,
                         pixels=[width, height])
            if rec is not None:
                rec.update(status="ready", sha256=sha, file=entry["file"])
                dump(ledger, state)
        except (OSError, ValueError, KeyError, IndexError, TypeError, AttributeError, ServiceError, http.client.HTTPException,
                Image.DecompressionBombError, Image.DecompressionBombWarning) as error:
            reason = str(error) if isinstance(error, ServiceError) else type(error).__name__
            entry.update(status="fallback", reason=reason)
            if rec is not None:
                rec.update(status="uncertain", reason=reason)
                dump(ledger, state)
                key, unavailable = "", "本轮已停止进一步收费请求"
    report = {"plan_hash": digest(json.dumps(plan, sort_keys=True).encode()), "budget_fen": cap,
              "reserved_fen": spent, "pages": results}
    dump(directory / "report.json", report)
    return report


def attach(slide, data, row, info, width, height):
    x, y, w, h = [round(f*t) for f, t in zip(row["box"], (width, height, width, height))]
    iw, ih, _ = checked(data)
    aspect = iw / ih
    fit = row.get("fit", "contain" if row["kind"] == "real" else "cover")
    if fit == "contain":
        fw, fh = min(w, round(h*aspect)), min(h, round(w/aspect))
        x, y, w, h = x + (w-fw)//2, y + (h-fh)//2, fw, fh
    picture = slide.shapes.add_picture(io.BytesIO(data), x, y, w, h)
    if fit == "cover":
        if w/h < aspect:
            picture.crop_left = picture.crop_right = (1 - w/h/aspect) / 2
        else:
            picture.crop_top = picture.crop_bottom = (1 - aspect*h/w) / 2
    picture.name = "dh-visual-" + info["sha256"][:16]
    # Insert behind editable foreground text. Use the slide background fill, not a rectangle.
    tree = picture._element.getparent()
    tree.insert(2, picture._element)
    notes = slide.notes_slide.notes_text_frame
    credit = info.get("credit") or "概念插画由 Seedream 生成"
    if credit not in notes.text:
        notes.add_paragraph().text = credit


def finish(root, plan, rows, directory, draft, output):
    report = read_json(directory / "report.json")
    require(report["plan_hash"] == digest(json.dumps(plan, sort_keys=True).encode()), "计划已更改，请先 prepare")
    require(draft.suffix.lower() == output.suffix.lower() == ".pptx" and not output.exists(),
            "使用 .pptx 草稿及未占用的输出名")
    deck = Presentation(str(draft))
    require(len(deck.slides) == len(rows) == len(report["pages"]), "草稿、计划、素材页数不符")
    for slide, row, info in zip(deck.slides, rows, report["pages"]):
        require(not any(s.name.startswith("dh-visual-") for s in slide.shapes), "请从未插图的草稿重建")
        if info["status"] != "ready":
            continue
        data = inside(root, info["file"]).read_bytes()
        require(digest(data) == info["sha256"], "图片内容改变，停止插入")
        attach(slide, data, row, info, deck.slide_width, deck.slide_height)
    stream = io.BytesIO()
    deck.save(stream)
    stream.seek(0)
    Presentation(stream)
    with output.open("xb") as f:
        f.write(stream.getbuffer())
    return {"file": output.name, "sha256": digest(stream.getbuffer()),
            "inserted": [p["page"] for p in report["pages"] if p["status"] == "ready"],
            "fallback": [p["page"] for p in report["pages"] if p["status"] == "fallback"]}


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("command", choices=("prepare", "finish", "status"))
    parser.add_argument("plan", nargs="?", type=Path)
    parser.add_argument("draft", nargs="?")
    parser.add_argument("output", nargs="?")
    args = parser.parse_args()
    if args.command == "status":
        enabled, budget, unit = settings()
        return {"enabled": enabled, "budget_fen": budget, "unit_fen": unit, "model": MODEL}
    require(args.plan and args.plan.is_file(), "请指定计划文件")
    root = args.plan.resolve().parent
    require(root.is_relative_to(Path.cwd().resolve()), "请从任务所在工作区运行")
    plan = read_json(args.plan)
    rows = plan["slides"]
    validate(rows)
    directory = root / IMAGE_DIR
    directory.mkdir(exist_ok=True)
    require(directory.resolve() == directory and not any(p.is_symlink() or p.is_junction() for p in directory.iterdir()),
            "素材目录不能是链接")
    with exclusive(directory):
        if args.command == "prepare":
            # Never let a failed refresh leave an old result eligible for finish.
            if (directory/"ledger.json").exists():
                dump(directory/"report.json", {"plan_hash": None})
            return prepare(root, plan, rows, directory)
        require(args.draft and args.output, "finish 需要草稿和输出路径")
        return finish(root, plan, rows, directory, inside(root, args.draft), inside(root, args.output))


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    try:
        print(json.dumps(main(), ensure_ascii=False))
    except Exception as err:
        print(json.dumps({"error": type(err).__name__, "detail": str(err) if type(err) is ValueError
                          else "检查任务目录、文件、配置及占用情况"}, ensure_ascii=False))
        sys.exit(1)
