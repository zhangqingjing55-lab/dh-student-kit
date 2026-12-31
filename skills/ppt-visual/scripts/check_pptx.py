"""Audit the saved PPTX, not the authoring script. Rendering is a separate DH step."""
import argparse
from hashlib import sha256
import io
import json
import math
from pathlib import Path
import sys
from zipfile import ZipFile
from PIL import Image, ImageChops, ImageStat
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE as T


def hash_bytes(data):
    return sha256(data).hexdigest()


def read(path):
    return json.loads(path.read_text(encoding="utf-8-sig"))


def overlap(a, b):
    return max(0, min(a.left+a.width, b.left+b.width)-max(a.left, b.left)) * max(
        0, min(a.top+a.height, b.top+b.height)-max(a.top, b.top))


def fit_risk(shape):
    if not shape.has_text_frame or not shape.text.strip():
        return False
    frame = shape.text_frame
    width = max(1, (shape.width-frame.margin_left-frame.margin_right)/12700)
    needed = 0
    for p in frame.paragraphs:
        pt = max(((r.font.size.pt if r.font.size else 18) for r in p.runs), default=18)
        for line in p.text.split("\v"):
            length = sum(1 if ord(c) > 255 else 0.53 for c in line)*pt
            if frame.word_wrap is False and length > width*1.08:
                return True
            needed += max(1, math.ceil(length/width))*1.12*pt
    return needed > (shape.height-frame.margin_top-frame.margin_bottom)/12700*1.12


def view_match(page, pic, size):
    # A coarse comparison catches an opaque overlay. Always inspect the actual page as well.
    w, h = size
    placed = page.crop(tuple(round(v) for v in (
        pic.left/w*page.width, pic.top/h*page.height, (pic.left+pic.width)/w*page.width,
        (pic.top+pic.height)/h*page.height)))
    with Image.open(io.BytesIO(pic.image.blob)) as src:
        raw = src.crop((round(src.width*pic.crop_left), round(src.height*pic.crop_top),
                        round(src.width*(1-pic.crop_right)), round(src.height*(1-pic.crop_bottom))))
        def small(im):
            return im.convert("RGB").resize((32, 32))
        diff = ImageChops.difference(small(raw), small(placed))
        return round(sum(ImageStat.Stat(diff).mean)/3, 1)


def audit(path, strict=False, previews=None):
    root = path.resolve().parent
    folder = root / ".dh-visuals"
    report = read(folder / "report.json")
    ledger = read(folder / "ledger.json")
    errors, warnings, evidence = [], [], []
    editable = 0
    deck_hash = hash_bytes(path.read_bytes())
    with ZipFile(path) as z:
        if z.testzip() is not None:
            raise ValueError("PPTX 压缩包损坏")
        deck = Presentation(str(path))
        if len(deck.slides) != len(report["pages"]) or not deck.slides:
            raise ValueError("文件页数与计划不符")
        if previews:
            manifest = read(previews / "manifest.json")
            if (manifest["sourceSha256"] != deck_hash or manifest["pageCount"] != len(deck.slides)
                    or sorted(i["page"] for i in manifest["images"]) != list(range(1, len(deck.slides)+1))):
                raise ValueError("预览与本次文件不对应")
            if manifest.get("missingFonts"):
                warnings.append(f"字体缺失 {manifest['missingFonts']}")
        W, H = deck.slide_width, deck.slide_height
        for n, (slide, info) in enumerate(zip(deck.slides, report["pages"]), 1):
            prefix = f"第 {n} 页"
            if n != info["page"] or slide._element.get("show") in ("false","0"):
                errors.append(prefix + " 顺序不符或隐藏")
            shapes = list(slide.shapes)
            texts = [s for s in shapes if s.has_text_frame and s.text.strip()]
            editable += len(texts) + sum(s.has_chart or s.has_table for s in shapes)
            pics = [s for s in shapes if s.shape_type == T.PICTURE]
            if not (texts or pics or any(s.has_chart or s.has_table or s.shape_type == T.GROUP for s in shapes)):
                errors.append(prefix + " 疑似空白")
            if info["kind"] == "chart" and not any(s.has_chart or s.has_table for s in shapes):
                errors.append(prefix + " 缺少可编辑图表或表格")
            if info["kind"] == "diagram" and not any(s.shape_type in (T.AUTO_SHAPE,T.LINE,T.GROUP) for s in shapes):
                warnings.append(prefix + " 请检查示意图是否可编辑")
            if info["status"] == "fallback":
                warnings.append(prefix + " 已降级，请核对替代版式")
                if len(texts) < 2 and not (pics or any(s.has_chart or s.has_table for s in shapes)):
                    errors.append(prefix + " 替代页内容不足")
            for j, s in enumerate(shapes):
                if any(k is None for k in (s.left,s.top,s.width,s.height)):
                    warnings.append(prefix + " 检查继承定位的元素")
                    continue
                if min(s.left,s.top,W-s.left-s.width,H-s.top-s.height) < -12700:
                    errors.append(prefix + " 越界 " + s.name)
                if s in texts and fit_risk(s):
                    warnings.append(prefix + " 可能溢出 " + s.name)
                if s.has_text_frame and any(t in s.text for t in ("{{","待插图","此处插入","Lorem ipsum")):
                    errors.append(prefix + " 含占位符")
                for other in shapes[j+1:]:
                    if None in (other.left,other.top,other.width,other.height):
                        continue
                    area = overlap(s,other)
                    if s in texts and other in texts and area > min(s.width*s.height,other.width*other.height)*.08:
                        warnings.append(prefix + " 文字框可能相交 " + s.name + " / " + other.name)
                    if s in pics and area > .85*s.width*s.height and (other in pics or (
                            other.shape_type == T.AUTO_SHAPE and str(other.fill.type).startswith("SOLID"))):
                        errors.append(prefix + " 图片被前景遮挡")
            for pic in pics:
                with Image.open(io.BytesIO(pic.image.blob)) as im:
                    im.verify()
                    aspect = (im.width*(1-pic.crop_left-pic.crop_right) /
                              max(1, im.height*(1-pic.crop_top-pic.crop_bottom)))
                if pic.height <= 0 or aspect <= 0 or abs(pic.width/max(1,pic.height)/max(.0001,aspect)-1) > .03:
                    errors.append(prefix + " 图片变形 " + pic.name)
            if info["status"] != "ready":
                continue
            sha = info["sha256"]
            matches = [p for p in pics if p.name == "dh-visual-"+sha[:16] and hash_bytes(p.image.blob) == sha]
            if len(matches) != 1:
                errors.append(prefix + " 找不到唯一匹配的内嵌图片")
                continue
            pic = matches[0]
            if pic.width*pic.height < .002*W*H or pic._element.nvPicPr.cNvPr.get("hidden") in ("1","true"):
                errors.append(prefix + " 图片过小或隐藏")
            rid = pic._element.blip_rId
            rel = slide.part.rels[rid]
            name = str(rel.target_part.partname).lstrip("/")
            original = (root / info["file"]).resolve()
            if (rel.is_external or not name.startswith("ppt/media/") or hash_bytes(z.read(name)) != sha or
                    original.parent != folder or hash_bytes(original.read_bytes()) != sha):
                errors.append(prefix + " 文件、包内媒体或图片关系不符")
            item = {"page":n, "kind":info["kind"], "part":name, "rid":rid, "sha256":sha}
            if info["kind"] == "generate":
                rec = ledger["requests"].get(info["request_hash"], {})
                receipt = rec.get("receipt", {})
                if (rec.get("status") != "ready" or rec.get("sha256") != sha or
                    receipt.get("provider") != "ark.cn-beijing.volces.com" or receipt.get("generated_images") != 1
                    or not receipt.get("model","").startswith("doubao-seedream-")):
                    errors.append(prefix + " 缺少一致的生图请求记录")
                item.update(receipt)
            if previews:
                ref = next(i for i in manifest["images"] if i["page"] == n)
                with Image.open(previews / Path(ref["path"]).name) as page:
                    item["render_difference"] = view_match(page, pic, (W,H))
                if item["render_difference"] > 35:
                    errors.append(prefix + " 渲染图片区域差异过大，检查遮挡")
            evidence.append(item)
    if not editable:
        errors.append("缺少可编辑文字或图表")
    if strict and not any(e.get("generated_images") == 1 for e in evidence):
        errors.append("没有真实生图回执与嵌入图片的对应证据")
    return {"slides":len(deck.slides), "editable":editable, "sha256":deck_hash, "pictures":evidence,
            "render_compared": bool(previews), "errors":errors, "warnings":warnings}


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    parser = argparse.ArgumentParser()
    parser.add_argument("file", type=Path)
    parser.add_argument("--require-seedream", action="store_true")
    parser.add_argument("--render-dir", type=Path)
    a = parser.parse_args()
    try:
        result = audit(a.file, a.require_seedream, a.render_dir)
    except Exception as error:
        result = {"errors":[type(error).__name__ + " " + str(error)[:180]]}
    print(json.dumps(result, ensure_ascii=False))
    sys.exit(1 if result["errors"] else 0)
