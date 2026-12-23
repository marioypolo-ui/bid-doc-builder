#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""从 .docx 提取原始嵌入图片，不压缩、不转格式，并生成来源清单。

用法：
    python extract_assets.py <输出目录> <文件或目录...> [--min-bytes N] [--allow-pdf]

规则：
    - 默认**只从 .docx 取图**（.doc 请先另存为 .docx）
    - 参考件原则只从 .doc/.docx 取原图；仅当无 Word/COM 无法转 .doc，或资料库原件
      仅为 PDF 时，才允许加 --allow-pdf 从 PDF 走内嵌流（严禁截图），
      且须满足 ≥200dpi、无重采样、来源表注明
    - 全流程按 MD5 去重；输出 manifest.md 记录来源文件、位置、格式、字节、像素宽×高、
      显示尺寸（wp:extent，cm）、MD5

注意：本脚本只负责抽取。插入文档时的尺寸规则见 references/05-取材规则.md。
"""
import sys
import os
import io
import hashlib
import zipfile
import argparse

MANIFEST = "manifest.md"
IMAGE_EXT = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".emf", ".wmf", ".webp"}
A4_WIDTH_CM = 21.0


def md5(data):
    return hashlib.md5(data).hexdigest()


def img_size(data):
    try:
        from PIL import Image
        with Image.open(io.BytesIO(data)) as im:
            return im.size
    except Exception:
        return None


def docx_extents(path):
    """解析 docx 内嵌图的显示尺寸：{media 文件名小写: (宽cm, 高cm)}。"""
    try:
        import docx
        d = docx.Document(path)
    except Exception:
        return {}
    W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
    A = "http://schemas.openxmlformats.org/drawingml/2006/main"
    R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    out = {}
    try:
        body = d.element.body
    except Exception:
        return out
    for drawing in body.findall(".//{%s}drawing" % W):
        ext_el = drawing.find(".//{%s}extent" % WP)
        blip = drawing.find(".//{%s}blip" % A)
        if ext_el is None or blip is None:
            continue
        rid = blip.get("{%s}embed" % R)
        if not rid:
            continue
        try:
            part = d.part.related_parts[rid]
        except Exception:
            continue
        name = os.path.basename(str(getattr(part, "partname", ""))).lower()
        try:
            cx = int(ext_el.get("cx"))
            cy = int(ext_el.get("cy"))
        except (TypeError, ValueError):
            continue
        if name and name not in out:
            out[name] = (round(cx / 360000.0, 2), round(cy / 360000.0, 2))
    return out


def save(out_dir, data, ext, base, tag, rows, min_bytes, px=None, disp=None, note=None):
    if len(data) < min_bytes:
        return
    h = md5(data)
    if h in rows["seen"]:
        return
    rows["seen"].add(h)
    stem = os.path.splitext(os.path.basename(base))[0].replace("/", "_").replace("\\", "_")
    name = f"{stem}_{tag}_{h[:8]}{ext}"
    path = os.path.join(out_dir, name)
    with open(path, "wb") as fh:
        fh.write(data)
    rows["items"].append({
        "file": os.path.basename(base),
        "where": tag,
        "ext": ext,
        "bytes": len(data),
        "px": px,
        "disp": disp,
        "note": note or "",
        "md5": h,
        "saved": name,
    })


def from_docx(path, out_dir, rows, min_bytes):
    extents = docx_extents(path)
    with zipfile.ZipFile(path) as z:
        for item in z.namelist():
            ext = os.path.splitext(item)[1].lower()
            if ext in IMAGE_EXT and ("media/" in item or "embeddings/" in item):
                data = z.read(item)
                tag = os.path.splitext(os.path.basename(item))[0]
                px = img_size(data)
                disp = extents.get(os.path.basename(item).lower())
                save(out_dir, data, ext, path, tag, rows, min_bytes, px=px, disp=disp)


def from_pdf(path, out_dir, rows, min_bytes):
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz
    doc = fitz.open(path)
    for pno, page in enumerate(doc, 1):
        for img in page.get_images(full=True):
            xref = img[0]
            try:
                info = doc.extract_image(xref)
            except Exception:
                continue
            ext = "." + info.get("ext", "bin")
            if ext not in IMAGE_EXT:
                continue
            w = info.get("width") or 0
            h = info.get("height") or 0
            note = ""
            if w:
                # 按 A4 宽（21cm）估算 DPI
                dpi = w / (A4_WIDTH_CM / 2.54)
                if dpi < 200:
                    note = "估算 %.0fdpi < 200dpi，请核实" % dpi
                    print(f"  [warn] {os.path.basename(path)} p{pno} 图片估算 {dpi:.0f}dpi < 200dpi")
            save(out_dir, info["image"], ext, path, f"p{pno}", rows, min_bytes,
                 px=(w, h) if w and h else None, disp=None, note=note)
    doc.close()


def main(argv):
    ap = argparse.ArgumentParser(description="从 .docx 提取原始嵌入图片")
    ap.add_argument("out_dir")
    ap.add_argument("paths", nargs="+")
    ap.add_argument("--min-bytes", type=int, default=2048)
    ap.add_argument("--allow-pdf", action="store_true")
    args = ap.parse_args(argv[1:])

    out_dir = args.out_dir
    min_bytes = args.min_bytes
    os.makedirs(out_dir, exist_ok=True)

    targets = []
    for p in args.paths:
        if os.path.isdir(p):
            for root, _, files in os.walk(p):
                for f in files:
                    if os.path.splitext(f)[1].lower() in {".docx", ".pdf"}:
                        targets.append(os.path.join(root, f))
        else:
            targets.append(p)

    rows = {"seen": set(), "items": []}
    allow_pdf = args.allow_pdf
    for t in sorted(targets):
        ext = os.path.splitext(t)[1].lower()
        if ext == ".pdf" and not allow_pdf:
            print(f"跳过 PDF（不作取材来源）：{os.path.basename(t)}")
            continue
        try:
            if ext == ".docx":
                from_docx(t, out_dir, rows, min_bytes)
            elif ext == ".pdf" and allow_pdf:
                from_pdf(t, out_dir, rows, min_bytes)
        except Exception as e:
            print(f"跳过 {os.path.basename(t)}: {e}")

    items = rows["items"]
    total = sum(i["bytes"] for i in items)
    lines = ["# 素材来源清单", "",
             f"- 来源文件：{len(targets)} 个",
             f"- 抽出图片：{len(items)} 张，合计 {total/1048576:.1f} MB",
             f"- 最小字节阈值：{min_bytes}",
             "- PDF 说明：--allow-pdf 时内嵌流按 A4 宽估算 DPI，<200dpi 在备注列出",
             "",
             "| 来源文件 | 位置 | 格式 | 字节 | 像素 | 显示尺寸(cm) | MD5 | 落地名 | 备注 |",
             "|---|---|---|---|---|---|---|---|---|"]
    for i in items:
        px = f"{i['px'][0]}×{i['px'][1]}" if i.get("px") else ""
        disp = f"{i['disp'][0]}×{i['disp'][1]}" if i.get("disp") else ""
        lines.append(f"| {i['file']} | {i['where']} | {i['ext']} | {i['bytes']} | "
                     f"{px} | {disp} | {i['md5'][:10]} | {i['saved']} | {i.get('note','')} |")
    with open(os.path.join(out_dir, MANIFEST), "w", encoding="utf-8") as fh:
        fh.write("\n".join(lines))
    print(f"抽出 {len(items)} 张，合计 {total/1048576:.1f} MB，清单 {MANIFEST}")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
