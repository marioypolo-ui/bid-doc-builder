#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""从 .docx 提取原始嵌入图片，不压缩、不转格式，并生成来源清单。

用法：
    python extract_assets.py <输出目录> <文件或目录...> [--min-bytes N] [--allow-pdf]

规则：
    - 默认**只从 .docx 取图**（.doc 请先另存为 .docx）
    - PDF 中的图不抽取：可能已被重编码、裁切或降采样，打印发虚
    - 确需从 PDF 取图时加 --allow-pdf，仅用于核对方便，不作为入卷来源
    - 全流程按 MD5 去重；输出 manifest.md 记录来源文件、格式、字节数、MD5

注意：本脚本只负责抽取。插入文档时的尺寸规则见 references/05-取材规则.md。
"""
import sys
import os
import hashlib
import zipfile
import glob

MANIFEST = "manifest.md"
IMAGE_EXT = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".emf", ".wmf", ".webp"}


def md5(data):
    return hashlib.md5(data).hexdigest()


def save(out_dir, data, ext, base, tag, rows, min_bytes):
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
        "md5": h,
        "saved": name,
    })


def from_docx(path, out_dir, rows, min_bytes):
    with zipfile.ZipFile(path) as z:
        for item in z.namelist():
            ext = os.path.splitext(item)[1].lower()
            if ext in IMAGE_EXT and ("media/" in item or "embeddings/" in item):
                data = z.read(item)
                tag = os.path.splitext(os.path.basename(item))[0]
                save(out_dir, data, ext, path, tag, rows, min_bytes)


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
            save(out_dir, info["image"], ext, path, f"p{pno}", rows, min_bytes)
    doc.close()


def main(argv):
    args = [a for a in argv[1:] if not a.startswith("--")]
    if len(args) < 2:
        print(__doc__)
        return 2
    out_dir = args[0]
    min_bytes = 2048
    if "--min-bytes" in argv:
        min_bytes = int(argv[argv.index("--min-bytes") + 1])
    os.makedirs(out_dir, exist_ok=True)

    targets = []
    for p in args[1:]:
        if os.path.isdir(p):
            for root, _, files in os.walk(p):
                for f in files:
                    if os.path.splitext(f)[1].lower() in {".docx", ".pdf"}:
                        targets.append(os.path.join(root, f))
        else:
            targets.append(p)

    rows = {"seen": set(), "items": []}
    allow_pdf = "--allow-pdf" in argv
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
             "",
             "| 来源文件 | 位置 | 格式 | 字节 | MD5 | 落地名 |",
             "|---|---|---|---|---|---|"]
    for i in items:
        lines.append(f"| {i['file']} | {i['where']} | {i['ext']} | {i['bytes']} | {i['md5'][:10]} | {i['saved']} |")
    with open(os.path.join(out_dir, MANIFEST), "w", encoding="utf-8") as fh:
        fh.write("\n".join(lines))
    print(f"抽出 {len(items)} 张，合计 {total/1048576:.1f} MB，清单 {MANIFEST}")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
