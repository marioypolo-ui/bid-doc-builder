#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Office COM 适配：优先用 Word，Word 不可用时退回 WPS。

装 Microsoft Office 的机器用 Word.Application；只装 WPS 的机器用 KWPS.Application。
本模块逐个尝试，第一个能真正打开文档的即为可用。
"""
import os
import win32com.client

CANDIDATES = ("Word.Application", "KWPS.Application")
WD_EXPORT_PDF = 17


def _new_app(prog):
    app = win32com.client.DispatchEx(prog)
    app.Visible = False
    try:
        app.DisplayAlerts = 0
    except Exception:
        pass
    return app


def page_counts(files):
    """返回 ({文件: 页数}, 使用的程序名)。Word 失败则整体换 WPS 重试一次。"""
    last = None
    for prog in CANDIDATES:
        app = None
        try:
            app = _new_app(prog)
            out = {}
            for f in files:
                doc = app.Documents.Open(os.path.abspath(f))
                try:
                    out[f] = int(doc.ComputeStatistics(2))
                finally:
                    doc.Close(0)
            return out, prog
        except Exception as e:
            last = e
        finally:
            if app is not None:
                try:
                    app.Quit()
                except Exception:
                    pass
    raise RuntimeError(f"Word 与 WPS 均不可用：{last}")


def export_pdf(src, dst):
    """导出 PDF，返回使用的程序名。"""
    last = None
    for prog in CANDIDATES:
        app = None
        try:
            app = _new_app(prog)
            doc = app.Documents.Open(os.path.abspath(src))
            try:
                doc.ExportAsFixedFormat(os.path.abspath(dst), WD_EXPORT_PDF)
            finally:
                doc.Close(0)
            return prog
        except Exception as e:
            last = e
        finally:
            if app is not None:
                try:
                    app.Quit()
                except Exception:
                    pass
    raise RuntimeError(f"Word 与 WPS 均不可用：{last}")
