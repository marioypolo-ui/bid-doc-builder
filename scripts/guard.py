# -*- coding: utf-8 -*-
"""写入闸门：任何覆盖前先比对指纹，文件被外部改过就拒绝，改动一律留备份。

背景：曾有生成脚本整篇重建，把用户人工复核后保存的改动覆盖了。
根因不是脚本写错，是"重建"这个动作本身——它不读磁盘上的现状，只按自己的数据重画。

用法（构建脚本的 save 里调一次）：

    from guard import protect
    protect(path)          # 文件被别人改过 → 抛 ProtectedFileError，不写
    protect(path, force=True)  # 确认要覆盖时显式声明，仍会先备份
    atomic_save(doc, path)  # 保护 → 写同目录临时文件 → os.replace 原子替换 → 刷新指纹

指纹存在 <项目根>/tmp/build/.last_write.json：{绝对路径: {mtime, size}}，每次成功写入后刷新。
项目根：从目标文件向上找含 _过程文档 或 投标文件 的目录；找不到就用文件所在目录。
写入前还会检查同目录的 Word 锁文件（~$ 开头），存在即拒绝写。
"""

import os
import json
import shutil
import time
import tempfile


class ProtectedFileError(RuntimeError):
    """目标文件存在写入风险（被外部修改、被 Word 占用）时抛出，拒绝覆盖。"""


def _find_project_root(path, project_root=None):
    if project_root:
        return os.path.abspath(project_root)
    cur = os.path.dirname(os.path.abspath(path))
    for _ in range(12):
        if (os.path.isdir(os.path.join(cur, '_过程文档'))
                or os.path.isdir(os.path.join(cur, '投标文件'))):
            return cur
        parent = os.path.dirname(cur)
        if parent == cur:
            break
        cur = parent
    return os.path.dirname(os.path.abspath(path))


def _manifest_path(root):
    return os.path.join(root, 'tmp', 'build', '.last_write.json')


def _load(root):
    p = _manifest_path(root)
    if os.path.exists(p):
        try:
            with open(p, encoding='utf-8') as f:
                return json.load(f)
        except Exception:
            return {}
    return {}


def _save_manifest(root, man):
    p = _manifest_path(root)
    os.makedirs(os.path.dirname(p), exist_ok=True)
    with open(p, 'w', encoding='utf-8') as f:
        json.dump(man, f, ensure_ascii=False, indent=1)


def _stamp(path):
    st = os.stat(path)
    return {'mtime': st.st_mtime, 'size': st.st_size}


def _find_lock_file(path):
    """同目录下是否存在对应目标文件的 Word 锁文件（~$ 开头）。

    Word 的锁文件名：'~$' + 原文件名（短名）或 '~$' + 原文件名去掉前 2 个字符（长名）。
    """
    d = os.path.dirname(path)
    base = os.path.basename(path)
    try:
        entries = os.listdir(d)
    except OSError:
        return None
    for name in entries:
        if not name.startswith('~$'):
            continue
        rest = name[2:]
        if not rest:
            continue
        if rest == base or base.endswith(rest) or rest.endswith(base):
            return os.path.join(d, name)
        if len(rest) >= 2 and base.endswith(rest[2:]):
            return os.path.join(d, name)
    return None


def backup(path, project_root=None):
    """覆盖前把现文件复制到 <项目根>/tmp/audit/before_write_<时间戳>/，保留相对路径。"""
    if not os.path.exists(path):
        return None
    root = _find_project_root(path, project_root)
    tag = time.strftime('%Y%m%d_%H%M%S')
    dst_dir = os.path.join(root, 'tmp', 'audit', 'before_write_' + tag)
    rel = os.path.relpath(path, root)
    if rel.startswith('..'):
        rel = os.path.basename(path)
    dst = os.path.join(dst_dir, rel)
    os.makedirs(os.path.dirname(dst), exist_ok=True)
    shutil.copy2(path, dst)
    return dst


def protect(path, force=False, verbose=True, project_root=None):
    """写前检查。文件被 Word 锁文件占用，或指纹对不上 → 抛异常（除非 force）。

    返回备份路径（未覆盖过的新文件或指纹一致时返回 None）。
    """
    path = os.path.abspath(path)
    root = _find_project_root(path, project_root)

    lock = _find_lock_file(path)
    if lock:
        raise ProtectedFileError(
            '目标文件正被 Word 占用（同目录存在锁文件 %s），拒绝写入：\n  %s\n'
            '  请先关闭打开该文档的 Word 窗口后重试。'
            % (os.path.basename(lock), path))

    if not os.path.exists(path):
        return None

    man = _load(root)
    rec = man.get(path)
    cur = _stamp(path)
    if rec is None:
        bak = backup(path, root)
        if verbose:
            print('   [guard] 无写入记录，已备份 ->', os.path.basename(bak))
        return bak

    same = (abs(cur['mtime'] - rec['mtime']) < 1.0) and (cur['size'] == rec['size'])
    if same:
        return None

    bak = backup(path, root)
    if not force:
        raise ProtectedFileError(
            '文件自上次写入后被改动，拒绝覆盖：\n  %s\n'
            '  上次写入 %s（%d 字节），现在 %s（%d 字节）\n'
            '  现场文件已备份到：%s\n'
            '  需覆盖请显式 force=True，或改成在这份文件上做增量修改。'
            % (path,
               time.strftime('%Y-%m-%d %H:%M:%S', time.localtime(rec['mtime'])), rec['size'],
               time.strftime('%Y-%m-%d %H:%M:%S', time.localtime(cur['mtime'])), cur['size'],
               bak))
    if verbose:
        print('   [guard] 文件有外部改动，已备份后强制覆盖 ->', os.path.basename(bak))
    return bak


def record(path, project_root=None):
    """写入成功后刷新指纹。"""
    path = os.path.abspath(path)
    root = _find_project_root(path, project_root)
    man = _load(root)
    man[path] = _stamp(path)
    _save_manifest(root, man)


def atomic_save(doc, path, force=False, verbose=True, project_root=None):
    """protect() → 写同目录临时文件 → os.replace()，SMB 不支持时降级 copyfile → record()。

    doc 为 python-docx Document 对象（或任何带 .save(path) 的对象）。
    UNC/SMB 共享盘常对 os.replace() 报 PermissionError/WindowsError(17/32)，
    此时用 shutil.copyfile 就地写回（protect 已先查指纹与 Word 锁文件），
    避免现场为绕错而写死 protect(path, force=True) 架空保护。
    """
    path = os.path.abspath(path)
    protect(path, force=force, verbose=verbose, project_root=project_root)
    d = os.path.dirname(path)
    fd, tmp = tempfile.mkstemp(suffix='.docx', dir=d)
    os.close(fd)
    try:
        doc.save(tmp)
        try:
            os.replace(tmp, path)
        except OSError as e:
            if isinstance(e, PermissionError) or getattr(e, 'winerror', None) in (5, 17, 32):
                if verbose:
                    print('   [guard] SMB/UNC 不支持原子替换，降级 staged 写 + copyfile')
                shutil.copyfile(tmp, path)
            else:
                raise
    finally:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass
    record(path, project_root=project_root)
    return path
