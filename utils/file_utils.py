"""文件收集与过滤。"""
import os

EXCEL_EXT = {".xlsx", ".xlsm", ".csv"}
WORD_EXT = {".docx"}
# 老格式：靠 doc_convert 转成 docx 之后才能处理
LEGACY_WORD_EXT = {".doc", ".wps", ".rtf", ".dot", ".wpt", ".docm", ".dotx"}
WORD_ALL_EXT = WORD_EXT | LEGACY_WORD_EXT
ALL_DOC_EXT = EXCEL_EXT | WORD_ALL_EXT


def _is_temp(name):
    return name.startswith("~$") or name.startswith(".")


def norm_path(p):
    """把前端/用户传来的路径还原成平台原生形态。

    前端老版本会把所有 / 换成 \\（那是当 Windows 写的）。在 Linux 上
    反斜杠不是分隔符，\\home\\a\\b.docx 会被 abspath 当成相对路径，
    拼到程序目录下变成不存在的怪路径，报「路径不存在」。
    这里统一还原：POSIX 上反斜杠一律换成 /。
    """
    if not p:
        return ""
    p = str(p).strip().strip('"').strip("'")
    if not p:
        return ""
    p = p.replace("\r", "").replace("\n", "")
    if os.sep == "/" and "\\" in p:
        p = p.replace("\\", "/")
    return os.path.normpath(p)


def ext_stats(paths, top=5):
    """统计选中的路径里实际有哪些后缀，用来在报错时告诉用户「你到底选了什么」。"""
    from collections import Counter
    c = Counter()
    for p in paths or ():
        p = norm_path(p)
        if not p:
            continue
        p = os.path.abspath(p)
        if os.path.isfile(p):
            c[os.path.splitext(p)[1].lower() or "(无后缀)"] += 1
        elif os.path.isdir(p):
            for root, dirs, files in os.walk(p):
                dirs[:] = [d for d in dirs if not d.startswith(".")]
                for f in files:
                    c[os.path.splitext(f)[1].lower() or "(无后缀)"] += 1
    items = sorted(c.items(), key=lambda kv: -kv[1])[:top]
    if not items:
        any_exist = any(os.path.exists(os.path.abspath(p)) for p in (paths or ()) if p)
        return "空目录" if any_exist else "路径不存在"
    return "、".join("%s %d 个" % (e, n) for e, n in items)


def describe_targets(paths):
    """把选中的路径本身描述出来，帮用户判断是不是选到了空文件夹。"""
    got = []
    for p in paths or ():
        p = norm_path(p)
        if not p:
            continue
        p = os.path.abspath(p)
        if os.path.isdir(p):
            got.append("目录 " + (os.path.basename(p.rstrip(os.sep)) or p) + "/")
        elif os.path.isfile(p):
            got.append("文件 " + os.path.basename(p))
        else:
            got.append("不存在 " + p)
    return "、".join(got[:6]) or "（未选择）"


def collect_files(paths, exts=None):
    """把文件/文件夹混合列表摊平成文件列表。跳过隐藏与 ~$ 临时文件。"""
    out = []
    exts = {e.lower() for e in exts} if exts else None
    for p in paths:
        p = norm_path(p)
        if not p:
            continue
        p = os.path.abspath(p)
        if os.path.isfile(p):
            if not _is_temp(os.path.basename(p)):
                if exts is None or os.path.splitext(p)[1].lower() in exts:
                    out.append(p)
        elif os.path.isdir(p):
            for root, dirs, files in os.walk(p):
                dirs[:] = [d for d in dirs if not d.startswith(".")]
                for f in files:
                    if _is_temp(f):
                        continue
                    if exts is None or os.path.splitext(f)[1].lower() in exts:
                        out.append(os.path.join(root, f))
    # 去重保序
    seen, uniq = set(), []
    for f in out:
        if f not in seen:
            seen.add(f)
            uniq.append(f)
    return uniq


def no_file_error(paths, exts, what="文档"):
    """一个文件都没筛出来时的错误消息。必须说清楚：支持什么、你选了什么。"""
    support = "、".join(sorted(exts))
    scanned = ext_stats(paths)
    return ValueError(
        "没有找到可处理的 %s。支持的后缀：%s\n"
        "你选中的是：%s\n"
        "实际扫到：%s\n"
        "如果是 .doc/.wps，需要装 LibreOffice 转换，或先另存为 .docx。"
        % (what, support, describe_targets(paths), scanned)
    )


def collect_word(paths, workdir=None, ctx=None):
    """收集 Word 文件，老格式自动转成 docx。

    返回 (docx 路径列表, 临时目录列表)。调用方跑完必须 cleanup(tmps)。

    和 collect_files 的区别：一个都找不到就抛 ValueError，绝不返回空列表
    让上层当成「跑完了，成功 0 个」。
    """
    from utils import doc_convert

    raw = collect_files(paths, WORD_ALL_EXT)
    if not raw:
        raise no_file_error(paths, WORD_ALL_EXT, "Word 文档")

    if workdir is None:
        import tempfile
        workdir = tempfile.mkdtemp(prefix="oa_word_")

    files, tmps, failed = [], [], []
    for f in raw:
        if not doc_convert.is_legacy(f):
            files.append(f)
            continue
        try:
            files.append(doc_convert.to_docx(f, workdir))
            tmps.append(os.path.dirname(files[-1]))
            if ctx:
                ctx.info("%s → 已转成 docx" % os.path.basename(f))
        except Exception as exc:
            failed.append("%s（%s）" % (os.path.basename(f), exc))
    if not files:
        raise ValueError(
            "选中的 %d 个文件都是 .doc/.wps 老格式，转换失败：\n%s"
            % (len(raw), "\n".join(failed[:6]))
        )
    if failed and ctx:
        ctx.warn("有 %d 个老格式文件转换失败，已跳过：%s"
                 % (len(failed), failed[0]))
    return files, tmps


def cleanup(tmps):
    from utils import doc_convert
    doc_convert.cleanup(tmps)


def human_size(n):
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024:
            return f"{n:.0f}{unit}"
        n /= 1024
    return f"{n:.1f}TB"
