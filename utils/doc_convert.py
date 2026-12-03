"""把 .doc / .wps / .rtf 等老格式转成 .docx，供只认 docx 的处理链使用。

python-docx 只吃 OOXML，读不了 Word 97-2003 的 .doc，也读不了 WPS 的 .wps。
这两个格式在部队/机关的老文档里占比很高，不转换就会出现「导入了文件但一个都
没处理」——所以这里用系统里现成的 Office 套件做一次无头转换。

找不到转换器时抛 RuntimeError，消息里直接告诉用户装什么，不要静默跳过。
"""
import os
import shutil
import subprocess
import tempfile

# 需要转换才能被 python-docx 读的格式
LEGACY_EXT = {".doc", ".wps", ".rtf", ".dot", ".wpt", ".docm", ".dotx"}

# Linux 常见位置（麒麟 / UOS 上 soffice 未必进 PATH）
_LINUX_GUESS = (
    "/usr/bin/soffice",
    "/usr/lib/libreoffice/program/soffice",
    "/usr/lib64/libreoffice/program/soffice",
    "/opt/libreoffice/program/soffice",
)

# Windows 只用于开发机自测
_WIN_GUESS = (
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
)


def is_legacy(path):
    return os.path.splitext(path)[1].lower() in LEGACY_EXT


def find_converter():
    """返回可执行文件路径；找不到返回 None。"""
    for name in ("soffice", "libreoffice", "lowriter"):
        p = shutil.which(name)
        if p:
            return p
    guesses = _WIN_GUESS if os.name == "nt" else _LINUX_GUESS
    for p in guesses:
        if os.path.isfile(p) and os.access(p, os.X_OK):
            return p
    return None


def hint():
    """转换不可用时的提示。分开说 WPS：它装了也帮不上忙，别让用户白试。"""
    if shutil.which("wps") or os.path.exists("/usr/bin/wps"):
        return ("检测到已装 WPS，但它没有命令行转换接口。"
                "请在 WPS 里「另存为 .docx」后再跑，"
                "或 sudo apt install libreoffice-writer 用 LibreOffice 自动转")
    return ("需要 LibreOffice 才能转换：sudo apt install libreoffice-writer；"
            "或在原程序里另存为 .docx 再跑")


def to_docx(path, workdir):
    """把老格式转成 docx 放进 workdir，返回新路径。

    .docx 原样返回。转换器缺失或转换失败一律抛 RuntimeError，绝不返回原路径假装成功。
    """
    if not is_legacy(path):
        return path

    exe = find_converter()
    if not exe:
        raise RuntimeError(hint())

    # 独立的用户配置目录：本机已经开着 WPS/LibreOffice 时，共用配置会让
    # headless 转换直接静默退出，产物一个都不出。转换完立刻删掉。
    profile = tempfile.mkdtemp(prefix="oa_lo_", dir=workdir)
    out_dir = tempfile.mkdtemp(prefix="oa_cv_", dir=workdir)
    cmd = [
        exe, "--headless", "--norestore", "--nologo",
        "-env:UserInstallation=file://" + profile.replace(os.sep, "/"),
        "--convert-to", "docx", "--outdir", out_dir, path,
    ]
    try:
        p = subprocess.run(cmd, capture_output=True, timeout=240)
    except subprocess.TimeoutExpired:
        shutil.rmtree(profile, ignore_errors=True)
        raise RuntimeError("转换超时（240 秒）：%s" % os.path.basename(path))
    except OSError as exc:
        shutil.rmtree(profile, ignore_errors=True)
        raise RuntimeError("转换器启动失败：%s" % exc)
    finally:
        shutil.rmtree(profile, ignore_errors=True)

    stem = os.path.splitext(os.path.basename(path))[0]
    cand = os.path.join(out_dir, stem + ".docx")
    if os.path.isfile(cand) and os.path.getsize(cand) > 0:
        return cand

    # 有些版本会把输出名字改掉，兜底扫一遍
    for fn in os.listdir(out_dir):
        if fn.lower().endswith(".docx"):
            got = os.path.join(out_dir, fn)
            if os.path.getsize(got) > 0:
                return got

    err = (p.stderr or b"").decode("utf-8", "replace").strip()
    raise RuntimeError("转换失败：%s%s" % (
        os.path.basename(path), ("　" + err[-160:]) if err else ""))


def cleanup(dirs):
    """删掉临时目录，失败不管。"""
    for d in dirs or ():
        shutil.rmtree(d, ignore_errors=True)
