# -*- coding: utf-8 -*-
"""一键诊断：检查环境、依赖、工具注册、样例任务、服务启动，生成诊断报告。

不依赖第三方库（只用标准库 + 项目自身），即使依赖缺光也能跑出报告。
用法： sh diagnose.sh
"""
import glob
import json
import os
import platform
import shutil
import socket
import subprocess
import sys
import tempfile
import time
import urllib.request

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)
for _v in (os.path.join(HERE, "vendor"),
           os.path.join(os.path.expanduser("~"), ".local", "share",
                        "office-assistant", "vendor")):
    if os.path.isdir(_v) and _v not in sys.path:
        sys.path.insert(0, _v)

# Windows 用命令行直接跑会显示乱码，统一 stdout 用 utf-8
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

_lines = []
_issues = []   # (标题, 建议)


def out(s=""):
    s = str(s)
    _lines.append(s)
    try:
        print(s)
    except Exception:
        print(s.encode("utf-8", "replace").decode("utf-8", "replace"))


def section(title):
    out("")
    out("-" * 42)
    out(title)
    out("-" * 42)


def _os_name():
    try:
        with open("/etc/os-release", "r", errors="replace") as f:
            for line in f:
                if line.startswith("PRETTY_NAME="):
                    return line.split("=", 1)[1].strip().strip('"')
    except OSError:
        pass
    return platform.platform()


def _disk_free(path):
    try:
        u = shutil.disk_usage(path)
        return "%.1f GB 可用 / 共 %.1f GB" % (u.free / 1e9, u.total / 1e9)
    except Exception:
        return "未知"


def _running_servers():
    """找正在跑的 main.py 进程（排查残留服务/端口占用）。"""
    found = []
    pdir = "/proc"
    if not os.path.isdir(pdir):
        return found
    me = str(os.getpid())
    for pid in os.listdir(pdir):
        if not pid.isdigit() or pid == me:
            continue
        try:
            with open(os.path.join(pdir, pid, "cmdline"), "rb") as f:
                raw = f.read().replace(b"\0", b" ").decode("utf-8", "replace")
        except OSError:
            continue
        if "main.py" in raw:
            found.append("%s  %s" % (pid, raw.strip()[:120]))
    return found


def _free_port():
    s = socket.socket()
    try:
        s.bind(("127.0.0.1", 0))
        return s.getsockname()[1]
    finally:
        s.close()


def _http(url, timeout=3):
    with urllib.request.urlopen(url, timeout=timeout) as r:
        return r.read().decode("utf-8", "replace")


# ---------------- 1. 环境 ----------------
def check_env():
    section("1. 环境")
    out("系统:    %s" % _os_name())
    out("内核:    %s" % platform.release())
    out("架构:    %s" % platform.machine())
    try:
        libc = platform.libc_ver()
        out("glibc:   %s %s" % (libc[0], libc[1]))
    except Exception:
        pass
    out("Python:  %s" % sys.version.split()[0])
    out("解释器:  %s" % sys.executable)
    out("程序目录: %s" % HERE)
    out("当前用户: %s (uid=%s)" % (_whoami(), getattr(os, "getuid", lambda: "?")()))
    try:
        out("目录可写: %s" % ("是" if os.access(HERE, os.W_OK) else "否"))
    except Exception:
        pass
    out("磁盘:    %s" % _disk_free(HERE))

    if sys.version_info < (3, 7):
        _issues.append(("Python 版本太低（%s），需要 3.7 以上" % sys.version.split()[0],
                        "升级 python3，或用系统自带的新版本"))
    if not os.access(HERE, os.W_OK):
        _issues.append(("程序目录不可写",
                        "把程序解压到用户主目录下（如 下载/office-assistant），不要放系统目录"))

    sec = _running_servers()
    if sec:
        out("")
        out("发现正在运行的服务进程：")
        for s in sec:
            out("  " + s)
        out("（如果页面打不开或行为异常，可能是旧进程残留）")
    else:
        out("运行中的服务进程：无")


def _whoami():
    try:
        import getpass
        return getpass.getuser()
    except Exception:
        return os.environ.get("USER", "?")


# ---------------- 2. 版本与文件 ----------------
def check_version():
    section("2. 版本与关键文件")
    try:
        import version as app_info
        out("代码版本: %s" % app_info.VERSION)
    except Exception as e:
        out("读取版本失败: %s" % e)
        _issues.append(("version.py 读取失败", "安装包不完整，重新解压"))
        return

    # app.js 里如果还有旧的「反斜杠转换」，说明前端是老版本
    appjs = os.path.join(HERE, "web", "app.js")
    if os.path.isfile(appjs):
        try:
            txt = open(appjs, "r", encoding="utf-8", errors="replace").read()
            old_flag = 'replace(/' in txt and '.replace(/\\//g, "\\\\")' in txt
            has_norm = "分隔符保持服务端返回的原样" in txt
            out("前端脚本: %s" % ("新（已修路径）" if has_norm and not old_flag
                                else "旧！含反斜杠转换" if old_flag else "未知"))
            if old_flag:
                _issues.append(("前端脚本是旧版本（还在把 / 换成 \\）",
                                "你解压的包不对或用到了旧目录，重新解压新包"))
        except Exception as e:
            out("前端脚本读取失败: %s" % e)
    else:
        _issues.append(("缺少 web/app.js", "安装包不完整，重新解压"))

    fu = os.path.join(HERE, "utils", "file_utils.py")
    if os.path.isfile(fu):
        try:
            s = open(fu, "r", encoding="utf-8", errors="replace").read()
            out("后端路径还原: %s" % ("有（norm_path）" if "def norm_path" in s else "无！旧版"))
            if "def norm_path" not in s:
                _issues.append(("后端没有 norm_path（旧版）",
                                "你跑的是旧目录/旧包，重新解压新包"))
        except Exception as e:
            out("file_utils 读取失败: %s" % e)

    # 关键文件是否齐
    must = ["main.py", "server.py", "service/task_service.py",
            "tools/word/doc_info_extract.py", "offline-deps/install-deps.py"]
    miss = [m for m in must if not os.path.isfile(os.path.join(HERE, m))]
    if miss:
        out("缺失关键文件: %s" % "、".join(miss))
        _issues.append(("安装包缺文件：%s" % "、".join(miss), "重新完整解压"))
    else:
        out("关键文件: 齐全")

    # vendor
    vd = os.path.join(HERE, "vendor")
    if os.path.isdir(vd):
        n = len([x for x in os.listdir(vd) if not x.startswith(".")])
        out("依赖目录: vendor/ 存在（%d 项）" % n)
    else:
        out("依赖目录: vendor/ 不存在（依赖可能来自系统或用户目录）")
    uv = os.path.join(os.path.expanduser("~"), ".local", "share",
                      "office-assistant", "vendor")
    if os.path.isdir(uv):
        out("用户依赖目录: %s 存在" % uv)


# ---------------- 3. 依赖 ----------------
def check_deps():
    section("3. 第三方依赖")
    REQ = [("openpyxl", "openpyxl"), ("docx", "python-docx"), ("lxml", "lxml")]
    OPT = [("PIL", "Pillow"), ("qrcode", "qrcode"), ("pypinyin", "pypinyin"),
           ("pypdf", "pypdf"), ("barcode", "python-barcode"),
           ("lunardate", "lunardate")]
    missing_req, missing_opt = [], []
    for mod, cn in REQ + OPT:
        is_req = (mod, cn) in REQ
        try:
            m = __import__(mod)
            v = getattr(m, "__version__", "") or "已安装"
            out("[OK]  %-14s %-10s %s" % (cn, "必需" if is_req else "可选", v))
        except Exception:
            out("[缺]  %-14s %-10s" % (cn, "必需" if is_req else "可选"))
            (missing_req if is_req else missing_opt).append(cn)

    if missing_req:
        _issues.append(("缺必需依赖：%s" % "、".join(missing_req),
                        "内网：python3 offline-deps/install-deps.py；有源：sudo apt install python3-openpyxl python3-docx python3-lxml"))
    if missing_opt:
        out("")
        out("缺可选依赖（只影响对应功能，不影响整体）：%s" % "、".join(missing_opt))

    # 离线 wheel 包是否匹配本机
    root = os.path.join(HERE, "offline-deps", "wheels")
    if os.path.isdir(root):
        have = sorted(d for d in os.listdir(root) if os.path.isdir(os.path.join(root, d)))
        combo = "py%d%d-%s" % (sys.version_info[0], sys.version_info[1], platform.machine())
        out("")
        out("内置离线包组: %s" % ("、".join(have) if have else "空"))
        out("本机需要的组: %s -> %s" % (combo, "有" if combo in have else "没有！"))
        if combo not in have and (missing_req or missing_opt):
            _issues.append(("内置离线包没有 %s 这组" % combo,
                            "换对应架构/Python 版本的完整内网包，或在本机用 apt 安装"))
    else:
        out("")
        out("内置离线包目录: 不存在（用的是精简版安装包）")


# ---------------- 4. 工具注册 ----------------
def check_tools():
    section("4. 工具注册")
    try:
        from service import task_service
        reg = task_service.discover()
        fails = task_service.import_failures() if hasattr(task_service, "import_failures") else {}
        out("注册成功: %d 个工具" % len(reg))
        if fails:
            out("加载失败: %d 个" % len(fails))
            for k, v in list(fails.items())[:12]:
                out("  %-26s %s" % (k, v))
            if len(fails) > 12:
                out("  …还有 %d 个" % (len(fails) - 12))
            _issues.append(("%d 个工具因依赖/导入失败没加载" % len(fails),
                            "看上面失败原因，多数是缺依赖；装完依赖重启即可"))
        else:
            out("加载失败: 0")
        for key in ("doc_info_extract", "doc_extract_img"):
            out("  %-18s %s" % (key, "在" if key in reg else "不在！"))
        if len(reg) == 0:
            _issues.append(("一个工具都没注册成功", "看第 3 节依赖；多半是 python-docx/openpyxl 没装上"))
        return reg
    except Exception as e:
        import traceback
        out("工具注册检查异常: %s" % e)
        out(traceback.format_exc())
        _issues.append(("工具注册检查崩溃", "把本报告发给开发者"))
        return {}


# ---------------- 5. 样例任务 ----------------
def check_sample(reg):
    section("5. 样例任务（程序内直跑）")
    if "doc_info_extract" not in reg:
        out("跳过：人员信息提取工具没加载")
        return
    tmp = tempfile.mkdtemp(prefix="oa_diag_")
    try:
        import docx
        d = os.path.join(tmp, "输入")
        os.makedirs(d, exist_ok=True)
        doc = docx.Document()
        t = doc.add_table(rows=2, cols=2)
        t.cell(0, 0).text = "姓名"
        t.cell(0, 1).text = "张三"
        t.cell(1, 0).text = "身份证号"
        t.cell(1, 1).text = "370102199503120011"
        fp = os.path.join(d, "个人档案（2025年度）.docx")
        doc.save(fp)
        out("样例文件: %s" % fp)

        from service import task_service
        out_dir = os.path.join(tmp, "输出")
        tid = task_service.start("doc_info_extract", [d], out_dir, {})
        t = None
        for _ in range(200):
            t = task_service.get(tid) or {}
            if t.get("status") in ("完成", "失败", "已取消"):
                break
            time.sleep(0.1)
        t = t or {}
        out("状态: %s" % t.get("status"))
        r = t.get("result") or {}
        out("成功=%s 失败=%s 产物=%d" % (r.get("success_count"),
                                      r.get("fail_count"),
                                      len(r.get("output_files") or [])))
        logs = task_service.logs(tid)
        for l in (logs or [])[-6:]:
            out("  " + str(l).strip())
        if t.get("status") != "完成":
            _issues.append(("样例任务没跑完（状态=%s）" % t.get("status"),
                            "把本报告发给开发者"))
        else:
            out("样例任务: 通过")
    except Exception as e:
        import traceback
        out("样例任务异常: %s" % e)
        out(traceback.format_exc())
        _issues.append(("样例任务异常: %s" % e, "把本报告发给开发者"))
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


# ---------------- 6. 服务启动 ----------------
def check_server():
    section("6. HTTP 服务启动")
    port = _free_port()
    env = dict(os.environ)
    env["PYTHONUNBUFFERED"] = "1"
    try:
        p = subprocess.Popen(
            [sys.executable, "main.py", "--port", str(port),
             "--token", "diagtok", "--no-browser", "--host", "127.0.0.1"],
            cwd=HERE, env=env, stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
    except Exception as e:
        out("启动失败: %s" % e)
        _issues.append(("服务进程起不来: %s" % e, "把本报告发给开发者"))
        return

    ok = False
    last_err = ""
    for _ in range(40):
        try:
            r = _http("http://127.0.0.1:%d/api/ping?t=diagtok" % port, timeout=1)
            out("ping: %s" % r.strip())
            ok = True
            break
        except Exception as e:
            last_err = str(e)
            if p.poll() is not None:
                break
            time.sleep(0.25)

    if ok:
        try:
            r = _http("http://127.0.0.1:%d/api/tools?t=diagtok" % port)
            j = json.loads(r)
            out("接口工具数: %d" % len(j.get("tools") or []))
            out("接口失败数: %d" % len(j.get("failed") or {}))
        except Exception as e:
            out("接口检查失败: %s" % e)
        try:
            r = _http("http://127.0.0.1:%d/api/deps?t=diagtok" % port)
            j = json.loads(r)
            out("依赖接口 ok=%s" % j.get("ok"))
        except Exception as e:
            out("依赖接口失败: %s" % e)
    else:
        out("服务没能起来: %s" % last_err)
        code = p.poll()
        out("进程退出码: %s" % code)
        try:
            outtxt = p.stdout.read().decode("utf-8", "replace") if p.stdout else ""
            for line in (outtxt or "").splitlines()[-15:]:
                out("  | " + line)
        except Exception:
            pass
        _issues.append(("HTTP 服务起不来",
                        "把本报告发给开发者；同时确认端口没被其他程序占用"))

    try:
        if p.poll() is None:
            p.terminate()
            p.wait(timeout=5)
    except Exception:
        try:
            p.kill()
        except Exception:
            pass


# ---------------- 7. 最近日志 ----------------
def check_logs():
    section("7. 最近任务日志")
    d = os.path.join(HERE, "logs")
    if not os.path.isdir(d):
        out("还没有 logs 目录（可能一次任务都没跑过）")
        return
    files = sorted(glob.glob(os.path.join(d, "*.log")),
                   key=lambda p: os.path.getmtime(p), reverse=True)[:3]
    if not files:
        out("logs 目录为空")
        return
    for fp in files:
        out("")
        out("文件: %s" % os.path.basename(fp))
        try:
            lines = open(fp, "r", encoding="utf-8", errors="replace").read().splitlines()
            for l in lines[-12:]:
                out("  " + l)
        except Exception as e:
            out("  读取失败: %s" % e)


# ---------------- 8. 结论 ----------------
def conclusion():
    section("8. 结论")
    if not _issues:
        out("本机自检全部通过。")
        out("如果页面上还是用不了：")
        out("  1) 关掉全部浏览器标签，重新运行 start.sh，用新打开的地址")
        out("  2) 确认你打开的是当前这个目录启动的服务（旧目录可能还开着一个）")
        out("  3) 把本报告和页面上的报错截图一起发给开发者")
    else:
        out("发现 %d 个问题：" % len(_issues))
        for i, (t, fix) in enumerate(_issues, 1):
            out("")
            out("%d) %s" % (i, t))
            out("   建议: %s" % fix)


def main():
    out("office办公助手 诊断报告")
    out("生成时间: %s" % time.strftime("%Y-%m-%d %H:%M:%S"))
    check_env()
    check_version()
    check_deps()
    reg = check_tools()
    check_sample(reg)
    check_server()
    check_logs()
    conclusion()

    out("")
    out("=" * 42)
    out("报告结束。请把本文件发给开发者：")
    out("  %s" % os.path.join(HERE, "诊断报告.txt"))

    report = "\n".join(_lines) + "\n"
    dest = os.path.join(HERE, "诊断报告.txt")
    try:
        with open(dest, "w", encoding="utf-8", newline="\n") as f:
            f.write(report)
    except OSError:
        alt = os.path.join(tempfile.gettempdir(), "诊断报告.txt")
        try:
            with open(alt, "w", encoding="utf-8", newline="\n") as f:
                f.write(report)
            print("报告已写入: %s" % alt)
        except OSError:
            print("报告写入失败，请直接复制上面的文字")
    return 1 if _issues else 0


if __name__ == "__main__":
    sys.exit(main())
