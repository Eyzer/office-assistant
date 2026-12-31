#!/bin/sh
# 一键诊断：把环境、依赖、工具注册、样例任务、服务启动、最近日志收进一份报告。
# 用法： sh diagnose.sh
# 结果同时打印到屏幕并保存为同目录下的 诊断报告.txt
DIR=$(cd "$(dirname "$0")" && pwd)
cd "$DIR" || exit 1

PY=""
for c in python3 python3.11 python3.10 python3.9 python3.8 python3.7 python; do
    if command -v "$c" >/dev/null 2>&1; then
        if "$c" -c 'import sys; sys.exit(0 if sys.version_info >= (3, 7) else 1)' 2>/dev/null; then
            PY="$c"
            break
        fi
    fi
done
if [ -z "$PY" ]; then
    echo "找不到 Python 3.7 或更高版本。"
    echo "本机情况: $(uname -a 2>/dev/null)"
    echo "请先装 python3，或把这段输出发给开发者。"
    exit 1
fi

export PYTHONIOENCODING=utf-8
exec "$PY" "$DIR/diagnose_run.py" "$@"
