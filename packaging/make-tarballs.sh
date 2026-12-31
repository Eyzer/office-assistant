#!/bin/sh
# 打三个分发包：
#   office-assistant-linux-<ver>.tar.gz            只含程序
#   office-assistant-intranet-aarch64-<ver>.tar.gz 程序 + py3.7~3.11 aarch64 的 wheel
#   office-assistant-intranet-x86_64-<ver>.tar.gz  程序 + py3.7~3.11 x86_64 的 wheel
#
# 用法：sh packaging/make-tarballs.sh [输出目录]
set -e

DIR=$(cd "$(dirname "$0")/.." && pwd)
OUT=${1:-$(cd "$DIR/.." && pwd)}
VER=$(sed -n 's/^VERSION = "\(.*\)"/\1/p' "$DIR/version.py")
NAME=office-assistant
STAGE=$(mktemp -d)
trap 'rm -rf "$STAGE"' EXIT

echo "版本 $VER，输出到 $OUT"

# ---------- 1. 拷程序，剔掉不该进包的东西 ----------
copy_app() {
    dst=$1
    rm -rf "$dst"
    mkdir -p "$dst"
    ( cd "$DIR" && tar -cf - \
        --exclude='.git' \
        --exclude='__pycache__' \
        --exclude='*.pyc' \
        --exclude='vendor/*' \
        --exclude='logs/*' \
        --exclude='output/*' \
        --exclude='uploads/*' \
        --exclude='offline-deps/wheels/*' \
        . ) | ( cd "$dst" && tar -xf - )
    # 空目录占位，程序运行时要用
    mkdir -p "$dst/vendor" "$dst/logs" "$dst/output" "$dst/uploads"
    cp "$DIR/vendor/README.txt" "$dst/vendor/" 2>/dev/null || true
    cp "$DIR/offline-deps/wheels/.gitkeep" "$dst/offline-deps/wheels/" 2>/dev/null || true
}

# .sh / .py 必须是 LF，.bat 必须是 CRLF，否则对端跑不起来
fix_eol() {
    root=$1
    find "$root" -type f \( -name '*.sh' -o -name '*.py' -o -name '*.md' \) -print0 |
        while IFS= read -r -d '' f; do
            if grep -q "$(printf '\r')" "$f" 2>/dev/null; then
                sed -i 's/\r$//' "$f"
            fi
        done
    chmod +x "$root/start.sh" "$root/check.sh" "$root/diagnose.sh" \
        "$root/offline-deps/install-deps.py" 2>/dev/null || true
}

pack() {
    target=$1
    file=$2
    rm -rf "$STAGE/$NAME"
    copy_app "$STAGE/$NAME"
    if [ -n "$target" ]; then
        # 纯 Python 的 wheel 所有平台共用
        cp -r "$DIR/offline-deps/wheels/common" "$STAGE/$NAME/offline-deps/wheels/"
        for d in "$DIR/offline-deps/wheels/"*/; do
            [ -d "$d" ] || continue
            base=$(basename "$d")
            # 只放目标架构；pyXX-<arch> 里 arch 不匹配的不要
            case $base in
                *"$target") cp -r "$d" "$STAGE/$NAME/offline-deps/wheels/" ;;
            esac
        done
    fi
    fix_eol "$STAGE/$NAME"
    ( cd "$STAGE" && tar -czf "$OUT/$file" "$NAME" )
    printf '  %-52s %s\n' "$file" "$(du -h "$OUT/$file" | cut -f1)"
}

pack ""       "$NAME-linux-$VER.tar.gz"
pack aarch64  "$NAME-intranet-aarch64-$VER.tar.gz"
pack x86_64   "$NAME-intranet-x86_64-$VER.tar.gz"

echo "完成："
ls -lh "$OUT"/$NAME-*.tar.gz
