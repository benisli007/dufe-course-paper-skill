#!/bin/bash
# macOS: double-click to install. With --ensure, only prepare the per-user runtime.
set -euo pipefail
umask 077
here=$(cd "$(dirname "$0")" && pwd -P)
root=${DUFE_HOME:-"$HOME/.local/share/dufe-course-paper"}
py="$root/venv/bin/python"
mode=${1:---install}
export DUFE_INTERACTIVE=0
if [[ $# -eq 0 && -t 0 ]]; then export DUFE_INTERACTIVE=1; fi
case "$mode" in --install|--upgrade|--ensure|--check|--with-office) ;; *) echo 'Use --install, --upgrade, --ensure, --check or --with-office.' >&2; exit 2;; esac
if [[ "$root" != /* ]]; then echo 'DUFE_HOME must be an absolute path.' >&2; exit 2; fi
run() { "$py" -E -s -B -X utf8 "$here/scripts/setup_runtime.py" "$1"; }
if [[ "$mode" == --check ]]; then
    [[ -x "$py" ]] || { echo '未准备环境。运行 setup.command --ensure。' >&2; exit 2; }
    run --check
    exit 0
fi
if [[ -x "$py" ]] && run --probe; then
    run "$mode"
    exit 0
fi
if [[ -e "$root/venv" && ! -x "$py" ]]; then
    echo "原环境不完整，未覆盖。请先备份或重命名 $root/venv" >&2; exit 2
fi
mkdir -p "$root"
uv=$(command -v uv || true)
if [[ -z "$uv" ]]; then
    for exe in "$HOME/.local/bin/uv" /opt/homebrew/bin/uv /usr/local/bin/uv; do
        if [[ -x "$exe" ]]; then uv=$exe; break; fi
    done
fi
if [[ -z "$uv" ]]; then
    case "$(uname -s)-$(uname -m)" in
        Darwin-arm64) arch=aarch64; sha=9e859ab62a9ad9a37ad8f33bb6982fd1529f1d6cd166355b77eb30fec703a5e5 ;;
        Darwin-x86_64) arch=x86_64; sha=3d03adbdd9f943190a6cc21042396d084f5389a2f2fdeea947616ed8f39d90f5 ;;
        *) echo '此平台请先安装 uv。' >&2; exit 2;;
    esac
    name="uv-$arch-apple-darwin"
    tmp=$(mktemp -d "$root/bootstrap.XXXXXXXX")
    trap 'rm -rf -- "$tmp"' EXIT
    echo '未找到 uv，正在从官方发布页下载并核对 SHA-256…'
    /usr/bin/curl --proto '=https' --proto-redir '=https' --fail --show-error --location --retry 2 --max-time 240 \
        "https://github.com/astral-sh/uv/releases/download/0.13.13/$name.tar.gz" -o "$tmp/uv.tar.gz"
    actual=$(/usr/bin/shasum -a 256 "$tmp/uv.tar.gz" | awk '{print $1}')
    [[ "$actual" == "$sha" ]] || { echo '下载摘要不符，已停止。' >&2; exit 2; }
    /usr/bin/tar -xzf "$tmp/uv.tar.gz" -C "$tmp" "$name/uv"
    uv="$tmp/$name/uv"
fi
if [[ ! -x "$py" ]]; then
    echo '正在准备专用 Python 3.12 环境…'
    "$uv" venv --no-project --no-config --python 3.12 "$root/venv"
fi
"$uv" pip install --no-config --python "$py" --only-binary :all: --require-hashes -r "$here/requirements.lock"
run "$mode"
