"""Shared, local-only runtime probe and explicit per-user skill installation."""
import argparse
import importlib.metadata
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
from datetime import datetime, timezone

from paths import chart_font, office_path

ROOT = Path(__file__).resolve().parents[1]
FILES = (
    'SKILL.md', 'agents/openai.yaml', 'assets/assessment.docx', 'assets/example.json',
    'references/production.md', 'references/rules.md', 'requirements.txt', 'requirements.lock',
    'setup.cmd', 'setup.command', 'scripts/charts.py', 'scripts/paper.py', 'scripts/paths.py',
    'scripts/review.py', 'scripts/revise.py', 'scripts/setup_runtime.py',
)


def probe():
    if sys.version_info < (3, 10) or sys.prefix == sys.base_prefix:
        raise RuntimeError('需要专用 Python 3.10+ 虚拟环境。')
    for item in (ROOT/'requirements.txt').read_text(encoding='utf-8').splitlines():
        if not item.strip() or item.startswith('#'):
            continue
        name, low, high = re.fullmatch(r'([\w-]+)>=([0-9.]+),<(\d+)', item).groups()
        version = importlib.metadata.version(name)
        actual = tuple(int(n) for n in re.match(r'\d+(?:\.\d+)*', version)[0].split('.'))
        if not tuple(map(int, low.split('.'))) <= actual < (int(high),):
            raise RuntimeError(f'{name} {version} 不符合 {item}')
    from docx import Document
    from lxml import etree
    from PIL import Image, ImageFont
    import pymupdf
    if not hasattr(pymupdf, 'open') or not hasattr(ImageFont, 'truetype'):
        raise RuntimeError('PDF 或绘图库不完整。')
    Document(ROOT/'assets/assessment.docx')


def install_skill(destination, upgrade=False):
    # Never recursively copy the source folder: it may contain a user's drafts.
    if destination.resolve() == ROOT:
        return '已在安装目录中'
    if destination.exists() or destination.is_symlink():
        if all((destination/f).is_file() and (destination/f).read_bytes() == (ROOT/f).read_bytes()
               for f in FILES):
            return '已安装相同版本'
        if not upgrade:
            raise RuntimeError(f'已有不同版本，未覆盖。若要安全升级并自动备份，请运行 setup --upgrade：{destination}')
    destination.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=destination.parent) as tmp:
        stage = Path(tmp)/'dufe-course-paper'
        for name in FILES:
            src, dst = ROOT/name, stage/name
            if not src.is_file() or not src.resolve().is_relative_to(ROOT):
                raise RuntimeError('安装包不完整或有外部链接：' + name)
            dst.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(src, dst)
        backup = None
        if destination.exists() or destination.is_symlink():
            stamp = datetime.now(timezone.utc).strftime('%Y%m%dT%H%M%SZ')
            backup = destination.parent.parent / 'skill-backups' / ('dufe-course-paper-' + stamp)
            backup.parent.mkdir(parents=True, exist_ok=True)
            if backup.exists():
                raise RuntimeError('备份目录已存在，未覆盖：' + str(backup))
            destination.rename(backup)
        try:
            stage.rename(destination)
        except Exception:
            if backup and not destination.exists():
                backup.rename(destination)
            raise
    return '已安装' + (f'，旧版本备份到 {backup}' if backup else '')


def office_command(platform):
    if platform == 'win32':
        exe = shutil.which('winget.exe')
        if exe:
            return [exe, 'install', '--id', 'TheDocumentFoundation.LibreOffice', '--exact', '--source', 'winget']
    if platform == 'darwin':
        exe = shutil.which('brew') or next((p for p in ('/opt/homebrew/bin/brew', '/usr/local/bin/brew')
                                             if Path(p).is_file()), None)
        if exe:
            return [exe, 'install', '--cask', 'libreoffice']
    raise RuntimeError('找不到 WinGet/Homebrew；基础环境可用。请自行安装 LibreOffice 或用 Word 更新域。')


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    mode = ap.add_mutually_exclusive_group(required=True)
    for name in ('probe', 'check', 'ensure', 'install', 'upgrade', 'with-office'):
        mode.add_argument('--' + name, action='store_true')
    args = ap.parse_args()
    probe()
    if args.probe:
        return
    if args.install or args.upgrade:
        home = Path(os.environ.get('CODEX_HOME') or Path.home()/'.codex').expanduser()
        if not home.is_absolute():
            raise RuntimeError('CODEX_HOME 必须是绝对路径')
        target = home/'skills'/'dufe-course-paper'
        print(install_skill(target, args.upgrade) + '：' + str(target))
        print('新开会话，使用 $dufe-course-paper。')
    print('Python:', sys.executable)
    print('DOCX: OK')
    print('图表字体:', chart_font() or '未发现；请将 DUFE_FONT 指向已授权的中文字体文件')
    office = office_path()
    request_office = args.with_office
    if ((args.install or args.upgrade) and not office and os.environ.get('DUFE_INTERACTIVE') == '1'
            and sys.stdin.isatty()):
        try:
            office_command(sys.platform)
        except RuntimeError as exc:
            print(exc)
        else:
            try:
                answer = input('需要通过系统包管理器安装 LibreOffice 以自动预排 PDF 吗？[y/N] ')
                request_office = answer.strip().lower() in ('y', 'yes')
            except EOFError:
                pass
    if request_office and not office:
        command = office_command(sys.platform)
        print('正在请求安装 LibreOffice；如有许可或管理员提示，由本人确认。', flush=True)
        subprocess.run(command, check=True)
        office = office_path()
        if not office:
            raise RuntimeError('安装后仍未找到 LibreOffice，请重开终端检查或设置 DUFE_SOFFICE。')
    print('LibreOffice:', office or '未发现。可写 Word；自动预排需另选 --with-office。')


if __name__ == '__main__':
    try:
        main()
    except (ImportError, importlib.metadata.PackageNotFoundError, OSError, RuntimeError,
            subprocess.CalledProcessError) as exc:
        if '--probe' not in sys.argv:
            print('检查未通过：', exc, file=sys.stderr)
        sys.exit(2)
