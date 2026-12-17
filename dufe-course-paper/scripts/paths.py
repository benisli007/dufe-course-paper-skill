"""Locate optional local tools without changing PATH, registry or font settings."""
import os
from pathlib import Path
import shutil
import sys


def first_file(candidates):
    for item in candidates:
        if item and Path(item).is_file():
            return str(Path(item).absolute())
    return None


def office_candidates(platform, env):
    yield env.get('DUFE_SOFFICE')
    if platform == 'win32':
        for key in ('ProgramW6432', 'ProgramFiles', 'ProgramFiles(x86)', 'LOCALAPPDATA'):
            if not env.get(key):
                continue
            base = Path(env[key])
            if key == 'LOCALAPPDATA':
                base = base / 'Programs'
            for name in ('soffice.com', 'soffice.exe'):
                yield base / 'LibreOffice' / 'program' / name
    elif platform == 'darwin':
        for base in (Path('/Applications'), Path.home() / 'Applications'):
            yield base / 'LibreOffice.app/Contents/MacOS/soffice'


def office_path():
    return (first_file(office_candidates(sys.platform, os.environ)) or
            shutil.which('soffice') or shutil.which('libreoffice'))


def font_candidates(platform, env):
    yield env.get('DUFE_FONT')
    if platform == 'win32':
        dirs = [Path(env.get('WINDIR') or env.get('SystemRoot') or 'C:/Windows') / 'Fonts']
        if env.get('LOCALAPPDATA'):
            dirs.append(Path(env['LOCALAPPDATA']) / 'Microsoft/Windows/Fonts')
        for name in ('simsun.ttc', 'simsun.ttf', 'NotoSerifCJKsc-Regular.otf', 'NotoSerifCJK-Regular.ttc'):
            for folder in dirs:
                yield folder / name
    elif platform == 'darwin':
        yield '/Library/Fonts/simsun.ttc'
        yield '/System/Library/Fonts/Supplemental/Songti.ttc'
    yield '/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc'


def chart_font():
    return first_file(font_candidates(sys.platform, os.environ))
