import os
from pathlib import Path

NAME = '주간,월간 운영계획 3월4주차.xlsx'
FOLDER = '세탁기주간운영'
CACHE = Path(os.getenv('LOCALAPPDATA') or Path.home()) / 'WasherPlan' / 'reference.txt'

def desktops():
    if os.name == 'nt':
        try:
            import winreg
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r'Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders') as key:
                yield Path(os.path.expandvars(winreg.QueryValueEx(key, 'Desktop')[0]))
        except OSError:
            pass
    yield Path.home() / 'Desktop'
    for var in ('OneDrive', 'OneDriveCommercial', 'OneDriveConsumer'):
        if os.getenv(var):
            yield Path(os.environ[var]) / 'Desktop'

def remember(path):
    try:
        CACHE.parent.mkdir(parents=True, exist_ok=True)
        CACHE.write_text(str(path), encoding='utf-8')
    except OSError:
        pass

def locate(base, source=''):
    roots = [desk / '필수파일' for desk in desktops()]
    for p in [base] + ([Path(source).parent] if source else []):
        roots.extend(a for a in (p, *p.parents) if a.name == '필수파일')
        roots.extend([p.parent, p.parent.parent, p])
    for root in dict.fromkeys(roots):
        folder = root / FOLDER
        exact = folder / NAME
        try:
            if exact.is_file():
                return str(exact)
            matches = [f for f in folder.glob('*.xlsx') if f.name.replace(' ', '') == NAME.replace(' ', '') and f.is_file()]
            if len(matches) == 1:
                return str(matches[0])
        except OSError:
            continue
    try:
        saved = Path(CACHE.read_text(encoding='utf-8').strip())
        if saved.is_file():
            return str(saved)
    except (OSError, ValueError, UnicodeError):
        pass
    return ''
