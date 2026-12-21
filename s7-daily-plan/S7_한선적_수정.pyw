from pathlib import Path
import os, tempfile
from tkinter import Tk, messagebox, filedialog

def patch(folder):
    path = folder / 'core.py'
    data = path.read_bytes()
    old = "memo.startswith(('서','베','필'))".encode()
    new = "memo.startswith(('서','베','필','한'))".encode()
    if new in data and old not in data:
        return '이미 적용되어 있습니다.'
    if data.count(old)!=1 or b'def build(' not in data or b'arrival_date(k, previous_date)' not in data:
        raise ValueError('지원하는 S7 core.py가 아닙니다. 파일을 변경하지 않았습니다.')
    updated = data.replace(old,new)
    compile(updated,str(path),'exec')
    backup = folder / 'core.py.before_han.bak'
    if backup.exists():
        if backup.read_bytes()!=data:
            raise ValueError('다른 백업이 이미 있습니다. 기존 백업을 별도로 보관한 뒤 다시 시도하세요.')
    else:
        with backup.open('xb') as f:
            f.write(data)
    with tempfile.NamedTemporaryFile(dir=folder,delete=False) as f:
        temp=Path(f.name)
        f.write(updated)
    try:
        if path.read_bytes()!=data:
            raise ValueError('파일이 변경되었습니다. 다시 시도하세요.')
        os.replace(temp,path)
    finally:
        temp.unlink(missing_ok=True)
    return '한 선적 입고일 수정 완료! 기존 S7을 다시 실행하세요.\n백업: '+str(backup)

if __name__=='__main__':
    root=Tk()
    root.withdraw()
    folder=Path(__file__).resolve().parent
    if not (folder/'core.py').is_file():
        choice=filedialog.askdirectory(title='기존 S7_Automation 폴더 선택 (core.py가 있는 곳)',mustexist=True)
        if not choice:
            raise SystemExit
        folder=Path(choice)
    try:
        messagebox.showinfo('S7 입고일 패치 1.0.67',patch(folder))
    except Exception as err:
        messagebox.showerror('S7 패치 오류',str(err))
