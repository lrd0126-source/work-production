"""허가된 Windows 개발 PC에서 실행 파일 폴더를 만든다."""
import os,sys,subprocess,shutil
from pathlib import Path
if sys.platform!='win32':raise SystemExit('Windows PC에서 실행해 주세요.')
root=Path(__file__).resolve().parent
subprocess.run([sys.executable,'-m','PyInstaller','--noconfirm','--clean','--windowed','--onedir',
 '--name','사내생산계획자동작성','--hidden-import','pythoncom','--hidden-import','pywintypes',
 '--hidden-import','win32timezone',str(root/'app.pyw')],cwd=root,check=True)
out=root/'dist'/'사내생산계획자동작성'
shutil.copy2(root/'사용안내.txt',out/'사용안내.txt')
archive=shutil.make_archive(str(root/'사내생산계획자동작성_Windows'),'zip',root/'dist','사내생산계획자동작성')
print('실행 파일:',out/'사내생산계획자동작성.exe')
print('배포 파일:',archive)
