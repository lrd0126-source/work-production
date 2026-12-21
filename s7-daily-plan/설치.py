"""Run once with the same Python that launches S7_실행.pyw."""
import subprocess
import sys
from pathlib import Path

if __name__=='__main__':
    print('S7 프로그램의 Excel 및 화면 읽기 모듈을 설치합니다.')
    print('회사에서 패키지 설치가 제한되어 있으면 담당자에게 설치를 요청하세요.')
    result=subprocess.run([sys.executable,'-m','pip','install','--user','-r',str(Path(__file__).with_name('requirements.txt'))])
    print('설치 완료. S7_실행.pyw를 실행하세요.' if result.returncode==0 else '설치 실패. 위 메시지를 확인하세요.')
    input('Enter 키를 누르면 닫힙니다.')
