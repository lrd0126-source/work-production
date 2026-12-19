# 사내생산계획 자동작성 v4.1

잠만보 복사오류개선판. 부족일 정렬, 재고 계산, 완료량 차감 및 부족 표시 자동화를 수행합니다.

## 실행

1. Windows 10/11, 데스크톱 Excel, Python 환경을 준비합니다.
2. 이 폴더의 파일을 함께 내려받고 `py -m pip install pywin32`를 실행합니다.
3. `app.pyw`를 실행하고 원본 생산계획 및 S2 파일을 선택합니다.
4. 완료량 차감 전 원본을 사용하고 결과 파일을 검토합니다.

EXE 제작은 Windows에서 `requirements-build.txt`의 의존성을 설치한 뒤 `build_windows.py`를 실행합니다.

[기존 사용 안내 및 변경 이력](사용안내.txt) · [AI 유지보수 지침](AGENTS.md)

## 확인

Python 문법 검사와 `python -m unittest discover -v` 실행 결과 18개 테스트 통과. Windows Excel 실구동은 별도 검증이 필요합니다.
