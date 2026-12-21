"""실행 정지 신호 (v1.0.61).

화면의 '실행 정지' 버튼을 누르면 request()가 불리고,
자료 받기·계획작성 코드는 기다리는 틈마다(nap) 이 신호를 확인해서 Stopped를 냅니다.
- ERP·네이트온: 지금 하던 클릭 하나를 마치고 바로 멈춥니다.
- 계획작성(Excel): 다음 단계로 넘어가기 직전에 멈추고, Excel은 저장하지 않고 정리해서 닫습니다.
"""
import threading
import time

_event = threading.Event()


class Stopped(BaseException):
    """사용자가 실행 정지를 눌렀습니다. paths에는 그때까지 받은 파일이 들어갑니다.
    일반 오류 처리(except Exception)에 걸려 무시되지 않도록 BaseException을 씁니다."""
    paths = {}

    def __init__(self, message='실행 정지를 눌러 작업을 멈췄습니다.'):
        super().__init__(message)


def reset():
    _event.clear()


def request():
    _event.set()


def requested():
    return _event.is_set()


def check():
    if _event.is_set():
        raise Stopped()


def nap(seconds):
    """time.sleep 대신 씁니다. 자기 전과 깬 뒤에 정지 신호를 확인합니다."""
    check()
    time.sleep(seconds)
    check()
