"""Run receipt deduction before the existing S7 workbook writer."""
import re
from datetime import timedelta
from pathlib import Path

from path_auto import file_date, known_folder, files_in


def original_pattern(today):
    expected = today - timedelta(days=1)
    return re.compile(rf'(?:{expected:%m%d}|{expected:%y%m%d}|{expected:%Y%m%d})s7\.xlsx', re.I)


def in_result_folder(path):
    return path.parent == known_folder('Downloads').resolve() or any(
        folder.name.startswith('S7_차감') for folder in path.parents
    )


def discover_original(today, *folders):
    pattern = original_pattern(today)
    matches = [
        (rank, str(path))
        for path, rank in files_in(folders)
        if pattern.fullmatch(path.name) and not in_result_folder(path.resolve())
    ]
    return min(matches)[1] if matches else ''


def validate_receipt_inputs(current, previous_path, receipt, today, previous_date):
    original = Path(previous_path).resolve()
    expected = today - timedelta(days=1)
    if previous_date != expected or not original_pattern(today).fullmatch(original.name):
        raise ValueError(f'입고 차감에는 {expected:%m%d}s7.xlsx 전날 원본 계획서를 선택하세요.')
    if in_result_folder(original):
        raise ValueError('전날 계획서에 차감 결과 폴더나 다운로드 폴더의 파일을 선택했습니다. 원본 계획서 폴더에서 선택하세요.')
    if file_date(current, today) != today:
        raise ValueError('오늘 PLAN_LIST 원본 파일명의 날짜가 작성일과 다릅니다.')
    if not receipt or not Path(receipt).is_file():
        raise ValueError('ERP에서 오늘 Stk_In_List를 다운로드한 뒤 ERP 입고 목록에 선택하세요.')
    receipt = Path(receipt).resolve()
    if receipt in {original, Path(current).resolve()}:
        raise ValueError('ERP 입고 목록은 S7 계획서와 다른 파일이어야 합니다.')
    return receipt


def write_plan(args, sources, receipt, progress):
    from excel_io import run

    if receipt is not None:
        try:
            from s7_deduct import RESULT_FOLDER, run_and_save
        except ImportError as exc:
            raise ValueError('설치.py를 실행해 입고 차감에 필요한 Excel 읽기 모듈을 설치하세요.') from exc
        progress('전날 S7 원본 계획서에서 ERP 입고량을 차감하는 중…')
        try:
            deducted, (_, amount, _) = run_and_save(
                Path(args[1]), receipt, 'plan', known_folder('Downloads') / RESULT_FOLDER
            )
        except ImportError as exc:
            raise ValueError('설치.py를 실행해 ERP 입고 목록을 읽는 모듈을 설치하세요.') from exc
        progress(f'입고량 {amount:,}EA 차감 완료. 차감본으로 오늘 S7 계획을 작성합니다.')
        args = (args[0], str(deducted), *args[2:])
    return run(*args, sources=sources, progress=progress)
