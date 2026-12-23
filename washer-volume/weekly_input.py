"""원본 계획서의 값만 결과용 통합문서에 반영한다."""


def find_sheet(book, name):
    for sheet in book.Worksheets:
        if sheet.Name.strip().casefold() == name.casefold():
            return sheet
    raise ValueError(f'{name} 시트가 없습니다.')


def import_plan(excel, path, target):
    book = excel.Workbooks.Open(str(path), UpdateLinks=0, ReadOnly=True,
                                IgnoreReadOnlyRecommended=True)
    try:
        sheets = list(book.Worksheets)
        sheet = sheets[0] if len(sheets) == 1 else find_sheet(book, 'Week_Plan_List')
        last = sheet.Cells(sheet.Rows.Count, 2).End(-4162).Row
        if last < 3:
            raise ValueError('원본 계획서에 품번이 없습니다.')
        values = sheet.Range(f'A1:S{last}').Value2
        if str(values[0][1]).strip() != '품번' or not all(values[1][2:5]):
            raise ValueError('Week_Plan_List의 B1 품번과 C2~E2 주차를 확인하세요.')
        if any(str(v).lstrip().startswith('=') for row in values for v in row if isinstance(v, str)):
            raise ValueError('원본 계획서에 수식으로 해석될 수 있는 텍스트가 있습니다.')
    finally:
        book.Close(SaveChanges=False)
    previous = target.UsedRange.Row + target.UsedRange.Rows.Count - 1
    if previous >= 3:
        target.Range(f'A3:S{previous}').ClearContents()
    # A/B 및 O~S는 양식에서 1~2행 병합 셀이다.
    for col in 'ABOPQRS':
        target.Range(col+'1').Value2 = values[0][ord(col)-65]
    target.Range('C1:N2').Value2 = tuple(row[2:14] for row in values[:2])
    target.Range(f'A3:S{last}').Value2 = values[2:]
    return values
