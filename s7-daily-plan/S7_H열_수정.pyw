"""Update only the H-column Excel formulas (place beside excel_io.py)."""
from pathlib import Path
from tkinter import Tk, messagebox
import io
import tokenize

def patch(path):
    raw = path.read_bytes()
    encoding, _ = tokenize.detect_encoding(io.BytesIO(raw).readline)
    source = raw.decode(encoding)
    replacements = (
        ('+SUM(W{a}:W{b})+I{row}', '+SUM(W{a}:W{b})+SUM(I{row})'),
        ('=H{row-1}+I{row}-IF(', '=H{row-1}+SUM(I{row})-IF('),
    )
    for old, new in replacements:
        if source.count(old) == 1:
            source = source.replace(old, new)
        elif source.count(new) != 1:
            raise ValueError('현재 excel_io.py의 재고 수식이 예상과 달라 수정하지 않았습니다.')
    marker = '''                raise ValueError(f"재고 검산 불일치: H{r['row']}, 예상 {expected}, Excel {v[0]}")'''
    diagnostic = """                row = r['row']
                entry = r.get('entry') or {}
                h = out.Cells(row, 8)
                refs = (f"X{row}={out.Cells(row, 24).Text}" if row in bounds else
                        f"H{row-1}={out.Cells(row-1, 8).Text}, G{row-1}={out.Cells(row-1, 7).Text}")
                raise ValueError(f"재고 검산 불일치: H{row}={h.Text}, 예상 {expected}, 품번 {r['v'][4]}\\n"
                                 f"수식: {h.Formula}\\n{refs}, I{row}={r['v'][8]!r}\\n"
                                 f"오늘 원본 행: {r.get('source')}, 전날 이관 행: {entry.get('source')}")"""
    if marker in source:
        newline = '\r\n' if '\r\n' in source else '\n'
        source = source.replace(marker, diagnostic.replace('\n', newline), 1)
    payload = source.encode(encoding)
    if payload == raw:
        return False
    compile(payload, str(path), 'exec')
    backup = path.with_name(path.name + '.before_h65.bak')
    if not backup.exists():
        backup.write_bytes(raw)
    temp = path.with_name(path.name + '.h65.tmp')
    temp.write_bytes(payload)
    temp.replace(path)
    return True

if __name__ == '__main__':
    root = Tk()
    root.withdraw()
    try:
        modified = patch(Path(__file__).resolve().with_name('excel_io.py'))
        messagebox.showinfo('S7 재고 수식', 'H열 수식을 수정했습니다. S7 프로그램을 다시 실행하세요.' if modified else '이미 적용되어 있습니다.')
    except Exception as exc:
        messagebox.showerror('S7 재고 수식', str(exc))
    finally:
        root.destroy()
