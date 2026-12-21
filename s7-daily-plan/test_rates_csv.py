import tempfile
import unittest
from pathlib import Path
from excel_io import rates_csv


class RatesCsvTests(unittest.TestCase):
    def read_bytes(self, data):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / '발주비율.csv'
            path.write_bytes(data)
            try:
                return rates_csv(path)
            finally:
                self.assertEqual(path.read_bytes(), data)

    def test_supported_encodings_and_duplicate_policy(self):
        text = 'P/NO,발주비율\r\nABC,25%\r\n한글품번,0.5\r\nABC,99%\r\n'
        for encoding in ('utf-8', 'utf-8-sig', 'cp949', 'euc-kr', 'utf-16'):
            with self.subTest(encoding=encoding):
                self.assertEqual(self.read_bytes(text.encode(encoding)), {'ABC': .25, '한글품번': .5})

    def test_invalid_input_is_not_silently_accepted(self):
        for data in (b'\xff', b'', b'wrong,header\nABC,1', 'P/NO,발주비율\n'.encode(), 'P/NO,발주비율\nABC,오류'.encode('cp949')):
            with self.subTest(data=data):
                with self.assertRaises(ValueError):
                    self.read_bytes(data)


if __name__ == '__main__':
    unittest.main()
