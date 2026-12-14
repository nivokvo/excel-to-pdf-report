import os, sys, unittest
import pandas as pd
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import report


class T(unittest.TestCase):
    def test_columns_by_alias(self):
        m = report.map_columns(["Дата продажи", "Номенклатура", "Кол-во", "Сумма, BYN"])
        self.assertEqual(m, {"date": "Дата продажи", "product": "Номенклатура", "qty": "Кол-во", "amount": "Сумма, BYN"})

    def test_clean_drops_and_reports(self):
        df = pd.DataFrame({"date": ["01.12.2026", "01.12.2026", "31.02.2026", "02.12.2026"],
                           "amount": ["1 200,50", "1 200,50", "5", ""], "source": "a"})
        p = []
        out = report.clean(df, p)
        self.assertEqual(list(out.amount), [1200.5])
        self.assertEqual(len(p), 3)  # дата, сумма, дубль


if __name__ == "__main__":
    unittest.main()
