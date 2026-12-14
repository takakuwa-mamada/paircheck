import io
import unittest
import openpyxl
from engine import amount, extract, read_table, reconcile
from reports import report, sample_files, sample_result


def table(rows, encoding='utf-8-sig'):
    return extract(read_table('test.csv', ('番号,額,名義\n'+rows).encode(encoding)), '番号','額','名義')


class PairCheckTests(unittest.TestCase):
    def test_equal_totals_with_four_problems(self):
        d = sample_result(sample_files())
        self.assertEqual(d['totals'],[741400,741400])
        self.assertEqual(d['counts'], [12,13])
        self.assertEqual(d['gap'],0)
        self.assertEqual(d['pending'],4)
        self.assertEqual([x['status'] for x in d['items'][:4]],['不足','超過','入金未確認','請求なし'])
        self.assertEqual([x['diff'] for x in d['items'][:4]],[-330,330,None,None])
        self.assertEqual(len(d['items']),13)

    def test_cp932_and_normalization(self):
        d=reconcile(table(' ００１ ,１００円,営業','cp932'),table('001,100,部門'))
        self.assertEqual(d['pending'],0)
        self.assertEqual(d['items'][0]['key'],'001')

    def test_preserve_leading_zero_and_case(self):
        self.assertEqual(reconcile(table('001,11\na,1'),table('1,11\nA,1'))['pending'],4)

    def test_split(self):
        d=reconcile(table('P,120000'),table('P,50000\nP,70000'))
        self.assertEqual(d['pending'],0)
        self.assertEqual(d['items'][0]['b'],120000)

    def test_zero_and_empty_are_different(self):
        d=reconcile(table('A,0\nB,'),table('A,0\nB,0'))
        self.assertEqual(d['invalid'],[1,0])
        self.assertIsNone(d['gap'])
        self.assertEqual(d['items'][0]['reason'],'金額不明')
        self.assertEqual(d['items'][1]['status'],'一致')

    def test_missing_ids_never_match(self):
        d=reconcile(table(',100'),table(',100'))
        self.assertEqual(d['pending'],2)
        self.assertTrue(all(x['status']=='番号不明' for x in d['items']))

    def test_duplicate_invoice_is_flagged_even_if_sum_matches(self):
        d=reconcile(table('P,50\nP,50'),table('P,100'))
        self.assertEqual(d['items'][0]['status'],'請求重複')
        self.assertIsNone(d['items'][0]['diff'])

    def test_reject_ambiguous_values(self):
        for v in ['1,3','3.14','-9','1e3','1 0','abc','1234567890123','']:
            self.assertIsNone(amount(v),v)
        self.assertEqual(amount('￥１２，３４０円'),12340)

    def test_bad_rows(self):
        for data in ['id,id\n1,2', 'id,amount\n1,2,3','id,amount\n','']:
            with self.assertRaises(ValueError):
                read_table('test.csv',data.encode())

    def test_excel_formula_is_never_evaluated(self):
        b=openpyxl.Workbook()
        b.active.append(['x','y'])
        b.active.append([1,'=1+1'])
        out=io.BytesIO()
        b.save(out)
        with self.assertRaises(ValueError):
            read_table('book.xlsx',out.getvalue())

    def test_excel_text_is_literal(self):
        data=reconcile(table('=1+1,3,https://example.com'),table('=1+1,3,x'))
        b=openpyxl.load_workbook(io.BytesIO(report(data)))
        self.assertEqual(b['全件']['A4'].data_type,'s')
        self.assertIsNone(b['請求元データ']['D4'].hyperlink)
        b.close()

    def test_workbook_roundtrip(self):
        b=openpyxl.load_workbook(io.BytesIO(report(sample_result(sample_files()))))
        self.assertEqual(b.sheetnames,['サマリー','要確認','全件','請求元データ','入金元データ'])
        self.assertEqual(b['要確認'].max_row,7)
        self.assertEqual(b['要確認']['F4'].value,-330)
        self.assertEqual(b['サマリー']['C6'].value,0)
        self.assertEqual(b['全件'].max_row,16)
        self.assertEqual(b['入金元データ'].max_row,16)
        b.close()

    def test_original_row_numbers(self):
        rows=table('AA,10\n\nBB,20')
        self.assertEqual([x['line'] for x in rows],[2,4])


if __name__ == '__main__':
    unittest.main()
