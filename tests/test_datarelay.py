import csv
import hashlib
import io
import json
import subprocess
import sys
import tempfile
import unittest
from datetime import date,datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook

from datarelay.core import (
    DataError, ingest, normalize_date, normalize_money, normalize_quantity,
    resolve_headers, summarize,
)
from datarelay.output import export_all

HEAD=['record_id','sale_date','product','quantity','unit_price','discount','currency']


class DataRelayTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory()
        self.root=Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def csv_input(self,rows,headers=HEAD,name='input.csv'):
        path=self.root/name
        with path.open('w',encoding='utf-8-sig',newline='') as f:
            w=csv.writer(f);w.writerow(headers);w.writerows(rows)
        return path

    def row(self,id='R-01',d='2026-01-05',product='Coffee',q='2',price='Rp 12.500',disc='1000',currency='IDR'):
        return [id,d,product,q,price,disc,currency]

    def test_idr_normalization(self):
        for raw,expected in [('Rp 12.500',12500),('IDR 1,200.00',1200),('12.345,00',12345),('2000',2000),('123,00',123),('123.00',123),(12.0,12),(0,0)]:
            self.assertEqual(normalize_money(raw),expected,raw)
        for raw in ['1,23','1.23','12,34,567','0.01','-500','1e3','Rp 1.234,50','USD 200',True,float('nan'),float('inf'),'999999999999']:
            with self.assertRaises(DataError,msg=str(raw)):normalize_money(raw)
        self.assertEqual(normalize_money('',default=0),0)

    def test_dates_are_explicit_and_calendar_valid(self):
        self.assertEqual(normalize_date('2024-02-29'),date(2024,2,29))
        self.assertEqual(normalize_date('02/03/2026','dmy'),date(2026,3,2))
        self.assertEqual(normalize_date('02/03/2026','mdy'),date(2026,2,3))
        self.assertEqual(normalize_date(datetime(2026,1,2)),date(2026,1,2))
        for raw in ['31/02/2026','2025-02-29','02/03/2026','2026-1-2',datetime(2026,1,2,1)]:
            with self.assertRaises(DataError):normalize_date(raw)

    def test_quantity_and_header_validation(self):
        self.assertEqual(normalize_quantity(2.0),2)
        for raw in [True,0,-1,'2.5','1,000','1e2','100001']:
            with self.assertRaises(DataError):normalize_quantity(raw)
        mapped=resolve_headers(['ID Transaksi','Tanggal','Produk','Jumlah','Harga Satuan','Diskon'])
        self.assertEqual(mapped['record_id'],0)
        for headers in [['record_id','sale_date','product','quantity'],HEAD+['id_transaksi'],HEAD+['record_id'],HEAD+['']]:
            with self.assertRaises(DataError):resolve_headers(headers)

    def test_duplicate_occurrences_never_counted(self):
        path=self.csv_input([self.row('ABC'),self.row('abc',q='bad'),self.row('XYZ'),self.row('ABC',d='2026-01-06')])
        result=ingest(path)
        self.assertEqual(len(result.records),4)
        self.assertEqual(len(result.accepted),1)
        self.assertEqual(len(result.review),3)
        self.assertTrue(all('duplicate record_id' in ' '.join(r.issues) for r in result.review))
        self.assertEqual(summarize(result)['totals']['net'],24000)

    def test_no_guessing_discounts_currency_and_width(self):
        rows=[self.row('A',disc='30000'),self.row('B',currency='USD'),self.row('C',price='bad'),
              self.row('D')[:-1],self.row('E')+['extra'],['']*7,self.row('F',q='bad')]
        result=ingest(self.csv_input(rows))
        self.assertEqual(len(result.accepted),0)
        self.assertEqual(len(result.review),7)
        self.assertIn('discount: exceeds gross sales',result.records[0].issues)
        self.assertIn('blank source row',result.records[5].issues)
        summary=summarize(result);self.assertIsNone(summary['period_start']);self.assertEqual(summary['totals']['net'],0)

    def test_exact_summary_week_month_boundaries(self):
        r=ingest(self.csv_input([self.row('A','2025-12-28',q='1',price='1000',disc='0'),
                                  self.row('B','2025-12-29',q='2',price='2000',disc='500'),
                                  self.row('C','2026-01-01',q='3',price='2500',disc='0'),
                                  self.row('D','2026-01-04',q='1',price='3000',disc='0'),
                                  self.row('E','2026-01-05',q='1',price='500',disc='0')]))
        s=summarize(r)
        self.assertEqual(s['totals'],{'records':5,'units':8,'gross':16000,'discount':500,'net':15500})
        self.assertEqual([x['key'] for x in s['groups']['weekly']],['2025-12-22','2025-12-29','2026-01-05'])
        self.assertEqual([x['net'] for x in s['groups']['monthly']],[4500,11000])
        for key,group in s['groups'].items():
            self.assertEqual(sum(x['net'] for x in group),s['totals']['net'],key)
            self.assertEqual(sum(x['records'] for x in group),5,key)

    def test_xlsx_sheet_and_formula_rejection(self):
        book=Workbook();ws=book.active;ws.title='Sales';ws.append(HEAD)
        ws.append(['X1',date(2026,1,1),'Coffee',2,12500,1000,'IDR'])
        ws.append(['X2',date(2026,1,1),'Coffee',2,'=1000+1',0,'IDR'])
        book.create_sheet('Notes');path=self.root/'input.xlsx';book.save(path)
        with self.assertRaises(DataError):ingest(path)
        with self.assertRaises(DataError):ingest(path,sheet='missing')
        r=ingest(path,sheet='Sales')
        self.assertEqual(len(r.accepted),1)
        self.assertEqual(r.accepted[0].normalized['sale_date'],date(2026,1,1))
        self.assertIn('unit_price: formula or expression not accepted',r.review[0].issues)

    def test_output_is_editable_and_audit_preserves_extra(self):
        headers=HEAD+['custom']
        rows=[self.row('A',product='<script>alert(1)</script>')+['=HYPERLINK("fake")'],self.row('B')+['demo','extra source field']]
        source=self.csv_input(rows,headers)
        result=ingest(source);summary=summarize(result)
        out=self.root/'out';out.mkdir();export_all(result,summary,out)
        self.assertEqual(summary['source_records'],2)
        self.assertEqual(summary['accepted_records'],1)
        with (out/'audit.csv').open(encoding='utf-8-sig',newline='') as f:
            audit=list(csv.DictReader(f))
        self.assertEqual(len(audit),2)
        self.assertEqual(json.loads(audit[0]['raw_fields_json'])[-1]['value'],'=HYPERLINK("fake")')
        self.assertEqual(json.loads(audit[1]['raw_fields_json'])[-1]['value'],'extra source field')
        workbook=load_workbook(out/'clean_sales.xlsx',data_only=False)
        self.assertEqual(workbook.sheetnames,['Overview','Weekly','Monthly','Products','Categories','Branches','Clean Sales','Audit','Start Here'])
        self.assertEqual(workbook['Clean Sales']['L5'].value,24000)
        self.assertEqual(workbook['Audit']['K5'].value,'=HYPERLINK("fake")')
        self.assertEqual(workbook['Audit']['K5'].data_type,'s')
        self.assertTrue(all(c.data_type!='f' for ws in workbook for row in ws for c in row))
        self.assertEqual(workbook['Audit']['B6'].value,'REVIEW')
        self.assertNotIn('<script>alert(1)</script>',(out/'report.html').read_text())
        self.assertIn('&lt;script&gt;alert(1)&lt;/script&gt;',(out/'report.html').read_text())
        workbook.close()

    def test_empty_inputs_and_bad_csv(self):
        source=self.csv_input([])
        result=ingest(source);summary=summarize(result)
        self.assertEqual(summary['source_records'],0)
        self.assertEqual(summary['review_records'],0)
        out=self.root/'out';out.mkdir();export_all(result,summary,out)
        self.assertTrue((out/'report.html').is_file())
        bad=self.root/'bad.csv';bad.write_text('record_id,sale_date,product,quantity,unit_price\n"unclosed')
        with self.assertRaises(DataError):ingest(bad)
        unknown=self.root/'unknown.txt';unknown.write_text('data')
        with self.assertRaises(DataError):ingest(unknown)

    def test_cli_actual_subprocess_non_destructive(self):
        source=self.csv_input([self.row('A'),self.row('B',price='bad')])
        original=hashlib.sha256(source.read_bytes()).hexdigest()
        out=self.root/'report'
        cmd=[sys.executable,'-m','datarelay',str(source),'--output-dir',str(out),'--strict']
        p=subprocess.run(cmd,capture_output=True,text=True)
        self.assertEqual(p.returncode,3,p.stderr)
        self.assertEqual(set(x.name for x in out.iterdir()),{'audit.csv','clean_sales.xlsx','report.html','summary.json'})
        self.assertEqual(hashlib.sha256(source.read_bytes()).hexdigest(),original)
        before=(out/'summary.json').read_bytes()
        p=subprocess.run(cmd,capture_output=True,text=True)
        self.assertEqual(p.returncode,2)
        self.assertEqual((out/'summary.json').read_bytes(),before)

    def test_cli_rejects_wrong_schema_without_partial_output(self):
        source=self.csv_input([['x']],headers=['wrong'])
        out=self.root/'report'
        p=subprocess.run([sys.executable,'-m','datarelay',str(source),'-o',str(out)],capture_output=True,text=True)
        self.assertEqual(p.returncode,2)
        self.assertFalse(out.exists())
        self.assertIn('Missing required',p.stderr)


if __name__=='__main__':unittest.main()
