"""Regenerate synthetic mixed-format inputs; no real transactions or customer data."""
import csv
from pathlib import Path
from datetime import date,timedelta
from openpyxl import Workbook

OUT=Path(__file__).parent
HEAD=['ID Transaksi','Tanggal','Produk','Kategori','Cabang','Quantity','Harga Satuan','Diskon','Mata Uang']
# Stable fictional records across week/month/year boundaries.
products=[('Kopi Susu','Minuman',18000),('Roti Bakar','Makanan',24000),('Teh Lemon','Minuman',12000),('Nasi Contoh','Makanan',28000),('Kue Mini','Makanan',9000)]
rows=[]
for i in range(36):
    day=date(2025,12,20)+timedelta(days=i*2)
    product,category,price=products[i%len(products)]
    rows.append([f'DEMO-{i+1:03d}',day.isoformat() if i%2 else day.strftime('%d/%m/%Y'),
                 '  '+product+'  ' if i%3==0 else product,category,'Outlet Utara' if i%3 else 'Outlet Selatan',
                 i%5+1, 'Rp '+f'{price:,}'.replace(',','.') if i%2 else f'{price:,}.00',
                 '1.000' if i%7==0 else '', 'idr' if i%4 else 'IDR'])
rows.extend([
 ['DEMO-DUP','05/01/2026','Kopi Susu','Minuman','Outlet Utara',2,'18.000',0,'IDR'],
 ['demo-dup','06/01/2026','Kopi Susu','Minuman','Outlet Selatan',1,'18.000',0,'IDR'],
 ['DEMO-BAD-DATE','31/02/2026','Roti Bakar','Makanan','Outlet Utara',2,24000,0,'IDR'],
 ['DEMO-BAD-PRICE','07/01/2026','Teh Lemon','Minuman','Outlet Utara',1,'12.50',0,'IDR'],
 ['DEMO-BAD-CURRENCY','08/01/2026','Kue Mini','Makanan','Outlet Utara',3,9000,0,'USD'],
 ['DEMO-BAD-DISCOUNT','09/01/2026','Nasi Contoh','Makanan','Outlet Utara',1,28000,35000,'IDR'],
 ['DEMO-BAD-QTY','10/01/2026','Kopi Susu','Minuman','Outlet Utara',0,18000,0,'IDR'],
 ['DEMO-SHORT','11/01/2026','Kue Mini'],
 ['','','','','','','','',''],
])
# CSV contains an unknown field to prove preservation in audit. A source row
# with truncated field count is intentionally malformed and remains in audit.
with (OUT/'synthetic_sales.csv').open('w',encoding='utf-8-sig',newline='') as f:
    w=csv.writer(f);w.writerow(HEAD+['Catatan Mentah'])
    for i,row in enumerate(rows):
        w.writerow(row+['Synthetic fixture'] if len(row)==len(HEAD) else row)
book=Workbook(); ws=book.active;ws.title='Sales'
ws.append(HEAD)
for row in rows:
    ws.append(row)
ws.append(['DEMO-XLSX-FORMULA',date(2026,1,12),'Synthetic formula','Makanan','Outlet Utara',1,'=1000+1',0,'IDR'])
ws.cell(ws.max_row,2).number_format='yyyy-mm-dd'
ws.append(['DEMO-XLSX-DATE',date(2026,1,13),'Kopi Susu','Minuman','Outlet Utara',2,18000,0,'IDR'])
ws.cell(ws.max_row,2).number_format='yyyy-mm-dd'
other=book.create_sheet('Instructions');other['A1']='Synthetic example. Select Sales using --sheet Sales.'
book.save(OUT/'synthetic_sales.xlsx')
print('Created synthetic CSV and XLSX.')
