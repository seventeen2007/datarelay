"""Deterministic, non-destructive validation and recap pipeline."""
from __future__ import annotations

import csv
import json
import re
import unicodedata
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any
from zipfile import ZipFile, BadZipFile

MAX_BYTES = 30 * 1024 * 1024
MAX_UNCOMPRESSED = 150 * 1024 * 1024
MAX_ROWS = 30_000
MAX_COLS = 64
MAX_CELL = 5_000
MAX_QTY = 100_000
MAX_PRICE = 1_000_000_000
MAX_ROW_TOTAL = 10_000_000_000
REQ = {'record_id', 'sale_date', 'product', 'quantity', 'unit_price'}
OPT = {'category', 'discount', 'branch', 'currency'}
ALIASES = {
    'record_id': {'record_id', 'sale_id', 'transaction_id', 'id_transaksi', 'id_penjualan', 'record', 'id'},
    'sale_date': {'sale_date', 'date', 'tanggal', 'tanggal_penjualan', 'transaction_date'},
    'product': {'product', 'product_name', 'item', 'nama_produk', 'produk', 'barang'},
    'quantity': {'quantity', 'qty', 'jumlah', 'kuantitas', 'unit'},
    'unit_price': {'unit_price', 'price', 'harga_satuan', 'harga', 'price_per_unit'},
    'category': {'category', 'kategori', 'group'},
    'discount': {'discount', 'diskon', 'discount_total', 'total_diskon'},
    'branch': {'branch', 'cabang', 'store', 'outlet', 'location'},
    'currency': {'currency', 'mata_uang', 'curr'},
}
NORMAL_FIELDS = ('record_id','sale_date','product','category','branch','currency','quantity','unit_price','discount','gross','net')


class DataError(ValueError):
    """A clear input or file-level error that requires correction."""


def canonical_header(value: Any) -> str:
    text=unicodedata.normalize('NFKC', str(value or '')).strip().lower()
    return re.sub(r'[^a-z0-9]+','_',text).strip('_')


def resolve_headers(headers):
    if not headers or len(headers)>MAX_COLS:
        raise DataError(f'Header must contain 1–{MAX_COLS} columns.')
    out={}
    names=set()
    for i, raw in enumerate(headers):
        name=canonical_header(raw)
        if not name:
            raise DataError(f'Blank or unsupported header in column {i+1}.')
        if name in names:
            raise DataError(f'Duplicate header: {raw!r}.')
        names.add(name)
        mapped=next((key for key,aliases in ALIASES.items() if name in aliases),None)
        if mapped:
            if mapped in out:
                raise DataError(f'Multiple columns map to {mapped}. Use a single canonical column.')
            out[mapped]=i
    missing=REQ-out.keys()
    if missing:
        raise DataError('Missing required column(s): '+', '.join(sorted(missing)))
    return out


def as_text(value):
    if value is None:
        return ''
    if isinstance(value,(date,datetime)):
        return value.isoformat()
    return str(value)


def normalize_text(value, max_len=120, required=False):
    value=' '.join(unicodedata.normalize('NFKC',as_text(value)).split())
    if required and not value:
        raise DataError('missing value')
    if len(value)>max_len:
        raise DataError(f'longer than {max_len} characters')
    if any(ord(ch)<32 for ch in value):
        raise DataError('contains control characters')
    return value


def normalize_id(value):
    if isinstance(value,bool) or isinstance(value,float):
        raise DataError('use a text or whole-integer record ID')
    value=normalize_text(value,80,True)
    if not re.fullmatch(r'[A-Za-z0-9][A-Za-z0-9_.:/-]{0,79}',value):
        raise DataError('use 1–80 letters, digits, dot, underscore, colon, slash or hyphen')
    return value


def normalize_date(value, order='iso'):
    if isinstance(value,datetime):
        if value.time()!=datetime.min.time() or value.tzinfo is not None:
            raise DataError('use a calendar date without a time or timezone')
        return value.date()
    if isinstance(value,date):
        return value
    text=as_text(value).strip()
    try:
        if re.fullmatch(r'\d{4}-\d{2}-\d{2}',text):
            return date.fromisoformat(text)
        if order in ('dmy','mdy') and re.fullmatch(r'\d{1,2}([/-])\d{1,2}\1\d{4}',text):
            a,b,y=map(int,re.split(r'[/-]',text))
            return date(y,b,a) if order=='dmy' else date(y,a,b)
    except ValueError:
        raise DataError('invalid calendar date') from None
    raise DataError('expected YYYY-MM-DD, or the explicitly selected DMY/MDY format')


def normalize_quantity(value):
    if isinstance(value,bool):
        raise DataError('expected a whole positive quantity')
    try:
        if isinstance(value,int):
            n=value
        elif isinstance(value,float) and value.is_integer():
            n=int(value)
        else:
            raw=as_text(value).strip()
            if not re.fullmatch(r'\d{1,6}',raw):
                raise DataError('expected ungrouped whole positive quantity')
            n=int(raw)
    except (ValueError,OverflowError):
        raise DataError('expected a whole positive quantity') from None
    if not 1<=n<=MAX_QTY:
        raise DataError(f'quantity outside 1–{MAX_QTY}')
    return n


def normalize_money(value, *, default=None, maximum=MAX_PRICE):
    """Accept nonnegative whole IDR; explicit grouping patterns, no guesswork."""
    if value is None or as_text(value).strip()=='':
        if default is not None:return default
        raise DataError('missing amount')
    if isinstance(value,bool):
        raise DataError('expected monetary amount')
    if isinstance(value,(int,float,Decimal)):
        try:
            amount=Decimal(str(value))
        except InvalidOperation:
            raise DataError('invalid amount') from None
    else:
        raw=as_text(value).strip()
        raw=re.sub(r'^(?:RP\.?|IDR)\s*','',raw,flags=re.IGNORECASE).strip()
        # Plain integer, conventional thousands grouping, optionally exactly zero decimals.
        if re.fullmatch(r'\d{1,18}',raw):
            canonical=raw
        elif re.fullmatch(r'\d{1,3}(?:\.\d{3})+(?:,00)?',raw):
            canonical=raw.split(',')[0].replace('.','')
        elif re.fullmatch(r'\d{1,3}(?:,\d{3})+(?:\.00)?',raw):
            canonical=raw.split('.')[0].replace(',','')
        elif re.fullmatch(r'\d{1,18}[,.]00',raw):
            canonical=raw[:-3]
        else:
            raise DataError('use whole IDR with valid grouping (e.g. Rp 12.500 or 12,500.00)')
        amount=Decimal(canonical)
    if not amount.is_finite() or amount!=amount.to_integral_value() or amount<0 or amount>maximum:
        raise DataError(f'amount must be a whole IDR value between 0 and {maximum:,}')
    return int(amount)


@dataclass
class Record:
    source_row: int
    raw: list[Any]
    normalized: dict[str,Any] = field(default_factory=dict)
    issues: list[str] = field(default_factory=list)

    @property
    def status(self): return 'REVIEW' if self.issues else 'ACCEPTED'


@dataclass
class Result:
    source_name: str
    sheet: str | None
    date_order: str
    headers: list[str]
    records: list[Record]

    @property
    def accepted(self): return [r for r in self.records if not r.issues]
    @property
    def review(self): return [r for r in self.records if r.issues]


def read_csv(path):
    try:
        with path.open('r',encoding='utf-8-sig',newline='') as stream:
            csv.field_size_limit(MAX_CELL)
            reader=csv.reader(stream,strict=True)
            headers=next(reader,None)
            if headers is None:
                raise DataError('Empty CSV file.')
            records=[]
            for raw in reader:
                if len(records)>=MAX_ROWS:
                    raise DataError(f'Input exceeds {MAX_ROWS:,} data rows; split the input.')
                if len(raw)>MAX_COLS:
                    raise DataError(f'Input row {reader.line_num} exceeds {MAX_COLS} columns.')
                records.append(Record(reader.line_num,list(raw)))
        return list(headers),records,None
    except UnicodeDecodeError:
        raise DataError('CSV must be UTF-8 (with optional BOM).') from None
    except csv.Error as e:
        raise DataError(f'Malformed CSV: {e}') from None


def read_xlsx(path, sheet):
    # Reject compressed-bomb inputs before opening; no macro formats or link resolution.
    from openpyxl import load_workbook
    try:
        with ZipFile(path) as archive:
            info=archive.infolist()
            if len(info)>10_000 or sum(x.file_size for x in info)>MAX_UNCOMPRESSED:
                raise DataError('XLSX exceeds the safe expanded-size limit.')
        book=load_workbook(path,read_only=True,data_only=False,keep_links=False)
    except (BadZipFile, OSError, ValueError, KeyError) as e:
        raise DataError(f'Unable to read XLSX: {type(e).__name__}') from None
    try:
        names=book.sheetnames
        if sheet is None and len(names)!=1:
            raise DataError('Workbook has multiple sheets. Select one with --sheet NAME.')
        sheet=sheet or names[0]
        if sheet not in names:
            raise DataError('Selected sheet does not exist.')
        view=book[sheet]
        # Do not silently truncate hidden or styled rows.
        if (view.max_row or 0)>MAX_ROWS+1 or (view.max_column or 0)>MAX_COLS:
            raise DataError('Selected worksheet exceeds the safe row/column limit.')
        # Read actual worksheet content rather than trusting an inaccurate dimension hint.
        view.reset_dimensions()
        rows=view.iter_rows(values_only=True)
        first=next(rows,None)
        if first is None:
            raise DataError('Selected worksheet has no header.')
        raw_headers=list(first)
        while raw_headers and raw_headers[-1] is None:raw_headers.pop()
        records=[]
        for i, row in enumerate(rows,2):
            if i>MAX_ROWS+1 or len(row)>MAX_COLS:
                raise DataError('Selected worksheet exceeds row/column limit.')
            raw=list(row)
            if len(raw)<len(raw_headers):raw.extend([None]*(len(raw_headers)-len(raw)))
            # Preserve actual extra data but not trailing absent cells caused by formatting.
            while len(raw)>len(raw_headers) and raw[-1] is None:raw.pop()
            if any(len(as_text(v))>MAX_CELL for v in raw):
                raise DataError(f'Cell at source row {i} exceeds {MAX_CELL} characters.')
            records.append(Record(i,raw))
        return [as_text(v) for v in raw_headers],records,sheet
    finally:
        book.close()


def ingest(path: Path | str, date_order='iso', sheet=None) -> Result:
    path=Path(path)
    if date_order not in ('iso','dmy','mdy'):raise DataError('Invalid date order.')
    if not path.is_file():raise DataError('Input file not found.')
    if path.stat().st_size>MAX_BYTES:raise DataError('Input exceeds 30 MiB.')
    ext=path.suffix.lower()
    if ext=='.csv':
        if sheet:raise DataError('--sheet is valid for XLSX only.')
        headers,records,sheet=read_csv(path)
    elif ext=='.xlsx':headers,records,sheet=read_xlsx(path,sheet)
    else:raise DataError('Only CSV and XLSX are supported.')
    mapping=resolve_headers(headers)
    for rec in records:
        if len(rec.raw)!=len(headers):
            rec.issues.append('row width differs from header')
        if not any(as_text(v).strip() for v in rec.raw):
            rec.issues.append('blank source row')
        def get(key):
            idx=mapping.get(key)
            return rec.raw[idx] if idx is not None and idx<len(rec.raw) else None
        # Formulas in mapped business cells are never accepted. Unknown fields are preserved only.
        for key in mapping:
            v=get(key)
            if isinstance(v,str) and v.lstrip().startswith('='):
                rec.issues.append(f'{key}: formula or expression not accepted')
        normalizers = {
            'record_id':lambda v:normalize_id(v),
            'sale_date':lambda v:normalize_date(v,date_order),
            'product':lambda v:normalize_text(v,120,True),
            'category':lambda v:normalize_text(v,80) or 'Uncategorized',
            'branch':lambda v:normalize_text(v,80) or 'Unspecified',
            'quantity':normalize_quantity,
            'unit_price':normalize_money,
            'discount':lambda v:normalize_money(v,default=0,maximum=MAX_ROW_TOTAL),
            'currency':lambda v:normalize_text(v,10).upper() or 'IDR',
        }
        for key,fn in normalizers.items():
            try:
                rec.normalized[key]=fn(get(key))
            except DataError as e:
                rec.issues.append(f'{key}: {e}')
        if rec.normalized.get('currency') not in ('IDR',None):
            rec.issues.append('currency: only IDR accepted; no automatic conversion')
        if all(key in rec.normalized for key in ('quantity','unit_price','discount')):
            gross=rec.normalized['quantity']*rec.normalized['unit_price']
            if gross>MAX_ROW_TOTAL:rec.issues.append(f'gross: above {MAX_ROW_TOTAL:,} IDR row limit')
            elif rec.normalized['discount']>gross:rec.issues.append('discount: exceeds gross sales')
            else:
                rec.normalized['gross']=gross
                rec.normalized['net']=gross-rec.normalized['discount']
    # Every occurrence of a repeated ID is held for review, case-insensitively.
    ids=Counter(r.normalized['record_id'].casefold() for r in records if 'record_id' in r.normalized)
    for r in records:
        key=r.normalized.get('record_id','').casefold()
        if key and ids[key]>1:r.issues.append('duplicate record_id: all occurrences held for review')
    return Result(path.name,sheet,date_order,headers,records)


def empty_totals():
    return {'records':0,'units':0,'gross':0,'discount':0,'net':0}


def add_totals(total,n):
    total['records']+=1
    total['units']+=n['quantity']
    for key in ('gross','discount','net'):total[key]+=n[key]


def summarize(result: Result):
    totals=empty_totals()
    groups={k:defaultdict(empty_totals) for k in ('weekly','monthly','products','categories','branches')}
    dates=[]
    for rec in result.accepted:
        n=rec.normalized; add_totals(totals,n)
        day=n['sale_date']; dates.append(day)
        keys={'weekly':(day-timedelta(days=day.weekday())).isoformat(),'monthly':day.strftime('%Y-%m'),
              'products':n['product'],'categories':n['category'],'branches':n['branch']}
        for group,key in keys.items():add_totals(groups[group][key],n)
    summaries={}
    for key,items in groups.items():
        order=sorted(items) if key in ('weekly','monthly') else sorted(items,key=lambda k:(-items[k]['net'],k.casefold(),k))
        summaries[key]=[{'key':k,**items[k]} for k in order]
    issue_counts=Counter(issue for rec in result.review for issue in rec.issues)
    return {'source':result.source_name,'sheet':result.sheet,'date_order':result.date_order,
            'source_records':len(result.records),'accepted_records':len(result.accepted),'review_records':len(result.review),
            'period_start':min(dates).isoformat() if dates else None,'period_end':max(dates).isoformat() if dates else None,
            'totals':totals,'groups':summaries,'issues':dict(sorted(issue_counts.items(),key=lambda kv:(-kv[1],kv[0])))}


def raw_json(headers, raw):
    # JSON array preserves duplicate/unknown values and unmatched extra cells in source order.
    width=max(len(headers),len(raw))
    return json.dumps([{'column':i+1,'header':headers[i] if i<len(headers) else None,
                        'value':as_text(raw[i]) if i<len(raw) else None} for i in range(width)],
                      ensure_ascii=False,separators=(',',':'))
