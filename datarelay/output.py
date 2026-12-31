"""Export reproducible, editable clean workbooks, source-row audit and static HTML."""
from __future__ import annotations

import csv
import html
import json
import re
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter

from .core import NORMAL_FIELDS, Result, raw_json, as_text

NAVY='193342'; TEAL='126D66'; PALE='E7F4EE'; WHITE='FFFFFF'; INK='20313E'; WARN='FFF0D2'; ERROR='873D19'
MONEY='#,##0;[Red](#,##0);0'
INT='#,##0'

def safe_excel(text):
    # Escape illegal XML/control characters without dropping them.
    return re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]',lambda m:f'\\u{ord(m.group()):04x}',str(text))


def cell_value(cell,value):
    if isinstance(value,str):
        cell.value=safe_excel(value)
        cell.data_type='s'  # no formulas, even if source begins '='
    else:
        cell.value=value


def append(ws, values):
    r=getattr(ws,'_datarelay_row',0)+1
    ws._datarelay_row=r
    for c,value in enumerate(values,1):cell_value(ws.cell(r,c),value)
    return r


def title(ws,text,subtitle):
    append(ws,[text]);append(ws,[subtitle]);append(ws,[''])
    ws.sheet_view.showGridLines=False
    ws['A1'].font=Font(name='Calibri',size=18,bold=True,color=NAVY)
    ws['A2'].font=Font(name='Calibri',size=10,color='526E78',italic=True)
    ws.row_dimensions[1].height=28;ws.row_dimensions[2].height=20


def table(ws, headers, rows, widths, name, money_cols=(), int_cols=(), date_cols=()):
    start=append(ws,headers)
    for row in rows:append(ws,row)
    end=ws.max_row
    ws.freeze_panes=f'A{start+1}'
    for i,w in enumerate(widths,1):ws.column_dimensions[get_column_letter(i)].width=w
    for c in ws[start]:
        c.fill=PatternFill('solid',fgColor=NAVY);c.font=Font(name='Calibri',bold=True,color=WHITE,size=10)
        c.alignment=Alignment(vertical='center',wrap_text=True)
    ws.row_dimensions[start].height=28
    for row in ws.iter_rows(min_row=start+1,max_row=end,min_col=1,max_col=len(headers)):
        for i,c in enumerate(row,1):
            c.font=Font(name='Calibri',size=10,color=INK)
            c.alignment=Alignment(vertical='center',wrap_text=False)
            if i in money_cols:c.number_format=MONEY
            elif i in int_cols:c.number_format=INT
            elif i in date_cols:c.number_format='yyyy-mm-dd'
    if end>start:
        ref=f'A{start}:{get_column_letter(len(headers))}{end}'
        tbl=Table(displayName=name,ref=ref)
        tbl.tableStyleInfo=TableStyleInfo(name='TableStyleMedium2',showFirstColumn=False,showLastColumn=False,showRowStripes=True,showColumnStripes=False)
        ws.add_table(tbl)
    ws.sheet_view.showGridLines=False
    return start,end


def make_workbook(result: Result, summary, path: Path):
    book=Workbook();overview=book.active;overview.title='Overview'
    title(overview,'DataRelay | Sales snapshot','Values are a fixed report snapshot. Correct the SOURCE, rerun DataRelay, and replace outputs.')
    metrics=[
        ['Source file',summary['source']],['Source sheet',summary['sheet'] or 'CSV'],['Date mode',summary['date_order']],
        ['Period start',summary['period_start'] or 'No accepted data'],['Period end',summary['period_end'] or 'No accepted data'],
        ['Source data rows',summary['source_records']],['Accepted rows (included)',summary['accepted_records']],
        ['Review rows (excluded)',summary['review_records']],['Reconciliation',summary['source_records']-summary['accepted_records']-summary['review_records']],
        ['Units sold',summary['totals']['units']],['Gross sales (IDR)',summary['totals']['gross']],
        ['Discounts (IDR)',summary['totals']['discount']],['Net sales (IDR)',summary['totals']['net']],
    ]
    s,e=table(overview,['Metric','Value'],metrics,[34,36],'OverviewMetrics')
    for r in range(s+1,e+1):
        if isinstance(overview.cell(r,2).value,int):overview.cell(r,2).number_format=MONEY
        if overview.cell(r,1).value in ('Net sales (IDR)','Review rows (excluded)'):
            for c in overview[r][:2]:
                c.fill=PatternFill('solid',fgColor=PALE if 'Net sales' in overview.cell(r,1).value else WARN)
                c.font=Font(name='Calibri',bold=True,color=INK,size=10)
    overview.sheet_view.zoomScale=100

    for key,label in [('weekly','Weekly'),('monthly','Monthly'),('products','Products'),('categories','Categories'),('branches','Branches')]:
        ws=book.create_sheet(label)
        title(ws,f'{label} recap','Accepted rows only; IDR whole amounts. Week = Monday start.' if key=='weekly' else 'Accepted rows only; IDR whole amounts.')
        rows=[[x['key'],x['records'],x['units'],x['gross'],x['discount'],x['net']] for x in summary['groups'][key]]
        # A total row is an explicit Python snapshot, not a formula feeding further outputs.
        table(ws,[('Week starting (ISO)' if key=='weekly' else 'Month' if key=='monthly' else label[:-1]),'Records','Units','Gross (IDR)','Discount (IDR)','Net (IDR)'],
              rows,[30,13,13,20,20,20],label+'Recap',money_cols=(4,5,6),int_cols=(2,3))
        r=append(ws,['TOTAL',summary['totals']['records'],summary['totals']['units'],summary['totals']['gross'],summary['totals']['discount'],summary['totals']['net']])
        for c in ws[r][:6]:
            c.fill=PatternFill('solid',fgColor=PALE);c.font=Font(name='Calibri',bold=True,color=INK,size=10)
        for col in (2,3,4,5,6):ws.cell(r,col).number_format=MONEY

    clean=book.create_sheet('Clean Sales')
    title(clean,'Accepted and normalized sales','Only ACCEPTED records feed totals. Keep your original source unchanged; review excluded rows in Audit.')
    accepted_rows=[[r.source_row]+[r.normalized[k] for k in NORMAL_FIELDS] for r in result.accepted]
    table(clean,['Source row','Record ID','Sale date','Product','Category','Branch','Currency','Quantity','Unit price (IDR)','Discount (IDR)','Gross (IDR)','Net (IDR)'],
          accepted_rows,[13,22,15,31,23,20,13,13,20,20,20,20],'AcceptedSales',money_cols=(9,10,11,12),int_cols=(1,8),date_cols=(3,))

    audit=book.create_sheet('Audit')
    title(audit,'All source rows | audit trail','Every row retained. REVIEW rows are excluded from all KPIs. CSV audit contains exact raw value mapping.')
    width=max([len(result.headers),*(len(r.raw) for r in result.records)])
    hdr=['Source row','Status','Issues']+[f'Raw {i+1}: {result.headers[i][:110]}' if i<len(result.headers) else f'Raw {i+1}: Extra field' for i in range(width)]
    trail=[[r.source_row,r.status,'; '.join(r.issues)]+[as_text(r.raw[i]) if i<len(r.raw) else None for i in range(width)] for r in result.records]
    s,e=table(audit,hdr,trail,[13,14,76]+[24]*width,'AllSourceRows',int_cols=(1,))
    for r in range(s+1,e+1):
        status=audit.cell(r,2)
        if status.value=='REVIEW':
            status.fill=PatternFill('solid',fgColor=WARN);status.font=Font(name='Calibri',bold=True,color=ERROR,size=10)
            audit.cell(r,3).alignment=Alignment(wrap_text=True,vertical='center')
            audit.row_dimensions[r].height=min(110, max(16,15*(1+len(str(audit.cell(r,3).value))//70)))
    guide=book.create_sheet('Start Here')
    title(guide,'How to refresh DataRelay','A fixed analysis snapshot, not a live formula model.')
    for text in [
        '1. Read Audit: each source row has an ACCEPTED or REVIEW status. All raw fields are preserved.',
        '2. Resolve REVIEW records in your original CSV/XLSX copy. Do not simply remove flags in this output.',
        '3. Choose one sheet per XLSX and explicit date order if required. Keep IDs unique per sale line.',
        '4. Rerun DataRelay into a new output folder. The tool never overwrites an existing report directory.',
        '5. Overview reconciliation should be zero. Weekly/monthly/product/category/branch totals should reconcile to Net.',
        '6. No currency conversion, refunds, fractional units, tax calculations or guessing ambiguous inputs.',
        'Edit this workbook normally if you need a manual copy. Its snapshot recap values do NOT recalculate from edits.',
        'For precise audit of original input fields including missing/extra positions, use the audit.csv file.',
    ]:
        rr=append(guide,[text]);guide.cell(rr,1).alignment=Alignment(wrap_text=True,vertical='center');guide.cell(rr,1).font=Font(name='Calibri',size=11,color=INK);guide.row_dimensions[rr].height=29
    guide.column_dimensions['A'].width=112;guide.freeze_panes='A4'
    book.active=0
    book.save(path)


def csv_safe(value):
    value=as_text(value)
    if value.lstrip().startswith(('=','+','-','@')) or value.startswith(('\t','\r','\n')):
        return "'"+value
    return value


def make_audit(result: Result,path):
    with path.open('w',encoding='utf-8-sig',newline='') as file:
        writer=csv.writer(file)
        writer.writerow(['source_row','status','issues','record_id_normalized','raw_fields_json'])
        for rec in result.records:
            writer.writerow([rec.source_row,rec.status,csv_safe('; '.join(rec.issues)),
                             csv_safe(rec.normalized.get('record_id','')),raw_json(result.headers,rec.raw)])


def idr(value):return 'Rp '+f'{value:,}'.replace(',','.')
def fmt(value):return f'{value:,}'.replace(',','.')
def esc(value):return html.escape(str(value),quote=True)


def recap_table(rows, heading):
    return '<div class="scroll"><table><thead><tr><th>'+esc(heading)+'</th><th>Records</th><th>Units</th><th>Gross</th><th>Discount</th><th>Net</th></tr></thead><tbody>'+(''.join(
        '<tr><td>'+esc(r['key'])+'</td><td>'+fmt(r['records'])+'</td><td>'+fmt(r['units'])+'</td><td>'+idr(r['gross'])+'</td><td>'+idr(r['discount'])+'</td><td class="net">'+idr(r['net'])+'</td></tr>' for r in rows) or '<tr><td colspan="6">No accepted records.</td></tr>')+'</tbody></table></div>'


def report(summary,path):
    t=summary['totals']; rows=summary['groups']['weekly']
    top=summary['groups']['products'][:6]
    maxnet=max((r['net'] for r in top),default=1) or 1
    bars=''.join('<div class="bar-row"><div><b>'+esc(r['key'])+'</b><span>'+idr(r['net'])+'</span></div><div class="track"><div class="bar" style="width:'+str(round(r['net']*100/maxnet,2))+'%"></div></div></div>' for r in top) or '<p>No accepted records.</p>'
    issues=''.join('<div class="issue"><span>'+esc(k)+'</span><b>'+fmt(v)+'</b></div>' for k,v in summary['issues'].items()) or '<p>No review issues.</p>'
    period=esc(summary['period_start'] or 'No accepted dates')+' – '+esc(summary['period_end'] or '—')
    kpis=''.join(f'<article class="metric {cls}"><small>{esc(label)}</small><strong>{esc(value)}</strong><p>{esc(note)}</p></article>' for label,value,note,cls in [
        ('Net sales',idr(t['net']),'Gross less discounts, accepted only','primary'),('Gross sales',idr(t['gross']),'Before row discounts',''),('Units sold',fmt(t['units']),'Whole units in accepted rows',''),('Review rows',fmt(summary['review_records']),'Excluded from all sales figures','alert')])
    content=f"""<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>DataRelay | Sales recap</title><style>
:root{{--bg:#f3f5f7;--ink:#193342;--muted:#5e737b;--line:#d9e2e5;--teal:#126d66}}*{{box-sizing:border-box}}body{{margin:0;background:var(--bg);color:var(--ink);font:15px/1.55 system-ui,-apple-system,sans-serif}}.wrap{{max-width:1300px;width:calc(100% - 64px);margin:auto}}header{{background:#193342;color:white;padding:20px 0}}.brand{{display:flex;align-items:center;gap:12px;font-size:22px;font-weight:760;letter-spacing:-.04em}}.mark{{background:#f7ca80;color:#193342;padding:6px 11px;border-radius:8px}}.tag{{font-size:11px;color:#b8cdd2;margin-left:auto;white-space:nowrap}}main{{padding:35px 0 50px}}.eyebrow{{font-size:11px;text-transform:uppercase;font-weight:800;letter-spacing:.13em;color:var(--teal)}}h1{{font-size:clamp(33px,4vw,49px);letter-spacing:-.05em;line-height:1.1;margin:6px 0 10px}}h2{{font-size:20px;margin:0 0 7px;letter-spacing:-.02em}}p{{margin:0 0 12px;color:var(--muted)}}.meta{{display:flex;gap:10px;flex-wrap:wrap;margin:20px 0}}.meta span{{padding:6px 11px;border:1px solid var(--line);background:white;border-radius:8px;font-size:12px;overflow-wrap:anywhere}}.metrics{{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:15px;margin:0 0 20px}}.metric,.panel{{background:white;border:1px solid var(--line);border-radius:14px;padding:24px;min-width:0}}.metric{{display:flex;flex-direction:column;gap:8px}}.metric.primary{{background:#dff2e9;border-color:#b3d9cd}}.metric.alert{{background:#fff8e9}}.metric small{{font-size:13px;font-weight:700;color:#50676e}}.metric strong{{font-size:clamp(19px,2.8vw,30px);letter-spacing:-.04em;overflow-wrap:anywhere;line-height:1.2}}.metric p{{font-size:12px;margin:0}}.panel{{margin-bottom:18px}}.columns{{display:grid;grid-template-columns:1fr 1fr;gap:18px}}.row{{display:flex;justify-content:space-between;gap:18px;align-items:center;padding:12px;border:1px solid var(--line);border-radius:9px;margin-top:10px;background:#f8faf9}}.row span{{color:var(--muted)}}.counts{{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:12px;margin:16px 0}}.counts div{{background:#f0f5f4;border-radius:9px;padding:12px}}.counts strong{{display:block;font-size:25px;letter-spacing:-.04em}}.counts small{{color:var(--muted)}}.scroll{{overflow:auto;max-width:100%}}table{{width:100%;border-collapse:collapse;font-size:13px;text-align:left}}th,td{{padding:12px 9px;border-bottom:1px solid var(--line);white-space:nowrap}}th{{color:#587077;background:#f4f7f7;text-transform:uppercase;font-size:10px;letter-spacing:.04em}}td:not(:first-child),th:not(:first-child){{text-align:right}}td:first-child{{white-space:normal;min-width:120px;overflow-wrap:anywhere}}.net{{font-weight:760;color:var(--teal)}}.bar-row{{margin:16px 0}}.bar-row>div:first-child{{display:flex;gap:10px;justify-content:space-between;font-size:13px}}.track{{height:10px;background:#e7eeed;border-radius:9px;overflow:hidden;margin-top:8px}}.bar{{height:100%;background:#1b8475;border-radius:9px}}.issue{{display:flex;justify-content:space-between;gap:20px;padding:10px 0;border-top:1px solid var(--line);font-size:13px}}.issue b{{color:#975a23}}.notice{{background:#fff3d9;border-radius:9px;padding:13px;font-size:13px;color:#80521d;margin-bottom:18px}}footer{{text-align:center;color:var(--muted);padding:22px}}@media(max-width:850px){{.wrap{{width:calc(100% - 38px)}}.metrics{{grid-template-columns:repeat(2,minmax(0,1fr))}}.columns{{grid-template-columns:1fr}}}}@media(max-width:500px){{.wrap{{width:calc(100% - 28px)}}.metric,.panel{{padding:14px}}.metrics{{gap:8px}}.tag{{white-space:normal;text-align:right}}.metric strong{{font-size:20px}}.counts{{gap:5px}}.counts div{{padding:8px}}.counts strong{{font-size:19px}}.counts small{{font-size:10px}}}}@media print{{body{{background:white}}.wrap{{width:100%}}header{{background:white;color:black}}.metric,.panel{{break-inside:avoid}}.scroll{{overflow:visible}}th,td{{white-space:normal;padding:5px}}}}
</style></head><body><header><div class="wrap brand"><span class="mark">DR</span> DataRelay <span class="tag">SALES OPERATIONS / LOCAL REPORT</span></div></header><main class="wrap"><div class="eyebrow">Snapshot / accepted records only</div><h1>Sales data, reconciled.</h1><p>Normalize source data, retain exceptions and report only validated records.</p><div class="meta"><span>Source: {esc(summary['source'])}</span><span>Period: {period}</span><span>Currency: IDR</span><span>Date mode: {esc(summary['date_order'])}</span></div><div class="metrics">{kpis}</div>
<section class="panel"><h2>Data quality and reconciliation</h2><p>Every parsed source record is accounted for. Duplicate IDs are held for review on all occurrences.</p><div class="counts"><div><small>Source records</small><strong>{fmt(summary['source_records'])}</strong></div><div><small>Accepted</small><strong>{fmt(summary['accepted_records'])}</strong></div><div><small>Held for review</small><strong>{fmt(summary['review_records'])}</strong></div></div><div class="row"><span>Unaccounted records (must equal zero)</span><b>{summary['source_records']-summary['accepted_records']-summary['review_records']}</b></div></section>
<div class="columns"><section class="panel"><h2>Leading products</h2><p>Top six by accepted net sales.</p>{bars}</section><section class="panel"><h2>Review issues</h2><p>Counts are per issue; one source row may have multiple flags. Resolve in original input and rerun.</p>{issues}</section></div>
<section class="panel"><h2>Weekly recap</h2><p>Periods use the Monday start date, chronologically.</p>{recap_table(rows,'Week starting')}</section>
<section class="panel"><h2>Monthly recap</h2><p>Calendar-month totals from accepted sales.</p>{recap_table(summary['groups']['monthly'],'Month')}</section>
<section class="panel"><h2>Category recap</h2>{recap_table(summary['groups']['categories'],'Category')}</section><section class="panel"><h2>Branch recap</h2>{recap_table(summary['groups']['branches'],'Branch')}</section>
<div class="notice">This is a reporting snapshot, not a live accounting system. Review records are preserved in audit.csv and the workbook Audit tab. No financial conversions, tax estimates or hidden record removal.</div></main><footer>DataRelay · Independent software portfolio project · Offline report</footer></body></html>"""
    path.write_text(content,encoding='utf-8')


def export_all(result,summary,out):
    make_workbook(result,summary,out/'clean_sales.xlsx')
    make_audit(result,out/'audit.csv')
    report(summary,out/'report.html')
    (out/'summary.json').write_text(json.dumps(summary,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
