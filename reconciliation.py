import io, os, re, csv
from datetime import datetime, date
from collections import defaultdict
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter


def norm(value):
    if value is None: return ''
    s = str(value).upper().strip()
    return re.sub(r'[^A-Z0-9]', '', s)


def as_date(v):
    if isinstance(v, datetime): return v.date()
    if isinstance(v, date): return v
    if v:
        for fmt in ('%d-%b-%y', '%d-%m-%Y', '%d/%m/%Y', '%Y-%m-%d', '%d-%b-%Y'):
            try: return datetime.strptime(str(v).strip(), fmt).date()
            except ValueError: pass
    return None


def as_amount(v):
    if isinstance(v, (int, float)): return float(v)
    if v is None: return 0.0
    s = str(v).replace(',', '').replace('₹', '').strip()
    if not s or s == '-': return 0.0
    neg = s.startswith('(') and s.endswith(')')
    s = s.strip('()')
    try: n = float(s)
    except ValueError: return 0.0
    return -n if neg else n


def read_excel_transactions(raw, filename, source):
    wb = load_workbook(io.BytesIO(raw), data_only=True, read_only=True)
    tx = []
    for ws in wb.worksheets:
        header_row = None; cols = {}
        for ridx, row in enumerate(ws.iter_rows(values_only=True), 1):
            vals = [str(x).strip().lower() if x is not None else '' for x in row]
            joined = ' '.join(vals)
            if 'date' in vals and any('amount' in x for x in vals) and (any('voucher' in x for x in vals) or any('invoice' in x for x in vals)):
                header_row = ridx
                for i, v in enumerate(vals):
                    if v in ('date',): cols['date'] = i
                    elif 'voucher' in v: cols['voucher'] = i
                    elif 'invoice' in v: cols['invoice'] = i
                    elif 'description' in v or 'particular' in v: cols['particulars'] = i
                    elif v == 'amount': cols['amount'] = i
                break
        if header_row:
            for row in ws.iter_rows(min_row=header_row+1, values_only=True):
                if not row or cols.get('date') is None: continue
                dt = as_date(row[cols['date']] if cols['date'] < len(row) else None)
                if not dt: continue
                voucher = row[cols['voucher']] if cols.get('voucher') is not None and cols['voucher'] < len(row) else ''
                invoice = row[cols['invoice']] if cols.get('invoice') is not None and cols['invoice'] < len(row) else ''
                part = row[cols['particulars']] if cols.get('particulars') is not None and cols['particulars'] < len(row) else ''
                amount = as_amount(row[cols['amount']] if cols.get('amount') is not None and cols['amount'] < len(row) else 0)
                refs = extract_refs([voucher, invoice, part])
                if not refs and not amount: continue
                tx.append({'date':dt,'reference':str(voucher or invoice or ''),'particulars':str(part or ''),'amount':amount,'refs':refs,'source':source})
            if tx: break
    return tx


def extract_refs(values):
    refs=[]
    for value in values:
        if value is None: continue
        s=str(value).upper()
        for token in re.findall(r'[A-Z]{1,8}[A-Z0-9]*(?:[-/][A-Z0-9]+){1,5}|[A-Z]{2,8}\d{5,}', s):
            n=norm(token)
            if len(n)>=5 and n not in refs: refs.append(n)
    return refs


def read_text_transactions(text, source):
    tx=[]
    # Handles Tally-style lines, including continuation lines that inherit the date.
    date_re=re.compile(r'^(\d{1,2}[-/][A-Za-z]{3}[-/]\d{2,4}|\d{1,2}[-/]\d{1,2}[-/]\d{2,4})\s*(.*)$')
    current_date=None
    for rawline in text.splitlines():
        line=' '.join(rawline.strip().split())
        if not line: continue
        m=date_re.match(line)
        if m:
            current_date=as_date(m.group(1)); line=m.group(2).strip()
        if not current_date: continue
        # Extract voucher reference and transaction amount from Tally ledger rows.
        refs=extract_refs([line])
        amounts=re.findall(r'(?<![A-Z0-9])(?:\d{1,3}(?:,\d{2,3})+|\d+)\.\d{2}(?![A-Z0-9])|(?<![A-Z0-9])\d{1,3}(?:,\d{2,3})+(?![A-Z0-9])', line)
        if not amounts: continue
        # Prefer currency-shaped values; do not mistake invoice/voucher suffixes for amounts.
        amount=as_amount(amounts[0])
        vch_type=''
        for typ in ('RTGS Receipt','NEFT Receipt','Receipt','Payment','Sales','TDS Journal','Journal'):
            if typ.lower() in line.lower(): vch_type=typ; break
        ref=refs[-1] if refs else ''
        tx.append({'date':current_date,'reference':ref,'particulars':line[:180],'amount':amount,'refs':refs,'source':source,'vch_type':vch_type})
    return tx


def read_any(raw, filename, pasted, source):
    ext=os.path.splitext(filename or '')[1].lower()
    if pasted: return read_text_transactions(pasted, source)
    if ext in ('.xlsx','.xlsm'): return read_excel_transactions(raw, filename, source)
    if ext=='.csv':
        text=raw.decode('utf-8-sig', errors='ignore')
        return read_text_transactions(text, source)
    if ext=='.txt': return read_text_transactions(raw.decode('utf-8-sig', errors='ignore'), source)
    if ext=='.pdf':
        try:
            import pdfplumber
            with pdfplumber.open(io.BytesIO(raw)) as pdf: text='\n'.join(p.extract_text() or '' for p in pdf.pages)
            return read_text_transactions(text, source)
        except ImportError:
            raise ValueError('PDF support needs pdfplumber. Install requirements.txt again.')
    raise ValueError('Supported inputs: .xlsx, .xlsm, .csv, .txt, .pdf')


def reconcile_files(account_raw, account_name, vendor_raw, vendor_name, vendor_text='', cutoff=''):
    account=read_any(account_raw, account_name, '', 'Account Statement')
    vendor=read_any(vendor_raw or b'', vendor_name, vendor_text, 'Vendor Statement')
    # Build candidate matching by normalized voucher/invoice reference.
    vendor_map=defaultdict(list)
    for j,t in enumerate(vendor):
        for r in t['refs']: vendor_map[r].append(j)
    used=set(); matched=[]; unmatched_account=[]; differences=[]
    for a in account:
        candidates=[]
        for r in a['refs']:
            candidates += [j for j in vendor_map.get(r,[]) if j not in used]
        if candidates:
            j=candidates[0]; v=vendor[j]; used.add(j)
            diff=round(abs(a['amount'])-abs(v['amount']),2)
            row={'date':a['date'] or v['date'],'reference':a['reference'] or v['reference'],'particulars':a['particulars'] or v['particulars'],'account_amount':abs(a['amount']),'vendor_amount':abs(v['amount']),'difference':diff}
            matched.append(row)
            if abs(diff)>0.009: differences.append(row)
        else:
            unmatched_account.append(a)
    unmatched_vendor=[v for j,v in enumerate(vendor) if j not in used]
    cats={k:[] for k in 'ABCDE'}
    # A: unmatched payment/receipt journal entries; B: debit notes; C: vendor-side invoices absent in account.
    for t in unmatched_account:
        ref=(t['reference']+' '+t['particulars']).upper()
        if 'DN' in norm(ref) or 'DEBIT NOTE' in ref:
            cats['B'].append(t)
        elif any(x in ref for x in ('JMP','PAYMENT','BANK','RTGS','NEFT','RECEIPT')):
            cats['A'].append(t)
        else:
            cats['E'].append(t)
    for t in unmatched_vendor:
        ref=(t['reference']+' '+t['particulars']).upper()
        if any(x in ref for x in ('DN','DEBIT NOTE')): cats['B'].append(t)
        else: cats['C'].append(t)
    for d in differences:
        cats['D'].append({'date':d['date'],'reference':d['reference'],'particulars':f"Account {d['account_amount']:,.2f} vs Vendor {d['vendor_amount']:,.2f}",'amount':d['difference'],'source':'Compared ledgers'})
    return {'account':account,'vendor':vendor,'matched':matched,'unmatched_account':unmatched_account,'unmatched_vendor':unmatched_vendor,'differences':differences,'categories':cats,'cutoff':cutoff,'account_name':account_name,'vendor_name':vendor_name}


def make_report(data):
    """Create the same two-sheet, A-E section layout as the supplied sample workbook.
    Account-specific closing balances are intentionally not fabricated when source
    statements do not expose a reliable closing-balance field.
    """
    wb=Workbook(); ws=wb.active; ws.title='Reconciliation'; audit=wb.create_sheet('Audit Trail')
    navy='17365D'; blue='D9EAF7'; white='FFFFFF'; thin=Side(style='thin',color='B7C9D6')
    account_label=os.path.splitext(data['account_name'])[0]
    vendor_label=os.path.splitext(data['vendor_name'])[0]
    ws.merge_cells('B2:G2'); ws['B2']='ACCOUNT RECONCILIATION'
    ws['B2'].font=Font(bold=True,size=16,color=white); ws['B2'].fill=PatternFill('solid',fgColor=navy)
    ws.merge_cells('B3:G3'); ws['B3']=f"{account_label} vs {vendor_label}"
    ws['B3'].font=Font(italic=True,color='44546A')
    summary=[
        ('Company ledger transactions',len(data['account'])),
        ('Vendor statement transactions',len(data['vendor'])),
        ('Matched references',len(data['matched'])),
        ('A. Payments in company ledger not in vendor statement',len(data['categories']['A'])),
        ('B. Debit notes / adjustments not matched',len(data['categories']['B'])),
        ('C. Vendor invoices not found in company ledger',len(data['categories']['C'])),
        ('D. Decimal / amount differences',len(data['categories']['D'])),
        ('E. Additional entries requiring review',len(data['categories']['E'])),
    ]
    r=5
    for label,val in summary:
        ws.cell(r,2,label); ws.cell(r,7,val); r+=1
    ws.cell(r+1,2,'Control check'); ws.cell(r+1,7,'Review required' if data['unmatched_account'] or data['unmatched_vendor'] or data['differences'] else 'Matched')
    sections=[
        (f"A. Payments in {account_label} not in {vendor_label}",'A'),
        (f"B. Debit note in {account_label} not matched in {vendor_label}",'B'),
        (f"C. Invoice in {vendor_label} not in {account_label}",'C'),
        ('D. Decimal differences','D'),
        ('E. Additional corrections found on recheck','E'),
    ]
    row=r+3
    audit.append(['Source','Date','Reference','Category','Particulars','Amount'])
    for c in range(1,7):
        audit.cell(1,c).font=Font(bold=True,color=white); audit.cell(1,c).fill=PatternFill('solid',fgColor=navy)
    for title,key in sections:
        ws.merge_cells(start_row=row,start_column=2,end_row=row,end_column=7)
        cell=ws.cell(row,2,title); cell.font=Font(bold=True,color=white); cell.fill=PatternFill('solid',fgColor=navy); row+=1
        for c,h in enumerate(['Date','Reference','Particulars',None,None,'Amount'],2):
            x=ws.cell(row,c,h)
            if h is not None: x.font=Font(bold=True); x.fill=PatternFill('solid',fgColor=blue); x.border=Border(bottom=thin)
        row+=1; total=0.0
        for t in data['categories'][key]:
            dt=t.get('date'); ref=t.get('reference',''); part=t.get('particulars','')
            amt=t.get('amount',t.get('difference',0))
            if key=='D':
                part=t.get('particulars','')
                amt=t.get('amount',t.get('difference',0))
            vals=[dt,ref,part,None,None,amt]
            for c,v in enumerate(vals,2): ws.cell(row,c,v)
            total+=float(amt or 0)
            audit.append([t.get('source','Compared ledgers'),dt,ref,key,part,amt])
            row+=1
        ws.cell(row,2,'Total'); ws.cell(row,7,total); ws.cell(row,2).font=Font(bold=True); ws.cell(row,7).font=Font(bold=True); row+=2
    for col,width in {'A':3,'B':19,'C':25,'D':58,'E':4,'F':4,'G':20}.items(): ws.column_dimensions[col].width=width
    ws.freeze_panes='B5'; ws.sheet_view.showGridLines=False
    for rr in ws.iter_rows():
        for cell in rr:
            if cell.column==7 and isinstance(cell.value,(int,float)): cell.number_format='#,##0.00;[Red](#,##0.00)'
            if cell.value is not None: cell.alignment=Alignment(vertical='top',wrap_text=cell.column in (2,3,4))
    for col,width in {'A':22,'B':14,'C':24,'D':12,'E':58,'F':18}.items(): audit.column_dimensions[col].width=width
    audit.freeze_panes='A2'; audit.auto_filter.ref=f'A1:F{audit.max_row}'; audit.sheet_view.showGridLines=False
    for rr in audit.iter_rows(min_row=2):
        for cell in rr:
            if cell.column==2 and isinstance(cell.value,(datetime,date)): cell.number_format='dd-mmm-yyyy'
            if cell.column==6 and isinstance(cell.value,(int,float)): cell.number_format='#,##0.00;[Red](#,##0.00)'
    out=io.BytesIO(); wb.save(out); out.seek(0); return out
