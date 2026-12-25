"""Conservative text-PDF transaction candidate extraction. No OCR or network requests."""
import re
from datetime import datetime
import pdfplumber
import pandas as pd

DATE = r'(?:\d{1,2}[/-]\d{1,2}(?:[/-]\d{2,4})?|\d{4}-\d{2}-\d{2})'
MONEY = r'\(?[-+]?\$?\d{1,3}(?:,\d{3})*(?:\.\d{2})\)?|\(?[-+]?\$?\d+\.\d{2}\)?'
DATE_START = re.compile(r'^\s*(' + DATE + r')\s+(.+)$')
AMOUNT_END = re.compile(r'(?<!\w)(' + MONEY + r')\s*$')
SKIP = re.compile(r'\b(?:beginning balance|ending balance|opening balance|closing balance|available balance|total deposits|total withdrawals|daily balance|statement period|account number|page \d+|subtotal|total fees|balance forward)\b', re.I)
KEYWORDS = re.compile(r'\b(?:transaction|date|description|debit|credit|withdrawal|deposit|amount|balance)\b', re.I)

def money(s):
    v=s.strip().replace('$','').replace(',','')
    negative=v.startswith('-') or (v.startswith('(') and v.endswith(')'))
    v=v.strip('()+-')
    return -float(v) if negative else float(v)

def parse_date(s, year):
    for fmt in ('%Y-%m-%d','%m/%d/%Y','%m-%d-%Y','%m/%d/%y','%m-%d-%y'):
        try: return datetime.strptime(s,fmt).strftime('%Y-%m-%d')
        except ValueError: pass
    for fmt in ('%m/%d','%m-%d'):
        try: return datetime.strptime(f'{s}/{year}' if '/' in s else f'{s}-{year}',fmt+'/%Y' if '/' in s else fmt+'-%Y').strftime('%Y-%m-%d')
        except ValueError: pass
    raise ValueError('unrecognized date')

def classify(desc, amount):
    d=desc.lower()
    if any(x in d for x in ('refund','reimbursement','returned purchase','merchant credit')) and amount>0:
        return 'Review',''  # reimbursement eligibility must be verified
    if any(x in d for x in ('transfer','zelle','venmo','cash app','paypal','deposit at atm','mobile deposit','check deposit')):
        return 'Review',''
    if amount>0 and any(x in d for x in ('payroll','salary','direct deposit employer')):
        return 'Income','Payroll'
    if amount<0:
        for tokens,cat in [(['rent','lease'],'Housing'),(['grocery','supermarket'],'Groceries'),(['restaurant','cafe','coffee'],'Dining'),(['utility','electric','water bill'],'Utilities'),(['metro','transit','uber','lyft'],'Transportation'),(['loan payment','credit card payment'],'Debt payment')]:
            if any(x in d for x in tokens): return 'Expense',cat
    return 'Review',''

def extract_pdf(file_bytes, filename, fallback_year=2026):
    """Return (candidate DataFrame, diagnostics). Fail closed on unparseable lines."""
    from io import BytesIO
    rows=[]; warnings=[]; candidates=0; pages=0
    with pdfplumber.open(BytesIO(file_bytes)) as pdf:
        pages=len(pdf.pages)
        if pages>30: raise ValueError('Maximum 30 pages per PDF in this demo.')
        for page_no,page in enumerate(pdf.pages,1):
            text=page.extract_text(layout=False) or ''
            if not text.strip():
                warnings.append(f'{filename} page {page_no}: no selectable text (possibly scanned).')
                continue
            for line in text.splitlines():
                match=DATE_START.match(line)
                if not match: continue
                rest=match.group(2).strip()
                if SKIP.search(rest): continue
                candidates+=1
                try: date=parse_date(match.group(1),fallback_year)
                except ValueError:
                    warnings.append(f'{filename} page {page_no}: could not interpret a transaction date.')
                    continue
                # Support one signed amount, or two trailing debit/credit columns; never guess sign for unsigned amounts.
                amounts=list(re.finditer(r'(?<![\w/])'+MONEY+r'(?![\w/])',rest))
                if not amounts:
                    warnings.append(f'{filename} page {page_no}: date-like row without a readable amount.')
                    continue
                # Strip last amount; if two trailing monetary columns, this could be amount + balance.
                last=amounts[-1]; desc=rest[:last.start()].strip(' -|')
                raw=last.group(0)
                if not desc:
                    warnings.append(f'{filename} page {page_no}: missing description.')
                    continue
                if len(amounts)>1:
                    # Ambiguous amount/balance or debit/credit column layout: do not silently choose.
                    warnings.append(f'{filename} page {page_no}: multiple amounts on a dated row; verify manually (not imported).')
                    continue
                amount=money(raw)
                # Without an explicit sign or directional indicator, do not assume debit/credit.
                explicit=raw.strip().startswith(('-', '+', '('))
                d=desc.lower()
                if not explicit:
                    if re.search(r'\b(debit|withdrawal|payment|purchase|paid|pos)\b',d): amount=-abs(amount)
                    elif re.search(r'\b(credit|deposit|refund|payroll|salary|interest paid)\b',d): amount=abs(amount)
                    else:
                        warnings.append(f'{filename} page {page_no}: unsigned amount with unclear direction (not imported).')
                        continue
                kind,cat=classify(desc,amount)
                rows.append((date,desc,amount,kind,cat))
    df=pd.DataFrame(rows,columns=['Date','Description','Amount','Type','Category'])
    return df, {'filename':filename,'pages':pages,'dated_lines':candidates,'imported':len(df),'warnings':warnings}
