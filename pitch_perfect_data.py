"""Validate full Pitch Perfect purchase exports and persist aggregate data only."""
import csv, io, os, json, tempfile
from datetime import datetime, timedelta, timezone
from decimal import Decimal, InvalidOperation
BASE=os.path.dirname(os.path.abspath(__file__))
DATA_DIR=os.environ.get('DATA_DIR',os.path.dirname(os.environ['DATABASE_PATH']) if os.environ.get('DATABASE_PATH') else BASE)
PATH=os.path.join(DATA_DIR,'pitch_perfect_current.json')
DEFAULT={'weeks':[('26 Oct',1,1,0,2084),('2 Nov',11,10,1,45840),('9 Nov',11,11,0,22924),('16 Nov',5,5,0,10420),('23 Nov',7,5,2,60420)],'as_of':'26 November 2026, 18:55','best_day':'2 November','best_day_count':10}
def load():
    try:
        with open(PATH,encoding='utf-8') as f:return json.load(f)
    except FileNotFoundError:return DEFAULT
def parse(raw):
    reader=csv.DictReader(io.StringIO(raw.decode('utf-8-sig')))
    required={'Unique Id','State','Product','Amount Paid','Quantity','Paid At'}
    if not required.issubset(reader.fieldnames or []):raise ValueError('Please select a full Pitch Perfect purchase export with the original CSV columns.')
    weeks={}; days={}; seen=set(); cancellations=0; payment_errors=0
    for row in reader:
        product=(row.get('Product') or '').strip()
        if product not in ('Pitch Perfect - Monthly','Pitch Perfect Fundraising - All together now'):continue
        state=(row.get('State') or '').strip().lower()
        cancelled=state=='subscription_cancelled' and product=='Pitch Perfect - Monthly'
        errored=state=='subscription_errored' and product=='Pitch Perfect - Monthly'
        if state not in ('paid','subscribed') and not cancelled and not errored:continue
        uid=(row.get('Unique Id') or '').strip()
        if not uid or uid in seen:raise ValueError('Missing or duplicate purchase ID.')
        seen.add(uid)
        try:
            q=int(row['Quantity']); amount=Decimal(row['Amount Paid'].strip().replace('€','').replace(',',''))
            if q!=1 or not amount.is_finite() or amount<0 or amount*100!=int(amount*100):raise ValueError()
            dt=datetime.fromisoformat(row['Paid At'].strip().replace('Z','+00:00'))
            if dt.tzinfo:dt=dt.astimezone(timezone.utc)
            day=dt.date()
        except (ValueError,TypeError,InvalidOperation,OverflowError,AttributeError):raise ValueError('Invalid quantity, payment amount or paid date in a Pitch Perfect row.')
        monday=day-timedelta(days=day.weekday())
        w=weeks.setdefault(monday,[0,0,0,0]);w[0]+=1;w[3]+=int(amount*100)
        if cancelled:cancellations+=1
        elif errored:payment_errors+=1
        else:w[1 if product=='Pitch Perfect - Monthly' else 2]+=1
        days[day]=days.get(day,0)+1
    if not seen:raise ValueError('No eligible Pitch Perfect purchases found. Existing figures have been retained.')
    if len(seen)>100:raise ValueError('Export exceeds the Club 100 target; please review before importing.')
    start=min(weeks); end=max(weeks); result=[]
    if (end-start).days>730:raise ValueError('Purchase date range is unexpectedly long.')
    while start<=end:
        result.append([start.strftime('%d %b %y').lstrip('0'),*weeks.get(start,[0,0,0,0])]);start+=timedelta(days=7)
    best=max(days,key=days.get)
    return {'cancellations':cancellations,'payment_errors':payment_errors,'weeks':result,'as_of':datetime.now(timezone.utc).strftime('%d %B %Y, %H:%M UTC'),'best_day':best.strftime('%d %B %Y'),'best_day_count':days[best]}
def save(raw):
    data=parse(raw)
    os.makedirs(DATA_DIR,exist_ok=True)
    fd,tmp=tempfile.mkstemp(dir=DATA_DIR,prefix='pitch-perfect-',suffix='.tmp')
    try:
        with os.fdopen(fd,'w',encoding='utf-8') as f:json.dump(data,f)
        os.replace(tmp,PATH)
    finally:
        if os.path.exists(tmp):os.unlink(tmp)
    return data
