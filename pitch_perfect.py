"""Pitch Perfect aggregate snapshot; no purchaser personal data."""
from datetime import date
TARGET=100
from pitch_perfect_data import load
def render():
    data=load()
    WEEKS=data['weeks']
    AS_OF=data['as_of']
    total=sum(w[1] for w in WEEKS)
    monthly=sum(w[2] for w in WEEKS)
    upfront=sum(w[3] for w in WEEKS)
    received=sum(w[4] for w in WEEKS)
    pct=total/TARGET*100
    money=lambda cents:f'€{cents/100:,.2f}'
    kpis=[('Total registrations',f'{total} / {TARGET}'),('Places remaining',str(TARGET-total)),('Recorded payments',money(received)),('Potential monthly income',money(monthly*2084)),('Monthly subscriptions',str(monthly)),('Paid upfront',str(upfront)),('Cancellations',str(data['cancellations']) if 'cancellations' in data else 'Re-upload CSV'),('Payment errors',str(data['payment_errors']) if 'payment_errors' in data else 'Re-upload CSV')]
    cards=''.join(f'<div class="card kpi"><div class="stat">{v}</div><b>{k}</b></div>' for k,v in kpis)
    rows=''; bars=''; points=[]; running=0
    for i,(week,n,m,u,paid) in enumerate(WEEKS):
        running+=n
        rows+=f'<tr><td>{week}{" (latest)" if i==len(WEEKS)-1 else ""}</td><td>{n}</td><td>{running}</td><td>{money(paid)}</td></tr>'
        x=30+(i+.5)*490/len(WEEKS); h=n*145/max(w[1] for w in WEEKS)
        bars+=f'<polygon points="{x+25},175 {x+33},169 {x+33},{169-h} {x+25},{175-h}" fill="#0B5032"/><rect x="{x-25}" y="{175-h}" width="50" height="{h}" fill="#23834e"/><polygon points="{x-25},{175-h} {x-17},{169-h} {x+33},{169-h} {x+25},{175-h}" fill="#D4A72C"/><text x="{x}" y="{160-h}" text-anchor="middle">{n}</text><text x="{x}" y="196" text-anchor="middle">{week}</text>'
        points.append((x,175-running*1.5))
    line=' '.join(f'{x},{y}' for x,y in points)
    dots=''.join(f'<circle cx="{x}" cy="{y}" r="5" fill="#23834e"/><text x="{x}" y="{y-10}" text-anchor="middle">{sum(w[1] for w in WEEKS[:i+1])}</text><text x="{x}" y="196" text-anchor="middle">{WEEKS[i][0]}</text>' for i,(x,y) in enumerate(points))
    ticks=''.join(f'<line x1="80" x2="91" y1="{260-n*2.2}" y2="{260-n*2.2}" stroke="#64748b"/><text x="97" y="{264-n*2.2}" font-size="12">{n}</text>' for n in range(0,101,10))
    milestones='<svg viewBox="0 0 480 240" width="100%" role="img" aria-label="Progress towards fundraising milestones">'
    for i,n in enumerate((25,50,75,100)):
        x=35+i*115; h=145*n/100; f=h*min(1,total/n); y=170-h
        milestones+=f'<rect x="{x}" y="{y}" width="55" height="{h}" fill="#e7f1e9"/><polygon points="{x+55},170 {x+65},162 {x+65},{y-8} {x+55},{y}" fill="#b8d4c2"/><rect x="{x}" y="{170-f}" width="55" height="{f}" fill="#23834e"/><polygon points="{x+55},170 {x+65},162 {x+65},{162-f} {x+55},{170-f}" fill="#0b5032"/><polygon points="{x},{170-f} {x+10},{162-f} {x+65},{162-f} {x+55},{170-f}" fill="#D4A72C"/><text x="{x+28}" y="{y-14}" text-anchor="middle" font-size="13" font-weight="bold">{n}</text><text x="{x+28}" y="188" text-anchor="middle" font-size="12">€{n*250:,}</text><text x="{x+28}" y="205" text-anchor="middle" font-size="11">{"Achieved" if total>=n else str(n-total)+" to go"}</text>'
    milestones+='</svg><small>Green = total registrations; pale green = remaining to milestone. Values are nominal gross fundraising targets.</small>'
    return f'''<div class="hero"><div><div class="eyebrow">Current Fundraiser</div><h2>Pitch Perfect</h2><p>Club 100 Draw · Purchase export as at {AS_OF}</p></div></div>
    <div class="grid">{cards}</div>
    <div class="card" style="margin-top:16px"><h3>Club 100 fundraising barometer</h3><div style="display:flex;align-items:center;gap:24px;flex-wrap:wrap"><svg viewBox="0 0 145 310" width="145" role="img" aria-label="{total} of 100 entries"><rect x="25" y="35" width="48" height="230" rx="24" fill="#e7f1e9" stroke="#23834e" stroke-width="3"/><rect x="31" y="{260-pct*2.2}" width="36" height="{pct*2.2+8}" rx="5" fill="#23834e"/><circle cx="49" cy="275" r="27" fill="#23834e"/><text x="49" y="282" text-anchor="middle" fill="white" font-size="20" font-weight="bold">{total}</text>{ticks}</svg><div style="flex:1;min-width:180px"><div style="font-size:48px;font-weight:800;color:#23834e">{pct:.0f}%</div><h3>{total} of 100 registrations · {monthly+upfront} active entries</h3><p>{TARGET-total} places remaining</p><p><b>{money(total*25000)}</b> nominal registration value (before cancellations and payment errors)</p><p><b>{money(TARGET*25000)}</b> overall target</p><div style="height:16px;background:#e5e7eb;border-radius:9px;overflow:hidden"><div style="width:{min(100,pct)}%;height:100%;background:#23834e"></div></div></div></div></div>
    <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(280px,1fr));gap:16px;margin-top:16px"><div class="card"><h3>New entries by week</h3><svg viewBox="0 0 550 210" width="100%" style="font-size:12px"><line x1="20" x2="535" y1="175" y2="175" stroke="#aaa"/>{bars}</svg><small>Latest recorded week may be incomplete.</small></div><div class="card"><h3>Progress towards 100</h3><svg viewBox="0 0 550 210" width="100%" style="font-size:12px"><line x1="20" x2="535" y1="25" y2="25" stroke="#b68a25" stroke-dasharray="5 4"/><text x="530" y="17" text-anchor="end">100 target</text><line x1="20" x2="535" y1="175" y2="175" stroke="#aaa"/><polyline points="{line}" transform="translate(2 4)" fill="none" stroke="#B8D4C2" stroke-width="5"/><polyline points="{line}" fill="none" stroke="#23834e" stroke-width="3"/>{dots}</svg></div></div>
    <div class="card" style="margin-top:16px"><h3>Weekly recruitment and recorded payments</h3><div class="tw"><table><thead><tr><th>Week commencing</th><th>New entries</th><th>Running total</th><th>Payments recorded</th></tr></thead><tbody>{rows}</tbody></table></div></div>
    <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(280px,1fr));gap:16px;margin-top:16px"><div class="card"><h3>Fundraising milestones</h3>{milestones}</div><div class="card"><h3>Committee insights</h3><p><b>Momentum returning:</b> {WEEKS[-1][1]} entries in the latest recorded week; {WEEKS[-2][1] if len(WEEKS)>1 else 0} in the preceding week.</p><p><b>Monthly option preferred:</b> {monthly/total:.1%} of entries.</p><p><b>Strongest recruitment day:</b> {data['best_day']}, {data['best_day_count']} entries.</p><p><b>Best recorded payment cohort:</b> week commencing {max(WEEKS,key=lambda w:w[4])[0]}, {money(max(w[4] for w in WEEKS))}.</p><p><b>Projected 12-month gross value:</b> {money(monthly*2084*12+upfront*25000)} assuming all monthly payments continue.</p><p>At 5, 10 or 15 new entries per week, approximately {max(0,TARGET-total+4)//5}, {max(0,TARGET-total+9)//10} or {max(0,TARGET-total+14)//15} weeks remain.</p></div></div>
    <div class="card" style="margin-top:16px"><h3>Data notes</h3><p>Snapshot of {total} paid, subscribed, cancelled or payment-error purchase entries, not verified unique individuals. Weeks use first paid date. Recorded amounts are grouped by entry cohort, not a complete transaction ledger. The €25,000 target uses nominal €250 per entry; monthly pricing totals €250.08 over 12 payments. No purchaser names or contact details are stored here. Administrators can refresh this snapshot with a full purchase export.</p></div>'''
