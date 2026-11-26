from io import BytesIO
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.graphics.shapes import Drawing, Rect, String, Line
from pitch_perfect import WEEKS, TARGET, AS_OF

def build_pdf():
    out=BytesIO()
    green=colors.HexColor('#123B2B')
    pale=colors.HexColor('#E8F2EB')
    styles=getSampleStyleSheet()
    for name in ('Title','Heading2'):
        styles[name].textColor=green
    total=sum(w[1] for w in WEEKS)
    monthly=sum(w[2] for w in WEEKS)
    upfront=sum(w[3] for w in WEEKS)
    money=lambda cents: '€'+format(cents/100,',.2f')
    story=[]
    def p(s,style='BodyText'):story.append(Paragraph(s,styles[style]))
    def table(rows,widths):
        t=Table(rows,colWidths=widths,repeatRows=1)
        t.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,0),green),('TEXTCOLOR',(0,0),(-1,0),colors.white),('FONTNAME',(0,0),(-1,0),'Helvetica-Bold'),('ROWBACKGROUNDS',(0,1),(-1,-1),[pale,colors.white]),('BOTTOMPADDING',(0,0),(-1,-1),8),('TOPPADDING',(0,0),(-1,-1),8),('VALIGN',(0,0),(-1,-1),'MIDDLE')]))
        story.append(t)
    p('EASTERN GAELS GAC','Heading2')
    p('Pitch Perfect | Club 100 Draw','Title')
    p('Fundraising progress report • '+AS_OF)
    p('Participation barometer','Heading2')
    d=Drawing(480,55)
    d.add(Rect(0,18,480,20,fillColor=pale,strokeColor=None))
    d.add(Rect(0,18,480*min(1,total/TARGET),20,fillColor=green,strokeColor=None))
    d.add(String(0,43,f'{total} / {TARGET} entries secured ({total/TARGET:.0%})',fontSize=13,fillColor=green))
    d.add(String(0,4,f'{max(0,TARGET-total)} places remaining',fontSize=10))
    story.append(d)
    table([['Financial measure','Value'],['Recorded payments',money(monthly*2084+upfront*25000)],['Potential monthly income',money(monthly*2084)],['Projected 12-month gross value',money(monthly*2084*12+upfront*25000)],['Nominal value secured',money(total*25000)],['Nominal target',money(TARGET*25000)]],[310,170])
    p('Weekly recruitment','Heading2')
    d=Drawing(480,125)
    peak=max(1,max(w[1] for w in WEEKS))
    for i,(week,n,m,u) in enumerate(WEEKS):
        x=30+i*90; h=n/peak*80
        d.add(Rect(x,20,44,h,fillColor=green,strokeColor=None))
        d.add(String(x+22,25+h,str(n),textAnchor='middle',fontSize=10))
        d.add(String(x+22,5,week,textAnchor='middle',fontSize=9))
    story.append(d)
    rows=[['Week commencing','New entries','Cumulative','Recorded payments']]
    running=0
    for i,(week,n,m,u) in enumerate(WEEKS):
        running+=n
        rows.append([week+(' (partial)' if i==len(WEEKS)-1 else ''),str(n),str(running),money(m*2084+u*25000)])
    table(rows,[135,90,100,155])
    story.append(Spacer(1,10))
    p('Committee insights','Heading2')
    p(f'{monthly} monthly subscriptions ({monthly/total:.1%}) and {upfront} upfront payments. Next milestone: 50 entries, requiring {max(0,50-total)} more. At 10 new entries per week, approximately {(max(0,TARGET-total)+9)//10} weeks remain.')
    p('Data notes','Heading2')
    p('Purchase entries are not verified unique individuals. Payments are grouped by entry cohort, not a complete recurring transaction ledger. Projections assume all monthly payments continue for 12 months. The latest week is incomplete. Figures are a fixed export snapshot, not a live feed.')
    def footer(c,doc):
        c.setFont('Helvetica',9);c.setFillColor(green);c.drawString(42,24,'Eastern Gaels GAC | Pitch Perfect');c.drawRightString(553,24,str(doc.page))
    SimpleDocTemplate(out,pagesize=A4,leftMargin=42,rightMargin=42,topMargin=35,bottomMargin=42,title='Pitch Perfect Fundraising Report').build(story,onFirstPage=footer,onLaterPages=footer)
    return out.getvalue()
