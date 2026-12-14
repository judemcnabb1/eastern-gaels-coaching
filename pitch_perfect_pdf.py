from io import BytesIO
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak
from reportlab.graphics.shapes import Drawing, Rect, String, Line, Circle, Polygon
from pitch_perfect import TARGET
from pitch_perfect_data import load

def build_pdf():
    data=load()
    WEEKS=data['weeks']
    AS_OF=data['as_of']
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
    d=Drawing(480,250)
    fraction=max(0,min(1,total/TARGET))
    d.add(Rect(58,36,40,200,rx=20,ry=20,fillColor=pale,strokeColor=green,strokeWidth=2))
    d.add(Rect(64,40,28,192*fraction,fillColor=colors.HexColor('#23834e'),strokeColor=None))
    d.add(Circle(78,30,25,fillColor=green,strokeColor=None))
    d.add(String(78,24,str(total),fontSize=17,fontName='Helvetica-Bold',fillColor=colors.white,textAnchor='middle'))
    for n in range(0,101,10):
        y=40+192*n/100
        d.add(Line(103,y,113,y,strokeColor=green))
        d.add(String(118,y-4,str(n),fontSize=10,fillColor=green))
    y=40+192*fraction
    d.add(Line(48,y,103,y,strokeColor=colors.HexColor('#D4A72C'),strokeWidth=2))
    d.add(String(190,176,f'{total/TARGET:.0%}',fontSize=42,fontName='Helvetica-Bold',fillColor=green))
    d.add(String(190,150,f'{total} of {TARGET} registrations',fontSize=15,fillColor=green))
    d.add(String(190,126,f'{max(0,TARGET-total)} places remaining',fontSize=13))
    d.add(String(190,95,money(total*25000)+' nominal registration value',fontSize=12))
    d.add(String(190,74,money(TARGET*25000)+' overall target',fontSize=12))
    story.append(d)
    table([['Financial measure','Value'],['Cancellations',str(data['cancellations']) if 'cancellations' in data else 'Re-upload CSV'],['Payment errors',str(data['payment_errors']) if 'payment_errors' in data else 'Re-upload CSV'],['Recorded payments',money(sum(w[4] for w in WEEKS))],['Potential monthly income',money(monthly*2084)],['Projected 12-month gross value',money(monthly*2084*12+upfront*25000)],['Nominal registration value',money(total*25000)],['Nominal target',money(TARGET*25000)]],[310,170])
    story.append(PageBreak())
    p('Weekly recruitment','Heading2')
    d=Drawing(480,125)
    peak=max(1,max(w[1] for w in WEEKS))
    for i,(week,n,m,u,paid) in enumerate(WEEKS):
        x=20+i*440/max(1,len(WEEKS)); h=n/peak*80
        d.add(Polygon([x+44,20,x+52,26,x+52,26+h,x+44,20+h],fillColor=colors.HexColor('#0B5032'),strokeColor=None))
        d.add(Rect(x,20,44,h,fillColor=colors.HexColor('#23834e'),strokeColor=None))
        d.add(Polygon([x,20+h,x+8,26+h,x+52,26+h,x+44,20+h],fillColor=colors.HexColor('#D4A72C'),strokeColor=None))
        d.add(String(x+22,33+h,str(n),textAnchor='middle',fontSize=10))
        d.add(String(x+22,5,week,textAnchor='middle',fontSize=9))
    story.append(d)
    p('Cumulative progress towards 100','Heading2')
    d=Drawing(480,125)
    d.add(Line(20,110,460,110,strokeColor=colors.HexColor('#D4A72C'),strokeDashArray=[4,3]))
    d.add(String(460,114,'100 target',fontSize=9,textAnchor='end'))
    running=0
    previous=None
    for i,(week,n,m,u,paid) in enumerate(WEEKS):
        running+=n
        x=42+i*440/max(1,len(WEEKS)); y=20+90*running/TARGET
        if previous:
            d.add(Line(previous[0],previous[1]-3,x,y-3,strokeColor=colors.HexColor('#B8D4C2'),strokeWidth=4))
            d.add(Line(previous[0],previous[1],x,y,strokeColor=green,strokeWidth=2))
        d.add(Circle(x,y,4,fillColor=green,strokeColor=None))
        d.add(String(x,y+9,str(running),fontSize=10,textAnchor='middle'))
        d.add(String(x,5,week,fontSize=9,textAnchor='middle'))
        previous=(x,y)
    story.append(d)
    rows=[['Week commencing','New entries','Cumulative','Recorded payments']]
    running=0
    for i,(week,n,m,u,paid) in enumerate(WEEKS):
        running+=n
        rows.append([week+(' (latest)' if i==len(WEEKS)-1 else ''),str(n),str(running),money(paid)])
    table(rows,[135,90,100,155])
    story.append(Spacer(1,10))
    story.append(PageBreak())
    p('Fundraising milestones','Heading2')
    d=Drawing(480,230)
    for i,n in enumerate((25,50,75,100)):
        x=35+i*115; h=145*n/100; f=h*min(1,total/n)
        d.add(Rect(x,45,55,h,fillColor=pale,strokeColor=None))
        d.add(Polygon([x+55,45,x+65,53,x+65,53+h,x+55,45+h],fillColor=colors.HexColor('#B8D4C2'),strokeColor=None))
        d.add(Rect(x,45,55,f,fillColor=colors.HexColor('#23834E'),strokeColor=None))
        d.add(Polygon([x+55,45,x+65,53,x+65,53+f,x+55,45+f],fillColor=colors.HexColor('#0B5032'),strokeColor=None))
        d.add(Polygon([x,45+f,x+10,53+f,x+65,53+f,x+55,45+f],fillColor=colors.HexColor('#D4A72C'),strokeColor=None))
        d.add(String(x+28,60+h,str(n)+' entries',fontSize=11,textAnchor='middle',fillColor=green))
        d.add(String(x+28,27,'€'+format(n*250,','),fontSize=11,textAnchor='middle'))
        d.add(String(x+28,12,'Achieved' if total>=n else str(n-total)+' to go',fontSize=10,textAnchor='middle',fillColor=green))
    story.append(d)
    p('Green shows total registrations; pale green shows remaining entries to each milestone. Euro values are nominal gross fundraising targets.')
    p('Committee insights','Heading2')
    p(f'{monthly} monthly subscriptions ({monthly/total:.1%}) and {upfront} upfront payments. Next milestone: {next((n for n in (25,50,75,100) if n>total),100)} entries, requiring {max(0,next((n for n in (25,50,75,100) if n>total),100)-total)} more. At 10 new entries per week, approximately {(max(0,TARGET-total)+9)//10} weeks remain.')
    p('Data notes','Heading2')
    p('Purchase entries are not verified unique individuals. Payments are grouped by entry cohort, not a complete recurring transaction ledger. Projections assume all monthly payments continue for 12 months. The latest recorded week may be incomplete. Figures are a fixed export snapshot, not a live feed.')
    def footer(c,doc):
        c.setFont('Helvetica',9);c.setFillColor(green);c.drawString(42,24,'Eastern Gaels GAC | Pitch Perfect');c.drawRightString(553,24,str(doc.page))
    SimpleDocTemplate(out,pagesize=A4,leftMargin=42,rightMargin=42,topMargin=35,bottomMargin=42,title='Pitch Perfect Fundraising Report').build(story,onFirstPage=footer,onLaterPages=footer)
    return out.getvalue()
