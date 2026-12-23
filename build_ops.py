import random, pandas as pd, datetime as dt
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Font, PatternFill
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.pivot.table import TableDefinition,Location,PivotField,FieldItem,RowColField,DataField
from openpyxl.pivot.cache import CacheDefinition,CacheSource,WorksheetSource,CacheField,SharedItems
from openpyxl.pivot.fields import Text
random.seed(11)
depts=['Customer Support','Finance','HR','IT','Operations']; slow={'IT':1.3,'Operations':1.6}
emps={f'{n}':depts[i%5] for i,n in enumerate('Aman Priya Rahul Neha Arjun Simran Karan Pooja Vikram Anjali Rohit Kavya Manish Isha Deepak Ritu Sahil Meera Nitin Tanya'.split())}
SLA={'High':2,'Medium':4,'Low':7}; asof=dt.date(2025,12,31); rows=[]
for i in range(1,901):
    e=random.choice(list(emps)); d=emps[e]; a=dt.date(2025,1,1)+dt.timedelta(random.randrange(362)); p=random.choices(list(SLA),[2,5,3])[0]
    c=a+dt.timedelta(max(1,round(random.uniform(.3,1.15)*SLA[p]*slow.get(d,1))))
    if c>asof or random.random()<.04: c=None
    rows.append([f'T{i:04d}',e,d,a,a+dt.timedelta(SLA[p]),c,p])
cols=['task_id','employee','department','assigned_date','due_date','completed_date','priority']
raw=pd.DataFrame(rows,columns=cols,dtype=object)
for i in random.sample(range(900),30): raw.at[i,'department']=' '+raw.at[i,'department'].lower()
for i in random.sample(range(900),12): raw.at[i,'employee']=None
raw=pd.concat([raw,raw.sample(18,random_state=2)],ignore_index=True)
df=raw.copy(); canon={x.lower():x for x in depts}; fixed=sum(x not in depts for x in df.department); df.department=[canon[x.strip().lower()] for x in df.department]
dups=int(df.duplicated().sum()); df=df.drop_duplicates(); miss=int(df.employee.isna().sum()); df=df.dropna(subset=['employee']).sort_values('assigned_date')
wb=Workbook(); db=wb.active; db.title='Dashboard'; mr=wb.create_sheet('Monthly_Report'); d=wb.create_sheet('Data'); rw=wb.create_sheet('Raw_Data'); ck=wb.create_sheet('Checks'); ls=wb.create_sheet('Lists')
head=cols+['month','status','tat_days','sla']; d.append(head)
for k,r in enumerate(df.values.tolist(),2):
    r=[None if pd.isna(x) else x for x in r]
    d.append(r+[r[3].strftime('%Y-M%m'),f'=IF(F{k}<>"","Completed",IF(Lists!$D$1>E{k},"Overdue","Open"))',f'=IF(F{k}="","",F{k}-D{k})',f'=IF(F{k}<>"",IF(F{k}<=E{k},"Met","Breached"),IF(Lists!$D$1>E{k},"Breached","Pending"))'])
    for c in 'DEF': d[f'{c}{k}'].number_format='dd-mmm-yy'
rw.append(cols)
for r in raw.where(raw.notna(),None).values.tolist(): rw.append(r)
for r in [['Check','Rows','Action'],['Inconsistent department names',fixed,'Standardised'],['Duplicate records',dups,'Removed'],['Missing employee',miss,'Excluded'],['Blank completed date','','Kept: task still open'],['Clean records',len(df),'']]: ck.append(r)
months=[f'2025-M{m:02d}' for m in range(1,13)]
for i,x in enumerate(['All']+depts,1): ls.cell(i,1,x)
for i,x in enumerate(months,1): ls.cell(i,2,x)
ls['C1']='As-of date'; ls['D1']=asof; ls['D1'].number_format='dd-mmm-yyyy'
N=len(df)+1
R=lambda c:f'Data!${c}$2:${c}${N}'
def count(*cr): return 'COUNTIFS('+','.join(f'{R(c)},{v}' for c,v in cr)+')'
def sla(*cr):
    m=count(*cr,('K','"Met"')); b=count(*cr,('K','"Breached"')); return f'=IFERROR({m}/({m}+{b}),0)'
def hdr(ws,row,vals):
    for j,v in enumerate(vals,1): c=ws.cell(row,j,v); c.font=Font(name='Arial',bold=True,color='FFFFFF'); c.fill=PatternFill('solid',fgColor='1F4E78')
def pick(ws,cell,ref,val):
    v=DataValidation(type='list',formula1=ref); ws.add_data_validation(v); v.add(cell); ws[cell]=val; ws[cell].fill=PatternFill('solid',fgColor='FFF2CC')
# dashboard
db['A1']='Operations KPI & SLA Dashboard 2025 (synthetic data)'; db['A2']='Department (select)'; pick(db,'B2','=Lists!$A$1:$A$6','All')
db['C2']='Filters KPIs and monthly trend'; f=('C','IF($B$2="All","*",$B$2)')
hdr(db,4,['Total tasks','Completed','Backlog','Overdue','SLA %','Avg TAT (days)'])
for j,x in enumerate(['='+count(f),'='+count(f,('I','"Completed"')),'=A5-B5','='+count(f,('I','"Overdue"')),sla(f),f'=IFERROR(AVERAGEIFS({R("J")},{R("C")},{f[1]}),0)'],1): db.cell(5,j,x).font=Font(name='Arial',bold=True,size=16)
db['E5'].number_format='0.0%'; db['F5'].number_format='0.0'
def table(top,title,keys,col,extra=()):
    hdr(db,top,[title,'Tasks','Completed','Overdue','SLA %','Avg TAT'])
    for i,k in enumerate(keys,top+1):
        cr=((col,f'$A{i}'),)+extra; db.cell(i,1,k)
        for j,x in enumerate(['='+count(*cr),'='+count(*cr,('I','"Completed"')),'='+count(*cr,('I','"Overdue"')),sla(*cr),f'=IFERROR(AVERAGEIFS({R("J")},'+','.join(f'{R(c)},{v}' for c,v in cr)+'),0)'],2): db.cell(i,j,x)
        db.cell(i,5).number_format='0.0%'; db.cell(i,6).number_format='0.0'
    end=top+len(keys)
    db.conditional_formatting.add(f'E{top+1}:E{end}',CellIsRule(operator='lessThan',formula=['0.75'],fill=PatternFill('solid',bgColor='F4CCCC')))
    db.conditional_formatting.add(f'E{top+1}:E{end}',CellIsRule(operator='greaterThanOrEqual',formula=['0.75'],fill=PatternFill('solid',bgColor='D9EAD3')))
    return end
a=table(7,'Department',depts,'C'); b=table(a+2,'Month',months,'H',(f,)); c=table(b+2,'Employee',list(emps),'B')
def chart(cls,title,col,s,e,pos):
    ch=cls(); ch.title=title; ch.title.overlay=False; ch.roundedCorners=False; ch.legend=None; ch.width=18
    ch.add_data(Reference(db,min_col=col,min_row=s,max_row=e),titles_from_data=True); ch.set_categories(Reference(db,min_col=1,min_row=s+1,max_row=e))
    ch.x_axis.delete=False; ch.y_axis.delete=False; db.add_chart(ch,pos)
chart(BarChart,'SLA % by department',5,7,a,'H4'); chart(LineChart,'Monthly SLA %',5,a+2,b,'H20'); chart(LineChart,'Monthly task volume',2,a+2,b,'H36'); chart(BarChart,'Workload by employee',2,b+2,c,'H52')
# monthly report
mr['A1']='Monthly Management Report'; mr['A2']='Month (select)'; pick(mr,'B2','=Lists!$B$1:$B$12','2025-M11')
mr['A3']='Status is as of the as-of date on the Lists sheet'
hdr(mr,4,['KPI','Selected month','Previous month','Change'])
prev='IFERROR(INDEX(Lists!$B$1:$B$12,MATCH($B$2,Lists!$B$1:$B$12,0)-1),"-")'
for i,k in enumerate(['Tasks assigned','Completed','Overdue','SLA %'],5):
    mr.cell(i,1,k)
    for j,m in ((2,'$B$2'),(3,prev)):
        cr=(('H',m),); mr.cell(i,j,sla(*cr) if k=='SLA %' else '='+count(*cr,*({'Completed':[('I','"Completed"')],'Overdue':[('I','"Overdue"')]}.get(k,[]))))
        if k=='SLA %': mr.cell(i,j).number_format='0.0%'
    mr.cell(i,4,f'=IF($B$2="2025-M01","n/a",B{i}-C{i})')
mr['D8'].number_format='+0.0%;-0.0%'
hdr(mr,10,['Department','Tasks','SLA %','Overdue'])
for i,x in enumerate(depts,11):
    mr.cell(i,1,x); mr.cell(i,2,'='+count(('H','$B$2'),('C',f'A{i}'))); mr.cell(i,3,sla(('H','$B$2'),('C',f'A{i}'))).number_format='0.0%'; mr.cell(i,4,'='+count(('H','$B$2'),('C',f'A{i}'),('I','"Overdue"')))
mr['A17']='Observations and actions'; mr['A17'].font=Font(name='Arial',bold=True)
worst='INDEX($A$11:$A$15,MATCH(MIN($C$11:$C$15),$C$11:$C$15,0))'
mr['A18']=f'="Lowest SLA: "&{worst}&" at "&TEXT(MIN($C$11:$C$15),"0%")&". Review its queue and handoffs."'
mr['A19']='="Best SLA: "&INDEX($A$11:$A$15,MATCH(MAX($C$11:$C$15),$C$11:$C$15,0))&". Share its working practices."'
mr['A20']='=IF(B7>0,B7&" tasks from this month are overdue: assign owners and clear oldest first.","No overdue tasks from this month.")'
mr['A21']='=IF($B$2="2025-M01","No earlier month to compare.",IF(B8<C8,"SLA fell from last month: check workload and staffing.","SLA held or improved from last month."))'
an=wb.create_sheet('Analysis',2); kd=wb.create_sheet('KPI_Definitions',3)
def block(top,heads,rows,pct=()):
    hdr(an,top,heads)
    for i,row in enumerate(rows,top+1):
        for j,v in enumerate(row,1):
            c=an.cell(i,j,v)
            if j in pct: c.number_format='0.0%'
# backlog ageing
ages=[('0-2 days',0,2),('3-7 days',3,7),('8-30 days',8,30),('Over 30 days',31,9999)]
block(1,['Overdue ageing (days past due)','Tasks'],[[n,f'=COUNTIFS({R("I")},"Overdue",{R("E")},"<="&(Lists!$D$1-{max(lo,1)}),{R("E")},">="&(Lists!$D$1-{hi}))'] for n,lo,hi in ages])
# priority
block(8,['Priority','Tasks','SLA %','Target','Status'],[[p,'='+count(('G',f'A{i}')),sla(('G',f'A{i}')),t,f'=IF(C{i}>=D{i},"On target","Below target")'] for i,(p,t) in enumerate([('High',.9),('Medium',.85),('Low',.8)],9)],(3,4))
# month-end snapshot backlog
ends=[dt.date(2025+(m==12),m%12+1,1)-dt.timedelta(1) for m in range(1,13)]
block(14,['Month end','Assigned to date','Completed to date','Backlog'],[[e,f'=COUNTIFS({R("D")},"<="&A{i})',f'=COUNTIFS({R("F")},"<="&A{i})',f'=B{i}-C{i}'] for i,e in enumerate(ends,15)])
for i in range(15,27): an[f'A{i}'].number_format='mmm-yy'
ch=LineChart(); ch.title='Month-end backlog'; ch.title.overlay=False; ch.roundedCorners=False; ch.legend=None
ch.add_data(Reference(an,min_col=4,min_row=14,max_row=26),titles_from_data=True); ch.set_categories(Reference(an,min_col=1,min_row=15,max_row=26)); ch.x_axis.delete=False; ch.y_axis.delete=False; ch.x_axis.number_format='mmm'; an.add_chart(ch,'G1')
# department x priority matrix
block(29,['SLA % by department','High','Medium','Low'],[[x]+[sla(('C',f'$A{i}'),('G',f'{col}$29')) for col in 'BCD'] for i,x in enumerate(depts,30)],(2,3,4))
an.conditional_formatting.add('B30:D34',CellIsRule(operator='lessThan',formula=['0.75'],fill=PatternFill('solid',bgColor='F4CCCC')))
an.conditional_formatting.add('E9:E11',CellIsRule(operator='equal',formula=['"Below target"'],fill=PatternFill('solid',bgColor='F4CCCC')))
hdr(kd,1,['KPI / field','Definition'])
for row in [['Task volume','Count of tasks by assigned date'],['Completed','Tasks with a completed date'],['Backlog','Tasks not completed as of the as-of date'],['Overdue','Open tasks past their due date'],['SLA %','Met / (Met + Breached); open tasks not yet due are excluded'],['TAT','Calendar days from assigned to completed'],['SLA days','High 2, Medium 4, Low 7'],['Targets (assumed)','High 90%, Medium 85%, Low 80%; dashboard threshold 75%'],['Month-end backlog','Assigned by month end minus completed by month end']]: kd.append(row)
kd.column_dimensions['B'].width=70
# formatting, validation, rules
for col,opts in (('C',','.join(depts)),('G','High,Medium,Low')):
    v=DataValidation(type='list',formula1=f'"{opts}"'); d.add_data_validation(v); v.add(f'{col}2:{col}{N}')
d.conditional_formatting.add(f'A2:K{N}',FormulaRule(formula=['$I2="Overdue"'],fill=PatternFill('solid',bgColor='F4CCCC')))
d.auto_filter.ref=f'A1:K{N}'
for ws in wb:
    for row in ws.iter_rows():
        for x in row:
            if not x.font.b: x.font=Font(name='Arial')
    for k in 'ABCDEFGHIJK': ws.column_dimensions[k].width=18
    ws.freeze_panes={'Dashboard':'A4','Monthly_Report':'A3'}.get(ws.title,'A2')
db['A1'].font=mr['A1'].font=Font(name='Arial',bold=True,size=14)
for num,field in enumerate(['department','employee','priority']):
    vals=sorted(df[field].unique())
    cache=CacheDefinition(cacheSource=CacheSource(type='worksheet',worksheetSource=WorksheetSource(ref=f'A1:K{N}',sheet='Data')),refreshOnLoad=True,
        cacheFields=[CacheField(name=h,sharedItems=SharedItems(_fields=[Text(v=v) for v in vals]) if h==field else SharedItems()) for h in head])
    pt=TableDefinition(name=f'pt_{field}',cacheId=num+1,dataCaption='Values',location=Location(ref=f'A3:B{len(vals)+4}',firstHeaderRow=1,firstDataRow=1,firstDataCol=1),
        pivotFields=[PivotField(axis='axisRow',showAll=False,items=[FieldItem(x=i) for i in range(len(vals))]+[FieldItem(t='default')]) if h==field else PivotField(dataField=h=='task_id',showAll=False) for h in head],
        rowFields=[RowColField(x=head.index(field))],dataFields=[DataField(name='Task count',fld=0,subtotal='count',baseField=0,baseItem=0)])
    pt.cache=cache; pv=wb.create_sheet(f'Pivot_{field.title()}'); pv.add_pivot(pt); pv.column_dimensions['A'].width=24
wb.save('Operations_SLA_Report.xlsx'); print(fixed,dups,miss,len(df))
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.chart.data import CategoryChartData
x=df.copy(); done=x.completed_date.notna(); x['met']=done & (x.completed_date.where(done,x.due_date)<=x.due_date)
x['closed']=done | (x.due_date<asof)
def rate(col): g=x[x.closed].groupby(col).met.mean(); return g.sort_values()
dp,pr=rate('department'),rate('priority'); total=x[x.closed].met.mean(); back=int((~done).sum()); over=int((~done&(x.due_date<asof)).sum())
prs=Presentation()
def slide(title,bul=None,data=None):
    s=prs.slides.add_slide(prs.slide_layouts[1 if bul else 5]); s.shapes.title.text=title; s.shapes.title.text_frame.paragraphs[0].font.size=Pt(28)
    if bul:
        tf=s.placeholders[1].text_frame; tf.text='\n'.join(bul)
        for p in tf.paragraphs: p.font.size=Pt(20)
    else:
        cd=CategoryChartData(); cd.categories=list(data.index); cd.add_series('SLA %',[round(v*100,1) for v in data])
        g=s.shapes.add_chart(57,Inches(.6),Inches(1.7),Inches(8.8),Inches(5.2),cd).chart; g.has_legend=False; g.plots[0].has_data_labels=True; g.font.size=Pt(14)
slide('Operations performance, 2025',[f'Tasks: {len(x)}',f'SLA compliance: {total:.1%}',f'Backlog: {back}, of which overdue: {over}','As of 31 Dec 2025, synthetic sample data'])
slide(f'{dp.index[0]} has the lowest SLA compliance (%)',data=dp)
slide('SLA compliance by priority (%)',data=pr)
slide('Recommended actions',[f'{dp.index[0]} ({dp.iloc[0]:.0%}): map the process and find the slowest step',f'{dp.index[1]} ({dp.iloc[1]:.0%}): review staffing against task volume',f'Clear the {over} overdue tasks, oldest first','Check tasks due within one day each morning','Review SLA results weekly with team leads'])
prs.save('Operations_Management_Report.pptx')
open('README.md','w').write('''# Operations KPI and SLA Performance Reporting System
Tools: Excel (also opens in Google Sheets; check it there), Python to generate sample data.
Data: synthetic, 2025. Flow: Raw_Data > cleaning (Checks) > Data > KPIs > Dashboard, Analysis, Monthly_Report.
Files: Operations_SLA_Report.xlsx, Operations_Management_Report.pptx, build_ops.py
Monthly routine: add records to Data, extend ranges and PivotTable source, update the as-of date on Lists, Refresh All, choose the month.
Limits: formula ranges are fixed to the current rows; employee results do not account for task difficulty.
''')
print(total,back,over,dp.to_dict(),pr.to_dict())
