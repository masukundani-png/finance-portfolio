import sys; from xl import *
wb=book()
h=sheet(wb,"History","Shoprite Holdings: reported figures","R million. Years to late June. Balance sheet lines grouped.",[40,13,13,13,13])
header(h,4,["Line","FY2023","FY2024","FY2025","FY2026"])
data=[('rev','Sales of merchandise',[214956,232088,252701,270775]),('ebit','Operating income',[10451,12237,14483,15513]),('ni','Net income',[5886,6248,7585,7945]),('da','Depreciation and amortisation',[7142,8120,9355,10011]),('capex','Capital expenditure',[6735,7762,8010,6828]),('ocf','Operating cash flow (reported)',[13201,17584,14969,20385]),('lp','Lease payments',[3282,3386,3870,4307]),('div','Dividends paid',[3370,3743,3985,4366]),('bb','Share buybacks',[318,239,1432,343]),
('cash','Cash and short-term investments',[13352,13020,10071,13122]),('rec','Receivables',[7484,7714,7455,7546]),('inv','Inventory',[25090,28366,29748,31711]),('oca','Other current assets',None),('fa','Property, equipment, goodwill and intangibles',[47607,54836,64326,66566]),('onc','Other non-current assets',None),('ta','Total assets',[102450,112328,124944,130789]),
('pay','Trade payables',[25106,32458,34084,36961]),('debt','Borrowings',[12972,8888,8856,6673]),('lease','Lease liabilities',[35582,40477,47020,49285]),('ol','Other liabilities',None),('eq','Total equity',[26278,27724,30117,33616])]
F={k:5+i for i,(k,_,_) in enumerate(data)}
for k,l,vals in data:
    r=F[k]; put(h,f'A{r}',l)
    for j in range(4):
        c=L(2+j)
        if vals: put(h,f'{c}{r}',vals[j],'n',inp=True)
    for j in range(4):
        c=L(2+j)
        if k=='oca': put(h,f'{c}{r}',[47965,50059,52867,56427][j]-0,'n')
for j,tc in enumerate([47965,50059,52867,56427]):
    c=L(2+j)
    put(h,f'{c}{F["oca"]}',f"={tc}-{c}{F['cash']}-{c}{F['rec']}-{c}{F['inv']}",'n')
    put(h,f'{c}{F["onc"]}',f"={c}{F['ta']}-SUM({c}{F['cash']}:{c}{F['oca']})-{c}{F['fa']}",'n')
    put(h,f'{c}{F["ol"]}',f"={c}{F['ta']}-{c}{F['eq']}-{c}{F['pay']}-{c}{F['debt']}-{c}{F['lease']}",'n')
a=sheet(wb,"Assumptions","Forecast drivers","Budget FY2026 uses only information up to FY2025 (back-test). FY2027 to FY2029 is the forward forecast.",[42,14,14,14,14,80])
header(a,4,["Driver","FY2026 budget","FY2027","FY2028","FY2029","Basis"])
H=lambda k,c:f"History!{c}{F[k]}"
drv=[('g','Sales growth',[f"=AVERAGE({H('rev','C')}/{H('rev','B')}-1,{H('rev','D')}/{H('rev','C')}-1)",.085,.07,.07],'p','Budget: two-year average. FY2027 includes a 53rd week'),
('m','Operating margin',[f"=AVERAGE({H('ebit','C')}/{H('rev','C')},{H('ebit','D')}/{H('rev','D')})",.0575,.057,.057],'p','FY2026 actual 5.7% operating margin. Management targets about 6% trading margin, a different measure'),
('int','Net finance cost / opening debt and leases',[0.084,0.085,0.085,0.085],'p','FY2025: operating profit less pre-tax profit of R10,350m'),
('tax','Tax and other, share of pre-tax profit',[0.267,0.27,0.27,0.27],'p','FY2025: net income against pre-tax profit'),
('dap','Depreciation / opening fixed assets',[f"={H('da','D')}/{H('fa','C')}",.155,.155,.155],'p','FY2025 ratio'),
('capex','Capital expenditure (Rm)',[7900,7700,8200,8700],'n','Budget: near FY2025. FY2027: management guidance about R7.7bn'),
('newl','New leases / sales',[.025,.025,.025,.025],'p','Assumption'),
('lp','Lease repayments / opening lease liability',[f"={H('lp','D')}/{H('lease','C')}",.092,.092,.092],'p','FY2025 ratio'),
('rec','Receivables / sales',[f"={H('rec','D')}/{H('rev','D')}",.028,.028,.028],'p','FY2025 ratio'),
('inv','Inventory / sales',[f"={H('inv','D')}/{H('rev','D')}",.118,.118,.118],'p','FY2025 ratio'),
('pay','Payables / sales',[f"={H('pay','D')}/{H('rev','D')}",.135,.134,.134],'p','FY2025 ratio'),
('rep','Net borrowings repaid (Rm)',[1000,1000,1000,500],'n','Assumption'),
('po','Dividends / net income',[f"={H('div','D')}/{H('ni','D')}",.55,.55,.55],'p','FY2025 ratio'),
('bb','Share buybacks (Rm)',[500,500,500,500],'n','Assumption')]
A={}
for i,(k,l,vals,f,b) in enumerate(drv):
    r=5+i; A[k]=r; put(a,f'A{r}',l); put(a,f'F{r}',b)
    for j,x in enumerate(vals):
        put(a,f'{L(2+j)}{r}',x,f,inp=not(isinstance(x,str)),key=(j==0 or k in('g','m')))
m=sheet(wb,"Forecast","Three-statement forecast","R million. FY2026 budget opens from FY2025 actual; FY2027 opens from FY2026 ACTUAL.",[44,15,14,14,14])
header(m,4,["Line","FY2026 budget","FY2027","FY2028","FY2029"])
lines=['INCOME STATEMENT','rev','ebit','fin','pbt','ni','CASH FLOW','da','dwc','ocf','capex','rep','lp','div','bb','dcash','BALANCE SHEET','cash','rec','inv','oca','fa','onc','ta','pay','debt','lease','ol','eq','tle','check']
names={'rev':'Sales','ebit':'Operating profit','fin':'Net finance cost','pbt':'Profit before tax','ni':'Net income','da':'Add: depreciation and amortisation','dwc':'Working capital movement','ocf':'Operating cash flow (before lease payments)','capex':'Capital expenditure','rep':'Borrowings repaid','lp':'Lease repayments','div':'Dividends','bb':'Buybacks','dcash':'Change in cash','cash':'Cash and investments','rec':'Receivables','inv':'Inventory','oca':'Other current assets','fa':'Fixed assets and intangibles','onc':'Other non-current assets','ta':'Total assets','pay':'Trade payables','debt':'Borrowings','lease':'Lease liabilities','ol':'Other liabilities','eq':'Equity','tle':'Total equity and liabilities','check':'Balance check (should be zero)'}
R={k:5+i for i,k in enumerate(lines)}
for k,r in R.items(): put(m,f'A{r}',names.get(k,k),bold=k.isupper() or k in('ni','dcash','ta','tle'))
for j in range(4):
    c=L(2+j); ac=c
    if j==0: op=lambda k:H(k,'D')
    elif j==1: op=lambda k:H(k,'E')
    else:
        pc=L(1+j); op=lambda k,pc=pc:f"{pc}{R[k]}"
    D=lambda k:f"Assumptions!{ac}{A[k]}"
    t=lambda k:f"{c}{R[k]}"
    f={'rev':f"={op('rev')}*(1+{D('g')})",'ebit':f"={t('rev')}*{D('m')}",'fin':f"=-({op('debt')}+{op('lease')})*{D('int')}",'pbt':f"={t('ebit')}+{t('fin')}",'ni':f"={t('pbt')}*(1-{D('tax')})",
    'da':f"={op('fa')}*{D('dap')}",'dwc':f"=({t('pay')}-{op('pay')})-({t('rec')}-{op('rec')})-({t('inv')}-{op('inv')})",'ocf':f"={t('ni')}+{t('da')}+{t('dwc')}",'capex':f"=-{D('capex')}",'rep':f"=-{D('rep')}",'lp':f"=-{op('lease')}*{D('lp')}",'div':f"=-{t('ni')}*{D('po')}",'bb':f"=-{D('bb')}",'dcash':f"={t('ocf')}+SUM({c}{R['capex']}:{c}{R['bb']})",
    'cash':f"={op('cash')}+{t('dcash')}",'rec':f"={t('rev')}*{D('rec')}",'inv':f"={t('rev')}*{D('inv')}",'oca':f"={op('oca')}",'fa':f"={op('fa')}+{D('capex')}+{t('rev')}*{D('newl')}-{t('da')}",'onc':f"={op('onc')}",'ta':f"=SUM({c}{R['cash']}:{c}{R['onc']})",
    'pay':f"={t('rev')}*{D('pay')}",'debt':f"={op('debt')}-{D('rep')}",'lease':f"={op('lease')}+{t('rev')}*{D('newl')}+{t('lp')}",'ol':f"={op('ol')}",'eq':f"={op('eq')}+{t('ni')}+{t('div')}+{t('bb')}",'tle':f"=SUM({c}{R['pay']}:{c}{R['eq']})",'check':f"=ROUND({t('ta')}-{t('tle')},3)"}
    for k,x in f.items(): put(m,f'{c}{R[k]}',x,'n',bold=k in('ni','dcash','ta','tle'))
v=sheet(wb,"Variance","FY2026: budget against actual","R million. Positive variance = favourable.",[44,14,14,16,13,70])
header(v,4,["Line","Budget","Actual","Variance","Var %","Comment"])
items=[('Sales','rev','rev',1),('Operating profit','ebit','ebit',1),('Net income','ni','ni',1),('Inventory','inv','inv',-1),('Trade payables','pay','pay',1),('Capital expenditure','capex','capex',-1),('Cash and investments','cash','cash',1),('Borrowings','debt','debt',-1),('Lease liabilities','lease','lease',-1)]
for i,(l,b,ak,sign) in enumerate(items):
    r=5+i; put(v,f'A{r}',l)
    put(v,f'B{r}',f"=ABS(Forecast!B{R[b]})",'n'); put(v,f'C{r}',f"={H(ak,'E')}",'n')
    put(v,f'D{r}',f"=(C{r}-B{r})*{sign}",'n'); put(v,f'E{r}',f"=IF(B{r}=0,0,D{r}/B{r})",'p')
put(v,'A15','Operating profit bridge',bold=True)
for r,l,f in [(16,'Budget operating profit','=B6'),(17,'Sales volume and price effect',f"=(C5-B5)*Assumptions!B{A['m']}"),(18,'Margin effect','=(C6/C5-B6/B5)*C5'),(19,'Actual operating profit','=SUM(B16:B18)')]:
    put(v,f'A{r}',l); put(v,f'B{r}',f,'n',bold=r in(16,19))
sources(wb,[("Income statement, balance sheet, cash flow","https://stockanalysis.com/quote/jse/SHP/financials/ and its balance-sheet and cash-flow pages (S&P Global data). Tie to the audited statements before sending."),
("Pre-tax profit, management targets","https://businesstech.co.za/news/?p=873057 and https://quartr.com/events/shoprite-holdings-shp-h2-2026_F9mgZcLL"),
("Restatements","Prior years have been restated for discontinued operations; the back-test is affected slightly."),
("Grouping","Lease payments shown under financing; operating cash flow therefore differs from the reported figure.")])
wb.save('04_Shoprite_Forecast_and_Variance/Shoprite_Forecast_Model.xlsx')
com=['Missed: growth slowed to about 7% from the two-year average of 8.4%','Beat: margin ahead of plan','Beat','Slightly below plan','On plan','Underspend: check whether projects slipped','Ahead: lower capex, lower debt repaid than cash generated','Paid down faster than planned','On plan']
from openpyxl.styles import Font
for i,c in enumerate(com): put(v,f'F{5+i}',c)
wb.save('04_Shoprite_Forecast_and_Variance/Shoprite_Forecast_Model.xlsx')
