import sys; from xl import *
wb=book()
a=sheet(wb,"Inputs","500 kWp solar PV for an Eswatini business: inputs","Emalangeni (E). Hypothetical business on a low-voltage time-of-use tariff.",[44,16,90])
header(a,4,["Assumption","Value","Basis"])
rows=[ # key,label,value,fmt,basis,key
('size','System size (kWp)',500,'n','Project definition',0),
('yield','Year 1 yield (kWh per kWp)',1550,'n','Assumption for Eswatini; confirm with a site irradiation study',1),
('deg','Annual panel degradation',0.005,'p','Assumption',0),
('cost','Installed cost per kWp (E)',15000,'n','Assumption; get 3 quotes. Reference: Tsamela 20 MW utility plant, over E400m (about E20,000/kWp)',1),
('self','Share of output used on site',0.90,'p','Assumption: daytime operating business',0),
('tariff','Avoided energy cost, year 1 (E/kWh)',1.90,'d','Estimate from 2024/25 EEC TOU rates escalated to 2026/27 (see below); confirm against actual bill',1),
('fit','Export feed-in tariff (E/kWh)',0.4351,'0.0000','EEC 2026/27 approved feed-in, TOU low-season standard 43.51c, excl. VAT',0),
('esc','Tariff escalation per year',0.07,'p','Assumption; approved average increase for 2026/27 was 13.61% before government relief',1),
('om','O&M and insurance per kWp (E)',180,'n','Assumption',0),
('inf','Cost inflation',0.05,'p','Assumption',0),
('inv','Inverter replacement, year 12, per kWp (E, today)',1200,'n','Assumption',0),
('tax','Corporate tax rate',0.25,'p','Assumption; confirm current rate and allowances with a tax adviser',0),
('dep','Tax write-off period (years)',5,'n','Assumption; business has enough taxable profit to use it',0),
('gear','Debt share of cost',0.70,'p','Assumption',0),
('kd','Interest rate on debt',0.115,'p','Prime of 10.50% (CBE, Sept 2026) plus 1.0% margin',0),
('tenor','Loan term (years)',10,'n','Assumption',0),
('ke','Cost of equity',0.17,'p','Assumption',1),
]
N={}
for i,(k,l,v,f,b,key) in enumerate(rows):
    r=5+i; N[k]=f'Inputs!$B${r}'; put(a,f'A{r}',l); put(a,f'B{r}',v,f,inp=True,key=bool(key)); put(a,f'C{r}',b)
r=5+len(rows); N['wacc']=f'Inputs!$B${r}'; put(a,f'A{r}','Discount rate (after-tax WACC)',bold=True)
put(a,f'B{r}',f"=(1-{N['gear']})*{N['ke']}+{N['gear']}*{N['kd']}*(1-{N['tax']})",'p',bold=True)
put(a,'A25','Tariff estimate',bold=True)
for r,(l,v,f) in enumerate([('T1 standard energy rate 2024/25 (E/kWh)',1.4707,'0.0000'),('T3 peak / T1 peak ratio 2024/25','=2.1620/2.0681','0.000'),('2025/26 average increase',0.08,'p'),('2026/27 average increase after relief',0.1174,'p')],26):
    put(a,f'A{r}',l); put(a,f'B{r}',v,f,inp=(r!=27))
put(a,'A30','Estimated T3 standard rate 2026/27'); put(a,'B30','=B26*B27*(1+B28)*(1+B29)','d'); put(a,'C30','Base case of E1.90 sits just above this because some solar hours fall in peak periods')
c=sheet(wb,"Cashflow","20-year cash flow","Year 0 is construction. Emalangeni.",[34]+[13]*21)
header(c,4,["Year"]+list(range(21)))
lab=['Generation (kWh)','Bill savings','Export income','O&M and insurance','Inverter replacement','Operating cash flow','Tax allowance','Tax on operating profit','Capital cost','Project cash flow','Cumulative project cash','Debt opening balance','Debt interest','Debt repayment','Equity cash flow','Debt service cover','Discount factor']
R={l:5+i for i,l in enumerate(lab)}
for l,r in R.items(): put(c,f'A{r}',l,bold=l in('Project cash flow','Equity cash flow'))
for y in range(21):
    col=L(2+y); p=L(1+y)
    def s(k,v,f='n'): put(c,f'{col}{R[k]}',v,f,bold=k in('Project cash flow','Equity cash flow'))
    s('Discount factor',f"=1/(1+{N['wacc']})^{col}$4",'0.000')
    if y==0:
        s('Capital cost',f"=-{N['size']}*{N['cost']}"); s('Project cash flow',f"={col}{R['Capital cost']}"); s('Cumulative project cash',f"={col}{R['Project cash flow']}")
        s('Equity cash flow',f"={col}{R['Capital cost']}*(1-{N['gear']})"); continue
    s('Generation (kWh)',f"={N['size']}*{N['yield']}*(1-{N['deg']})^({col}$4-1)")
    s('Bill savings',f"={col}{R['Generation (kWh)']}*{N['self']}*{N['tariff']}*(1+{N['esc']})^({col}$4-1)")
    s('Export income',f"={col}{R['Generation (kWh)']}*(1-{N['self']})*{N['fit']}*(1+{N['esc']})^({col}$4-1)")
    s('O&M and insurance',f"=-{N['size']}*{N['om']}*(1+{N['inf']})^({col}$4-1)")
    s('Inverter replacement',f"=IF({col}$4=12,-{N['size']}*{N['inv']}*(1+{N['inf']})^11,0)")
    s('Operating cash flow',f"=SUM({col}{R['Bill savings']}:{col}{R['Inverter replacement']})")
    s('Tax allowance',f"=IF({col}$4<={N['dep']},{N['size']}*{N['cost']}/{N['dep']},0)")
    s('Tax on operating profit',f"=-({col}{R['Operating cash flow']}-{col}{R['Tax allowance']})*{N['tax']}")
    s('Project cash flow',f"={col}{R['Operating cash flow']}+{col}{R['Tax on operating profit']}")
    s('Cumulative project cash',f"={p}{R['Cumulative project cash']}+{col}{R['Project cash flow']}")
    s('Debt opening balance',f"={N['size']}*{N['cost']}*{N['gear']}" if y==1 else f"=MAX(0,{p}{R['Debt opening balance']}-{p}{R['Debt repayment']})")
    s('Debt interest',f"={col}{R['Debt opening balance']}*{N['kd']}")
    s('Debt repayment',f"=IF({col}$4<={N['tenor']},-PMT({N['kd']},{N['tenor']},{N['size']}*{N['cost']}*{N['gear']})-{col}{R['Debt interest']},0)")
    s('Equity cash flow',f"={col}{R['Project cash flow']}-{col}{R['Debt interest']}*(1-{N['tax']})-{col}{R['Debt repayment']}")
    s('Debt service cover',f"=IF({col}$4<={N['tenor']},{col}{R['Project cash flow']}/({col}{R['Debt interest']}+{col}{R['Debt repayment']}),0)",'x')
o=sheet(wb,"Results","Results and sensitivity","All values flow from Inputs and Cashflow.",[40,16,16,16,16,16])
rng=lambda k:f"Cashflow!B{R[k]}:V{R[k]}"
items=[('Capital cost (E)',f"=-Cashflow!B{R['Capital cost']}",'n'),
('Year 1 operating cash flow (E)',f"=Cashflow!C{R['Operating cash flow']}",'n'),
('Project NPV (E)',f"=SUMPRODUCT({rng('Project cash flow')},{rng('Discount factor')})",'n'),
('Project IRR',f"=IRR({rng('Project cash flow')})",'p'),
('Equity IRR',f"=IRR({rng('Equity cash flow')})",'p'),
('Payback (years)',f"=COUNTIF(Cashflow!C{R['Cumulative project cash']}:V{R['Cumulative project cash']},\"<0\")+-INDEX(Cashflow!B{R['Cumulative project cash']}:V{R['Cumulative project cash']},COUNTIF({rng('Cumulative project cash')},\"<0\"))/INDEX(Cashflow!B{R['Project cash flow']}:V{R['Project cash flow']},COUNTIF({rng('Cumulative project cash')},\"<0\")+1)",'d'),
('Lowest debt service cover',f"=MIN(Cashflow!C{R['Debt service cover']}:L{R['Debt service cover']})",'x'),
('PV of after-tax savings (E)',f"=SUMPRODUCT({rng('Bill savings')},{rng('Discount factor')})*(1-{N['tax']})",'n'),
('PV of after-tax generation income (E)',f"=B12+SUMPRODUCT({rng('Export income')},{rng('Discount factor')})*(1-{N['tax']})",'n'),
('PV of capital cost net of tax allowance (E)',f"=-Cashflow!B{R['Capital cost']}-SUMPRODUCT({rng('Tax allowance')},{rng('Discount factor')})*{N['tax']}",'n'),
('Break-even avoided tariff (E/kWh)',f"={N['tariff']}*(1-B7/B12)",'d')]
header(o,4,["Measure","Base case"])
for i,(l,fm,f) in enumerate(items):
    put(o,f'A{5+i}',l); put(o,f'B{5+i}',fm,f)
put(o,'A18','NPV (E): tariff down the side, capital cost across',bold=True)
header(o,19,["Avoided tariff (E/kWh)","Cost -20%","Cost -10%","Base cost","Cost +20%","Cost +40%"])
for j,v in enumerate([-0.2,-0.1,0,0.2,0.4]): put(o,f'{L(2+j)}20',v,'p',inp=True)
put(o,'A20','Change in capital cost')
for i,t in enumerate([1.20,1.50,1.70,1.90,2.20]):
    r=21+i; put(o,f'A{r}',t,'d',inp=True)
    for j in range(5):
        col=L(2+j); put(o,f'{col}{r}',f"=$B$7+($A{r}/{N['tariff']}-1)*$B$12-{col}$20*$B$14",'n')
put(o,'A27','NPV (E) if yield changes',bold=True); header(o,28,["Change in yield","NPV (E)"])
for i,v in enumerate([-0.2,-0.1,0,0.1]):
    r=29+i; put(o,f'A{r}',v,'p',inp=True); put(o,f'B{r}',f"=$B$7+A{r}*$B$13",'n')
sources(wb,[("EEC feed-in tariffs 2026/27","https://www.eec.co.sz/electricity/production/eg/docs/Schedule_for_Approved_Feed_in_Tariffs_and_Associated_Costs_for_EG_26_27.pdf"),
("EEC time-of-use tariffs 2024/25","https://www.eec.co.sz/commercial/tariffs/ (2026/27 time-of-use rates were not retrievable; hence the estimate)"),
("2026/27 tariff increase","https://www.esera.org.sz/tariffs/structure/ and https://www.eswatiniobserver.com/e200m-electricity-cushion-minimal-relief/"),
("Prime rate","https://www.riotimesonline.com/eswatini-central-bank-rate-hike-7-percent-2026/"),
("Tsamela project cost","https://www.pv-magazine.com/?p=327292"),
("Not modelled","Demand-charge savings, connection fee, battery storage, load profile, curtailment.")])
wb.move_sheet("Results",-2)
wb.save('01_Solar_Project_Appraisal/Solar_Appraisal_Model.xlsx')
