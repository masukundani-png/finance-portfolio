import sys; from xl import *
wb=book()
a=sheet(wb,"Inputs","Nedbank Eswatini: valuation inputs","E million unless stated. Year end 31 December.",[46,14,92])
header(a,4,["Input","Value","Basis"])
rows=[('he','Headline earnings FY2025',212.1,'m','Abridged results FY2025',0),
('heps','Headline earnings per share FY2025 (E)',8.61,'d','Abridged results FY2025',0),
('roe25','Return on equity FY2025',0.1879,'p','Abridged results FY2025',0),
('eq','Equity at 30 June 2026',1010,'n','Interim results HY2026 (rounded to E1.01bn)',0),
('dps','Final dividend FY2025 per share (E)',7.10,'d','Abridged results FY2025',0),
('price','Quoted share price (E)',18.00,'d','ESE quote, Oct/Nov 2026. Thinly traded: VERIFY with a broker',1),
('h1','Profit after tax, six months to June 2026',73.7,'m','Interim results HY2026',0),
('roe','Sustainable return on equity',0.16,'p','Judgement: below FY2025 because impairments rose and H1 2026 annualises to about 15%',1),
('rf','Long-term government bond yield',0.11,'p','Assumption; confirm latest CBE auction',1),
('beta','Beta',1.0,'d','Assumption; the share trades too little to measure',0),
('erp','Equity risk premium',0.06,'p','Assumption',1),
('g','Long-term growth',0.05,'p','Assumption, near regional inflation target range',1)]
N={}
for i,(k,l,v,f,b,key) in enumerate(rows):
    r=5+i; N[k]=f'Inputs!$B${r}'; put(a,f'A{r}',l); put(a,f'B{r}',v,f,inp=True,key=bool(key)); put(a,f'C{r}',b)
v=sheet(wb,"Valuation","Valuation","Justified price-to-book, cross-checked with residual income and dividends.",[46,14,14,14,14,14,14])
def row(r,l,f,fm,bold=False): put(v,f'A{r}',l,bold=bold); put(v,f'B{r}',f,fm,bold=bold)
header(v,4,["Measure","Value"])
row(5,'Shares in issue (million, derived)',f"={N['he']}/{N['heps']}",'d')
row(6,'Book value per share (E)',f"={N['eq']}/B5",'d')
row(7,'Cost of equity',f"={N['rf']}+{N['beta']}*{N['erp']}",'p')
row(8,'Justified price / book',f"=({N['roe']}-{N['g']})/(B7-{N['g']})",'x')
row(9,'Value per share: price / book (E)',"=B8*B6",'d',True)
row(10,'Payout consistent with growth',f"=1-{N['g']}/{N['roe']}",'p')
row(11,'Value per share: dividend discount (E)',f"=B6*{N['roe']}*B10/(B7-{N['g']})",'d')
header(v,13,["Residual income","2026","2027","2028","2029","2030"])
for j in range(5):
    c=L(2+j); p=L(1+j)
    put(v,f'{c}14',"=B6" if j==0 else f"={p}17",'d')
    put(v,f'{c}15',f"={c}14*{N['roe']}",'d'); put(v,f'{c}16',f"={c}15*$B$10",'d'); put(v,f'{c}17',f"={c}14+{c}15-{c}16",'d')
    put(v,f'{c}18',f"={c}15-{c}14*$B$7",'d'); put(v,f'{c}19',f"={c}18/(1+$B$7)^{j+1}",'d')
for r,l in zip(range(14,20),['Opening book per share','Earnings per share','Dividend per share','Closing book per share','Residual income','Present value']): put(v,f'A{r}',l)
row(20,'Terminal value, present value',f"=F18*(1+{N['g']})/(B7-{N['g']})/(1+B7)^5",'d')
row(21,'Value per share: residual income (E)',"=B6+SUM(B19:F19)+B20",'d',True)
row(23,'Quoted price (E)',f"={N['price']}",'d')
row(24,'Upside to value',"=B9/B23-1",'p')
row(25,'Price / book at quote',"=B23/B6",'x')
row(26,'Price / earnings FY2025 at quote',f"=B23/{N['heps']}",'x')
row(27,'Dividend yield at quote',f"={N['dps']}/B23",'p')
row(28,'Cost of equity implied by quote',f"=({N['roe']}-{N['g']})/B25+{N['g']}",'p')
s=sheet(wb,"Scenarios","Scenarios and sensitivity","Value per share (E).",[34,14,14,14,14,14])
header(s,4,["Scenario","ROE","Cost of equity","Growth","Value (E)","Upside"])
for i,(n,a_,b_,c_) in enumerate([('Bear',.128,.19,.04),('Base',.16,.17,.05),('Bull',.188,.16,.05)]):
    r=5+i; put(s,f'A{r}',n); put(s,f'B{r}',a_,'p',inp=True); put(s,f'C{r}',b_,'p',inp=True); put(s,f'D{r}',c_,'p',inp=True)
    put(s,f'E{r}',f"=(B{r}-D{r})/(C{r}-D{r})*Valuation!$B$6",'d'); put(s,f'F{r}',f"=E{r}/{N['price']}-1",'p')
put(s,'A9','Return on equity down, cost of equity across',bold=True)
header(s,10,["ROE","15%","17%","19%","22%","30%"])
for j,x in enumerate([.15,.17,.19,.22,.30]): put(s,f'{L(2+j)}11',x,'p',inp=True)
put(s,'A11','Cost of equity')
for i,x in enumerate([.10,.13,.16,.19,.22]):
    r=12+i; put(s,f'A{r}',x,'p',inp=True)
    for j in range(5): put(s,f'{L(2+j)}{r}',f"=($A{r}-{N['g']})/({L(2+j)}$11-{N['g']})*Valuation!$B$6",'d')
sources(wb,[("FY2025 results","https://africanfinancials.com/document/sz-nedb-2025-ab-00/ (summary page; tie to the published abridged report before sending)"),
("HY2026 interim","https://africanfinancials.com/document/sz-nedb-2026-ir-hy/ (equity E1.01bn, profit E73.7m, capital adequacy 13.07%)"),
("Share price","https://www.financialafrik.com/societe/nedbank-eswatini/ and https://mystocks.africa/buy/ned-sz"),
("2023 and 2024 comparatives","https://nedbank.com.na/content/dam/africa/Swaziland/Site_Assets/documents/interim-financial-results-ended-31-december-2024.pdf"),
("Caveat","The quote implies an unusually high dividend yield. Treat it as unverified.")])
wb.save('03_Nedbank_Eswatini_Valuation/Nedbank_Eswatini_Valuation.xlsx')
