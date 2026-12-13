from openpyxl import load_workbook as L
from docx import Document
from docx.shared import Pt, Mm, RGBColor, Inches
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import matplotlib; matplotlib.use('Agg'); import matplotlib.pyplot as plt
NAVY=RGBColor(0x1F,0x38,0x64)
def doc(title,sub):
    d=Document(); s=d.sections[0]; s.page_height,s.page_width=Mm(297),Mm(210)
    s.left_margin=s.right_margin=Mm(20); s.top_margin=s.bottom_margin=Mm(16)
    st=d.styles['Normal']; st.font.name='Arial'; st.font.size=Pt(10.5); st.paragraph_format.space_after=Pt(5)
    for n,sz in [('Heading 1',15),('Heading 2',11.5)]:
        h=d.styles[n]; h.font.name='Arial'; h.font.size=Pt(sz); h.font.color.rgb=NAVY
        h.element.rPr.rFonts.set(qn('w:asciiTheme'),'Arial') if False else None
        rf=h.element.rPr.rFonts
        for a in ('w:asciiTheme','w:hAnsiTheme','w:eastAsiaTheme','w:cstheme'): rf.attrib.pop(qn(a),None)
        rf.set(qn('w:ascii'),'Arial'); rf.set(qn('w:hAnsi'),'Arial')
        h.paragraph_format.space_before=Pt(9); h.paragraph_format.space_after=Pt(4)
    d.add_heading(title,1)
    p=d.add_paragraph(); r=p.add_run(sub+"\nKhumbulani Lindani Masuku  |  13 December 2026  |  Portfolio analysis from public information, not investment or lending advice"); r.font.size=Pt(8.5); r.italic=True
    return d
def h(d,t): d.add_heading(t,2)
def p(d,t,b=None):
    q=d.add_paragraph()
    if b: q.add_run(b+' ').bold=True
    q.add_run(t)
def bl(d,items):
    for i in items: d.add_paragraph(i,style='List Bullet').paragraph_format.space_after=Pt(1)
def table(d,rows,w):
    t=d.add_table(rows=len(rows),cols=len(rows[0])); t.style='Light Shading Accent 1'
    for i,r in enumerate(rows):
        for j,v in enumerate(r):
            c=t.cell(i,j); c.width=Mm(w[j]); c.text=str(v)
            q=c.paragraphs[0]; q.paragraph_format.space_after=0; q.alignment=0 if j==0 else 2
            for run in q.runs: run.font.size=Pt(9)
def chart(d,fn):
    plt.tight_layout(); plt.savefig(fn,dpi=200); plt.close(); d.add_picture(fn,width=Mm(160))
def fig(title):
    f,ax=plt.subplots(figsize=(7,2.4)); ax.set_title(title,fontsize=10,loc='left'); ax.spines[['top','right']].set_visible(False); ax.tick_params(labelsize=8); return ax
W=lambda f:L('recalculated/'+f.split('/')[-1],data_only=True)
# 1 solar
w=W('01_Solar_Project_Appraisal/Solar_Appraisal_Model.xlsx'); R=w['Results']; C=w['Cashflow']; v=lambda a:R[a].value
d=doc("Should a business invest E7.5 million in 500 kWp of solar?","Investment memo: Eswatini commercial solar project appraisal")
h(d,"Recommendation")
p(d,f"Proceed to firm quotes and a site study, but do not sign yet. The base case is worth E{v('B7')/1e6:.1f} million more than it costs (NPV), returns {v('B8'):.0%} against a discount rate of {w['Inputs']['B22'].value:.1%}, and pays back in about {v('B10'):.1f} years. The result rests on an estimated tariff, so twelve months of actual electricity bills come first.")
h(d,"The proposal")
p(d,"A daytime business on a low-voltage time-of-use tariff installs 500 kWp, uses 90% of the output itself and exports the rest at the approved feed-in rate (E0.4351/kWh). Cost is taken as E15,000 per kWp, funded 70% by a 10-year loan at 11.5%.")
table(d,[["Measure","Base case"],["Capital cost",f"E{v('B5')/1e6:.2f}m"],["First-year net operating cash",f"E{v('B6')/1e6:.2f}m"],["Project NPV",f"E{v('B7')/1e6:.2f}m"],["Project IRR",f"{v('B8'):.1%}"],["Equity IRR",f"{v('B9'):.1%}"],["Payback",f"{v('B10'):.1f} years"],["Lowest debt service cover",f"{v('B11'):.2f}x"],["Break-even avoided tariff",f"E{v('B15'):.2f}/kWh"]],[90,50])
h(d,"What drives the value")
p(d,f"Bill savings are almost all of the income; export adds very little. The tariff could fall from the assumed E1.90 to E{v('B15'):.2f}/kWh before the project stops creating value. A 20% lower solar yield still leaves an NPV of E{v('B29')/1e6:.1f}m. The weakest tested combination, a E1.20 tariff with cost 40% over budget, is negative (-E{-v('F21')/1e6:.1f}m).")
ax=fig("Cumulative project cash (E million)"); vals=[C.cell(15,2+i).value/1e6 for i in range(21)]
ax.bar(range(21),vals,color=['#b23b3b' if x<0 else '#1F3864' for x in vals]); chart(d,'c1.png')
h(d,"Financing")
p(d,f"Cash flow covers loan payments at least {v('B11'):.2f} times. A lender would commonly look for a margin above 1.2 to 1.3 times, so the structure looks bankable if the savings are proven. The {v('B9'):.0%} equity return depends heavily on borrowing and on using the tax allowance.")
h(d,"Risks and conditions before signing")
bl(d,["Tariff: replace the E1.90 estimate with the rate on actual bills, split by time of use.","Load: confirm that the site can absorb 90% of output, including weekends and holidays.","Price and quality: three installer quotes with panel and inverter warranties and a performance guarantee.","Regulation: confirm embedded generation approval, grid connection and the current feed-in schedule.","Tax: confirm the tax rate and capital allowance with an adviser."])
h(d,"What would change my view")
p(d,"A measured avoided tariff below about E1.20, self-use well under 70%, or quotes above E18,000 per kWp would each call for a smaller system. Review once bills and quotes are in hand.")
p(d,"Demand-charge savings and battery storage are not modelled. The tariff estimate is built from 2024/25 time-of-use rates and later average increases; sources are listed in the model.","Limitations.")
d.save('01_Solar_Project_Appraisal/1 Solar appraisal memo.docx')
# 2 credit
w=W('02_RCL_Credit_and_Stress_Test/RCL_Credit_Model.xlsx'); s=w['Stress']; q=w['Ratios']; sc=w['Scorecard']
d=doc("Should we lend RCL FOODS R1 billion over five years?","Credit memo and stress test (hypothetical facility)")
h(d,"Recommendation")
p(d,f"Approve with conditions, and do not offer a straight five-year repayment. The balance sheet is strong, but on FY2026 cash flow the company would cover only {s['B26'].value:.2f} times its debt payments after the new loan. Even with the two-year capital holiday proposed below, cover would be only about {s['B21'].value/(s['B22'].value-s['B6'].value):.2f} times, which is why drawdown waits for better cash flow. Scorecard: {sc['E10'].value:.2f} out of 5.")
h(d,"Proposed conditions")
bl(d,["Seven-year term with no capital repayment in the first two years.","Drawdown only after interim FY2027 results show operating cash of at least 90% of EBITDA.","Net debt including leases no more than 2.5 times EBITDA; EBITDA at least 4 times interest.","No increase in dividends while debt service cover is below 1.2 times."])
h(d,"Borrower")
p(d,"RCL FOODS is a JSE-listed producer of groceries, bread and sugar, with an investment in Royal Eswatini Sugar. FY2026 revenue fell 4.1% to R24.5 billion and underlying EBITDA fell 8.6% to R2.18 billion, mainly in Sugar, where imports and lower world prices hurt. The share of Royal Eswatini Sugar turned from a R95m profit to a R32m loss.")
table(d,[["Ratio","FY2025","FY2026"]]+[[q[f'A{r}'].value,f"{q[f'B{r}'].value:{fm}}",f"{q[f'C{r}'].value:{fm}}"] for r,fm in [(5,'.1%'),(6,',.0f'),(7,'.2f'),(8,'.1f'),(10,'.2f'),(12,',.0f'),(13,'.0%')]],[105,28,28])
p(d,f"Leverage is low. Cash generation is the concern: it fell from {q['B13'].value:.0%} to {q['C13'].value:.0%} of EBITDA as inventory rose and payables fell. FY2025 was unusually strong, so neither year alone is a safe guide.")
h(d,"Stress test")
table(d,[["Result after the loan","Base","Downturn","Severe"],["Sugar EBITDA fall","0%","50%","100%"],["Other food EBITDA fall","0%","10%","25%"],["Extra working capital (Rm)","0","400","800"],["Rate rise","0 pts","2 pts","4 pts"],["EBITDA (Rm)"]+[f"{s[c+'19'].value:,.0f}" for c in 'BCD'],["Net debt / EBITDA"]+[f"{s[c+'24'].value:.2f}x" for c in 'BCD'],["EBITDA / interest"]+[f"{s[c+'25'].value:.1f}x" for c in 'BCD'],["Debt service cover"]+[f"{s[c+'26'].value:.2f}x" for c in 'BCD'],["Leverage covenant"]+[s[c+'27'].value.title() for c in 'BCD']],[75,30,30,30])
ax=fig("Net debt / EBITDA against a 2.5x covenant"); ax.bar(['Base','Downturn','Severe'],[s[c+'24'].value for c in 'BCD'],color='#1F3864'); ax.axhline(2.5,color='#b23b3b',ls='--'); chart(d,'c2.png')
p(d,f"EBITDA would have to fall {s['B30'].value:.0%} to break the leverage covenant. Cash runs short well before the covenant does: in the downturn case there is nothing left to service debt, so the lender would rely on cash balances, cuts to capital spending and lower dividends.")
h(d,"Strengths and risks")
p(d,"Well-known food brands, diversified segments, low debt, and the company reports meeting its own covenants comfortably (leverage 0.4 against a limit of 3.0).","Strengths:")
p(d,"Sugar prices and import protection, weak consumer demand, working capital swings, and reliance on continued refinancing.","Risks:")
h(d,"What would change my view")
p(d,"Cash conversion back above 90% with firmer sugar import protection would support easing the conditions. A further fall in Sugar EBITDA with weak cash at the interim results would lead me to decline.")
p(d,"The test applies one-year shocks and treats replacement capital spending as unavoidable. The loan is hypothetical. Figures should be tied to the published statements before use.","Limitations.")
d.save('02_RCL_Credit_and_Stress_Test/2 RCL credit memo.docx')
# 3 nedbank
w=W('03_Nedbank_Eswatini_Valuation/Nedbank_Eswatini_Valuation.xlsx'); V=w['Valuation']; S=w['Scenarios']; x=lambda a:V[a].value
d=doc("Is Nedbank Eswatini worth more than its share price?","Equity valuation and recommendation")
h(d,"Recommendation")
p(d,f"Conditional buy. I value the share at about E{x('B9'):.0f} against a quoted E18. Buy only if a broker confirms that shares can actually be bought at E28 or less (a 25% margin of safety) and capital has stopped falling. The quote looks too low to take at face value.")
h(d,"Why the quote needs checking")
p(d,f"At E18 the share trades at {x('B25'):.2f} times book value and {x('B26'):.1f} times earnings, with a dividend yield of {x('B27'):.0%}. That implies investors demand a {x('B28'):.0%} annual return. Such figures usually point to a stale price, very little trading, or a risk that the published numbers do not show.")
h(d,"Valuation")
p(d,f"For a bank, value depends on what it earns on shareholders' money compared with what shareholders require. I assume a sustainable return on equity of 16% (FY2025: 18.8%), a 17% cost of equity and 5% growth. That supports {x('B8'):.2f} times book value of E{x('B6'):.0f} per share. Because the return is slightly below the cost of equity, the share is worth a little less than book. Residual income and dividend discount give the same figure, as expected with constant assumptions; they are consistency checks, not independent evidence.")
table(d,[["Scenario","Return on equity","Cost of equity","Value per share"]]+[[S[f'A{r}'].value,f"{S[f'B{r}'].value:.1%}",f"{S[f'C{r}'].value:.0%}",f"E{S[f'E{r}'].value:.0f}"] for r in (5,6,7)],[50,40,40,35])
ax=fig("Value per share (E) against the quoted E18"); ax.bar(['Bear','Base','Bull'],[S[f'E{r}'].value for r in (5,6,7)],color='#1F3864'); ax.axhline(18,color='#b23b3b',ls='--'); chart(d,'c3.png')
h(d,"Business performance")
table(d,[["Measure","2023","2024","2025"],["Headline earnings (Em)","178","202","212"],["Loan impairments (Em)","46.7","24.4","61.1"],["Efficiency ratio","51.7%","53.0%","52.3%"],["Capital adequacy","18.4%","17.9%","15.2%"]],[70,30,30,30])
p(d,"Customer deposits grew 22.3% and loans 13.0% in 2025, with profit after tax of E73.7m in the first half of 2026.")
h(d,"Main risks")
bl(d,["Capital: the ratio was 13.07% at June 2026, down from 18.4% in 2023. It remains above the 8% minimum, but high dividends and loan growth may not both continue.","Credit quality: impairments more than doubled in 2025.","Liquidity: a shareholder may be unable to sell when wanted.","Concentration: one small economy, closely tied to South African rates and SACU revenue."])
h(d,"What would change my view")
p(d,"A further fall in capital adequacy, a cut in the dividend, or return on equity settling near 13% would lower the value toward the bear case. Review at the FY2026 results.")
p(d,"Built from results summaries, not the full annual report. Bond yield, beta and risk premium are assumptions; the model shows their effect.","Limitations.")
d.save('03_Nedbank_Eswatini_Valuation/3 Nedbank Eswatini valuation memo.docx')
# 4 shoprite
w=W('04_Shoprite_Forecast_and_Variance/Shoprite_Forecast_Model.xlsx'); F=w['Forecast']; Vr=w['Variance']; Hs=w['History']
rows={F[f'A{r}'].value:r for r in range(5,F.max_row+1)}; g=lambda n,c:F[f'{c}{rows[n]}'].value
d=doc("What should Shoprite budget for FY2027?","Three-statement forecast and variance analysis")
h(d,"Recommendation")
p(d,f"Budget sales of R{g('Sales','C')/1000:.0f} billion and operating profit of R{g('Operating profit','C')/1000:.1f} billion, holding margin near the FY2026 level. Track sales growth and supplier payables monthly. Do not budget on a 6% operating margin until it shows in the results.")
h(d,"How good was the FY2026 budget?")
p(d,"I built a FY2026 budget using only information to FY2025, then compared it with what Shoprite reported. This is a back-test of my method, not the company's budget.")
table(d,[["R million","Budget","Actual","Variance"]]+[[Vr[f'A{r}'].value,f"{Vr[f'B{r}'].value:,.0f}",f"{Vr[f'C{r}'].value:,.0f}",f"{Vr[f'E{r}'].value:+.1%}"] for r in range(5,14)],[70,35,35,30])
p(d,f"Positive variance is favourable. Sales volume and price cost R{-Vr['B17'].value:,.0f}m of operating profit and better margin added R{Vr['B18'].value:,.0f}m. A two-year average overstated growth as inflation eased, and understated the margin. Cash finished well ahead, helped by capital spending R1.1 billion below budget, which may be delay rather than saving.")
h(d,"Forecast")
table(d,[["R million","FY2027","FY2028","FY2029"]]+[[n]+[f"{g(n,c):,.0f}" for c in 'CDE'] for n in ['Sales','Operating profit','Net income','Operating cash flow (before lease payments)','Capital expenditure','Cash and investments','Borrowings','Lease liabilities','Equity']],[80,30,30,30])
ax=fig("Sales, actual and forecast (R billion)"); ys=['FY23','FY24','FY25','FY26','FY27f','FY28f','FY29f']
vals=[Hs[c+'5'].value/1000 for c in 'BCDE']+[g('Sales',c)/1000 for c in 'CDE']; ax.bar(ys,vals,color=['#1F3864']*4+['#8ea1c7']*3); chart(d,'c4.png')
h(d,"Key assumptions")
bl(d,["Sales growth of 8.5% in FY2027, which has a 53rd week, then 7%.","Operating margin of 5.75% in FY2027 and 5.7% after.","Capital expenditure of R7.7 billion in FY2027, in line with management guidance.","Dividends at 55% of net income and R500m of buybacks a year."])
h(d,"Sensitivity and risks")
p(d,f"Each 0.1 point of operating margin is worth about R{g('Sales','C')*0.001:,.0f}m of operating profit in FY2027. Each 1% of sales not achieved removes about R{g('Sales','C')*0.01*0.0575:,.0f}m. Payables of over R36 billion fund much of the inventory, so shorter supplier terms would hit cash quickly. Food inflation, electricity and security costs, and lease growth are the other pressures.")
h(d,"What would change my view")
p(d,"Interim FY2027 sales growth below 6%, or margin below 5.5%, would call for a reforecast. Review at the interim results.")
p(d,"Data comes from a financial data service with grouped balance sheet lines and restated prior years. The balance sheet balances in every forecast year. Figures should be tied to the audited statements before use.","Limitations.")
d.save('04_Shoprite_Forecast_and_Variance/4 Shoprite forecast memo.docx')
