from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
NAVY="1F3864"
FMT={'m':'#,##0.0;(#,##0.0);-','n':'#,##0;(#,##0);-','p':'0.0%;(0.0%);-','x':'0.00"x";(0.00"x");-','d':'#,##0.00;(#,##0.00);-','t':'@'}
def book():
    wb=Workbook(); wb.remove(wb.active); return wb
def sheet(wb,name,title,note,widths):
    ws=wb.create_sheet(name); ws.sheet_view.showGridLines=False
    ws['A1']=title; ws['A1'].font=Font(name="Arial",bold=True,size=14,color=NAVY)
    ws['A2']=note; ws['A2'].font=Font(name="Arial",italic=True,size=9,color="595959")
    for i,w in enumerate(widths): ws.column_dimensions[L(i+1)].width=w
    ws.page_setup.orientation='landscape'; ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=0
    ws.sheet_properties.pageSetUpPr.fitToPage=True
    return ws
def put(ws,ref,v,f=None,inp=False,bold=False,key=False):
    c=ws[ref]; c.value=v
    cross=isinstance(v,str) and v.startswith('=') and '!' in v
    c.font=Font(name="Arial",size=10,bold=bold,color="0000FF" if inp else ("008000" if cross else "000000"))
    if f: c.number_format=FMT.get(f,f)
    if key: c.fill=PatternFill('solid',fgColor="FFF2CC")
    return c
def header(ws,row,vals,start=1):
    for i,v in enumerate(vals):
        c=ws.cell(row,start+i,v); c.font=Font(name="Arial",bold=True,size=10,color="FFFFFF")
        c.fill=PatternFill('solid',fgColor=NAVY); c.alignment=Alignment(horizontal='left' if i==0 else 'right',wrap_text=True)
def sources(wb,rows):
    ws=sheet(wb,"Sources","Sources and caveats","Blue = typed input. Black = formula. Green = link to another sheet. Shaded = key judgement; change it and the model updates.",[46,110])
    header(ws,4,["Item","Source or basis"])
    for i,(a,b) in enumerate(rows):
        put(ws,f'A{5+i}',a); put(ws,f'B{5+i}',b)
        ws[f'A{5+i}'].alignment=ws[f'B{5+i}'].alignment=Alignment(wrap_text=True,vertical='top')
