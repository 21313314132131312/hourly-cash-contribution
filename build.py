from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule
from openpyxl.utils import get_column_letter
root=Path(__file__).resolve().parent
w=Workbook()
g=w.active
g.title='使用说明'
a=w.create_sheet('实际现金')
e=w.create_sheet('报价估算')
f='Microsoft YaHei'
NAVY='17344C'; TURQ='176865'; LIGHT='E7F5EF'; CREAM='FFF4CF'; GREY='EDF0F4'
def write_header(s, row, labels, widths):
 for col,(h,width) in enumerate(zip(labels,widths),1):
  c=s.cell(row,col,h); c.font=Font(name=f,bold=True,color='FFFFFF',size=11); c.fill=PatternFill('solid',fgColor=NAVY); c.alignment=Alignment(wrap_text=True,vertical='center'); s.column_dimensions[c.column_letter].width=width
 s.row_dimensions[row].height=31
def band(s, rng, label):
 s.merge_cells(rng)
 c=s[rng.split(':')[0]];c.value=label; c.fill=PatternFill('solid',fgColor=TURQ); c.font=Font(name=f,size=12,bold=True,color='FFFFFF'); c.alignment=Alignment(wrap_text=True,vertical='center');s.row_dimensions[c.row].height=30
def note(s, rng, label):
 s.merge_cells(rng);c=s[rng.split(':')[0]];c.value=label;c.font=Font(name=f,size=11,color=NAVY);c.alignment=Alignment(wrap_text=True,vertical='center');s.row_dimensions[c.row].height=35
def style_body(s,r,c,formula=False,fmt=None):
 x=s.cell(r,c);x.font=Font(name=f,color=NAVY,size=11);x.fill=PatternFill('solid',fgColor=LIGHT if formula else CREAM);x.alignment=Alignment(vertical='center',wrap_text=True);x.border=Border(bottom=Side(style='hair',color='CCD5DC'))
 if fmt:x.number_format=fmt
def validation(s,df,rng):
 s.add_data_validation(df);df.add(rng)
 df.promptTitle='输入提示';df.prompt='未发生填 0；未知保持空白。';df.showInputMessage=True;df.errorTitle='检查输入';df.error='请输入有效数值。';df.showErrorMessage=True;df.errorStyle='stop'
g.column_dimensions['A'].width=21
for ch in 'BCDEF':g.column_dimensions[ch].width=18
band(g,'A1:F1','真实每小时税前现金贡献 · CNY · 私密练习表')
notes=[
('1. 用途','这是虚构固定项目/家教小单的现金记录，不是利润、工资、税额或任何财务/就业建议。仅支持人民币（CNY），不同币种不能合计。'),
('2. 先估算','在「报价估算」中输入合同报价、预计全部扣除和预计投入总时数。估算不代表收到的钱，始终与现金记录分开。'),
('3. 毛额方式','在「实际现金」中选择 毛额。金额填已经收取的退款前金额，不是合同价；退款、手续费和未包含的直接成本分别输入；未发生填 0。'),
('4. 净额方式','选择 净额。金额填已扣退款及手续费的实际到账净额，允许负值。退款、手续费两列必须留空；直接成本只填尚未从到账金额扣除的部分。'),
('5. 时间','以小时为单位分别填工作、准备、路程、返工/修改、行政和失败投标耗时。并非全部都是可计费时间；失败投标时间应分配一次，不能重复。'),
('6. 真实结果','实际现金贡献 = 毛额 − 退款 − 手续费 − 直接成本，或净额 − 剩余直接成本；总小时等于 6 类之和；现金贡献除以总小时。'),
('7. 加权汇总','仅计入资料完整且总时间大于 0 的记录；总现金贡献 ÷ 总有效时间。它不是各行时薪的简单平均。负值保留。'),
('8. 未完整','未知填空白，未发生填 0。总时间为 0 显示不可算；错误或冲突不计入汇总。不要用预计金额填补未知实收。'),
('9. 日期和界限','只记同一核算窗口中的实收、退款、实际发生的费用和相关时间；跨期退款/费用需先统一核算口径。空白模板预留到第 55 行。'),
('10. 示例','两个工作表中的记录皆为虚构演示，并非收入证据。使用时可清除黄色单元格内样例后填入实际记录；勿修改绿色公式。'),
]
for i,(title,body) in enumerate(notes,3):
 c=g.cell(i,1,title);c.font=Font(name=f,bold=True,color=TURQ,size=11);c.alignment=Alignment(wrap_text=True,vertical='center')
 g.merge_cells(start_row=i,start_column=2,end_row=i,end_column=6); c=g.cell(i,2,body);c.font=Font(name=f,color=NAVY,size=11);c.alignment=Alignment(wrap_text=True,vertical='center');g.row_dimensions[i].height=39
g.sheet_view.showGridLines=False
g.freeze_panes='B3'
band(a,'A1:P1','实际现金 · 税前现金贡献 / 实际总小时')
note(a,'A2:P2','黄色是输入，绿色是公式。毛额计独立退款和费用；净额不能再填这两列。所有时间均填小时。')
a['A3']='完整记录数';a['B3']='=COUNTIF(M6:M55,"完整")';a['D3']='现金贡献合计';a['E3']='=IF(B3=0,"",SUM(O6:O55))';a['G3']='总小时';a['H3']='=IF(B3=0,"",SUM(N6:N55))';a['J3']='加权每小时';a['K3']='=IF(B3>0,E3/H3,"不可算")'
for cell in ['A3','B3','D3','E3','G3','H3','J3','K3']:
 c=a[cell];c.font=Font(name=f,color=NAVY,bold=True,size=12);c.fill=PatternFill('solid',fgColor=LIGHT)
for c in ['E3','K3']:a[c].number_format='#,##0.00;[Red]-#,##0.00'
a['H3'].number_format='0.00'
a.row_dimensions[3].height=26
write_header(a,5,['虚构案例 / 名称','方式','毛收/净到账\nCNY','实际退款\nCNY','实际手续费\nCNY','剩余直接成本\nCNY','工作\nh','准备\nh','路程\nh','修改\nh','行政\nh','失败投标\nh','记录状态','总小时','税前现金贡献\nCNY','每实际小时\nCNY/h'],[24,11,15,13,13,16,10,10,10,10,10,12,19,12,17,17])
cases=[
['海报排版（示例）','毛额',500,20,30,50,4,1,0,1,0.5,1],
['家教辅导（示例）','净额',270,None,None,20,2,1,0.5,0,0.5,0],
['文档排版亏损（示例）','毛额',100,80,10,40,2,0.5,0,0.5,0,1],
['收款未知（示例）','毛额',None,0,0,20,2,1,0,1,0,0],
['零工时（示例）','净额',75,None,None,5,0,0,0,0,0,0],
['净额重复费（示例）','净额',100,None,10,0,1,0,0,0,0,0],
['未中标（示例）','毛额',0,0,0,0,0,0,0,0,0,2],
['仅有退款净流出（示例）','净额',-30,None,None,0,0,0,0,0,0.5,0],
]
for r,row in enumerate(cases,6):
 for j,v in enumerate(row,1):a.cell(r,j,v)
for r in range(6,56):
 a.cell(r,13,f'=IFERROR(IF(COUNTA(A{r}:L{r})=0,"",IF(OR(A{r}="",AND(B{r}<>"毛额",B{r}<>"净额")),"资料不完整",IF(COUNT(C{r},F{r}:L{r})<>8,"金额/时间不完整",IF(MIN(F{r}:L{r})<0,"检查负数输入",IF(AND(B{r}="毛额",COUNT(D{r}:E{r})<>2),"毛额扣除不完整",IF(AND(B{r}="毛额",MIN(C{r}:E{r})<0),"检查毛额负数",IF(AND(B{r}="净额",COUNTA(D{r}:E{r})>0),"净额重复扣除",IF(SUM(G{r}:L{r})=0,"零时间不可算","完整")))))))),"资料错误")')
 a.cell(r,14,f'=IF(M{r}="完整",SUM(G{r}:L{r}),"")')
 a.cell(r,15,f'=IF(M{r}="完整",IF(B{r}="毛额",C{r}-D{r}-E{r}-F{r},C{r}-F{r}),"")')
 a.cell(r,16,f'=IF(M{r}="完整",O{r}/N{r},"")')
 for col in range(1,17):style_body(a,r,col,col>=13,'#,##0.00;[Red]-#,##0.00' if col in (3,4,5,6,14,15,16) else ('0.00' if 7<=col<=12 else None))
 a.row_dimensions[r].height=28
validation(a,DataValidation(type='list',formula1='"毛额,净额"',allow_blank=True),'B6:B55')
validation(a,DataValidation(type='decimal',operator='greaterThanOrEqual',formula1=0,allow_blank=True),'D6:L55')
a.freeze_panes='C6';a.auto_filter.ref='A5:P55';a.sheet_view.showGridLines=False
band(e,'A1:G1','报价估算 · 预计税前现金贡献 / 预计总小时（不是实际收入）')
note(e,'A2:G2','此表只做计划：预计扣除应统一口径并且不重复；报价即使签约也不等于收到的钱。总小时包括全部投入。')
write_header(e,5,['虚构案例 / 名称','合同报价\nCNY','预计总扣除\nCNY','预计总小时','估算状态','预计税前贡献\nCNY','预计每小时\nCNY/h'],[25,18,19,16,23,19,19])
for r,row in enumerate([
['海报排版（示例）',600,100,7],
['家教辅导（示例）',300,30,4],
['文档排版亏损（示例）',120,160,3.5],
['收款未知（示例）',200,20,5],
['报价未知（示例）',None,0,3],
['零时间估算（示例）',50,0,0]],6):
 for j,v in enumerate(row,1):e.cell(r,j,v)
for r in range(6,56):
 e.cell(r,5,f'=IFERROR(IF(COUNTA(A{r}:D{r})=0,"",IF(OR(A{r}="",COUNT(B{r}:D{r})<>3,MIN(B{r}:D{r})<0),"资料不完整",IF(D{r}=0,"零时间不可算","仅估算"))),"资料错误")')
 e.cell(r,6,f'=IF(E{r}="仅估算",B{r}-C{r},"")')
 e.cell(r,7,f'=IF(E{r}="仅估算",F{r}/D{r},"")')
 for col in range(1,8):style_body(e,r,col,col>=5,'#,##0.00;[Red]-#,##0.00' if col in (2,3,6,7) else ('0.00' if col==4 else None))
 e.row_dimensions[r].height=28
validation(e,DataValidation(type='decimal',operator='greaterThanOrEqual',formula1=0,allow_blank=True),'B6:D55')
e.freeze_panes='B6';e.auto_filter.ref='A5:G55';e.sheet_view.showGridLines=False
for s in (a,e):
 s.sheet_properties.pageSetUpPr.fitToPage=True
 s.page_setup.orientation='landscape';s.page_setup.fitToWidth=1;s.page_setup.fitToHeight=0
s= a
a.print_title_rows='1:5';e.print_title_rows='1:5'
w.save(root/'真实每小时现金贡献_虚构示例.xlsx')
