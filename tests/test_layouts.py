import os
# A differently laid-out company: other sheet names, one sheet, year order reversed, labels reworded, header text different.
import sys,openpyxl,os
sys.path.insert(0,''+os.path.join(os.path.dirname(os.path.abspath(__file__)),'..','app')+'')
import statements
def mk(p,rows,title="Accounts"):
    wb=openpyxl.Workbook(); ws=wb.active; ws.title=title
    for r in rows: ws.append(r)
    wb.save(p)
def check(c,m): print('PASS' if c else 'FAIL',m)
os.makedirs('/tmp/work/lay',exist_ok=True)
# 1 one sheet, previous year first, text headers "FY 2025-26"
rows=[["XYZ Pvt Ltd"],["Balance Sheet as on 31st March"],[],["Particulars","Note","31-Mar-25","31-Mar-26"],
["EQUITY AND LIABILITIES"],["Shareholders' funds"],["Share Capital",2,100000,100000],["Reserves & Surplus",3,200000,500000],
["Current liabilities"],["Short-term borrowings",4,0,50000],["Trade payables",5,30000,40000],["Other current liabilities",6,0,10000],
["TOTAL EQUITY AND LIABILITIES",None,330000,700000],["ASSETS"],["Non-current assets"],["Property, Plant & Equipment",7,100000,90000],
["Current assets"],["Inventories",8,50000,300000],["Trade receivables",9,100000,200000],["Cash & cash equivalents",10,80000,110000],["TOTAL ASSETS",None,330000,700000]]
mk('/tmp/work/lay/a.xlsx',rows)
r=statements.from_excel('/tmp/work/lay/a.xlsx'); v=r.values
check(v['share_capital']['cy']==100000 and v['reserves']['cy']==500000 and v['reserves']['py']==200000,'one sheet, reversed years: current year chosen by date')
check(v['inventories']['cy']==300000 and v['cash']['cy']==110000 and v['ppe']['cy']==90000,'reworded labels (&, Short-term, Cash &) matched')
check(v['total_assets']['cy']==v['total_equity_liab']['cy']==700000,'totals found')
check('Note' not in str(r.unmapped) and not any(u[1]==2 for u in r.unmapped),'Note-number column not read as money')
# 2 no year headers at all -> must warn
rows2=[["Balance Sheet"],["Share capital",100,90],["Reserves and surplus",50,40],["Total equity and liabilities",150,130],["Total assets",150,130]]
mk('/tmp/work/lay/b.xlsx',rows2,"Sheet1"); r=statements.from_excel('/tmp/work/lay/b.xlsx')
check(r.year_assumed and r.values['share_capital']['cy']==100,'no year headings: assumes left=current and flags it')
# 3 in lakhs -> refuse
rows3=[["Balance Sheet (Rs. in lakhs)"],["Particulars","31 March 2026","31 March 2025"],["Share capital",10,10]]
mk('/tmp/work/lay/c.xlsx',rows3); r=statements.from_excel('/tmp/work/lay/c.xlsx')
check(r.problems and not r.values,'lakhs refused')
# 4 not a financial file at all
mk('/tmp/work/lay/d.xlsx',[["Name","Age"],["A",3]]); r=statements.from_excel('/tmp/work/lay/d.xlsx')
check(not r.values and not r.problems,'non-financial workbook gives nothing, no crash')
# 5 hidden/odd: empty workbook, formulas w/o cached values
wb=openpyxl.Workbook(); wb.save('/tmp/work/lay/e.xlsx'); r=statements.from_excel('/tmp/work/lay/e.xlsx'); check(not r.values,'empty workbook ok')
