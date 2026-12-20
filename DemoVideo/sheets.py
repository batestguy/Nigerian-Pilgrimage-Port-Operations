from grab import *
import grab
x=com.DispatchEx('Excel.Application');grab.x=x
x.EnableEvents=False;x.DisplayAlerts=False;x.AutomationSecurity=3
try:
 b=x.Workbooks.Open(str(root/'Public/Reports/Public-Operator-17.xlsm'),0,True)
 x.Visible=True;x.WindowState=-4137
 x.DisplayFormulaBar=False
 for i in range(1,9):
  s=b.Sheets(i);s.Activate();w=x.ActiveWindow;w.Zoom=95 if i==1 else 85
  w.ScrollRow=1;w.ScrollColumn=1
  shot('sheet'+str(i))
  if i in (3,4,5,7):
   t=s.ListObjects(1)
   print(i,t.Range.Address,flush=True)
   col,v={3:(3,'AFRICAN STORK'),4:(4,'ABTL-Berth 2'),5:(5,'Listed'),7:(4,'Duplicate')}[i]
   t.Range.AutoFilter(col,v);x.CalculateFull()
   shot('filter'+str(i));s.ShowAllData()
  if i==1:
   w.ScrollRow=12;shot('controls')
 b.Close(False)
finally:x.Quit()
