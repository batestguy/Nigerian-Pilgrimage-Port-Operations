from grab import *
import grab
x=com.DispatchEx('Excel.Application');grab.x=x
x.EnableEvents=False;x.DisplayAlerts=False;x.AutomationSecurity=3
try:
 b=x.Workbooks.Open(str(root/'Sample/Reports/Sample-Operator-17.xlsm'),0,True)
 x.Visible=True;x.WindowState=-4137
 x.DisplayFormulaBar=False
 for i in (1,6,8):
  s=b.Sheets(i);s.Activate();w=x.ActiveWindow;w.Zoom=80
  w.ScrollRow=1;w.ScrollColumn=1
  shot('sample'+str(i))
  if i==1:
   w.ScrollRow=14;shot('samplebtn')
 b.Close(False)
finally:x.Quit()
