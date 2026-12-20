import win32com.client as com,win32gui as wg,win32ui as ui,ctypes,time,os
from pathlib import Path
from PIL import Image
ctypes.windll.user32.SetProcessDPIAware()
root=Path.cwd()
dest=root/'DemoVideo/frames'
def shot(name):
 time.sleep(.75)
 h=x.Hwnd
 l,t,r,b=wg.GetWindowRect(h);w=r-l;ht=b-t
 dc=wg.GetWindowDC(h);a=ui.CreateDCFromHandle(dc); mem=a.CreateCompatibleDC()
 bm=ui.CreateBitmap();bm.CreateCompatibleBitmap(a,w,ht);mem.SelectObject(bm)
 ok=ctypes.windll.user32.PrintWindow(h,mem.GetSafeHdc(),2)
 im=Image.frombuffer('RGB',(w,ht),bm.GetBitmapBits(True),'raw','BGRX',0,1)
 im.save(dest/(name+'.png')); im.thumbnail((800,450));im.save(dest/(name+'-sm.png'))
 mem.DeleteDC();a.DeleteDC();wg.ReleaseDC(h,dc);wg.DeleteObject(bm.GetHandle())
 print(name,ok,w,ht,flush=True)
x=com.DispatchEx('Excel.Application')
x.Visible=True;x.WindowState=-4137;x.EnableEvents=False;x.DisplayAlerts=False;x.AutomationSecurity=2
try:
 p=next(root.glob('Apapa-Pilot-17-*/Public/Reports/Public-Operator-17.xlsm'))
 book=x.Workbooks.Open(str(p),0,True)
 book.Sheets('Home').Activate()
 shot('opening')
 try:x.CommandBars.ExecuteMso('FileInfo')
 except Exception as e: print(str(e)[:90])
 shot('info')
finally:
 x.DisplayAlerts=False;x.Quit()
