from grab import *
import subprocess,win32process,win32api,win32con,shutil
p=dest/'Public-Operator-17.xlsm'
shutil.copyfile(root/'Public/Reports'/p.name,p)
app=subprocess.Popen([r'C:\Program Files (x86)\Microsoft Office\Root\Office16\EXCEL.EXE','/x',str(p)])
def focus():
 h=wg.GetForegroundWindow()
 return h if win32process.GetWindowThreadProcessId(h)[1]==app.pid and wg.GetClassName(h)=='XLMAIN' and 'Public-Operator-17' in wg.GetWindowText(h) else 0
for j in range(40):
 time.sleep(.5)
 if focus():break
if not focus():raise RuntimeError('Excel not active')
class x:Hwnd=focus()
import grab
grab.x=x
wg.ShowWindow(x.Hwnd,3)
time.sleep(2)
shot('warning')
def key(k):
 if not focus():raise RuntimeError('Excel not active')
 win32api.keybd_event(k,0,0,0);win32api.keybd_event(k,0,2,0);time.sleep(.45)
key(18);key(70);key(73)
time.sleep(1)
shot('fileinfo')
key(27)
wg.PostMessage(x.Hwnd,16,0,0)
