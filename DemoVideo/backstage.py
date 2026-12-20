from grab import *
import subprocess,win32process,win32api,win32con,shutil
p=dest.parent/'Public-Operator-17.xlsm'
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
try:
 time.sleep(.35)
 if focus():
  com.Dispatch('WScript.Shell').SendKeys('%f')
  time.sleep(.65)
  if focus():com.Dispatch('WScript.Shell').SendKeys('i')
  time.sleep(.8)
  shot('backstage')
  if focus():com.Dispatch('WScript.Shell').SendKeys('{ESC}')
finally:
 wg.PostMessage(x.Hwnd,16,0,0)
