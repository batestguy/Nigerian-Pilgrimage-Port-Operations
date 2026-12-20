from grab import *
import grab,win32process,win32api
hw=[]
wg.EnumWindows(lambda h,l:hw.append(h) if win32process.GetWindowThreadProcessId(h)[1]==8104 and wg.GetClassName(h)=='XLMAIN' and 'Public-Operator-17' in wg.GetWindowText(h) else None,None)
class x:Hwnd=hw[0]
grab.x=x
sh=com.Dispatch("WScript.Shell")
sh.AppActivate(8104)
time.sleep(.5)
if wg.GetForegroundWindow()==x.Hwnd:
 sh.SendKeys('%f')
 time.sleep(.65)
 if wg.GetForegroundWindow()==x.Hwnd:sh.SendKeys('i')
 time.sleep(1)
 shot('fileinfo')
 if wg.GetForegroundWindow()==x.Hwnd:sh.SendKeys('{ESC}')
wg.PostMessage(x.Hwnd,16,0,0)
