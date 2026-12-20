import cv2
from pathlib import Path
p=Path('DemoVideo/frames/vba')
p.mkdir(parents=True,exist_ok=True)
v=cv2.VideoCapture(str(p/'new.mp4'))
old=cv2.VideoCapture('DemoVideo/frames/base.mp4')
def frame(v,n):
 v.set(1,n)
 ok,im=v.read()
 assert ok
 return im
def compare(x,y):
 err=cv2.absdiff(x,y).mean()
 assert err<6,err
for i,(a,b,t) in enumerate([(43,50,43),(240,248,233),(267,274,252)]):
 img=cv2.imread(str(p/f'{i}.png'))
 compare(frame(v,a*24-1),frame(old,t*24-1))
 compare(frame(v,a*24),img)
 compare(frame(v,b*24-1),img)
 compare(frame(v,b*24),frame(old,t*24))
 print('Verified',a,b)
for t in [5,294]:
 assert cv2.QRCodeDetector().detectAndDecode(frame(v,t*24))[0]=='https://github.com/batestguy'
print('Both QR codes passed')
