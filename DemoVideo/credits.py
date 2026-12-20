from pathlib import Path
import re,subprocess as sp,shutil,json,qrcode,cv2
from PIL import Image,ImageDraw,ImageFont
d=Path('DemoVideo').resolve(); f=d/'frames'; url='https://github.com/batesthommie'
ff=Path(shutil.which('ffmpeg')).resolve()
def run(*args):sp.run([str(ff),'-hide_banner','-v','error','-y',*map(str,args)],check=True)
teal='#49e5dd';white='#ffffff';navy='#10182f';grey='#c6d1e6'
def text(x,y,s,size,c=white,b=True):
 font=ImageFont.truetype('C:/Windows/Fonts/segoeui'+('b' if b else '')+'.ttf',size)
 draw.text((x,y),s,c,font=font,anchor='lm')
 return x+font.getlength(s)
qr=qrcode.QRCode(box_size=10,border=4);qr.add_data(url);qr.make(fit=True);code=qr.make_image().convert('RGB')
for i in [0,1]:
 im=Image.new('RGB',(1920,1080),navy); draw=ImageDraw.Draw(im)
 draw.rectangle((0,0,1920,104),fill='#21174b')
 text(85,50,'APAPA HARBOUR     /     LAGOS, NIGERIA',32,teal)
 text(1450,50,'PORT OPERATIONS',32,white)
 text(86,214,['Port Operations Sentinel','Skills behind the project'][i],88)
 text(90,333,['How the port team uses the workbook','Tools and techniques'][i],44,teal)
 rows=[
 [('Track vessel movements','Check expected arrivals and follow up with terminals.'),
 ('Plan cargo handling','Compare import quantities and prepare storage.'),
 ('Prepare the morning briefing','Flag duplicate records and review reports before export.')],
 [('Excel VBA and Power Query','Import shipping lists and automate workbook controls.'),
 ('Data analysis and dashboard design','Check records and visualise vessel and cargo activity.'),
 ('PowerShell and automated testing','Test approvals, PDF exports and recovery after errors.')]][i]
 for j,(title,desc) in enumerate(rows):
  y=465+j*148
  draw.ellipse((92,y-12,113,y+9),fill=teal)
  text(144,y,title,45)
  assert text(144,y+58,desc,36,grey,False)<1330
 draw.line((1340,307,1340,854),fill='#3f4964',width=3)
 im.paste(code,(1595-code.width//2,359))
 text(1420,793,'Scan for my GitHub',37,teal)
 draw.rectangle((0,924,1920,1080),fill='#21174b')
 text(91,1000,'Created by',38,grey,False)
 text(304,998,'batesthommie',48)
 text(1102,998,'github.com/batesthommie',49,teal)
 im.save(f/f'credit{i}.png')
 im.resize((800,450)).save(f/f'view{i}.png')
 if 'preview' in __import__('sys').argv:continue
 run('-loop','1','-framerate','24','-i',f/f'credit{i}.png','-t','12','-vf','format=yuv420p,fade=in:d=0.35,fade=out:st=11.55:d=0.45','-c:v','libx264','-threads','4','-preset','veryfast','-crf','16','-video_track_timescale','12288',f/f'credit{i}.mp4')
if 'preview' in __import__('sys').argv:quit()
run('-i',d/'Apapa.mp4','-map','0:v:0','-an','-map_chapters','-1','-c:v','copy',f/'original-video.mp4')
(f/'join.txt').write_text("file 'credit0.mp4'\nfile 'original-video.mp4'\nfile 'credit1.mp4'\n")
old=(f/'meta.txt').read_text(encoding='utf8').split('[CHAPTER]',1)[1]
old=re.sub(r'(?m)^(START|END)=(\d+)',lambda m:m[1]+'='+str(int(m[2])+12),old)
meta=';FFMETADATA1\ntitle=Apapa Harbour | Port Operations Sentinel\nartist=batesthommie\ncomment='+url+'\n[CHAPTER]\nTIMEBASE=1/1\nSTART=0\nEND=12\ntitle=Project purpose • batesthommie\n[CHAPTER]'+old+'\n[CHAPTER]\nTIMEBASE=1/1\nSTART=266\nEND=278\ntitle=Skills and GitHub\n'
(f/'creditmeta.txt').write_text(meta,encoding='utf8')
out=d/'Apapa-batesthommie.mp4'
run('-f','concat','-safe','0','-i',f/'join.txt','-i',next(Path.cwd().glob('*.m4a')),'-f','ffmetadata','-i',f/'creditmeta.txt','-map','0:v:0','-map','1:a:0','-map_metadata','2','-map_chapters','2','-c:v','copy','-t','278','-af','volume=-3dB,afade=t=in:d=1,afade=t=out:st=272:d=6','-c:a','aac','-b:a','192k','-movflags','+faststart',out)
def stamp(n):return '00:%02d:%02d,000'%(n//60,n%60)
srt=(d/'Apapa.srt').read_text(encoding='utf8').strip()
srt=re.sub(r'00:(\d\d):(\d\d),000',lambda m:stamp(int(m[1])*60+int(m[2])+12),srt)
srt=re.sub(r'(?m)^\d+$',lambda m:str(int(m[0])+1),srt)
out.with_suffix('.srt').write_text('1\n00:00:00,000 --> 00:00:12,000\nTrack vessels, plan cargo handling and prepare the morning briefing.\ngithub.com/batesthommie\n\n'+srt+'\n\n41\n00:04:26,000 --> 00:04:38,000\nExcel VBA, Power Query, data analysis, dashboard design,\nPowerShell and automated testing. github.com/batesthommie\n',encoding='utf8')
info=json.loads(sp.check_output([str(ff.with_name('ffprobe.exe')),'-v','error','-show_chapters','-show_streams','-of','json',str(out)]))
print(len(info['chapters']),[(s['codec_name'],s['duration']) for s in info['streams']],flush=True)
assert len(info['chapters'])==15 and all(abs(float(s['duration'])-278)<.1 for s in info['streams'][:2])
for t in [5,271]:
 path=f/f'scan{t}.png';run('-ss',t,'-i',out,'-frames:v','1',path)
 assert cv2.QRCodeDetector().detectAndDecode(cv2.imread(str(path)))[0]==url
print('Both QR codes decoded',flush=True)
run('-xerror','-i',out,'-f','null','-')
print('Full decode passed')
