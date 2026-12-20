from pathlib import Path
from PIL import Image,ImageFont,ImageDraw
import re,subprocess as sp,os,json
p=Path('DemoVideo/frames/vba')
p.mkdir(parents=True,exist_ok=True)
d=Path('DemoVideo')
v=d/'frames/base.mp4'
ff=next((Path(os.environ['LOCALAPPDATA'])/'Microsoft/WinGet/Packages').rglob('ffmpeg.exe'))
def probe(path):return json.loads(sp.check_output([str(ff.with_name('ffprobe.exe')),'-v','error','-show_chapters','-show_streams','-of','json',str(path)]))
cards=[
(43,7,'Preview draft','Reports',4,10,'VBA opens the Reports sheet in print preview.','If preview fails, the operator sees the Excel error.'),
(233,8,'Refresh and validate','Refresh',20,26,'VBA checks the workbook and the requested action.','PowerShell then rechecks the saved records.'),
(252,7,'Export approved PDF','Reports',12,14,'VBA sends the export request to PowerShell.','The current validation must have a matching approval.')]
inputs=[]; filters=[];caps=[];chap={};offset=0
def shift(t):return t+sum(b for a,b,*_ in cards if a<=t)
def stamp(t):return '%02d:%02d'%(t//60,t%60)
for i,(t,dur,title,mod,a,b,c1,c2) in enumerate(cards):
 start=t+offset;offset+=dur
 caps.append((start,start+dur,c1+'\n'+c2));chap[start]='Excel VBA | '+title
 im=Image.new('RGB',(1920,1080),'#10182f');dr=ImageDraw.Draw(im)
 def txt(x,y,s,n,color='white',face='segoeuib'):
  f=ImageFont.truetype('C:/Windows/Fonts/'+face+'.ttf',n)
  assert x+f.getlength(s)<1900,s
  dr.text((x,y),s,font=f,fill=color,anchor='lm')
  return x+f.getlength(s)
 teal='#49e5dd'
 dr.rectangle((0,0,1920,104),fill='#21174b')
 txt(86,50,'APAPA     /     EXCEL VBA',32,teal);txt(1450,50,'AUTOMATION     0'+str(i+1)+' / 03',29)
 txt(85,190,title,72)
 txt(88,282,f'mod{mod}.bas     /     lines {a}–{b}',32,teal)
 dr.rounded_rectangle((84,345,1836,827),radius=20,fill='#1c2945')
 lines=Path('VBA/mod'+mod+'.bas').read_text().splitlines()[a-1:b]
 indent=min(len(s)-len(s.lstrip()) for s in lines)
 for j,line in enumerate(lines):
  y=585+(j-(len(lines)-1)/2)*59
  txt(127,y,str(a+j).rjust(2),32,'#aabbd5','consola')
  x=219
  for s in re.split(r'("[^"]*"|\b(?:Public|Sub|End|On|Error|GoTo|Exit|Select|Case|Else)\b)',line[indent:]):
   x=txt(x,y,s,39,'#ffd590' if s.startswith('"') else teal if s in 'Public Sub End On Error GoTo Exit Select Case Else'.split() else 'white','consola')
 txt(87,904,c1,47);txt(87,980,c2,43,'#c6d1e6','segoeui')
 path=p/f'{i}.png';im.save(path);im.resize((768,432)).save(p/f'check{i}.png')
 inputs+=['-i',str(path)]
 filters.append(f"[v{i}][{i+1}:v]overlay=enable='gte(t,{start})*lt(t,{start+dur})'[v{i+1}]")
for block in v.with_suffix('.srt').read_text(encoding='utf8').strip().split('\n\n'):
 _,time,body=block.split('\n',2)
 a,b=[int(m)*60+int(s) for m,s in re.findall(r'00:(\d+):(\d+),',time)]
 caps.append((shift(a),shift(a)+b-a,body))
caps.sort()
assert all(x[1]==y[0] for x,y in zip(caps,caps[1:])) and caps[-1][1]==300
(p/'new.srt').write_text(''.join(f'{i}\n00:{stamp(a)},000 --> 00:{stamp(b)},000\n{body}\n\n' for i,(a,b,body) in enumerate(caps,1)),encoding='utf8')
for c in probe(v)['chapters']:chap[shift(round(float(c['start_time'])))]=c['tags']['title']
chap[50]='Daily brief preview';chap[248]='Submit and record a decision';chap[274]='Verify the sample PDF'
times=sorted(chap)
meta=';FFMETADATA1\ntitle=Apapa Harbour | Port Operations Sentinel\nartist=batestguy\ncomment=https://github.com/batestguy\n'
for a,b in zip(times,times[1:]+[300]):meta+=f'[CHAPTER]\nTIMEBASE=1/1\nSTART={a}\nEND={b}\ntitle={chap[a]}\n'
(p/'meta.txt').write_text(meta,encoding='utf8')
guide=(d/'Guide.md').read_text(encoding='utf8').replace('batestguy/VBAPilgrimage','batestguy/Nigerian-Pilgrimage-Port-Operations')
guide=guide[:guide.index('| 00:00')]+''.join(f'| {stamp(t)} | {chap[t].replace("|","·")} |\n' for t in times)+'\n'+guide[guide.index('## Production notes'):]
if 'Three code excerpts' not in guide: guide=guide.replace('The walkthrough uses','Three code excerpts from [modReports](../VBA/modReports.bas) and [modRefresh](../VBA/modRefresh.bas) show how the buttons connect to the review workflow.\n\nThe walkthrough uses')
(p/'guide.md').write_text(guide,encoding='utf8')
vf="[0:v]setpts='PTS+(7*gte(N,1032)+8*gte(N,5592)+7*gte(N,6048))/TB',fps=24[v0];"+';'.join(filters)
out=p/'new.mp4'
sp.run([str(ff),'-v','error','-y','-i',str(v),*inputs,'-i',str(next(Path.cwd().glob('*.m4a'))),'-f','ffmetadata','-i',str(p/'meta.txt'),'-filter_complex',vf,'-map','[v3]','-map','4:a','-map_metadata','5','-map_chapters','5','-t','300','-af','volume=-3dB,afade=t=in:d=1,afade=t=out:st=294:d=6','-c:a','aac','-b:a','192k','-c:v','libx264','-threads','4','-preset','veryfast','-crf','16','-pix_fmt','yuv420p','-movflags','+faststart',str(out)],check=True)
info=probe(out);print([(s['duration'],s['nb_frames']) for s in info['streams']],len(info['chapters']))
assert len(info['chapters'])==len(times) and int(info['streams'][0]['nb_frames'])==7200
sp.run([str(ff),'-v','error','-xerror','-i',str(out),'-f','null','-'],check=True)
