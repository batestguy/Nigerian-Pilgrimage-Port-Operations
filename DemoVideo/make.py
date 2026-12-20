from pathlib import Path
from PIL import Image,ImageDraw,ImageFont,ImageOps
import pymupdf as pdf,subprocess as sp,os,sys,json,shutil
root=Path.cwd(); d=root/'DemoVideo'; f=d/'frames'; W,H=1920,1080
navy='#10182f';teal='#49e5dd';white='#ffffff';gold='#ffb536';ink='#241550'
def font(size,b=True):return ImageFont.truetype('C:/Windows/Fonts/segoeui'+('b' if b else '')+'.ttf',size)
def txt(x,y,s,size,color=white,b=True,anchor='lm'):
 draw.text((x,y),s,font=font(size,b),fill=color,anchor=anchor)
def rect(x,y,w,h,c):draw.rectangle((x,y,x+w,y+h),fill=c)
def wrap(s,size,width):
 a=['']
 for w in s.split():
  if font(size).getlength(a[-1]+' '+w)>width:a.append('')
  a[-1]=(a[-1]+' '+w).strip()
 return a
def source(name):
 if name.startswith('pdf'):
  page=pdf.open(root/'Public/Reports/Modern-Reports-17.pdf')[int(name[-1])-1]
  pix=page.get_pixmap(matrix=pdf.Matrix(3,3))
  return Image.frombytes('RGB',(pix.width,pix.height),pix.samples)
 return Image.open(f/(name+'.png')).convert('RGB')
# Crops use an 800-pixel reference width. Highlights follow the workbook cells.
scenes=[]
def group(title,role):global head,who;head=title;who=role
def add(n,src,box,cap,mark=None):scenes.append((n,head,who,src,box,cap,mark))
group('A morning at Apapa','NIGERIAN PORT OPERATIONS')
add(5,'cover',None,'How do 161 source records become a morning briefing?')
group('Before you start','EXCEL  /  WORKBOOK SETUP')
add(5,'sheet1',(5,6,510,213),'Open the installed operator workbook. The Home buttons use Excel macros.',(7,24,41,45))
add(5,'menu',None,'Select File in the top left, then choose Info.')
add(6,'enable',None,'If Excel shows a security warning, enable content only for a workbook you trust.')
add(5,'enable',None,'If your organisation blocks macros, contact your administrator. Leave global settings unchanged.')
add(5,'controls',(17,247,675,300),'Return to Home and choose Preview draft to check that the button works.',(239,282,453,300))
add(5,'pdf1',(70,47,730,298),'Look for the Daily brief. Close the preview to start the morning review.')
group('01   Home','DUTY OFFICER')
add(7,'sheet1',(17,109,677,386),'Check the date, time and draft status first. This is an archived morning snapshot of Apapa.',(20,164,400,200))
add(7,'sheet1',(18,200,675,389),'Of 161 source rows, 33 remain after checks. A vessel can appear more than once.',(19,202,456,249))
add(7,'opening',(16,247,569,384),'Read the chart by list. Three expected, one awaiting, six berthed and 23 departed.',(293,264,566,371))
group('02   Executive Summary','PORT MANAGER')
add(7,'sheet2',(18,109,523,320),'Why were 128 rows excluded? Start with the totals, then read across each shipping list.',(270,170,392,207))
add(8,'sheet2',(18,217,523,387),'There are 80 held records, 46 vacant labels, one duplicate and one unresolved link.',(18,298,521,317))
add(7,'sheet2',(192,144,523,285),'The 20.5% figure is the share of rows retained. It tells you nothing about port efficiency.',(393,171,520,207))
group('03   Vessel Schedule','MARINE OPERATIONS OFFICER')
add(6,'sheet3',(18,109,615,356),'A shipping agent asks about AFRICAN STORK. Open the Vessel filter and search by name.',(127,229,223,252))
add(8,'filter3',(17,167,613,282),'The expected list shows ENL Consortium on 21 December at 08:21. Confirm the time zone with the terminal.',(128,249,607,273))
add(7,'sheet3',(18,197,615,345),'EA JERSEY has an earlier expected date. Ask the agent for an update before calling it overdue.',(19,249,610,272))
group('04   Berth Monitor','BERTH PLANNER')
add(7,'sheet4',(17,110,620,360),'Filter by Location before discussing a berth. The 46 vacant labels cannot confirm live availability.',(222,228,310,251))
add(7,'filter4',(18,168,614,302),'At ABTL-Berth 2, GENCO WEATHERLY appears twice. One entry is flagged as a duplicate.',(123,251,390,294))
add(6,'filter4',(17,229,612,297),'Confirm occupancy and timing with the terminal before assigning another vessel.')
group('05   Cargo Analysis','LOGISTICS MANAGER')
add(7,'sheet5',(18,110,600,350),'Keep expected and awaiting imports separate. Compare metric tonnes only with other tonnes.',(19,170,463,201))
add(7,'filter5',(18,229,600,388),'Gypsum accounts for 31,340 of the 56,340 expected tonnes. Check bulk storage and truck capacity.',(149,268,593,285))
add(7,'filter5',(17,229,599,388),'Plan separately for 20,000 tonnes of diesel and 5,000 tonnes of wheat. These are expected quantities.')
group('06   Performance','OPERATIONS MANAGER')
add(7,'sheet6',(18,110,504,301),'Only one December morning was captured. We cannot infer the queue at 17:00 from an 08:49 snapshot.',(18,239,502,282))
add(7,'sheet6',(18,214,504,388),'Turnaround needs a verified arrival and departure for the same visit. Missing figures stay unavailable.',(20,318,501,340))
group('06   Performance','SYNTHETIC EXAMPLE')
add(7,'sample6',(17,109,623,278),'Switch to Sample to see the calculation. The two test visits lasted 26 and 28 hours.',(241,213,301,271))
add(6,'sample6',(17,150,422,271),'The median is 27 hours. This example uses invented visits and says nothing about actual Apapa delays.',(78,179,302,200))
group('07   Exceptions','DATA REVIEWER')
add(7,'sheet7',(17,109,738,386),'Review 82 exceptions. The 46 vacant labels are counted separately.',(19,170,618,211))
add(7,'filter7',(17,170,740,370),'Filter Treatment to Duplicate. Choose Open source row to trace GENCO WEATHERLY back to the schedule.',(613,250,735,271))
add(6,'filter7',(16,230,665,371),'Record your evidence in the draft notes. Only Record decision on Home creates a formal decision.',(18,289,620,355))
group('08   Reports','REPORTING OFFICER')
add(6,'sheet8',(17,111,503,309),'Choose Daily, Weekly or Monthly to match the meeting. Each page includes its own source references.',(258,185,452,205))
add(7,'pdf1',(69,166,731,438),'Daily briefing. Explain the listed rows, flag possible overdue dates and say why the queue is unavailable.')
add(7,'pdf2',(69,176,731,445),'Weekly meeting. Only one date has a snapshot. There is no reliable week-to-week queue comparison.')
add(7,'pdf3',(69,166,731,440),'Monthly review. Coverage is 3.2% of December. Expected imports cannot establish monthly throughput.')
group('From draft to PDF','SAMPLE  /  REVIEW WORKFLOW')
add(6,'samplebtn',(17,154,473,286),'In Sample, choose Refresh and validate. It rechecks saved records. Each refresh needs a new review.',(18,235,244,250))
add(6,'samplebtn',(17,162,473,288),'Preview the draft. Submit for review and save the identifier shown in the console.',(244,235,470,250))
add(7,'samplebtn',(17,162,473,288),'The reviewer selects Record decision, enters the identifier and gives a reason. Check Decision history.',(245,250,470,266))
add(6,'samplebtn',(17,162,473,288),'Choose Export approved PDF only after approval. The identifier must match the current validation.',(245,266,470,281))
add(7,'proof',None,'Check the sample label, decision and review identifier on all three pages. No public report was approved.')
group('Morning handover','APAPA  /  19 DECEMBER 2026')
add(7,'end',None,'Confirm the vessel schedule, verify berth availability and follow up on the held records.')

total=sum(s[0] for s in scenes)
def ts(t):return f'00:{t//60:02}:{t%60:02},000'
def paste(im,box):
 x,y,w,h=box
 k=min(w/im.width,h/im.height)
 im=im.resize((round(im.width*k),round(im.height*k)),Image.Resampling.LANCZOS)
 xy=(x+(w-im.width)//2,y+(h-im.height)//2)
 canvas.paste(im,xy)
 return xy,k
def crop(im,b):
 return im.crop(tuple(round(z*im.width/800) for z in b))
points={}
def arrow(x,y):
 points[i]=(int(x),int(y))
def shape(x,y):
 xy=[(x+a,y+b) for a,b in [(0,0),(11,57),(23,44),(36,67),(46,61),(32,39),(53,38)]]
 draw.ellipse((x-29,y-29,x+29,y+29),outline=gold,width=6)
 draw.polygon(xy,fill=white,outline=navy,width=4)
def field(b):
 x,y,r,u=b
 draw.rounded_rectangle((x-3,y-3,r+3,u+3),radius=7,outline=navy,width=9)
 draw.rounded_rectangle((x-3,y-3,r+3,u+3),radius=7,outline=gold,width=5)
def clip(i):
 global canvas,draw
 sec,title,role,src,box,caption,mark=scenes[i]
 canvas=Image.new('RGB',(W,H),navy);draw=ImageDraw.Draw(canvas)
 rect(0,0,W,96,'#21174b')
 txt(62,45,title,43)
 txt(1856,47,role,28,teal,anchor='rm')
 rect(0,96,W,790,'#e6eaf3')
 if src in ['cover','end']:
  a=ImageOps.fit(Image.open(root/'Photos/Apapa_port.lagos.jpg').convert('RGB'),(1920,790))
  a=Image.blend(a,Image.new('RGB',a.size,navy),.50)
  canvas.paste(a,(0,96))
  rect(86,246,9,312,teal)
  txt(130,279,'APAPA HARBOUR     /     LAGOS, NIGERIA',34,teal)
  txt(122,395,'Port Operations Sentinel' if src=='cover' else 'Ready for the briefing?',104)
  txt(130,515,'19 December 2026     •     08:49 WAT     /     Archived snapshot' if src=='cover' else 'Public snapshot     /     Draft pending review',43)
  txt(92,836,'Apapa port.lagos  •  Quadrex24  •  CC BY-SA 4.0  •  Cropped and darkened',24,white,False)
 elif src in ['enable','menu']:
  rect(0,96,1920,790,'#f3f5fa')
  a=crop(source('backstage'),(5,20,217,212))
  (x,y),k=paste(a,(74,134,770,705))
  if src=='menu':
   field((x+8,y+440,x+295,y+521));arrow(x+221,y+488)
  txt(941,209,'EXCEL   /   QUICK GUIDE',29,'#4c4086')
  for j,word in enumerate(['File','Info','Enable Content']):
   y=330+142*j
   active=j==(1 if src=='menu' else 2)
   rect(941,y-50,859,113,'#1b6947' if active else '#e1e6f0')
   txt(974,y+2,'0'+str(j+1),34,white if active else ink)
   txt(1087,y+2,word,51,white if active else ink)
   if active and j==2:arrow(1615,y)
  txt(943,765,'Only when a security warning appears',34,ink,False)
 elif src=='proof':
  doc=pdf.open(f/'sample.pdf')
  for j,pg in enumerate(doc):
   pix=pg.get_pixmap(matrix=pdf.Matrix(3,3),clip=pdf.Rect(60,18,570,132))
   im=Image.frombytes('RGB',(pix.width,pix.height),pix.samples)
   for word in pg.get_text('words'):
    if chr(92) in word[4]:
     a,b,c,h=word[:4];ImageDraw.Draw(im).rectangle(((a-61)*3,(b-19)*3,(c-59)*3,(h-17)*3),fill=navy)
   paste(im,(280,109+256*j,1360,245))
   txt(123,227+j*256,'0'+str(j+1),48,ink)
 else:
  a=source(src);im=crop(a,box)
  (x,y),k=paste(im,(45,119,1830,744))
  if mark:
   scale=k*a.width/800
   q=[round((v-box[j%2])*scale+(x if j%2==0 else y)) for j,v in enumerate(mark)]
   field(q);arrow(q[2]-max(8,min(60,(q[2]-q[0])*.18)),q[3]-8)
 lines=wrap(caption,43,1600)
 if len(lines)>1:
  words=caption.split(); mid=min(range(1,len(words)),key=lambda k:abs(font(43).getlength(' '.join(words[:k]))-font(43).getlength(' '.join(words[k:]))));lines=[' '.join(words[:mid]),' '.join(words[mid:])]
 assert len(lines)<=2,(i,lines)
 for j,line in enumerate(lines):txt(960,975+(j-(len(lines)-1)/2)*60,line,43,white,True,'mm')
 canvas.save(f/f'card{i:02}.png',compress_level=1)
 return '\n'.join(lines)
time=0;sub=[];ls=[];bookmarks=[';FFMETADATA1','title=Apapa Harbour | A morning in port operations']
for i,row in enumerate(scenes):
 sec=row[0]
 if not i or scenes[i-1][1:3]!=row[1:3]:
  end=time
  for r in scenes[i:]:
   if r[1:3]!=row[1:3]:break
   end+=r[0]
  bookmarks.extend(['[CHAPTER]','TIMEBASE=1/1',f'START={time}',f'END={end}','title='+row[1]+' • '+row[2]])
 cap=clip(i)
 sub.append(f'{i+1}\n{ts(time)} --> {ts(time+sec)}\n{cap}\n')
 ls.extend([f"file 'card{i:02}.png'",f'duration {sec}'])
 time+=sec
ls.append(ls[-2])
(f/'timeline.txt').write_text('\n'.join(ls),encoding='utf8')
(f/'meta.txt').write_text('\n'.join(bookmarks),encoding='utf8')
(d/'Apapa.srt').write_text('\n'.join(sub),encoding='utf8')
(d/'scenes.json').write_text(json.dumps(scenes,ensure_ascii=False,indent=1),encoding='utf8')
print(total,len(scenes),flush=True)
if 'draft' in sys.argv:sys.exit()
ff=Path(shutil.which('ffmpeg')).resolve()
music=next(root.glob('*.m4a'))
cursor=Image.new('RGBA',(104,110),(0,0,0,0));draw=ImageDraw.Draw(cursor);shape(32,32);cursor.save(f/'pointer.png')
expr=['-200','-200']
for j,(a,b) in points.items():
 start=sum(v[0] for v in scenes[:j]);stop=start+scenes[j][0]
 for axis,dest in enumerate([a,b]):
  delta=(240 if a<960 else -240) if not axis else (110 if b<540 else -110)
  expr[axis]=f"if(between(t,{start},{stop}-.35),{dest-32}+({delta})*pow(max(0,1-(t-{start})/1.15),3),{expr[axis]})"
vf=f"[0:v]fps=24,format=yuv420p[base];color=c=0x49e5dd:s=1920x10:r=24:d={total}[bar];[base][3:v]overlay=x='{expr[0]}':y='{expr[1]}'[pointed];[pointed][bar]overlay=x='-1920+1920*t/{total}':y=1070:shortest=1,fade=in:0:12,fade=out:st={total-1}:d=1,format=yuv420p[vid]"
sp.run([str(ff),'-hide_banner','-loglevel','error','-y','-f','concat','-safe','0','-i',str(f/'timeline.txt'),'-i',str(music),'-f','ffmetadata','-i',str(f/'meta.txt'),'-i',str(f/'pointer.png'),'-filter_complex',vf,'-map','[vid]','-map','1:a','-map_metadata','2','-map_chapters','2','-t',str(total),'-af',f'volume=-3dB,afade=t=in:d=1,afade=t=out:st={total-6}:d=6','-c:v','libx264','-threads','4','-preset','veryfast','-crf','17','-c:a','aac','-b:a','192k','-movflags','+faststart',str(d/'Apapa.mp4')],check=True)
