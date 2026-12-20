from PIL import Image,ImageChops,ImageStat
import json,shutil,subprocess as sp
from pathlib import Path
d=Path('DemoVideo');f=d/'frames';v=str(d/'Apapa.mp4')
ff=Path(shutil.which('ffmpeg')).resolve();probe=ff.with_name('ffprobe.exe')
meta=json.loads(sp.check_output([str(probe),'-v','error','-show_streams','-show_chapters','-of','json',v]))
print([(s['codec_name'],s.get('duration'),s.get('width'),s.get('height')) for s in meta['streams']],len(meta['chapters']),flush=True)
assert len(meta['chapters'])==13
assert all(abs(float(s['duration'])-254)<.12 for s in meta['streams'][:2])
sc=json.loads((d/'scenes.json').read_text())
frames=sp.check_output([str(ff),'-v','error','-xerror','-i',v,'-vf','fps=1,scale=320:180','-pix_fmt','rgb24','-f','rawvideo','-','-map','0:a','-f','null','-'])
sz=320*180*3
assert len(frames)==254*sz
t=0; worst=0;out=Image.new('RGB',(960,540))
for j,s in enumerate(sc):
 n=t+2;a=Image.frombytes('RGB',(320,180),frames[n*sz:(n+1)*sz]);b=Image.open(f/f'card{j:02}.png').resize(a.size)
 diff=sum(ImageStat.Stat(ImageChops.difference(a,b)).mean)/3;worst=max(worst,diff)
 if diff>7:print('CHECK',j,diff)
 samples=[0,3,7,14,17,20,24,30,37]
 if j in samples:
  k=samples.index(j);out.paste(a,(320*(k%3),180*(k//3)))
 t+=s[0]
out.save(f/'verified.png')
print('Checked',len(sc),'scenes. Max deviation',worst)
assert worst<7
