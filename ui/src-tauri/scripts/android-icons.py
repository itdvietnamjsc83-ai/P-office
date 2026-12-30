# Dựng bộ biểu tượng Android (mipmap-*) từ icons/icon.png của bản Windows/Mac: tách chữ P và ba vạch màu khỏi nền,
# đặt vào lớp trước của biểu tượng thích ứng (nền #1F4E79), bản đơn sắc cho biểu tượng theo chủ đề. Chạy: python3 scripts/android-icons.py
import numpy as np
from PIL import Image, ImageDraw
src=np.asarray(Image.open('/home/user/p-office/ui/src-tauri/icons/icon.png').convert('RGBA')).astype(float)
B=np.array([31,78,121.]); FG=[np.array(c,float) for c in [(255,255,255),(60,129,181),(15,118,110),(157,23,77)]]
H,W,_=src.shape
rgb=src[...,:3]; a0=src[...,3]
out=np.zeros((H,W,4))
best=np.full((H,W),1e9)
for F in FG:
    d=F-B; t=((rgb-B)@d)/(d@d); t=np.clip(t,0,1)
    res=np.linalg.norm(rgb-(B+t[...,None]*d),axis=-1)
    m=res<best
    best=np.where(m,res,best)
    for k in range(3): out[...,k]=np.where(m,F[k],out[...,k])
    out[...,3]=np.where(m,t*255,out[...,3])
# chỉ lấy phần bên trong ô vuông bo góc (bỏ mép trong suốt)
yy,xx=np.mgrid[0:H,0:W]; inner=(xx>40)&(xx<W-40)&(yy>40)&(yy<H-40)
out[...,3]=np.where((a0>250)&inner,out[...,3],0)
out[...,3]=np.where(out[...,3]<8,0,out[...,3])
mark=Image.fromarray(out.astype(np.uint8),'RGBA')
bb=mark.getbbox(); print('bbox',bb)
mark=mark.crop(bb)
mw,mh=mark.size
import os
R='/home/user/p-office/ui/src-tauri/gen/android/app/src/main/res/'
dens={'mdpi':1,'hdpi':1.5,'xhdpi':2,'xxhdpi':3,'xxxhdpi':4}
BG=(31,78,121,255)
def place(canvas, frac, color=None):
    S=canvas.size[0]; w=int(round(S*frac)); h=int(round(w*mh/mw))
    m=mark.resize((w,h),Image.LANCZOS)
    if color is not None:
        al=m.split()[3]; m=Image.new('RGBA',m.size,color); m.putalpha(al)
    canvas.alpha_composite(m,((S-w)//2,(S-h)//2)); return canvas
for k,f in dens.items():
    fg=int(108*f); L=int(48*f)
    place(Image.new('RGBA',(fg,fg),(0,0,0,0)),0.42).save(R+f'mipmap-{k}/ic_launcher_foreground.png')
    place(Image.new('RGBA',(fg,fg),(0,0,0,0)),0.42,(255,255,255,255)).save(R+f'mipmap-{k}/ic_launcher_monochrome.png')
    # biểu tượng cũ (Android < 8): đúng như bản Windows/Mac
    Image.open('/home/user/p-office/ui/src-tauri/icons/icon.png').convert('RGBA').resize((L,L),Image.LANCZOS).save(R+f'mipmap-{k}/ic_launcher.png')
    big=L*4; c=Image.new('RGBA',(big,big),(0,0,0,0)); ImageDraw.Draw(c).ellipse((0,0,big-1,big-1),fill=BG)
    place(c,0.56).resize((L,L),Image.LANCZOS).save(R+f'mipmap-{k}/ic_launcher_round.png')
