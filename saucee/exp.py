from PIL import Image,ImageFilter
import glob,os,numpy as np
from scipy.ndimage import gaussian_filter as G
D='images/'
tot=0
for f in glob.glob('r/*.png'):
    n=os.path.basename(f)[:-4]
    if n.startswith(('deluge_noir','crachin_noir','bruine_bord-jaune')): continue
    i=Image.open(f).convert('RGBA'); b=i.getchannel('A').point(lambda v:255 if v>8 else 0).getbbox(); c=i.crop(b)
    s=max(c.size); m=1.03 if 'dessus' in n else 1.12; S=int(s*m); O=Image.new('RGBA',(S,S)); O.paste(c,((S-c.width)//2,(S-c.height)//2))
    if S>1000: O=O.resize((1000,1000),Image.LANCZOS)
    p=D+'saucee-'+n.replace('_','-')+'.webp'; O.save(p,quality=84,method=5); tot+=os.path.getsize(p)
b=Image.open('bitume.png').convert('RGB'); b.save(D+'saucee-rue.webp',quality=62,method=5)
z=Image.open('zebra.png'); z.save(D+'saucee-passage.webp',quality=70,method=5)
r=np.random.default_rng(3); H,W=700,1400
u=.62*G(r.standard_normal((H,W)),1.3,mode='wrap')*4.6+.75*G(r.standard_normal((H,W)),10,mode='wrap')*34+.5*G(r.standard_normal((H,W)),34,mode='wrap')*110
a=np.clip((u+1.75)/.5,0,1)*(.90+.05*np.clip(u,-1,1))
P=np.full((H,W,4),255,'uint8'); P[...,3]=(np.clip(a,0,1)*255).astype('uint8'); Image.fromarray(P).save(D+'saucee-peinture.webp',quality=60,method=5)
# image de partage
O=b.resize((1600,1200)).crop((200,250,1400,880))
for n,x,y,s in (('averse_jaune',-60,250,470),('giboulee_rouge-blanc',330,-190,420),('embellie_creme-bleu',820,-90,430),('crachin_ciel',560,330,400),('grain_noir-blanc',960,300,400)):
    i=Image.open(f'r/{n}_dessus.png').convert('RGBA').resize((s,s)); m=Image.new('L',(s+120,s+120)); m.paste(i.split()[3],(60,60)); m=m.filter(ImageFilter.GaussianBlur(20)).point(lambda v:int(v*.6)); O.paste((6,9,11),(x-30,y-10),m); O.paste(i,(x,y),i)
O.save(D+'saucee-partage.jpg',quality=84)
Image.open('r/averse_jaune_dessus.png').convert('RGBA').resize((256,256)).save(D+'saucee-icone.png')
print(tot//1024,'Ko')
