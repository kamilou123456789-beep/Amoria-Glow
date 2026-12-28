import numpy as np
from PIL import Image
from scipy.ndimage import gaussian_filter as G
rng=np.random.default_rng(7); W,H=2000,1500
def bruit(s): 
    n=G(rng.standard_normal((H,W)),s,mode='wrap'); return (n-n.mean())/n.std()
def lis(a,b,x): t=np.clip((x-a)/(b-a),0,1); return t*t*(3-2*t)
# cailloux : bruit fin multi-echelle
h=.55*bruit(1.0)+.9*bruit(1.9)+.35*bruit(4)
c=np.abs(bruit(1.6)); h+=.35*lis(1.2,2.2,c)*2
big=.75*bruit(120)+.35*bruit(45)+.12*bruit(14)+.03*bruit(4)
eau=lis(1.02,1.16,big); bord=lis(.55,1.02,big)
gy,gx=np.gradient(h); k=.55; nz=1/np.sqrt(1+(k*gx)**2+(k*gy)**2); nx=-k*gx*nz; ny=-k*gy*nz
L=np.array([-.55,-.55,.63]); d=np.clip(nx*L[0]+ny*L[1]+nz*L[2],0,1); sp=np.clip(nx*-.36+ny*-.36+nz*.86,0,1)**38
base=.155+.045*np.clip(h,-2,2)/2+.012*bruit(60)
sol=(base*(.55+.75*d)+.16*sp*(1+.9*bord))*(1-.30*bord)
col=np.stack([sol*.93,sol*1.0,sol*1.045],-1)
# ronds de pluie dans l'eau
r=np.zeros((H,W)); ys,xs=np.mgrid[0:H,0:W]
P=np.argwhere(eau>.9)
for y,x in P[rng.choice(len(P),46,replace=False)]:
    dx=(xs-x+W/2)%W-W/2; dy=(ys-y+H/2)%H-H/2; q=np.hypot(dx,dy); R=rng.uniform(14,62)
    r+=np.sin((q-R)*.55)*np.exp(-((q-R*.72)/(R*.34))**2)*rng.uniform(.5,1)
r+=.10*bruit(5)
gy,gx=np.gradient(r)
ciel=.40+.07*bruit(150)*.6
refl=np.clip(ciel+(-gx-gy)*.42,0.1,1)
batim=lis(-.1,.5,bruit(210)); refl*=1-.34*batim
fond=np.stack([refl*.86,refl*.97,refl*1.04],-1)
fond=fond*.80+col*.35
a=eau[...,None]; img=col*(1-a)+fond*a
lis_b=np.clip(1-np.abs(eau-.5)*2,0,1)[...,None]; img=img*(1-.22*lis_b)
img=np.clip(img*1.12,0,1)
Image.fromarray((img*255).astype('uint8')).save('bitume.png'); 
# passage pieton : bandes usees, en transparence
W2,H2=2000,620
u=.7*G(rng.standard_normal((H2,W2)),1.6)*4+.8*G(rng.standard_normal((H2,W2)),14)*30+.5*G(rng.standard_normal((H2,W2)),40)*70
x=np.arange(W2)%250; b=np.clip(np.minimum(x-4,129-x)/2+.5+0,0,1)[None,:]*np.clip(np.minimum(np.arange(H2)-6,H2-6-np.arange(H2))/2,0,1)[:,None]
al=b*(lis(-1.9,-.9,u)*.93)*(.93+.07*lis(-1,1,u))
t=np.clip(.86+.03*u,0,1); z=np.stack([t*.97,t,t*.99,al],-1)
Image.fromarray((np.clip(z,0,1)*255).astype('uint8')).save('zebra.png')
print(img.mean(), eau.mean())
