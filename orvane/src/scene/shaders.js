const BRUIT = /* glsl */`
float h1(vec2 p){return fract(sin(dot(p,vec2(12.9898,78.233)))*43758.5453);}
float no(vec2 p){vec2 i=floor(p),f=fract(p);f=f*f*(3.-2.*f);return mix(mix(h1(i),h1(i+vec2(1,0)),f.x),mix(h1(i+vec2(0,1)),h1(i+vec2(1,1)),f.x),f.y);}
float fb(vec2 p){float a=.5,s=0.;for(int i=0;i<3;i++){s+=a*no(p);p=p*2.03+7.1;a*=.5;}return s;}`;
const COUPE = /* glsl */`uniform vec2 uX; uniform vec2 uE; // bornes du panneau, taille de l'écran en pixels
void coupe(){ float x=gl_FragCoord.x/uE.x; if(x<uX.x||x>=uX.y) discard; }`;

/* Le décor : la photo sans son flacon. La carte de profondeur décale chaque point selon sa distance. */
export const DECOR = {
  v: /* glsl */`uniform vec4 uCam; varying vec2 vU; varying vec2 vS; // centre x, point visé u, v, échelle
  uniform vec2 uE; uniform vec2 uC;
  void main(){ vS=position.xy; vec2 px=(position.xy*.5+.5)*uE; vU=vec2(uCam.x+(px.x-uC.x)/uCam.z, uCam.y-(px.y-uC.y)/(uCam.z*2.)); gl_Position=vec4(position.xy,.9,1.); }`,
  f: /* glsl */`precision highp float; ${COUPE}
  uniform sampler2D uD,uP; uniform vec2 uPar; uniform float uT,uFlou,uBord,uAll; uniform vec3 uW,uF; varying vec2 vU,vS; ${BRUIT}
  // la texture couvre la photo et une demi-largeur de chaque côté
  vec2 mir(vec2 u){ u.x=(u.x+.5)*.5; u=abs(u); return vec2(1.)-abs(vec2(1.)-mod(u,2.)); }
  vec3 lit(vec2 u,float l){ vec2 m=mir(u); m.y=1.-m.y; if(l<.4) return texture2D(uD,m).rgb; float r=exp2(l)/2100.; vec3 c=vec3(0.); for(int i=0;i<8;i++){ float a=float(i)*2.399+.4; float q=sqrt((float(i)+.5)/8.); vec2 o=vec2(cos(a),sin(a)*.5)*q*r*3.4; vec2 w=mir(u+o); c+=textureLod(uD,vec2(w.x,1.-w.y),l-.6).rgb; } return c/8.; }
  void main(){
    coupe(); vec2 u=vU;
    // relief : on cherche le point de la photo qui se projette ici
    for(int i=0;i<3;i++){ vec2 m=mir(u); float p=texture2D(uP,vec2(m.x,1.-m.y)).r; u=vU-uPar*(p-.42); }
    vec2 dh=max(max(-u,u-1.),vec2(0.)); float d=max(max(dh.x-.16,0.),dh.y*1.6); float l=max(smoothstep(0.,.34,d)*7.,uFlou);
    vec3 c=lit(u,l);
    float t=uT; vec2 q=vec2(u.x,u.y*2.); vec2 b=mat2(.8,-.6,.6,.8)*q;
    float ref=smoothstep(.35,.9,dot(c,vec3(.33)));
    if(uW.y>.5){ // Solaire : l'ombre des feuilles bouge sur le mur et la pierre
      float o=fb(vec2(b.x*3.+sin(t*.35)*.25,b.y*6.+cos(t*.28)*.2));
      c*=vec3(1.)+(smoothstep(.35,.62,o)-.5)*.26*(1.-smoothstep(.0,.25,d)*.75)*vec3(.85,1.,1.25);
    } else if(uW.x>.5){ // Obsidienne : l'ambre respire, les rayons glissent, une fumée monte derrière le flacon
      float br=max(c.r-c.b*1.4,0.); c*=1.+br*(.35+.35*sin(t*1.1+u.y*9.+u.x*5.))+(fb(vec2(b.x*1.6-t*.05,b.y*5.))-.45)*.35;
      vec2 s=vec2(q.x*2.1+sin(q.y*2.4+t*.35)*.22,q.y*1.25+t*.20); float w=fb(s*1.7+vec2(t*.05,0.)); float f=fb(s*vec2(2.3,1.15)+w*1.9);
      float vo=smoothstep(.40,.86,f)*smoothstep(1.86,1.15,q.y)*(.35+.65*smoothstep(.1,.9,q.y))*(.55+.45*smoothstep(-.1,.35,abs(q.x-.5)));
      c+=vo*vec3(.36,.255,.165)*(.42+ref*.9);
    } else { // Brume : deux nappes de vapeur, la plus proche rase la pierre
      float v=fb(vec2(q.x*1.9-t*.075,q.y*2.4+t*.035)+fb(q*2.6+t*.05)); float n=fb(vec2(q.x*1.3+t*.11,q.y*3.4-t*.02)+fb(q*1.9-t*.06)*1.2);
      c=mix(c,vec3(.74,.77,.85),smoothstep(.42,1.02,v)*.50); c=mix(c,vec3(.80,.83,.90),smoothstep(.40,.95,n)*smoothstep(1.02,1.72,q.y)*.62);
    }
    c=mix(c,uF,smoothstep(.0,.6,d)*uBord);
    c+=(h1(gl_FragCoord.xy+fract(t))-.5)/140.;
    gl_FragColor=vec4(c,1.);
  }`,
};

/* Le flacon : la photo détourée, posée sur un vrai volume (corps bombé, bouchon cylindrique) */
export const FLACON = {
  v: /* glsl */`uniform vec4 uCam,uCorps,uCap; uniform vec2 uE,uC,uR,uDec; uniform float uS,uB,uEstCap; attribute vec2 photo;
  varying vec2 vU,vP; varying vec3 vN; varying float vZ;
  float prof(vec2 p,out vec3 n){
    n=vec3(0.,0.,1.);
    if(uEstCap>.5){ float r=(uCap.z-uCap.x)*.5; float t=clamp((p.x-(uCap.x+uCap.z)*.5)/r,-1.,1.); n=vec3(t,0.,sqrt(max(1.-t*t,.0))); return sqrt(max(1.-t*t,.0))*r-r*.12; }
    float mx=(uCorps.x+uCorps.z)*.5, r=(uCorps.z-uCorps.x)*.5; float a=abs(p.x-mx)/r; float k=smoothstep(.8,1.02,a);
    if(p.y<uCorps.y){ float t=clamp((p.x-mx)/.13,-1.,1.); n=vec3(t,0.,sqrt(1.-t*t*.98)); return sqrt(max(1.-t*t,0.))*.13; }
    n=normalize(vec3(sign(p.x-mx)*k*1.1,0.,1.)); return .17-k*k*.13;
  }
  void main(){
    vec2 p=photo; vec3 n; float z=prof(p,n); vec2 c=vec2((uCorps.x+uCorps.z)*.5,uCorps.w);
    vec3 q=vec3(p.x-c.x,c.y-p.y,z)*uS; // origine : milieu du pied
    if(uEstCap>.5){ vec2 cc=vec2((uCap.x+uCap.z)*.5-c.x,c.y-(uCap.y+uCap.w)*.5)*uS; float an=-uB*.36; vec2 d=q.xy-cc; q.xy=cc+vec2(d.x*cos(an)-d.y*sin(an),d.x*sin(an)+d.y*cos(an)); q.x+=uB*uB*.2; q.y+=uB*.30; q.z+=uB*.06; }
    float cy=cos(uR.y),sy=sin(uR.y); q=vec3(q.x*cy+q.z*sy,q.y,-q.x*sy+q.z*cy); n=vec3(n.x*cy+n.z*sy,n.y,-n.x*sy+n.z*cy);
    float cx=cos(uR.x),sx=sin(uR.x); q=vec3(q.x,q.y*cx-q.z*sx,q.y*sx+q.z*cx);
    float per=1./(1.-(q.z-.17)*.42); q.x*=per; q.y=(q.y-.86)*per+.86; // perspective, œil à hauteur du col
    vec2 w=vec2(c.x+q.x+uDec.x,c.y-q.y+uDec.y); // photo : x de 0 à 1, y de 0 à 2
    vec2 px=vec2(uC.x+(w.x-uCam.x)*uCam.z,uC.y-(w.y*.5-uCam.y)*uCam.z*2.);
    vU=uv; vP=p; vN=n; vZ=z; gl_Position=vec4(px/uE*2.-1.,.5-q.z*.2,1.);
  }`,
  f: /* glsl */`precision highp float; ${COUPE}
  uniform sampler2D uF; uniform vec4 uCorps,uCap; uniform vec2 uR,uLum; uniform vec3 uW; uniform float uT,uEstCap,uA,uB,uGl; varying vec2 vU,vP; varying vec3 vN; varying float vZ; ${BRUIT}
  void main(){
    coupe(); vec2 u=vU; vec2 r=vec2((vP.x-uCorps.x)/(uCorps.z-uCorps.x),(vP.y-uCorps.y)/(uCorps.w-uCorps.y)); // 0 à 1 dans le corps
    float corps=step(0.,r.y)*(1.-uEstCap);
    float etiq=smoothstep(.015,-.005,max(abs(r.x-.512)-.312,abs(r.y-.417)-.243));
    float liq=corps*(1.-etiq)*smoothstep(.0,.05,r.x-.13)*smoothstep(.0,.05,.87-r.x)*smoothstep(.0,.03,r.y-.07)*smoothstep(0.,.06,.82-r.y);
    // le liquide ondule et la lumière s'y promène
    float in1=sin(uR.y*6.); u+=liq*vec2(sin(vP.y*34.+uT*1.1)*.0035,cos(vP.x*30.-uT*.9)*.0022)+liq*vec2(uR.y*-.035,0.);
    vec4 c=texture2D(uF,u); vec3 k=c.rgb; if(c.a<.004) discard; k/=max(c.a,.001);
    float lu=dot(k,vec3(.3,.6,.1));
    float ca=fb(vec2(vP.x*7.+uT*.12+uLum.x*1.4,vP.y*4.-uT*.16)+fb(vP*5.+uT*.1));
    k*=1.+liq*(smoothstep(.42,.8,ca)*.75-.1);
    float ba=exp(-pow((r.x+r.y*.3-.62-uLum.x*.75-uR.y*2.2)*4.5,2.)); // la lumière traverse le bloc de côté
    k+=k*liq*ba*.85; k+=corps*(1.-etiq)*pow(lu,1.5)*ba*.55;
    // reflet de fenêtre sur la face, seulement quand elle tourne
    float x=r.x+r.y*.18-.5-uR.y*3.2-uLum.x*.5; float vi=(smoothstep(-.34,-.31,x)*smoothstep(-.16,-.19,x)+.5*smoothstep(-.13,-.12,x)*smoothstep(-.07,-.08,x))*smoothstep(1.,.1,r.y)*corps*smoothstep(0.,.02,r.y);
    k+=vi*vec3(1.,.97,.92)*.075*(1.-etiq*.55);
    // un reflet doré traverse le verre de temps en temps, et à chaque survol
    float gx=r.x+r.y*.42; float g1=fract(uT/8.5+uW.x*.33+uW.z*.66)*4.2-.7; float g2=uGl*2.6-.7;
    float gl=exp(-pow((gx-g1)*8.,2.))+.45*exp(-pow((gx-g1-.17)*22.,2.))+(exp(-pow((gx-g2)*7.,2.))+.5*exp(-pow((gx-g2-.18)*20.,2.)))*1.25*step(.001,uGl)*step(uGl,.999);
    k+=gl*corps*(1.-etiq*.82)*vec3(1.,.93,.80)*(.055+pow(lu,1.15)*.62);
    // ombrage du volume quand on le tourne
    k*=1.+vN.x*uR.y*.9*(1.-etiq*.3);
    if(uEstCap>.5){ float s=pow(max(dot(normalize(vN),normalize(vec3(-.55-uLum.x*.8,.2,.8))),0.),18.); k+=vec3(1.,.95,.86)*(s*.10+exp(-pow((r.x-g1*.8)*5.,2.))*.07); k*=1.+uB*.2; }
    k=mix(k,vec3(.72,.75,.83),uW.z*.22*smoothstep(.5,1.,fb(vec2(vP.x*2.2-uT*.07,vP.y*2.)+fb(vP*2.6+uT*.05)))*(1.-etiq*.6));
    gl_FragColor=vec4(k,c.a*uA);
  }`,
};

/* Ombre et lumière colorée au pied du flacon */
export const PIED = {
  v: /* glsl */`uniform vec4 uCam,uCorps; uniform vec2 uE,uC; varying vec2 vU; void main(){ vU=position.xy; vec2 w=vec2((uCorps.x+uCorps.z)*.5,uCorps.w+.02)+position.xy*vec2(.36,.16); vec2 px=vec2(uC.x+(w.x-uCam.x)*uCam.z,uC.y-(w.y*.5-uCam.y)*uCam.z*2.); gl_Position=vec4(px/uE*2.-1.,.8,1.); }`,
  f: /* glsl */`precision highp float; ${COUPE} uniform vec3 uCol; uniform float uA,uT; varying vec2 vU;
  void main(){ coupe(); float o=exp(-dot(vU*vec2(1.7,3.2)+vec2(0.,.3),vU*vec2(1.7,3.2)+vec2(0.,.3)));
    vec2 w=vU*vec2(4.,5.); float s=0.; for(int i=0;i<3;i++){ float k=float(i)+1.; w+=.6*vec2(sin(w.y*1.3+uT*.4*k),cos(w.x*1.2-uT*.3*k)); s+=1./(1.+9.*abs(sin(w.x+w.y*.4))); }
    float ca=pow(s*.45,1.8)*exp(-dot(vU-vec2(.15,.3),vU-vec2(.15,.3))*3.); gl_FragColor=vec4(uCol*ca*1.2*uA,o*.34*uA); }`,
};

/* Les lettres : derrière le flacon, devant le décor. Leur couleur change d'une photo à l'autre. */
export const LETTRE = {
  v: /* glsl */`uniform vec4 uL; uniform vec2 uE; varying float vY; void main(){ vec2 p=position.xy*uL.z+uL.xy; vY=p.y; gl_Position=vec4(p/uE*2.-1.,.7,1.); }`,
  f: /* glsl */`precision highp float; uniform vec2 uE,uH; uniform vec4 uBo; uniform vec3 uCo[3]; uniform float uA; varying float vY;
  void main(){ if(vY<uH.x||vY>uH.y) discard; float x=gl_FragCoord.x/uE.x; vec3 c=x<uBo.y?uCo[0]:(x<uBo.z?uCo[1]:uCo[2]); gl_FragColor=vec4(c,uA); }`,
};

/* Le fondu sous les textes : la couleur du décor gagne un côté de l'image, ou le bas */
export const VOILE = {
  v: `varying vec2 vS; void main(){ vS=position.xy*.5+.5; gl_Position=vec4(position.xy,.1,1.); }`,
  f: /* glsl */`precision highp float; uniform vec3 uF; uniform vec3 uV; uniform float uL,uEc; varying vec2 vS; ${BRUIT}
  void main(){ float g=(1.-smoothstep(mix(.26,.20,uL),mix(.54,.38,uL),vS.x))*uV.x, d=smoothstep(mix(.46,.62,uL),mix(.72,.80,uL),vS.x)*uV.y, b=(1.-smoothstep(.2,.52,vS.y))*uV.z; float a=max(max(g,d),b); a+=(h1(gl_FragCoord.xy)-.5)/200.; a=clamp(a,0.,1.)*.97; // une lame de lumière passe quand on change de parfum
    float l=exp(-pow((vS.x+vS.y*.35-uEc*2.1+.35)*3.6,2.))*sin(min(uEc,1.)*3.1416)*.62; gl_FragColor=vec4(mix(uF,vec3(1.,.86,.62),l/max(a+l,.001)),min(1.,a+l)); }`,
};

/* Ce qui flotte dans l'air : pétales de Solaire, étincelles d'Obsidienne, gouttelettes de Brume */
export const AIR = {
  v: /* glsl */`uniform vec4 uCam; uniform vec2 uE,uC,uLum; uniform vec3 uW; uniform float uT,uVite; attribute vec4 gr; varying vec2 vU; varying float vA,vL;
  void main(){
    float pet=uW.y, t=uT*(.5+gr.z*.7), vie=fract(gr.x+t*(pet>.5?.052:(uW.x>.5?.085:.03))); float pro=.55+gr.y*.9; // proche ou lointain
    vec2 w; float ta,a=gr.w*6.283+t*(.5+gr.y);
    if(pet>.5){ w=vec2(fract(gr.y*7.31+gr.w)*1.7-.35+sin(t*.55+gr.w*6.)*.13+vie*.16,-.12+vie*2.25); ta=.034*pro; }
    else if(uW.x>.5){ w=vec2(fract(gr.y*5.17+gr.w)*1.5-.25+sin(t*.8+gr.x*9.)*.07,1.75-vie*1.7); ta=.0062*pro; }
    else { w=vec2(fract(gr.y*3.7+gr.w)*1.6-.3+vie*.25,1.7-vie*1.3+sin(t*.4+gr.x*8.)*.05); ta=.0085*pro; }
    w+=uLum*.035*pro; w.y+=uVite*.10*pro;
    vec2 p=position.xy*ta; if(pet>.5){ p*=vec2(1.,1.5); p.x*=cos(a*1.15)*.85+.15; p.y*=.72+.28*sin(a*.8); p=vec2(p.x*cos(a*.5)-p.y*sin(a*.5),p.x*sin(a*.5)+p.y*cos(a*.5)); }
    w+=p; vec2 px=vec2(uC.x+(w.x-uCam.x)*uCam.z,uC.y-(w.y*.5-uCam.y)*uCam.z*2.);
    vU=position.xy*.5+.5; vL=.93+.13*cos(a*1.15); vA=smoothstep(0.,.10,vie)*smoothstep(1.,.86,vie)*(pet>.5?.96:(.35+.65*abs(sin(t*2.+gr.x*20.)))); gl_Position=vec4(px/uE*2.-1.,.05,1.);
  }`,
  f: /* glsl */`precision highp float; ${COUPE} uniform sampler2D uPe; uniform vec3 uW; varying vec2 vU; varying float vA,vL;
  void main(){ coupe(); if(uW.y>.5){ vec4 c=texture2D(uPe,vU); gl_FragColor=vec4(c.rgb*vL,c.a*vA); }
    else { float r=length(vU-.5)*2.; float g=exp(-r*r*5.)*1.1*smoothstep(1.,.6,r); gl_FragColor=vec4(uW.x>.5?vec3(1.,.62,.24):vec3(.93,.96,1.),g*vA*(uW.x>.5?1.:.42)); } }`,
};
