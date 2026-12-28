import bpy, math, sys, json
from mathutils import Vector
# usage: para.py job.json  -> liste de rendus
def lin(h):
    h=h.lstrip('#'); c=[int(h[i:i+2],16)/255 for i in (0,2,4)]
    return tuple(((x/12.92) if x<=.04045 else ((x+.055)/1.055)**2.4) for x in c)+(1,)
def mat(name,col,rough=.5,metal=0,trans=0,sheen=0,bump=False):
    m=bpy.data.materials.new(name); m.use_nodes=True; n=m.node_tree; b=n.nodes['Principled BSDF']
    b.inputs['Base Color'].default_value=lin(col); b.inputs['Roughness'].default_value=rough; b.inputs['Metallic'].default_value=metal
    if trans: b.inputs['Transmission Weight'].default_value=trans; b.inputs['IOR'].default_value=1.12
    if sheen: b.inputs['Sheen Weight'].default_value=sheen
    if bump:
        w=n.nodes.new('ShaderNodeTexNoise'); w.inputs['Scale'].default_value=9; w.inputs['Detail'].default_value=3
        t=n.nodes.new('ShaderNodeBump'); t.inputs['Strength'].default_value=.12; t.inputs['Distance'].default_value=.05
        n.links.new(w.outputs['Fac'],t.inputs['Height']); n.links.new(t.outputs['Normal'],b.inputs['Normal'])
    return m
def prof(t,R,H,dome):
    # t 0..1 du sommet au bord : (rayon, hauteur)
    a=t*(math.pi/2)*(.98 if dome else .78)
    k=math.sin((math.pi/2)*(.98 if dome else .78)); kc=1-math.cos((math.pi/2)*(.98 if dome else .78))
    return R*math.sin(a)/k, -H*(1-math.cos(a))/kc
def canopy(N,R,H,mats,pat,dome=False,sub=14,rings=36,ferme=0):
    v=[];f=[];mi=[]
    S=N*sub
    for i in range(rings+1):
        t=i/rings
        for s in range(S):
            u=(s%sub)/sub; th=2*math.pi*s/S
            r,z=prof(t,R,H,dome)
            cr=math.sin(math.pi*u)            # creux entre deux baleines
            r2=r*(1-.045*cr*t**1.5); z2=z-(-.045*R*cr*t**1.2) *-1
            chord=math.cos(math.pi/N)/math.cos(math.pi/N*(2*u-1))
            r2*=1-(1-chord)*.9
            v.append((r2*math.cos(th),r2*math.sin(th),z2))
    for i in range(rings):
        for s in range(S):
            a=i*S+s;b=i*S+(s+1)%S
            f.append((a,a+S,b+S,b))
            p=s//sub; t=(i+.5)/rings
            if pat=='alt': k=p%2
            elif pat=='bord': k=1 if t>.84 else 0
            elif pat=='anneaux': k=int(t*7)%2
            elif pat=='quart': k=1 if p%N==1 else 0
            else: k=0
            mi.append(k)
    me=bpy.data.meshes.new('toile'); me.from_pydata(v,[],f); me.update()
    o=bpy.data.objects.new('toile',me); bpy.context.collection.objects.link(o)
    for m in mats: me.materials.append(m)
    for p,k in zip(me.polygons,mi): p.material_index=k; p.use_smooth=True
    so=o.modifiers.new('e','SOLIDIFY'); so.thickness=.004*R
    return o
def tube(pts,r,m,name='t',cyc=False):
    c=bpy.data.curves.new(name,'CURVE'); c.dimensions='3D'; c.bevel_depth=r; c.bevel_resolution=6; c.use_fill_caps=True
    s=c.splines.new('POLY'); s.points.add(len(pts)-1)
    for p,q in zip(s.points,pts): p.co=(*q,1)
    s.use_smooth=True
    o=bpy.data.objects.new(name,c); bpy.context.collection.objects.link(o); c.materials.append(m); return o
def ball(p,r,m,sc=(1,1,1)):
    bpy.ops.mesh.primitive_uv_sphere_add(radius=r,location=p,segments=32,ring_count=16); o=bpy.context.object; o.scale=sc
    bpy.ops.object.shade_smooth(); o.data.materials.append(m); return o
def handle(kind,zb,r,m,R):
    if kind=='canne':
        q=.115*R; pts=[(0,0,zb+.30*R),(0,0,zb)]+[(q-q*math.cos(a),0,zb-q*math.sin(a)) for a in [math.pi*i/24 for i in range(1,25)]]+[(2*q,0,zb+.05*R)]
        return tube(pts,r*2.1,m)
    return tube([(0,0,zb+.13*R),(0,0,zb-.13*R)],r*3.1,m)
def ouvert(j,mats,met,poi):
    N,R,H=j['N'],j['R'],j['H']
    canopy(N,R,H,mats,j['pat'],j.get('dome',False))
    L=j['L']; r=.0115
    tube([(0,0,.0),(0,0,-L)],r,met); tube([(0,0,-.02),(0,0,.085)],r*.95,poi); ball((0,0,.005),.034*max(R,.7),poi,(1,1,.45))
    for k in range(N):
        th=2*math.pi*k/N; c,s=math.cos(th),math.sin(th); P=[]
        for i in range(25):
            a,z=prof(i/24,R,H,j.get('dome',False)); P.append((a*c*.997,a*s*.997,z-.012))
        tube(P,.0042,met); a,z=prof(1,R,H,j.get('dome',False)); ball((a*c*1.004,a*s*1.004,z-.004),.0105,poi)
        a,z=prof(.52,R,H,j.get('dome',False)); tube([(0,0,-H*1.35-.05),(a*c,a*s,z-.014)],.0036,met)
    tube([(0,0,-H*1.35-.09),(0,0,-H*1.35-.03)],r*1.9,poi)
    handle(j['man'],-L,r,poi,R)
def ferme(j,mats,met,poi):
    N=j['N']; pl=j['man']!='canne'; L=j['L']; T=(.30 if pl else j['R']*1.02); rm=.05 if not pl else .043
    v=[];f=[];mi=[];S=N*24;K=60
    for i in range(K+1):
        t=i/K
        e=rm*(math.sin(min(1,t*3.2)*math.pi/2)**.8)*(1-.42*max(0,t-.5)*1.3) if not pl else rm*(min(1,t*9)**.5)*(1 if t<.93 else 1-(t-.93)*3)
        lien=math.exp(-((t-.72)/.035)**2)*.12
        for s in range(S):
            th=2*math.pi*s/S; u=(s%24)/24
            pli=1+.20*math.sin(math.pi*u)**2-.13*math.cos(2*math.pi*u*2)
            r=max(.009,e*pli*(1-lien)); tw=th+t*1.5
            zz=-T*t-(.02*T*math.cos(2*math.pi*u) if t>.94 else 0)
            v.append((r*math.cos(tw),r*math.sin(tw),zz))
    for i in range(K):
        for s in range(S):
            a=i*S+s;b=i*S+(s+1)%S; f.append((a,a+S,b+S,b)); p=s//24; t=i/K
            mi.append({'alt':p%2,'bord':int(t>.84),'anneaux':int(t*7)%2,'quart':int(p==1)}.get(j['pat'],0))
    me=bpy.data.meshes.new('f'); me.from_pydata(v,[],f); o=bpy.data.objects.new('f',me); bpy.context.collection.objects.link(o)
    for m in mats: me.materials.append(m)
    for p,k in zip(me.polygons,mi): p.material_index=k; p.use_smooth=True
    import mathutils
    bpy.ops.mesh.primitive_torus_add(major_radius=rm*(1.02 if pl else .92),minor_radius=.007,location=(0,0,-T*.72)); b=bpy.context.object; b.scale=(1,1,2.2); b.data.materials.append(mats[-1]); bpy.ops.object.shade_smooth()
    zb=-T-(.10 if pl else .16); tube([(0,0,.0),(0,0,zb)],.0115,met); tube([(0,0,-.02),(0,0,.03 if pl else .06)],.013 if pl else .011,poi)
    if pl: tube([(0,0,-T-.012),(0,0,zb-.02)],.030,poi)
    else: handle('canne',zb-.02,.0115,poi,j['R'])
    return zb
def scene(j):
    bpy.ops.wm.read_factory_settings(use_empty=True)
    s=bpy.context.scene; s.render.engine='CYCLES'; s.cycles.device='CPU'; s.cycles.samples=j.get('spp',48); s.cycles.use_denoising=True
    s.render.film_transparent=True; s.view_settings.view_transform='AgX' if j.get('agx') else 'Standard'
    s.cycles.max_bounces=6; s.render.threads_mode='AUTO'
    s.render.image_settings.file_format='PNG'; s.render.image_settings.color_mode='RGBA'
    w=bpy.data.worlds.new('w'); s.world=w; w.use_nodes=True; w.node_tree.nodes['Background'].inputs[0].default_value=(.75,.82,.9,1); w.node_tree.nodes['Background'].inputs[1].default_value=.55
    tr=j.get('trans',0)
    mats=[mat('a',j['c1'],.42 if not tr else .06,trans=tr,sheen=.0 if tr else .08,bump=not tr),mat('b',j.get('c2',j['c1']),.42,sheen=.08,bump=True)]
    met=mat('m','#BFC4C6',.25,1); poi=mat('p',j.get('man_c','#1B2327'),.32)
    def aire(p,cible,e,t,c=(1,1,1)):
        l=bpy.data.lights.new('l','AREA'); l.energy=e; l.size=t; l.color=c; o=bpy.data.objects.new('l',l); s.collection.objects.link(o); o.location=p
        o.rotation_euler=(Vector(cible)-Vector(p)).to_track_quat('-Z','Y').to_euler()
    cam=bpy.data.cameras.new('c'); co=bpy.data.objects.new('c',cam); s.collection.objects.link(co); s.camera=co
    vue=j['vue']; X=j.get('px',1100)
    if vue=='dessus':
        ouvert(j,mats,met,poi); aire((-2.4,2.2,2.6),(0,0,0),100,1.3); aire((2.5,-2,3),(0,0,0),20,3)
        cam.type='ORTHO'; cam.ortho_scale=2.06*j['R']; co.location=(0,0,5); s.render.resolution_x=s.render.resolution_y=X
        bpy.data.objects['toile'].rotation_euler=(0,0,0)
    elif vue=='trois':
        ouvert(j,mats,met,poi); e=bpy.data.objects.new('e',None); s.collection.objects.link(e)
        for o in list(s.collection.objects):
            if o.type in('MESH','CURVE') : o.parent=e
        e.rotation_euler=(math.radians(24),math.radians(-20),0); aire((-2.6,-2.6,3),(0,0,-.2),118,1.6); aire((3,-1,1),(0,0,-.3),38,2.5); aire((0,3,2),(0,0,0),50,2)
        cam.lens=70; c=Vector((.0,0,-.40*j['L'])); co.location=c+Vector((0,-5.2,.75)); co.rotation_euler=(c-co.location).to_track_quat('-Z','Y').to_euler(); s.render.resolution_x=X; s.render.resolution_y=int(X*1.15)
        cam.sensor_fit='HORIZONTAL'; cam.lens=36*5.25/(2.45*max(j['R'],j['L']*.62))
    else:
        zb=ferme(j,mats,met,poi); aire((-2,-2.6,1.4),(0,0,-.4),110,1.2); aire((2.4,-1,.6),(0,0,-.4),45,1.6); aire((0,2.5,1),(0,0,-.4),60,1.6)
        h=(-zb+.40) if j['man']=='canne' else .56; cam.type='ORTHO'; cam.ortho_scale=h; mz=(zb-.13+.09)/2 if j['man']=='canne' else (zb+.0)/2
        co.location=(0.05 if j['man']=='canne' else 0,-4,mz); co.rotation_euler=(math.pi/2,0,0); s.render.resolution_y=int(X*1.15); s.render.resolution_x=X//2; cam.sensor_fit='VERTICAL'
    s.render.filepath=j['out']; bpy.ops.render.render(write_still=True)
if __name__=='__main__':
    import os
    for j in json.load(open(sys.argv[1])):
        if not os.path.exists(j['out']): scene(j)
