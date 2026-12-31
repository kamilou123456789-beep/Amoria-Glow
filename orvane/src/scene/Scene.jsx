'use client';
import { useEffect, useMemo, useRef, useState } from 'react';
import { Canvas, useFrame, useThree } from '@react-three/fiber';
import { PerformanceMonitor } from '@react-three/drei';
import * as THREE from 'three';
import { SVGLoader } from 'three/addons/loaders/SVGLoader.js';
import { scene, MATIERES, GABARIT, DECOUPE } from '../lib/scene';
import { useBoutique } from '../lib/boutique';
import { PARFUMS } from '../lib/parfums';
import { fichier, calme } from '../lib/chemin';
import { DECOR, FLACON, PIED, LETTRE, VOILE, AIR } from './shaders';
import logo from '../lib/logo.json';

const N = PARFUMS.length, borne = (v, a, b) => Math.min(b, Math.max(a, v)), mel = (a, b, t) => a + (b - a) * t;
const unite = (z) => new THREE.Vector4(...z.map((v) => v / 512)); // en largeurs de photo

// Grille fine : chaque point garde sa place dans la photo, le volume est calculé dans le shader
function grille([x0, y0, x1, y1], nx, ny) {
  const g = new THREE.PlaneGeometry(1, 1, nx, ny), uv = g.attributes.uv, p = new Float32Array(uv.count * 2);
  for (let i = 0; i < uv.count; i++) { p[i * 2] = mel(x0, x1, uv.getX(i)) / 512; p[i * 2 + 1] = mel(y0, y1, 1 - uv.getY(i)) / 512; }
  g.setAttribute('photo', new THREE.BufferAttribute(p, 2));
  return g;
}
// Pétales, étincelles ou gouttelettes : une poignée de petits carrés, placés par le shader
function poussieres(n, graine) {
  const g = new THREE.InstancedBufferGeometry(), q = new THREE.PlaneGeometry(2, 2), a = new Float32Array(n * 4); let x = graine;
  g.index = q.index; g.setAttribute('position', q.attributes.position); for (let i = 0; i < a.length; i++) a[i] = (x = (x * 16807) % 2147483647) / 2147483647;
  g.setAttribute('gr', new THREE.InstancedBufferAttribute(a, 4)); g.instanceCount = n; return g;
}
const bordBouchon = (id) => { const [a, b, c, d] = GABARIT[id].bouchon; return [a - 6, b - 6, c + 6, d + 6]; };

function Studio({ onPret }) {
  const doux = useMemo(calme, []); // animations réduites : pas de vent, pas de glissé, chaque cadrage arrive net
  const { gl, invalidate } = useThree(), pret = useRef(0), init = useRef(false), d = useRef({}), poids = useRef([0, 0, 0]);
  const parfum = useBoutique((s) => s.parfum), i0 = PARFUMS.findIndex((p) => p.id === parfum);
  const avant = useRef(i0), coup = useRef(1), eclat = useRef([1, 1, 1]), surv = useRef([0, 0, 0]), dernier = useRef(-1);

  const P = useMemo(() => {
    const com = { uE: { value: new THREE.Vector2(1, 1) }, uC: { value: new THREE.Vector2() }, uT: { value: 0 }, uLum: { value: new THREE.Vector2() }, uR: { value: new THREE.Vector2() } };
    const quad = new THREE.PlaneGeometry(2, 2), corps = grille(DECOUPE, 48, 40);
    return PARFUMS.map((p, k) => {
      const w = new THREE.Vector3(...PARFUMS.map((_, j) => (j === k ? 1 : 0))), c = new THREE.Color(p.fond).convertLinearToSRGB(), loc = { uC: { value: new THREE.Vector2() }, uCam: { value: new THREE.Vector4(0.5, 0.5, 500, 1) }, uX: { value: new THREE.Vector2(0, 1) }, uW: { value: w }, uCorps: { value: unite(GABARIT[p.id].corps) }, uCap: { value: unite(GABARIT[p.id].bouchon) } };
      const mat = (s, u, o) => new THREE.ShaderMaterial({ vertexShader: s.v, fragmentShader: s.f, uniforms: { ...com, ...loc, ...u }, depthTest: false, depthWrite: false, toneMapped: false, transparent: true, ...o });
      const fla = { uF: { value: null }, uS: { value: 1 }, uB: { value: 0 }, uA: { value: 1 }, uGl: { value: 0 }, uDec: { value: new THREE.Vector2() } };
      return {
        ...loc, quad, corps, cap: grille(bordBouchon(p.id), 40, 4),
        decor: mat(DECOR, { uD: { value: null }, uP: { value: null }, uPar: { value: new THREE.Vector2() }, uFlou: { value: 0 }, uBord: { value: 0.5 }, uF: { value: c } }, { transparent: false }),
        pied: mat(PIED, { uCol: { value: new THREE.Color(p.eclat).convertLinearToSRGB() }, uA: { value: 0 } }, { blending: THREE.CustomBlending, blendSrc: THREE.OneFactor, blendDst: THREE.OneMinusSrcAlphaFactor }),
        poudre: poussieres([26, 13, 34][k], 71 + k * 97), air: mat(AIR, { uPe: { value: null }, uVite: { value: 0 } }, k === 0 ? { blending: THREE.AdditiveBlending } : {}),
        flacon: mat(FLACON, { ...fla, uEstCap: { value: 0 } }), bouchon: mat(FLACON, { ...fla, uF: { value: null }, uEstCap: { value: 1 } }),
      };
    });
  }, []);
  const voile = useMemo(() => new THREE.ShaderMaterial({ vertexShader: VOILE.v, fragmentShader: VOILE.f, uniforms: { uF: { value: new THREE.Color(PARFUMS[i0].fond).convertLinearToSRGB() }, uV: { value: new THREE.Vector3() }, uL: { value: 0 }, uEc: { value: 1 } }, transparent: true, depthTest: false, depthWrite: false, toneMapped: false }), []);
  const L = useMemo(() => {
    const ld = new SVGLoader(), bo = { value: new THREE.Vector4(0, 0, 1, 1) }, co = { value: PARFUMS.map((p) => new THREE.Color(p.sombre ? '#F5F1E9' : '#1a1510').convertLinearToSRGB()) };
    return logo.lettres.map((a) => ({ a, g: new THREE.ShapeGeometry(ld.parse(`<svg><path d="${a.d}"/></svg>`).paths.flatMap((q) => q.toShapes()), 14), m: new THREE.ShaderMaterial({ vertexShader: LETTRE.v, fragmentShader: LETTRE.f, side: THREE.DoubleSide, uniforms: { uE: P[0].decor.uniforms.uE, uL: { value: new THREE.Vector4() }, uH: { value: new THREE.Vector2() }, uBo: bo, uCo: co, uA: { value: 1 } }, depthTest: false, depthWrite: false, transparent: true, toneMapped: false }) }));
  }, []);

  // Le parfum affiché d'abord, les deux autres ensuite
  useEffect(() => {
    let vivant = true; const ld = new THREE.TextureLoader();
    const tex = async (f, mip) => { const t = await ld.loadAsync(fichier('images/' + f)); t.colorSpace = THREE.NoColorSpace; t.generateMipmaps = mip; t.minFilter = mip ? THREE.LinearMipmapLinearFilter : THREE.LinearFilter; t.anisotropy = mip ? 4 : 1; t.premultiplyAlpha = false; return t; };
    const charge = async (k) => {
      const id = PARFUMS[k].id, p = P[k], [a, b, c, e] = await Promise.all([tex(`${id}-decor.webp`, true), tex(`${id}-flacon.webp`, true), tex(`${id}-bouchon.webp`, true), tex(`${id}-relief.webp`, false)]);
      if (id === 'solaire') tex('petale.webp', true).then((t) => { p.air.uniforms.uPe.value = t; }).catch(() => {});
      for (const t of [a, b, c, e]) gl.initTexture(t);
      p.decor.uniforms.uD.value = a; p.decor.uniforms.uP.value = e; p.flacon.uniforms.uF.value = b; p.bouchon.uniforms.uF.value = c;
      if (vivant) { pret.current++; invalidate(); }
    };
    (async () => { const o = [i0, ...[0, 1, 2].filter((k) => k !== i0)]; try { await charge(o[0]); if (innerWidth < 768) { onPret(); await charge(o[1]); await charge(o[2]); } else { await Promise.all([charge(o[1]), charge(o[2])]); onPret(); } } catch { useBoutique.setState({ sans3d: true, pret: true }); } })();
    return () => { vivant = false; };
  }, []);

  useFrame(({ clock, size }, dt0) => {
    const dt = Math.min(dt0, 0.05), net = window.__net || doux || !init.current, k = net ? 1 : 1 - Math.exp(-dt * 7), t = doux ? 4 : clock.elapsedTime; init.current = true;
    const q = d.current, dpr = gl.getPixelRatio(), W = size.width * dpr, H = size.height * dpr;
    const suivre = (n, v, kk = k) => (q[n] = q[n] === undefined || net ? v : q[n] + (v - q[n]) * kk);
    // rotation au doigt : retenue comme un ressort, avec de l'élan
    if (!scene.tenu) { scene.tirer += scene.vit * dt; scene.vit *= Math.exp(-dt * 5); scene.tirer *= Math.exp(-dt * 2.4); }
    const kp = 1 - Math.exp(-dt * 3.5), px = doux ? 0 : suivre('px', scene.px, kp), py = doux ? 0 : suivre('py', scene.py, kp), trio = suivre('trio', scene.trio);
    // changement de parfum : la caméra prend du recul, le flacon pivote, une lame de lumière passe
    if (avant.current !== i0) { avant.current = i0; coup.current = net ? 1 : 0; eclat.current[i0] = net ? 1 : 0; }
    coup.current = Math.min(1, coup.current + dt / 1.25); const cp = coup.current, elan = Math.pow(1 - cp, 2.2) * Math.sin(Math.min(1, cp * 6) * Math.PI / 2);
    if (scene.sur !== dernier.current) { dernier.current = scene.sur; if (scene.sur >= 0 && !doux) eclat.current[scene.sur] = 0; }
    for (let j = 0; j < N; j++) { eclat.current[j] = Math.min(1, eclat.current[j] + dt / 1.1); surv.current[j] += ((scene.sur === j ? 1 : 0) - surv.current[j]) * k; }
    const vite = doux ? 0 : suivre('vite', borne((window.__lenis?.velocity || 0) / 60, -1, 1), kp), zo = suivre('zoom', scene.zoom), zu = suivre('zu', scene.zu), zv = suivre('zv', scene.zv);
    const vent = Math.sin(t * 0.5) * 0.5 + Math.sin(t * 0.23 + 1) * 0.5;
    const ry = borne(suivre('ry', scene.ry) + 0.34 * Math.tanh(scene.tirer / 0.34) + px * 0.13 * (1 - zo * 0.8) + vent * 0.03 - elan * 0.42, -0.42, 0.42), rx = borne(suivre('rx', scene.rx) + py * 0.045, -0.12, 0.12);
    // caméra : entre le cadrage demandé et la matière de la note
    const foc = suivre('foc', scene.foc), nt = suivre('note', scene.note), M = MATIERES[parfum], n0 = Math.floor(borne(nt, 0, 1.999)), nf = nt - n0, A = M[n0], B = M[n0 + 1];
    const larg = size.width / size.height > 0.8, cadre = (j) => mel(A[j], B[j], nf);
    let u = mel(suivre('u', scene.u), cadre(0), foc), v = mel(suivre('v', scene.v), cadre(1), foc), h = mel(suivre('h', scene.h), cadre(2) * (larg ? 1 : 1.25), foc);
    const recul = Math.sin(nf * Math.PI) * foc; h *= 1 + recul * 0.35;
    h *= 1 - elan * 0.2; u = mel(u, zu, zo); v = mel(v, zv, zo); h = mel(h, larg ? 0.34 : 0.4, zo);
    const sx = mel(mel(suivre('sx', scene.sx), larg ? scene.fx : 0, foc), 0, zo), sy = mel(mel(suivre('sy', scene.sy), larg ? 0 : 0.3, foc), 0, zo);
    // largeur de chaque photo à l'écran : trois portes qui s'ouvrent et se ferment
    const po = poids.current, kv = net ? 1 : 1 - Math.exp(-dt * 4.2); let som = 0;
    const vers = scene.glis < 0 ? i0 + 1 : i0 - 1, gli = vers >= 0 && vers < N ? Math.abs(scene.glis) : 0; // le doigt ouvre la photo voisine
    for (let j = 0; j < N; j++) { po[j] = mel(po[j], j === i0 ? 1 - gli : gli && j === vers ? gli : 0, gli ? 1 - Math.exp(-dt * 22) : kv); if (po[j] < 0.0015) po[j] = 0; }
    // le dernier centième est effacé, sinon un filet de photo reste au bord
    const w = po.map((v) => mel(Math.max(0, v - 0.012 * (1 - v)), 1, trio < 0.004 ? 0 : trio)); som = w[0] + w[1] + w[2];
    const parL = (W / N), eT = Math.max(parL, H / 2) * 1.02, e = mel(H / (2 * h), eT, trio);
    let x = 0; const bo = [0];
    P.forEach((p, j) => {
      const l = w[j] / som, a = x, b = x + l; x = b; bo.push(b);
      const vu = b - a > 0.0008 && p.decor.uniforms.uD.value; p.vis = !!vu; if (!vu) return;
      p.uX.value.set(a, b); const c = p.uC.value;
      // le contenu glisse avec son panneau pendant l'ouverture
      const mil = ((a + b) / 2) * W; c.set(mel(mel(mil, W / 2, po[j] * po[j]) + (sx * W) / 2, mil, trio), mel(H / 2 + (sy * H) / 2, H / 2, trio));
      const act = mel(po[j], 1, trio);
      const sv = surv.current[j]; p.uCam.value.set(mel(u, 0.5, trio), mel(v, 0.495, trio), e * (1 + sv * 0.045 * trio), 1);
      const D = p.decor.uniforms, pa = 0.05 + 0.03 * foc; D.uPar.value.set(-(px * 0.55 + ry * 1.1) * pa, (py * 0.4 + vite * 2.2) * pa * 0.5); D.uFlou.value = suivre('flou', scene.flou) + elan * 3.2 + zo * 1.6; D.uBord.value = 0.88 * (1 - trio);
      const pa_ = j === i0 ? (scene.absent ? (q.pa = 0) : (q.pa = mel(q.pa ?? 1, 1, net ? 1 : dt * 5))) : 1; const F = p.flacon.uniforms, G = p.bouchon.uniforms, s = suivre('s', scene.s), bb = suivre('b', scene.bouchon);
      for (const X of [F, G]) { X.uS.value = s; X.uB.value = bb; X.uA.value = pa_; X.uGl.value = eclat.current[j]; X.uDec.value.set(px * 0.006 + (1 - act) * 0.02, -py * 0.002 - vite * 0.016 - sv * 0.012 * trio); }
      p.air.uniforms.uVite.value = vite; p.aire = !doux && (j !== 1 || !!p.air.uniforms.uPe.value);
      if (j === i0 && trio < 0.5) { const g = GABARIT[PARFUMS[j].id], zx = (v0) => (c.x + (v0 / 512 - p.uCam.value.x) * e) / dpr, zy = (v0) => (H - c.y + (v0 / 1024 - p.uCam.value.y) * e * 2) / dpr; scene.ecran = { x: zx(g.corps[0]), y: zy(g.bouchon[1]), l: zx(g.corps[2]) - zx(g.corps[0]), h: zy(g.corps[3]) - zy(g.bouchon[1]), u: p.uCam.value.x, v: p.uCam.value.y, e: e / dpr, cx: c.x / dpr, cy: (H - c.y) / dpr }; }
      p.pied.uniforms.uA.value = pa_ * 0.55 + 0.45 * Math.abs(Math.sin(t * 0.2));
    });
    const C = P[0].decor.uniforms; C.uE.value.set(W, H); C.uT.value = t; P[0].flacon.uniforms.uR.value.set(rx, ry); P[0].flacon.uniforms.uLum.value.set(px * 0.6 + vent * 0.4, py);
    voile.uniforms.uF.value.lerp(P[i0].decor.uniforms.uF.value, kv * 1.4 > 1 ? 1 : kv * 1.4); voile.uniforms.uV.value.set(suivre('vg', scene.vg), suivre('vd', scene.vd), suivre('vb', scene.vb)); voile.uniforms.uL.value = suivre('vl', scene.vl); voile.uniforms.uEc.value = doux ? 1 : cp; const zz = 1 - zo * 0.85; voile.uniforms.uV.value.multiplyScalar(zz); voile.visible = cp < 1 || scene.vg + scene.vd + scene.vb > 0.001;
    // lettres
    const vis = scene.mots > 0 && scene.motsFin < 1, tot = logo.largeur, el = (W * (larg ? 0.9 : 0.9)) / tot, hl = logo.h * el;
    const base = H - (larg ? Math.max(H * 0.145, 104 * dpr) : Math.max(H * 0.115, 88 * dpr)) - hl;
    L[0].m.uniforms.uBo.value.set(bo[0], bo[1], bo[2], bo[3]);
    L.forEach(({ a, m }, i) => {
      const s1 = Math.min(1, Math.max(0, scene.mots * 1.75 - i * 0.15)), arr = 1 - Math.pow(1 - s1, 4), f = Math.min(1, Math.max(0, scene.motsFin * 1.5 - i * 0.1));
      m.visible = vis; m.uniforms.uL.value.set((W - tot * el) / 2 + a.x * el, base - (1 - arr) * hl * 1.15 + f * f * hl * 1.15, el, 1); m.uniforms.uH.value.set(base - hl * 0.04, base + hl * 1.04);
    });
  }, -1);

  return <>{P.map((p, j) => <Couches key={j} p={p} j={j} />)}{L.map((l, i) => <mesh key={i} geometry={l.g} material={l.m} frustumCulled={false} renderOrder={10} />)}<mesh geometry={P[0].quad} material={voile} frustumCulled={false} renderOrder={60} /></>;
}
function Couches({ p, j }) {
  const g = useRef(), a = useRef(); useFrame(() => { g.current.visible = !!p.vis; a.current.visible = !!p.aire; });
  return (
    <group ref={g} visible={false}>
      <mesh geometry={p.quad} material={p.decor} frustumCulled={false} renderOrder={j} />
      <mesh geometry={p.quad} material={p.pied} frustumCulled={false} renderOrder={20 + j} />
      <mesh geometry={p.corps} material={p.flacon} frustumCulled={false} renderOrder={30 + j} />
      <mesh geometry={p.cap} material={p.bouchon} frustumCulled={false} renderOrder={40 + j} />
      <mesh ref={a} geometry={p.poudre} material={p.air} frustumCulled={false} renderOrder={50 + j} />
    </group>
  );
}

export default function Scene({ actif }) {
  const allege = useBoutique((s) => s.allege), fige = useBoutique((s) => s.fige);
  const [dpr, setDpr] = useState(() => Math.min(window.devicePixelRatio || 1, window.innerWidth < 800 ? 2 : 1.75));
  return (
    <Canvas frameloop={actif && !fige ? 'always' : 'never'} dpr={allege ? 1 : dpr} flat linear gl={{ antialias: true, alpha: false, powerPreference: 'high-performance', preserveDrawingBuffer: !!window.__capture }}
      onCreated={({ gl }) => { gl.outputColorSpace = THREE.LinearSRGBColorSpace; }}>
      <PerformanceMonitor flipflops={3} onDecline={() => setDpr((v) => Math.max(0.8, v - 0.3))} />
      <Studio onPret={() => setTimeout(() => useBoutique.setState({ pret: true }), 60)} />
    </Canvas>
  );
}
