// La chevelure : des milliers de mèches dessinées par la carte graphique (WebGL2, sans bibliothèque).
// Toutes les longueurs vont de 0 (racine) à 1 (pointe naturelle).
const TEINTES = {
  cuivre:  { racine: [.20, .060, .025], milieu: [.56, .200, .070], pointe: [.78, .340, .130], reflet: [1, .74, .46] },
  chatain: { racine: [.085, .042, .026], milieu: [.25, .130, .075], pointe: [.42, .240, .140], reflet: [.96, .76, .56] },
  blond:   { racine: [.33, .215, .115], milieu: [.72, .540, .320], pointe: [.90, .760, .530], reflet: [1, .95, .80] },
  noir:    { racine: [.018, .017, .024], milieu: [.050, .046, .062], pointe: [.095, .088, .110], reflet: [.62, .70, .86] },
  argent:  { racine: [.23, .235, .25], milieu: [.52, .535, .56], pointe: [.76, .775, .79], reflet: [1, 1, 1] }
};
const TEXTURES = {
  raides:  { onde: .006, tours: 5,  tasse: 1 },
  ondules: { onde: .030, tours: 13, tasse: .96 },
  boucles: { onde: .042, tours: 30, tasse: .86 }
};

const SEG = 40;
const VS = `#version 300 es
precision highp float;
layout(location=0) in vec2 a;
layout(location=1) in vec4 i0;
layout(location=2) in vec4 i1;
uniform vec2 uRes; uniform vec4 uBox; uniform float uTemps, uEp, uChute, uTasse;
uniform vec2 uOnde; uniform vec4 uLong; uniform vec2 uMeche; uniform vec4 uDoigt;
out float vK, vZ, vU, vP, vR, vFin; out float vCote;
vec3 courbe(float k){
  float u = i0.x, W = uBox.y;
  float serre = smoothstep(.12, 1., k);
  float fondFond = smoothstep(.62, .42, i0.y);
  float c = mix(u, i1.x, serre * mix(.40, .04, fondFond));
  float large = mix(.84, 1., smoothstep(0., .45, k)) - .13 * smoothstep(.55, 1., k);
  float x = (c - .5) * W * large;
  float amp = uOnde.x * W * smoothstep(.04, .42, k) * mix(.75 + .5 * i1.w, .7, fondFond);
  float ph = i1.y + k * uOnde.y * (1. + (i1.w - .5) * .07) + i0.z * .5;
  x += amp * sin(ph);
  float z = cos(ph) * min(uOnde.x * uOnde.y * .9, .85) * smoothstep(.04, .42, k);
  x += (i0.w - .5) * W * .022 * sin(k * 8. + i0.z * 40.) * k;
  float y = k * uBox.z * uTasse;
  x += sin(uTemps * .7 + u * 2.6 + k * 1.7) * k * k * W * .016;
  float dx = (x + uBox.x - uDoigt.x) / (W * .17);
  x += uDoigt.z * exp(-dx * dx) * smoothstep(uDoigt.y - 60., uDoigt.y + 160., y + uBox.w);
  return vec3(x + uBox.x, y + uBox.w, z);
}
void main(){
  float nat = 1. - i1.z * .10 - i0.w * .035;
  float dansMeche = step(abs(i1.x - uMeche.x), uMeche.y);
  float net = (i0.z - .5) * .007;
  float neuf = min(nat, mix(uLong.x, uLong.y, dansMeche) + net);
  float avant = min(nat, mix(uLong.z, uLong.w, dansMeche) + net);
  float k = uChute < 0. ? a.x * neuf : mix(neuf, max(neuf, avant), a.x);
  vec3 p = courbe(k), q = courbe(k + .008);
  vec2 d = normalize(q.xy - p.xy);
  float bout = uChute < 0. ? (neuf >= nat - .001 ? 1. - smoothstep(.72, 1., a.x) : 1.) : 1. - smoothstep(.7, 1., a.x);
  vec2 pos = p.xy;
  if (uChute >= 0.) {
    float t = max(0., uChute - i1.w * .16 - i0.z * .05);
    pos.y += 1500. * t * t;
    pos.x += (i1.w - .5) * 260. * t + (i0.w - .5) * 90. * t + sin(t * 6. + i1.y) * 14. * t;
    if (avant <= neuf + .001) bout = 0.;
  }
  pos += vec2(-d.y, d.x) * a.y * uEp * .5 * (.35 + .65 * bout) * step(.0001, bout + step(uChute, -.5));
  vK = k; vZ = p.z; vU = i0.x; vP = i0.y; vR = i0.z; vCote = a.y;
  vFin = pos.y;
  gl_Position = vec4(pos.x / uRes.x * 2. - 1., 1. - pos.y / uRes.y * 2., 0., 1.);
}`;
const FS = `#version 300 es
precision highp float;
in float vK, vZ, vU, vP, vR, vFin, vCote;
uniform vec3 cR, cM, cP, cS, cFond; uniform float uApercu;
out vec4 o;
void main(){
  vec3 c = mix(cR, cM, smoothstep(0., .42, vK));
  c = mix(c, cP, smoothstep(.35, 1., vK) * .75);
  c *= .74 + .52 * fract(vR * 17.31);
  c *= .30 + .82 * vP;
  float rond = 1. - pow(abs(vU - .5) * 2., 2.6) * .58;
  c *= rond;
  float tz = .82 * cos(vK * 3.5 + .28) + vZ + (fract(vR * 7.77) - .5) * .34;
  float s = sqrt(max(0., 1. - tz * tz));
  float brille = pow(s, 46.) * .42 + pow(s, 9.) * .13;
  c += cS * brille * rond * (.25 + .85 * vP) * (.55 + .45 * (1. - abs(vCote)));
  float sous = smoothstep(uApercu - 1., uApercu + 1., vFin);
  c = mix(c, cFond, sous * .62);
  o = vec4(c, 1.);
}`;

function creerCheveux(canvas, opts = {}) {
  const gl = canvas.getContext('webgl2', { antialias: true, alpha: true, premultipliedAlpha: true, powerPreference: 'high-performance', preserveDrawingBuffer: !!opts.garde });
  if (!gl) return null;
  const prog = gl.createProgram();
  for (const [type, src] of [[gl.VERTEX_SHADER, VS], [gl.FRAGMENT_SHADER, FS]]) {
    const s = gl.createShader(type); gl.shaderSource(s, src); gl.compileShader(s);
    if (!gl.getShaderParameter(s, gl.COMPILE_STATUS)) { console.error(gl.getShaderInfoLog(s)); return null; }
    gl.attachShader(prog, s);
  }
  gl.linkProgram(prog); gl.useProgram(prog);
  const U = new Proxy({}, { get: (t, n) => t[n] ??= gl.getUniformLocation(prog, n) });

  let graine = opts.graine || 7;
  const h = () => { graine = (graine * 16807) % 2147483647; return graine / 2147483647; };
  const N = opts.nombre || 7000, NM = opts.meches || 46;
  const meches = Array.from({ length: NM }, (_, i) => [(i + .5 + (h() - .5) * .9) / NM, ((i + .5) / NM) * 5 + Math.sin(i * .37) * .7 + (h() - .5) * 1.1, h(), h()]);
  const brins = [];
  for (let i = 0; i < N; i++) {
    const u = h(), prof = Math.pow(i / N, .8);
    const m = meches[Math.max(0, Math.min(NM - 1, Math.floor(u * NM + (h() - .5) * 1.4)))];
    brins.push(u, prof, h(), h(), m[0], m[1], m[2] * .7 + h() * .3, m[3]);
  }
  const bande = [];
  for (let i = 0; i <= SEG; i++) bande.push(i / SEG, -1, i / SEG, 1);
  gl.bindVertexArray(gl.createVertexArray());
  const buf = d => { gl.bindBuffer(gl.ARRAY_BUFFER, gl.createBuffer()); gl.bufferData(gl.ARRAY_BUFFER, new Float32Array(d), gl.STATIC_DRAW); };
  buf(bande); gl.enableVertexAttribArray(0); gl.vertexAttribPointer(0, 2, gl.FLOAT, false, 0, 0);
  buf(brins);
  for (const l of [1, 2]) { gl.enableVertexAttribArray(l); gl.vertexAttribPointer(l, 4, gl.FLOAT, false, 32, (l - 1) * 16); gl.vertexAttribDivisor(l, 1); }

  const e = {
    boite: [0, 0, 0, 0], ep: 1.7, temps: 0,
    long: 1, meche: 1, avantLong: 1, avantMeche: 1, chute: 9,
    onde: TEXTURES.ondules.onde, tours: TEXTURES.ondules.tours, tasse: TEXTURES.ondules.tasse,
    doigt: [-9999, 0, 0], apercu: 1e5, teinte: structuredClone(TEINTES.cuivre), fond: [.83, .87, .9], centreMeche: .5, demiMeche: .085
  };
  return {
    etat: e, gl,
    taille(w, ht, dpr) { canvas.width = Math.round(w * dpr); canvas.height = Math.round(ht * dpr); e.w = w; e.h = ht; gl.viewport(0, 0, canvas.width, canvas.height); },
    dessine() {
      gl.clearColor(0, 0, 0, 0); gl.clear(gl.COLOR_BUFFER_BIT);
      gl.uniform2f(U.uRes, e.w, e.h); gl.uniform4f(U.uBox, ...e.boite);
      gl.uniform1f(U.uTemps, e.temps); gl.uniform1f(U.uEp, e.ep); gl.uniform1f(U.uTasse, e.tasse);
      gl.uniform2f(U.uOnde, e.onde, e.tours); gl.uniform4f(U.uLong, e.long, e.meche, e.avantLong, e.avantMeche);
      gl.uniform2f(U.uMeche, e.centreMeche, e.demiMeche); gl.uniform4f(U.uDoigt, ...e.doigt, 0);
      gl.uniform3f(U.cR, ...e.teinte.racine); gl.uniform3f(U.cM, ...e.teinte.milieu); gl.uniform3f(U.cP, ...e.teinte.pointe);
      gl.uniform3f(U.cS, ...e.teinte.reflet); gl.uniform3f(U.cFond, ...e.fond);
      gl.uniform1f(U.uApercu, e.apercu); gl.uniform1f(U.uChute, -1);
      gl.drawArraysInstanced(gl.TRIANGLE_STRIP, 0, (SEG + 1) * 2, N);
      if (e.chute < 1.6) { gl.uniform1f(U.uApercu, 1e5); gl.uniform1f(U.uChute, e.chute); gl.drawArraysInstanced(gl.TRIANGLE_STRIP, 0, (SEG + 1) * 2, N); }
    }
  };
}
