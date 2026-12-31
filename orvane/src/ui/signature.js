// L'animation signature : le flacon se soulève, rejoint son coffret noir, le couvercle se pose,
// un reflet doré passe et le coffret part dans le panier. 1,45 s au plus, coupée par un toucher ou par le réglage.
import gsap from 'gsap';
import { useBoutique } from '../lib/boutique';
import { scene } from '../lib/scene';
import { calme, fichier, image } from '../lib/chemin';

export const DUREE = 1.45;
const img = (n) => fichier(`images/${n}.webp`);
let pretes = false;
export function preparer() { if (pretes || typeof Image === 'undefined') return; pretes = true; for (const n of ['coffret-dos', 'coffret-face', 'coffret-couvercle', 'obsidienne-seul', 'solaire-seul', 'brume-seul']) { const i = new Image(); i.decoding = 'async'; i.src = img(n); } }

// D'où part le flacon : la photo voisine du bouton, sinon celui de la scène, sinon le bouton
function origine(depart) {
  const f = depart.closest('[data-article]')?.querySelector('[data-flacon]'), vu = (r) => r.width > 20 && r.bottom > 40 && r.top < innerHeight - 40;
  if (f) { const r = f.getBoundingClientRect(); if (vu(r)) return { x: r.left, y: r.top, l: r.width, el: f }; }
  const e = scene.ecran, fin = document.querySelector('[data-fin3d]'), m = document.getElementById('monde');
  if (e && m && m.style.visibility !== 'hidden' && !useBoutique.getState().sans3d && scene.trio < 0.5 && (!fin || fin.getBoundingClientRect().top > e.y + e.h * 0.6)) return { x: e.x, y: e.y, l: e.l, scene: true };
  const b = depart.getBoundingClientRect(); return { x: b.left + b.width / 2 - 30, y: b.top - 90, l: 60 };
}

let enCours = null;
export function volPanier(depart, id, format, montrer) { // montrer : la séquence à filmer joue l'animation sans rien acheter
  const s = useBoutique.getState(), but = document.querySelector('[data-sac]');
  const fin = () => { if (montrer) return; s.ajouter(id, format); s.ouvrir('panier'); };
  if (enCours) return; if (!but || calme() || (!s.signature && !montrer)) return fin();
  preparer();
  const o = origine(depart), cof = id === 'coffret', B = Math.min(300, innerWidth * 0.64, innerHeight * 0.42), H = (B * 480) / 420, x = (innerWidth - B) / 2, y = (innerHeight - H) / 2 + innerHeight * 0.03;
  const z = document.createElement('div'); z.setAttribute('aria-hidden', 'true'); z.className = 'signature';
  const calque = (n, st = '') => `<img src="${img(n)}" alt="" style="position:absolute;${st}">`, plein = 'inset:0;width:100%;height:100%;';
  z.innerHTML = `<div data-f class="signature-fond"></div><div data-c style="position:absolute;left:${x}px;top:${y}px;width:${B}px;height:${H}px;will-change:transform">${cof
    ? calque('coffret', 'left:-14%;width:128%;top:22%') : calque('coffret-dos', plein + 'opacity:0') + calque(id + '-seul', `left:28%;width:44%;bottom:9.6%`) + calque('coffret-face', plein + 'opacity:0') + calque('coffret-couvercle', plein + 'opacity:0')}<div data-r class="signature-reflet ${cof ? 'large' : ''}" style="--m1:url(${JSON.stringify(new URL(img(cof ? 'coffret' : 'coffret-face'), document.baseURI).href).slice(1, -1)});--m2:url(${JSON.stringify(new URL(img(cof ? 'coffret' : 'coffret-couvercle'), document.baseURI).href).slice(1, -1)})"><i></i></div></div>`;
  document.body.append(z);
  const q = (a) => z.querySelector(a), c = q('[data-c]'), [dos, fla, face, couv] = cof ? [] : c.querySelectorAll('img'), b = but.getBoundingClientRect();
  if (o.el) o.el.style.visibility = 'hidden';
  if (o.scene) { scene.absent = true; }
  const gel = setTimeout(() => useBoutique.setState({ fige: true }), 90); // la 3D se fige : toute la puissance va à l'animation
  const ranger = () => { clearTimeout(gel); enCours = null; z.remove(); if (o.el) o.el.style.visibility = ''; scene.absent = false; useBoutique.setState({ fige: false }); gsap.fromTo(but, { scale: 1.28 }, { scale: 1, duration: 0.55, ease: 'back.out(3)', clearProps: 'scale' }); fin(); };
  const t = gsap.timeline({ onComplete: ranger }); enCours = t; if (window.__net) window.__sig = t; z.addEventListener('pointerdown', () => t.progress(1));
  t.fromTo(q('[data-f]'), { opacity: 0 }, { opacity: 1, duration: 0.24, ease: 'none' }, 0);
  if (cof) t.fromTo(c, { x: o.x + o.l / 2 - innerWidth / 2, y: o.y - y, scale: Math.max(0.3, o.l / (B * 1.28)) }, { x: 0, y: 0, scale: 1, duration: 0.5, ease: 'power3.out' }, 0);
  else {
    const L = B * 0.44, hf = (L * 892) / 460, x1 = x + B * 0.28, y1 = y + H * 0.904 - hf;
    t.set(fla, { transformOrigin: '0 0' }, 0)
      .fromTo(fla, { x: o.x - x1, y: o.y - y1, scale: o.l / L }, { x: 0, y: -H * 0.5, scale: 1, duration: 0.4, ease: 'power3.out' }, 0)
      .fromTo([dos, face], { opacity: 0, y: 46 }, { opacity: 1, y: 0, duration: 0.3, ease: 'power3.out' }, 0.12)
      .to(fla, { y: 0, duration: 0.28, ease: 'power2.in' }, 0.4)
      .fromTo([dos, face], { y: 0 }, { y: 5, duration: 0.05, yoyo: true, repeat: 1, ease: 'none', immediateRender: false }, 0.67)
      .fromTo(couv, { opacity: 0, y: -H * 0.55 }, { opacity: 1, duration: 0.12, ease: 'none' }, 0.5).to(couv, { y: 0, duration: 0.3, ease: 'power3.in' }, 0.54)
      .fromTo(c, { scaleY: 1 }, { scaleY: 0.975, transformOrigin: '50% 100%', duration: 0.05, yoyo: true, repeat: 1, ease: 'none', immediateRender: false }, 0.84);
  }
  const d = cof ? 0.45 : 0.86, v = cof ? 0.8 : 1.06;
  t.fromTo(q('[data-r] i'), { xPercent: -160, skewX: -14 }, { xPercent: 270, skewX: -14, duration: 0.3, ease: 'power1.inOut' }, d)
    .to(c, { x: b.left + b.width / 2 - innerWidth / 2, duration: 0.36, ease: 'power1.in' }, v).to(c, { y: b.top + b.height / 2 - (y + H / 2), duration: 0.36, ease: 'power2.inOut' }, v)
    .to(c, { scale: 0.07, transformOrigin: '50% 50%', duration: 0.36, ease: 'power2.in' }, v).to(q('[data-f]'), { opacity: 0, duration: 0.3, ease: 'none' }, v + 0.03).to(c, { opacity: 0, duration: 0.07, ease: 'none' }, v + 0.29);
}
