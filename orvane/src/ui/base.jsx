'use client';
import { useEffect, useRef, useState, createContext, useContext, useId } from 'react';
import Link from 'next/link';
import { motion, useMotionValue, useSpring, useInView, LayoutGroup } from 'motion/react';
import gsap from 'gsap';
import logo from '../lib/logo.json';
import { MARQUE, FORMATS, parId } from '../lib/parfums';
import { useBoutique } from '../lib/boutique';
import { calme, image } from '../lib/chemin';

export const Navigation = createContext({ aller: () => {} });
export const useAller = () => useContext(Navigation).aller;

export function Lien({ href, onClick, children, ...r }) {
  const aller = useAller();
  return <Link href={href} {...r} onClick={(e) => { onClick?.(e); if (e.metaKey || e.ctrlKey || e.shiftKey || e.defaultPrevented) return; e.preventDefault(); aller(href); }}>{children}</Link>;
}

const X0 = logo.lettres[0].b[0];
export function Logo({ className = '', ...r }) {
  return (
    <svg viewBox={`${X0} ${-logo.h - 22} ${logo.largeur - 2 * X0} ${logo.h + 44}`} className={className} fill="currentColor" role="img" aria-label={MARQUE} {...r}>
      <g transform="scale(1 -1)">{logo.lettres.map((a, i) => <path key={i} transform={`translate(${a.x} 0)`} fillRule="evenodd" d={a.d} />)}</g>
    </svg>
  );
}
/* L'étiquette du flacon : le signe de la maison */
export const Signe = ({ className = '' }) => (
  <svg viewBox="0 0 90 100" className={className} fill="none" aria-hidden="true"><path d="M1 1h88v98H1z" stroke="currentColor" strokeWidth="1.2" /><path d="M6 6h78v88H6z" stroke="currentColor" strokeWidth=".6" /><g transform={`translate(${45 - 0.056 * (logo.lettres[0].b[0] + logo.lettres[0].b[2]) / 2} ${50 + (0.056 * logo.h) / 2}) scale(.056 -.056)`}><path fill="currentColor" d={logo.lettres[0].d} /></g></svg>
);

const TRACES = {
  loupe: <><circle cx="10.5" cy="10.5" r="6.5" /><path d="m15.5 15.5 5 5" /></>,
  coeur: <path d="M12 20s-7.5-4.6-7.5-10.2A4.2 4.2 0 0 1 12 7.300a4.2 4.2 0 0 1 7.500 2.500C19.500 15.400 12 20 12 20Z" />,
  sac: <><path d="M5.500 9.500h13V20.500h-13z" /><path d="M8.500 9.500V8a3.500 3.500 0 0 1 7 0v1.500" /></>,
  croix: <path d="m5 5 14 14M19 5 5 19" />, menu: <path d="M3 8.500h18M3 15.500h18" />,
  gauche: <path d="M20 12H4m6-6-6 6 6 6" />, droite: <path d="M4 12h16m-6-6 6 6-6 6" />,
  plus: <path d="M12 5v14M5 12h14" />, moins: <path d="M5 12h14" />, bas: <path d="M12 4v16m-6-6 6 6 6-6" />,
};
export const Icone = ({ n, plein, t = 22 }) => <svg width={t} height={t} viewBox="0 0 24 24" fill={plein ? 'currentColor' : 'none'} stroke="currentColor" strokeWidth="1.3" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">{TRACES[n]}</svg>;

/* Le texte monte derrière un masque, mot par mot */
export function Titre({ as: T = 'h2', children, className = '', delai = 0, pas = 0.045, joue, id }) {
  const r = useRef(), dedans = useInView(r, { once: true, amount: 0.3 }), va = joue === undefined ? dedans : joue, mots = String(children).split(' ');
  return (
    <T ref={r} className={className} id={id}>
      <span className="sr-only">{children}</span>
      <span aria-hidden="true">{mots.map((m, i) => (
        <span key={i}><span className="masque"><motion.span initial={{ y: '115%', rotate: 3 }} animate={va ? { y: '0%', rotate: 0 } : { y: '115%', rotate: 3 }} transition={{ duration: 0.95, ease: [0.16, 1, 0.3, 1], delay: delai + i * pas }}>{m}</motion.span></span>{i < mots.length - 1 ? ' ' : ''}</span>
      ))}</span>
    </T>
  );
}
export const Fondu = ({ children, className = '', delai = 0, y = 18 }) => <motion.div className={className} initial={{ opacity: 0, y }} whileInView={{ opacity: 1, y: 0 }} viewport={{ once: true, amount: 0.2 }} transition={{ duration: 0.8, ease: [0.16, 1, 0.3, 1], delay: delai }}>{children}</motion.div>;

/* Bouton légèrement attiré par le curseur (souris seulement) */
export function Aimant({ children, className = '', force = 0.22 }) {
  const r = useRef(), x = useSpring(useMotionValue(0), { stiffness: 220, damping: 18 }), y = useSpring(useMotionValue(0), { stiffness: 220, damping: 18 });
  return (
    <motion.span ref={r} style={{ x, y }} className={'inline-block ' + className}
      onPointerMove={(e) => { if (e.pointerType !== 'mouse' || calme()) return; const b = r.current.getBoundingClientRect(); x.set((e.clientX - b.left - b.width / 2) * force); y.set((e.clientY - b.top - b.height / 2) * force); }}
      onPointerLeave={() => { x.set(0); y.set(0); }}>{children}</motion.span>
  );
}

/* Prix : chaque chiffre roule jusqu'à sa valeur */
export function Prix({ valeur, className = '' }) {
  const ch = String(valeur).split('');
  return (
    <span className={'inline-flex tabular-nums !font-texte !font-medium !tracking-normal ' + className}><span className="sr-only" aria-live="polite">{valeur} euros</span>
      <span aria-hidden="true" className="inline-flex">{ch.map((c, i) => <span key={ch.length - i} className="inline-block overflow-hidden" style={{ height: '1.2em', lineHeight: 1.2 }}><motion.span className="block" initial={false} animate={{ y: `${-c * 10}%` }} transition={{ type: 'spring', stiffness: 130, damping: 20, delay: i * 0.05 }}>{[...Array(10)].map((_, d) => <span key={d} className="block" style={{ height: '1.2em' }}>{d}</span>)}</motion.span></span>)}<span style={{ lineHeight: 1.2 }}>&nbsp;€</span></span>
    </span>
  );
}

export function Choix({ options, valeur, onChange, label, className = '' }) {
  const id = useId();
  return (
    <LayoutGroup id={id}><div className={'choix ' + className} role="group" aria-label={label}>
      {options.map((o) => <button key={o.v} type="button" aria-pressed={o.v === valeur} onClick={() => onChange(o.v)}>{o.v === valeur && <motion.span layoutId="pion" className="pion" transition={{ type: 'spring', stiffness: 380, damping: 34 }} />}{o.t}</button>)}
    </div></LayoutGroup>
  );
}
export const ChoixFormat = (p) => <Choix label="Format" options={FORMATS.map((f) => ({ v: f, t: `${f} ml` }))} {...p} />;

export function Favori({ id, className = '' }) {
  const oui = useBoutique((s) => s.favoris.includes(id)), favori = useBoutique((s) => s.favori);
  return <button type="button" className={'rond ' + className} aria-pressed={oui} aria-label={`${oui ? 'Retirer' : 'Ajouter'} ${parId(id).nom} ${oui ? 'des' : 'aux'} favoris`} onClick={() => favori(id)}><motion.span key={String(oui)} initial={{ scale: oui ? 0.6 : 1 }} animate={{ scale: 1 }} transition={{ type: 'spring', stiffness: 400, damping: 14 }} className={oui ? 'text-champagne' : ''}><Icone n="coeur" plein={oui} /></motion.span></button>;
}

/* Le flacon quitte la page et rejoint le panier, puis le volet s'ouvre */
export function volPanier(depart, id, format) {
  const s = useBoutique.getState(), but = document.querySelector('[data-sac]');
  const fin = () => { s.ajouter(id, format); s.ouvrir('panier'); };
  if (!but || calme()) return fin();
  const a = depart.getBoundingClientRect(), b = but.getBoundingClientRect(), l = Math.min(150, innerWidth * 0.32), h = l * 1.32;
  const el = document.createElement('div');
  el.className = 'etiq'; el.setAttribute('aria-hidden', 'true');
  el.style.cssText = `position:fixed;z-index:80;left:0;top:0;width:${l}px;height:${h}px;pointer-events:none;background:#eee url(${image(id)}) center/cover;box-shadow:0 20px 50px rgb(17 17 17/.25)`;
  document.body.append(el);
  const x0 = a.left + a.width / 2 - l / 2, y0 = Math.max(80, a.top + a.height / 2 - h * 0.8), x1 = b.left + b.width / 2 - l / 2, y1 = b.top + b.height / 2 - h / 2;
  gsap.timeline({ onComplete: () => { el.remove(); gsap.fromTo(but, { scale: 1.25 }, { scale: 1, duration: 0.5, ease: 'back.out(3)', clearProps: 'scale' }); fin(); } })
    .fromTo(el, { x: x0, y: y0 + 30, scale: 0.7, opacity: 0 }, { y: y0, scale: 1, opacity: 1, duration: 0.35, ease: 'power3.out' })
    .to(el, { x: x1, duration: 0.7, ease: 'power2.in' }, 0.42).to(el, { y: y1, duration: 0.7, ease: 'power3.inOut' }, 0.42).to(el, { scale: 0.12, duration: 0.7, ease: 'power2.in' }, 0.42).to(el, { opacity: 0, duration: 0.12 }, 1.02);
}
export function Ajouter({ id, format, className = 'btn btn-plein', children }) {
  const [occ, setOcc] = useState(false), t = useRef();
  useEffect(() => () => clearTimeout(t.current), []);
  return <button type="button" className={className} aria-busy={occ} onClick={(e) => { if (occ) return; setOcc(true); t.current = setTimeout(() => setOcc(false), 1300); volPanier(e.currentTarget, id, format); }}>{children || 'Ajouter au panier'}</button>;
}

/* Rangée à glisser : au doigt, à la souris, au clavier. L'élément du milieu est le plus grand. */
export function useGlisse(onIndice) {
  const r = useRef(), ind = useRef(-1);
  const aller = (i) => { const e = r.current?.children[Math.max(0, Math.min(r.current.children.length - 1, i))]; if (e) r.current.scrollTo({ left: e.offsetLeft + e.offsetWidth / 2 - r.current.clientWidth / 2, behavior: calme() ? 'auto' : 'smooth' }); };
  useEffect(() => {
    const el = r.current; let raf = 0, x0 = null, s0 = 0, bouge = 0;
    const maj = () => { raf = 0; const m = el.scrollLeft + el.clientWidth / 2; let best = 0, bd = 1e9; [...el.children].forEach((c, i) => { const d = (c.offsetLeft + c.offsetWidth / 2 - m) / c.offsetWidth; c.style.setProperty('--d', Math.max(-1.5, Math.min(1.5, d)).toFixed(3)); c.style.setProperty('--a', Math.min(1, Math.abs(d)).toFixed(3)); if (Math.abs(d) < bd) { bd = Math.abs(d); best = i; } }); if (best !== ind.current) { ind.current = best; onIndice?.(best); } };
    const sc = () => { raf ||= requestAnimationFrame(maj); };
    const dn = (e) => { if (e.pointerType !== 'mouse' || e.target.closest('button,a')) return; x0 = e.clientX; s0 = el.scrollLeft; bouge = 0; };
    const mv = (e) => { if (x0 === null) return; bouge = e.clientX - x0; if (Math.abs(bouge) > 4) el.classList.add('tenu'); el.scrollLeft = s0 - bouge; };
    const up = () => { if (x0 === null) return; x0 = null; el.classList.remove('tenu'); if (Math.abs(bouge) > 4) aller(ind.current); };
    el.addEventListener('scroll', sc, { passive: true }); el.addEventListener('pointerdown', dn); addEventListener('pointermove', mv); addEventListener('pointerup', up); addEventListener('resize', sc); maj();
    return () => { cancelAnimationFrame(raf); el.removeEventListener('scroll', sc); el.removeEventListener('pointerdown', dn); removeEventListener('pointermove', mv); removeEventListener('pointerup', up); removeEventListener('resize', sc); };
  }, []);
  return [r, aller];
}
