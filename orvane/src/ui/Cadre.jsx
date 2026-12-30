'use client';
import { Component, useCallback, useEffect, useMemo, useRef, useState } from 'react';
import dynamic from 'next/dynamic';
import { usePathname, useRouter } from 'next/navigation';
import gsap from 'gsap';
import { ScrollTrigger } from 'gsap/ScrollTrigger';
import Lenis from 'lenis';
import { AnimatePresence, motion } from 'motion/react';
import { useBoutique, compte } from '../lib/boutique';
import { scene } from '../lib/scene';
import { parId, MARQUE } from '../lib/parfums';
import { image, calme } from '../lib/chemin';
import { Navigation, Lien, Logo, Signe, Icone } from './base';
import Volets from './Volets';

gsap.registerPlugin(ScrollTrigger);
const Scene = dynamic(() => import('../scene/Scene'), { ssr: false });
class Filet extends Component { state = { k: 0 }; static getDerivedStateFromError() { return { k: 1 }; } componentDidCatch() { useBoutique.setState({ sans3d: true, pret: true }); } render() { return this.state.k ? null : this.props.children; } }
export const a3d = (ch) => ch === '/' || ch.startsWith('/parfums') || ch.startsWith('/sequences');

function Monde({ ch }) {
  const { sans3d, pret, parfum } = useBoutique(), [vu, setVu] = useState(false), [visible, setVisible] = useState(true);
  const route = a3d(ch);
  useEffect(() => { try { const c = document.createElement('canvas'); if (!c.getContext('webgl2')) throw 0; } catch { useBoutique.setState({ sans3d: true, pret: true }); } }, []);
  useEffect(() => { if (route) setVu(true); }, [route]);
  // La 3D s'arrête dès qu'une section pleine la recouvre, ou que l'onglet passe derrière
  useEffect(() => {
    if (!route) return;
    const f = () => { const e = document.querySelector('[data-fin3d]'); setVisible(!document.hidden && (!e || e.getBoundingClientRect().top > 4)); };
    f(); addEventListener('scroll', f, { passive: true }); document.addEventListener('visibilitychange', f); addEventListener('resize', f);
    return () => { removeEventListener('scroll', f); document.removeEventListener('visibilitychange', f); removeEventListener('resize', f); };
  }, [ch]);
  useEffect(() => { const f = (e) => { if (e.pointerType !== 'mouse') return; scene.px = (e.clientX / innerWidth) * 2 - 1; scene.py = (e.clientY / innerHeight) * 2 - 1; }; addEventListener('pointermove', f, { passive: true }); return () => removeEventListener('pointermove', f); }, []);
  return (
    <div id="monde" aria-hidden="true" className="[&>div]:!absolute [&>div]:inset-0 fixed inset-0 z-0 overflow-hidden transition-colors duration-1000" style={{ visibility: route ? 'visible' : 'hidden', background: parId(parfum).fond, height: '100lvh' }}>
      {(sans3d || !pret) && <img src={image(parfum, 'photo')} alt="" className={sans3d ? 'mx-auto h-full w-full object-cover md:mt-[6vh] md:h-[88%] md:w-auto md:object-contain' : 'h-full w-full object-cover md:hidden'} />}
      {!sans3d && vu && <Filet><Scene actif={route && visible} /></Filet>}
    </div>
  );
}

function Entete({ ch, sombre }) {
  const n = useBoutique((s) => compte(s.panier).articles), ouvrir = useBoutique((s) => s.ouvrir), tournage = useBoutique((s) => s.tournage), [cache, setCache] = useState(false);
  useEffect(() => { let y = scrollY; const f = () => { const d = scrollY - y; if (Math.abs(d) > 8) { setCache(d > 0 && scrollY > innerHeight * 0.7); y = scrollY; } }; addEventListener('scroll', f, { passive: true }); return () => removeEventListener('scroll', f); }, []);
  const L = [['Collection', '/collection'], ['Maison', '/maison'], ['Questions', '/faq'], ['Contact', '/contact']];
  return (
    <header data-sombre={sombre ? 1 : 0} onFocus={() => setCache(false)} className="fixed inset-x-0 top-0 z-40 px-3 pt-[max(12px,env(safe-area-inset-top))] transition-transform duration-700 ease-pose" style={{ transform: tournage || cache ? 'translateY(-150%)' : 'none', color: 'var(--encre)' }}>
      <div className="verre mx-auto grid h-[60px] max-w-[1240px] grid-cols-[1fr_auto_1fr] items-center rounded-full px-2">
        <div className="flex items-center">
          <button type="button" className="rond md:!hidden" aria-label="Ouvrir le menu" onClick={() => ouvrir('menu')}><Icone n="menu" /></button>
          <nav className="nav-large hidden gap-7 pl-6 md:flex" aria-label="Navigation">{L.map(([t, h]) => <Lien key={h} href={h} className="lien" aria-current={ch.replace(/\/$/, '') === h ? 'page' : undefined}>{t}</Lien>)}</nav>
        </div>
        <Lien href="/" aria-label={`${MARQUE}, accueil`} className="px-3 py-3"><Logo className="h-[16px]" aria-hidden="true" /></Lien>
        <div className="flex justify-end">
          <button type="button" className="rond" aria-label="Rechercher" onClick={() => ouvrir('recherche')}><Icone n="loupe" /></button>
          <Lien href="/favoris" className="rond max-md:!hidden" aria-label="Favoris"><Icone n="coeur" /></Lien>
          <button type="button" className="rond" data-sac aria-label={`Panier, ${n} article${n > 1 ? 's' : ''}`} onClick={() => ouvrir('panier')}><Icone n="sac" />
            <AnimatePresence>{n > 0 && <motion.span key={n} initial={{ scale: 0 }} animate={{ scale: 1 }} exit={{ scale: 0 }} transition={{ type: 'spring', stiffness: 420, damping: 18 }} className="absolute right-[3px] top-[3px] grid h-[19px] min-w-[19px] place-items-center rounded-full bg-champagne px-1 text-[13px] leading-none text-noir">{n}</motion.span>}</AnimatePresence></button>
        </div>
      </div>
    </header>
  );
}

export default function Cadre({ children }) {
  const ch = usePathname(), router = useRouter(), rideau = useRef(), porte = useRef(), attente = useRef(null), tournage = useBoutique((s) => s.tournage);
  const parfum = useBoutique((s) => s.parfum), sombre = a3d(ch) && parId(parfum).sombre;

  useEffect(() => {
    useBoutique.persist.rehydrate();
    if (calme()) return;
    const l = new Lenis({ lerp: 0.11, anchors: true }); window.__lenis = l;
    l.on('scroll', ScrollTrigger.update); const f = (t) => l.raf(t * 1000); gsap.ticker.add(f); gsap.ticker.lagSmoothing(0);
    return () => { gsap.ticker.remove(f); l.destroy(); window.__lenis = null; };
  }, []);

  // Transition : le noir monte avec le signe de la maison, puis l'étiquette s'agrandit et découvre la page
  const aller = useCallback((href) => {
    const but = href.replace(/\/$/, '') || '/', ici = ch.replace(/\/$/, '') || '/';
    if (but === ici) { useBoutique.getState().fermer(); window.__lenis ? window.__lenis.scrollTo(0) : scrollTo(0, 0); return; }
    if (attente.current) return;
    const direct = calme() || (but.startsWith('/parfums/') && ici.startsWith('/parfums/'));
    attente.current = direct ? 'direct' : 'rideau';
    if (direct) { if (!calme()) window.__lenis?.scrollTo(0, { duration: 0.8 }); return router.push(href, { scroll: calme() }); }
    gsap.timeline().set(rideau.current, { visibility: 'visible' }).fromTo(rideau.current.children[0], { yPercent: 100 }, { yPercent: 0, duration: 0.62, ease: 'power3.inOut' }).fromTo(rideau.current.children[1], { opacity: 0, y: 24 }, { opacity: 1, y: 0, duration: 0.3 }, 0.38).add(() => router.push(href));
  }, [ch, router]);
  useEffect(() => {
    const mode = attente.current; attente.current = null;
    document.querySelector('main')?.focus({ preventScroll: true });
    if (mode !== 'rideau') { const t = setTimeout(() => ScrollTrigger.refresh(), 900); return () => clearTimeout(t); }
    window.__lenis?.start(); window.__lenis?.resize(); window.__lenis?.scrollTo(0, { immediate: true, force: true }); scrollTo(0, 0); ScrollTrigger.refresh();
    const [noir, mot] = rideau.current.children, R = Math.hypot(innerWidth, innerHeight) / 90;
    gsap.timeline({ delay: 0.12, onComplete: () => gsap.set(rideau.current, { visibility: 'hidden' }) })
      .set(porte.current, { visibility: 'visible', scale: 1 }).set(noir, { yPercent: 100 }, 0.02)
      .to(mot, { opacity: 0, duration: 0.2 }, 0).to(porte.current, { scale: R * 1.6, duration: 0.95, ease: 'power3.in' }, 0.02).set(porte.current, { visibility: 'hidden' });
  }, [ch]);

  const nav = useMemo(() => ({ aller }), [aller]);
  return (
    <Navigation.Provider value={nav}>
      <div id="site" data-sombre={sombre ? 1 : 0}>
        <a href="#contenu" className="fixed left-4 top-4 z-[90] -translate-y-24 rounded-full bg-noir px-5 py-3 text-ivoire focus:translate-y-0">Aller au contenu</a>
        <Monde ch={ch} />
        <Entete ch={ch} sombre={sombre} />
        <main id="contenu" tabIndex={-1} className="relative z-10 outline-none">{children}</main>
        <Volets />
        <div ref={rideau} aria-hidden="true" className="pointer-events-none fixed inset-0 z-[70]" style={{ visibility: 'hidden' }}>
          <div className="absolute -inset-x-[12vw] -top-[14vh] bottom-0 bg-noir" />
          <Signe className="absolute left-1/2 top-1/2 h-[100px] -translate-x-1/2 -translate-y-1/2 text-champagne opacity-0" />
          <div ref={porte} className="absolute left-1/2 top-1/2 -ml-[45px] -mt-[50px] h-[100px] w-[90px]" style={{ visibility: 'hidden', overflow: 'visible', boxShadow: '0 0 0 400vmax #111' }} />
        </div>
      </div>
    </Navigation.Provider>
  );
}

export function Pied() {
  const allege = useBoutique((s) => s.allege);
  return (
    <footer className="nuit z-10 overflow-hidden pt-20">
      <div className="large grid gap-12 md:grid-cols-[1.4fr_1fr_1fr]">
        <p className="titre max-w-[11em] text-[clamp(28px,3.4vw,42px)]">L’invisible laisse une empreinte.</p>
        <nav aria-label="Boutique" className="flex flex-col items-start"><Lien className="lien" href="/collection">Collection</Lien><Lien className="lien" href="/maison">La maison</Lien><Lien className="lien" href="/faq">Questions fréquentes</Lien><Lien className="lien" href="/contact">Nous écrire</Lien></nav>
        <nav aria-label="Informations" className="flex flex-col items-start"><Lien className="lien" href="/mentions-legales">Mentions légales</Lien><Lien className="lien" href="/confidentialite">Confidentialité</Lien><Lien className="lien" href="/cgv">Conditions de vente</Lien><button type="button" className="lien" aria-pressed={allege} onClick={() => useBoutique.setState({ allege: !allege })}>{allege ? 'Animation complète' : 'Alléger l’animation'}</button></nav>
      </div>
      <div className="large mt-16 flex flex-wrap justify-between gap-x-10 gap-y-2 text-[15px] text-ivoire/75"><p>Marque fictive, site de démonstration. Rien n’est vendu ici.</p><p>Site créé par <strong className="font-semibold text-champagne">KAMS Web Digital</strong></p></div>
      <Logo className="mt-10 block w-full translate-y-[6%] px-4 text-champagne" aria-hidden="true" />
    </footer>
  );
}
