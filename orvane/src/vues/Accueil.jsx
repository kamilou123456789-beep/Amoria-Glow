'use client';
import { useEffect, useRef, useState } from 'react';
import gsap from 'gsap';
import { ScrollTrigger } from 'gsap/ScrollTrigger';
import { AnimatePresence, motion, useScroll, useTransform } from 'motion/react';
import { useBoutique } from '../lib/boutique';
import { scene, REPOS } from '../lib/scene';
import { PARFUMS, parId, euros, MARQUE } from '../lib/parfums';
import { image, calme, fichier } from '../lib/chemin';
import { Titre, Aimant, Lien, Icone, Prix, ChoixFormat, Ajouter, Favori, Choix, Fondu, useGlisse, useAller } from '../ui/base';
import { useBalayer } from '../ui/gestes';
import Coffret from './Coffret';
import { useTourner } from '../ui/tourner';
import { Pied } from '../ui/Cadre';

const MOTIF = { enter: { y: '105%' }, center: { y: 0 }, exit: { y: '-105%' } };
export const Glissant = ({ cle, children, className = '', d = 0 }) => (
  <span className={'grid overflow-hidden px-[.08em] pb-[.2em] ' + className}><AnimatePresence initial={false}><motion.span key={cle} className="[grid-area:1/1]" variants={MOTIF} initial="enter" animate="center" exit="exit" transition={{ duration: 0.75, ease: [0.77, 0, 0.175, 1], delay: d }}>{children}</motion.span></AnimatePresence></span>
);

const MONTE = { initial: { y: '112%' }, transition: (d) => ({ duration: 0.95, ease: [0.16, 1, 0.3, 1], delay: d }) };
const Leve = ({ va, d = 0, children, className = '' }) => <span className={'block overflow-hidden px-[.06em] pb-[.14em] -mb-[.14em] ' + className}><motion.span className="block" initial={MONTE.initial} animate={va ? { y: 0 } : MONTE.initial} transition={MONTE.transition(d)}>{children}</motion.span></span>;

export default function Accueil() {
  const film = useRef(), barre = useRef(), balai = useRef(), aller = useAller(), [note, setNote] = useState(0), [format, setFormat] = useState(50);
  const { parfum, choisir, pret, sans3d } = useBoutique(), p = parId(parfum), fond = { '--fond': p.fond }, rang = PARFUMS.indexOf(p);
  useTourner(film);
  useBalayer(balai, () => aller(`/parfums/${useBoutique.getState().parfum}`)); // toucher le flacon ouvre sa fiche

  // Arrivée : les lettres montent derrière les flacons. Sur téléphone, la photo voisine se montre un instant.
  useEffect(() => {
    if (!pret) return;
    const t = gsap.timeline().fromTo(scene, { mots: 0 }, { mots: 1, duration: calme() ? 0.01 : 2.3, ease: 'none', delay: calme() ? 0 : 0.15 });
    if (!calme() && innerWidth / innerHeight < 0.8) t.to(scene, { glis: -0.17, duration: 0.55, ease: 'power2.out' }, 2.7).to(scene, { glis: 0, duration: 0.5, ease: 'power2.inOut' }, 3.3);
    const stop = () => t.time() > 2.6 && t.progress(1); balai.current?.addEventListener('pointerdown', stop);
    return () => { t.kill(); scene.glis = 0; };
  }, [pret]);

  useEffect(() => {
    Object.assign(scene, REPOS, { mots: useBoutique.getState().pret ? scene.mots : 0 });
    const mm = gsap.matchMedia(film);
    mm.add({ mob: '(max-aspect-ratio: 4/5)', large: '(min-aspect-ratio: 4/5)' }, (c) => {
      const m = c.conditions.mob, S = [...film.current.querySelectorAll('section')];
      Object.assign(scene, { trio: m ? 0 : 1, v: m ? 0.52 : 0.495, h: m ? 1.04 : 1 });
      const h = innerHeight, haut = S.map((s) => s.offsetTop / h), total = film.current.offsetHeight / h - 1, [, A, B, C] = haut;
      const tl = gsap.timeline({ defaults: { ease: 'sine.inOut' }, scrollTrigger: { trigger: film.current, start: 'top top', end: 'bottom bottom', scrub: true, invalidateOnRefresh: true, onUpdate: (s) => {
        const u = s.progress * total; barre.current.style.transform = `scaleY(${s.progress})`; if (u > 0.05) scene.sur = -1;
        setNote(Math.max(0, Math.min(2, Math.floor((u - B - 0.55) / 0.65))));
      } } });
      tl.set({}, {}, total);
      tl.fromTo('[data-ouverture]', { autoAlpha: 1 }, { autoAlpha: 0, duration: 0.3, ease: 'none', immediateRender: false }, 0.06);
      // le nom s'en va, la photo choisie pousse les deux autres
      tl.to(scene, { motsFin: 1, duration: 0.55, ease: 'none' }, 0.1);
      tl.to(scene, { trio: 0, vg: m ? 0 : 1, sx: m ? 0 : 0.36, h: m ? 0.86 : 0.78, v: m ? 0.57 : 0.45, ry: -0.3, duration: 0.75 }, 0.2);
      // on tourne autour du verre, de très près
      tl.to(scene, { h: m ? 0.62 : 0.54, v: m ? 0.62 : 0.5, ry: 0.34, duration: B - A - 0.35, ease: 'none' }, A);
      // le bouchon se lève, puis la caméra va voir chaque matière
      tl.to(scene, { h: m ? 1.02 : 0.9, v: m ? 0.56 : 0.42, ry: 0, duration: 0.45 }, B - 0.35);
      tl.to(scene, { bouchon: 1, duration: 0.4 }, B - 0.1);
      tl.to(scene, { foc: 1, duration: 0.4 }, B + 0.35).to(scene, { note: 1, duration: 0.4 }, B + 1).to(scene, { note: 2, duration: 0.4 }, B + 1.65);
      // le flacon se referme et s'écarte : place à l'achat
      tl.set(scene, { sx: m ? 0 : -0.4, h: m ? 1.12 : 0.82, v: m ? 0.665 : 0.45, ry: 0.2 }, B + 1.2);
      tl.to(scene, { foc: 0, bouchon: 0, vg: 0, vd: m ? 0 : 1, duration: 0.6 }, C - 0.65);
    });
    return () => { mm.revert(); };
  }, []);

  const versNote = (i) => { const s = film.current.querySelectorAll('section')[2], y = s.offsetTop + innerHeight * (0.82 + i * 0.65); window.__lenis?.scrollTo ? window.__lenis.scrollTo(y, { duration: 1.1 }) : scrollTo(0, y); };

  return (
    <>
      <h1 className="sr-only">{MARQUE}, maison de parfum. Trois eaux de parfum : Obsidienne, Solaire et Brume.</h1>
      <div ref={film} className="film tourne relative">
        {/* Ouverture : chaque flacon mène à sa fiche */}
        <section data-ouverture className="voile trois relative flex h-svh flex-col justify-end pb-[max(18px,env(safe-area-inset-bottom))] md:pb-8" style={fond}>
          {sans3d && <img src={fichier('images/trio.webp')} alt="" className="absolute inset-0 -z-20 h-full w-full object-cover max-md:hidden" />}
          <div ref={balai} data-balaye aria-hidden="true" className="balaye pointer-events-auto absolute inset-x-0 bottom-[36%] top-0 cursor-pointer md:hidden" />
          <div className="absolute inset-0 hidden grid-cols-3 md:grid">
            {PARFUMS.map((q, i) => (
              <Lien key={q.id} href={`/parfums/${q.id}`} onPointerEnter={(e) => { if (e.pointerType === 'mouse') { scene.sur = i; choisir(q.id); } }} onPointerLeave={() => { scene.sur = -1; }} onFocus={() => { scene.sur = i; }} onBlur={() => { scene.sur = -1; }}
                className="group flex flex-col items-center justify-end bg-[linear-gradient(to_top,rgb(14_10_6/.86),rgb(14_10_6/.62)_20%,transparent_44%)] px-6 pb-[clamp(104px,15.5svh,150px)] text-center text-ivoire focus-visible:!-outline-offset-8">
                <Leve va={pret} d={0.9 + i * 0.12} className="petit-paysage titre nomp text-[clamp(30px,2.9vw,46px)] leading-none">{q.nom}</Leve>
                <Leve va={pret} d={1.02 + i * 0.12} className="mt-1"><span className="inline-flex items-baseline gap-3"><span className="petit-paysage">{q.court}</span><strong className="text-[19px] font-medium">{euros(q.prix[50])}</strong></span></Leve>
              </Lien>))}
          </div>
          <div className="large ouverture flex flex-col gap-3 md:flex-row md:items-end md:justify-between">
            <Titre as="p" joue={pret} delai={0.55} className="titre max-w-[8.5em] text-[clamp(34px,2.9vw,46px)] md:max-w-none md:text-ivoire">L’invisible laisse une empreinte.</Titre>
            <div className="md:hidden">
              <Lien href={`/parfums/${parfum}`} className="flex items-end justify-between gap-4 border-t pt-2" style={{ borderColor: 'var(--trait)' }}>
                <Leve va={pret} d={0.85} className="min-w-0"><Glissant cle={parfum} className="titre nomp text-[30px] leading-[1.05]">{p.nom}</Glissant><Glissant cle={parfum} d={0.05} className="!pb-1 text-[15px]">{p.court}</Glissant></Leve>
                <Leve va={pret} d={0.95} className="flex-none"><Prix valeur={p.prix[50]} className="text-[23px]" /></Leve>
              </Lien>
              <div className="flex" role="group" aria-label="Choisir un parfum">{PARFUMS.map((q, i) => <button key={q.id} type="button" aria-label={q.nom} aria-pressed={i === rang} onClick={() => choisir(q.id)} className="-mb-[7px] grid h-[44px] flex-1 items-center px-[3px]"><span className="block h-[2px] overflow-hidden" style={{ background: 'var(--trait)' }}><motion.span className="block h-full origin-left" style={{ background: 'var(--encre)' }} initial={false} animate={{ scaleX: i === rang ? 1 : 0 }} transition={{ duration: 0.6, ease: [0.16, 1, 0.3, 1] }} /></span></button>)}</div>
            </div>
            <motion.div initial={{ opacity: 0, y: 14 }} animate={pret ? { opacity: 1, y: 0 } : { opacity: 0, y: 14 }} transition={{ duration: 0.8, delay: pret ? 1.15 : 0, ease: [0.16, 1, 0.3, 1] }}>
              <Aimant className="max-md:!block max-md:w-full"><Lien href="/collection" className="btn btn-champagne w-full">Découvrir la collection</Lien></Aimant>
            </motion.div>
          </div>
        </section>

        {/* 1. La découverte */}
        <section className="h-[150svh]"><div className="voile sticky top-0 flex h-svh items-end pb-12 md:items-center md:pb-0" style={fond}><div className="large">
          <div className="max-w-[31rem]"><Titre className="text-[clamp(40px,5.4vw,78px)]">Un bloc de lumière.</Titre>
            <Fondu delai={0.25}><p className="mt-4 max-w-[27em]">Un verre épais, une étiquette de papier au filet doré, un bouchon noir strié. La lumière entre d’un côté et ressort colorée de l’autre.</p></Fondu></div>
        </div></div></section>

        {/* 2. La composition */}
        <section className="h-[300svh]"><div className="voile sticky top-0 flex h-svh items-end pb-9 md:items-center md:pb-0" style={fond}><div className="large">
          <div className="relative max-w-[25rem]">
            <h2 className="sr-only">La composition de {p.nom}</h2>
            <div className="petit-paysage pointer-events-none relative h-[150px] w-[190px] max-md:absolute max-md:-top-[152px] max-md:right-0 md:mb-6 md:h-[210px] md:w-[270px]"><AnimatePresence initial={false}><motion.img key={parfum + note} src={image(parfum, 'n' + note)} alt="" className="ombre absolute inset-0 h-full w-full object-contain object-right md:object-left" initial={{ opacity: 0, y: 70, scale: 0.7, rotate: -14 }} animate={{ opacity: 1, y: 0, scale: 1, rotate: 0 }} exit={{ opacity: 0, y: -50, scale: 1.12, rotate: 8 }} transition={{ duration: 0.75, ease: [0.16, 1, 0.3, 1] }} /></AnimatePresence></div>
            <div className="mb-4 md:mb-7"><Choix label="Notes du parfum" valeur={note} onChange={versNote} options={['Tête', 'Cœur', 'Fond'].map((t, v) => ({ v, t }))} /></div>
            <p className="titre text-[clamp(42px,5.4vw,78px)]"><Glissant cle={parfum + note}>{p.notes[note].nom}</Glissant></p>
            <div className="mt-2 h-[3.2em] max-w-[24em]"><AnimatePresence mode="wait"><motion.p key={parfum + note} initial={{ opacity: 0, y: 10 }} animate={{ opacity: 1, y: 0 }} exit={{ opacity: 0 }} transition={{ duration: 0.3 }}>{p.notes[note].texte}</motion.p></AnimatePresence></div>
          </div>
        </div></div></section>

        {/* 3. Choisir et acheter : le décor change avec le parfum */}
        <section className="h-[150svh]" id="mondes"><div className="voile droite sticky top-0 flex h-svh items-end pb-6 md:items-center md:pb-0" style={fond}><div className="large flex md:justify-end">
          <div className="panneau w-full md:w-[440px]">
            <Choix label="Choisir un parfum" valeur={parfum} onChange={choisir} options={PARFUMS.map((q) => ({ v: q.id, t: q.nom }))} className="mb-4 !flex max-sm:text-[15px] md:mb-8 [&_button]:flex-1 [&_button]:!px-2" />
            <div className="flex items-start justify-between"><h2 className="text-[clamp(44px,5.4vw,80px)]"><Glissant cle={parfum} className="titre nomp">{p.nom}</Glissant></h2><Favori id={parfum} /></div>
            <Glissant cle={parfum} d={0.05}>{p.phrase}</Glissant>
            <div className="ligne-prix my-4 flex flex-wrap items-center justify-between gap-3 md:my-7"><ChoixFormat valeur={format} onChange={setFormat} /><Prix valeur={p.prix[format]} className="text-[27px]" /></div>
            <Ajouter id={parfum} format={format} className="btn btn-champagne w-full" bloc="!block w-full" />
            <Lien href={`/parfums/${parfum}`} className="petit-paysage lien trait mt-2">Entrer dans l’univers {p.nom}</Lien>
          </div>
        </div></div></section>

        <div aria-hidden="true" className="pointer-events-none fixed right-[14px] top-1/2 z-20 h-[120px] w-px -translate-y-1/2 max-md:hidden md:right-6" style={{ background: 'var(--trait)' }}><div ref={barre} className="h-full w-full origin-top" style={{ background: 'var(--encre)', transform: 'scaleY(0)' }} /></div>
      </div>
      <div data-fin3d className="relative z-30">
        <Invitation />
        <Galerie />
        <Coffret />
        <Pied />
      </div>
    </>
  );
}

/* Les matières dérivent à des vitesses différentes et mènent au questionnaire */
// (parfum, matière, gauche et haut sur ordinateur, largeur, dérive, puis gauche et haut sur téléphone)
const SEMIS = [['solaire', 0, -3, 5, 20, 90, 3, 2], ['obsidienne', 2, 82, 1, 19, 150, 66, 3], ['brume', 1, 83, 55, 16, 60, 70, 74], ['obsidienne', 1, -1, 62, 20, 170, 3, 76], ['brume', 0, 31, 79, 20, 110, 37, 84], ['solaire', 2, 58, 77, 13, 200], ['solaire', 1, 42, 0, 15, 190]];
function Derive({ v, d, children, style, className }) { const y = useTransform(v, [0, 1], [d, -d]); return <motion.div style={{ ...style, y }} className={className}>{children}</motion.div>; }
export function Invitation() {
  const r = useRef(), { scrollYProgress: v } = useScroll({ target: r, offset: ['start end', 'end start'] }), petit = typeof innerWidth !== 'undefined' && innerWidth < 768;
  return (
    <section ref={r} className="nuit overflow-hidden py-[clamp(190px,21vw,300px)]"><div aria-hidden="true" className="semis absolute inset-0">
      {SEMIS.map(([id, n, x, y, l, d, mx, my], i) => <Derive key={i} v={v} d={petit ? d * 0.16 : d} className={'derive absolute ' + (i > 4 ? 'max-md:hidden' : '')} style={{ '--x': x + '%', '--y': y + '%', '--mx': mx + '%', '--my': my + '%', width: `clamp(108px, ${l}vw, 280px)` }}><img src={image(id, 'n' + n)} alt="" loading="lazy" decoding="async" className="flotte h-auto w-full" style={{ '--r': `${-i * 1.3}s` }} /></Derive>)}</div>
      <div className="large relative flex flex-col items-center text-center"><Titre className="max-w-[9em] text-[clamp(46px,6.6vw,100px)]">Lequel vous ressemble ?</Titre><Fondu className="mt-5"><p className="mx-auto max-w-[24em] text-[18px]">Quatre questions, un parfum, et les raisons de ce choix.</p><Aimant className="mt-7"><Lien href="/parfum-ideal" className="btn btn-champagne">Trouver mon parfum</Lien></Aimant></Fondu></div>
    </section>
  );
}

const VUES = [
  ['obsidienne', 'matiere', 'Ambre brut et bois brûlé'], ['solaire', 'detail', 'Le bouchon strié, sa bague dorée'], ['solaire', 'matiere', 'Bergamote au soleil'],
  ['obsidienne', 'detail', 'L’étiquette et son filet d’or'], ['brume', 'matiere', 'Iris sous la rosée'], ['brume', 'detail', 'Le socle de verre'],
];
function Galerie() {
  const [n, setN] = useState(1), [r, aller] = useGlisse(setN);
  useEffect(() => { const t = setTimeout(() => { const e = r.current; if (e) e.scrollLeft = e.children[1].offsetLeft + e.children[1].offsetWidth / 2 - e.clientWidth / 2; }, 60); return () => clearTimeout(t); }, []);
  return (
    <section className="plein overflow-hidden pb-[clamp(54px,6vw,90px)] pt-[clamp(64px,8vw,120px)]" aria-label="Galerie">
      <div className="large"><Titre className="max-w-[11em] text-[clamp(38px,5.4vw,78px)]">De plus près.</Titre></div>
      <div ref={r} tabIndex={0} role="group" aria-label="Images à faire glisser" onKeyDown={(e) => { if (e.key === 'ArrowRight') { e.preventDefault(); aller(n + 1); } if (e.key === 'ArrowLeft') { e.preventDefault(); aller(n - 1); } }} className="glisse mt-9 gap-[3vw] px-[14vw] md:gap-6 md:px-[36vw]">
        {VUES.map(([id, vue, t]) => (
          <figure key={id + vue} className="w-[72vw] max-w-[430px] md:w-[28vw]" style={{ transform: 'scale(calc(1 - var(--a, 0) * .12))', transition: 'transform .1s linear' }}>
            <div className="etiq filet aspect-[3/4] bg-noir/5"><img src={image(id, vue)} alt={`${parId(id).nom} : ${t}`} loading="lazy" width="900" height="1200" draggable="false" className="h-full w-full object-cover" style={{ transform: 'scale(1.16) translateX(calc(var(--d, 0) * -5%))' }} /></div>
          </figure>))}
      </div>
      <div className="large mt-8 flex items-center justify-between"><p className="titre text-[24px]"><Glissant cle={n}>{VUES[n][2]}</Glissant></p><div className="flex"><button type="button" className="rond" aria-label="Image précédente" disabled={n === 0} onClick={() => aller(n - 1)}><Icone n="gauche" /></button><button type="button" className="rond" aria-label="Image suivante" disabled={n === VUES.length - 1} onClick={() => aller(n + 1)}><Icone n="droite" /></button></div></div>
    </section>
  );
}
