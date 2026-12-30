'use client';
import { useEffect, useRef, useState } from 'react';
import gsap from 'gsap';
import { ScrollTrigger } from 'gsap/ScrollTrigger';
import { AnimatePresence, motion } from 'motion/react';
import { useBoutique } from '../lib/boutique';
import { scene, REPOS } from '../lib/scene';
import { PARFUMS, parId, MARQUE } from '../lib/parfums';
import { image, calme, fichier } from '../lib/chemin';
import { Titre, Fondu, Aimant, Lien, Icone, Prix, ChoixFormat, Ajouter, Favori, Choix, useGlisse } from '../ui/base';
import { useTourner } from '../ui/tourner';
import { Pied } from '../ui/Cadre';

const MOTIF = { enter: { y: '105%' }, center: { y: 0 }, exit: { y: '-105%' } };
export const Glissant = ({ cle, children, className = '', d = 0 }) => (
  <span className={'grid overflow-hidden px-[.08em] pb-[.2em] ' + className}><AnimatePresence initial={false}><motion.span key={cle} className="[grid-area:1/1]" variants={MOTIF} initial="enter" animate="center" exit="exit" transition={{ duration: 0.75, ease: [0.77, 0, 0.175, 1], delay: d }}>{children}</motion.span></AnimatePresence></span>
);

export default function Accueil() {
  const film = useRef(), barre = useRef(), [sorti, setSorti] = useState(false), [note, setNote] = useState(0), [format, setFormat] = useState(50);
  const { parfum, choisir, pret, sans3d } = useBoutique(), p = parId(parfum), fond = { '--fond': p.fond };
  useTourner(film);

  // Arrivée : les lettres montent derrière le flacon
  useEffect(() => {
    if (!pret) return;
    const t = gsap.fromTo(scene, { mots: 0 }, { mots: 1, duration: calme() ? 0.01 : 2.5, ease: 'none', delay: calme() ? 0 : 0.15 });
    return () => t.kill();
  }, [pret]);

  useEffect(() => {
    Object.assign(scene, REPOS, { mots: useBoutique.getState().pret ? scene.mots : 0 });
    const mm = gsap.matchMedia(film);
    mm.add({ mob: '(max-aspect-ratio: 4/5)', large: '(min-aspect-ratio: 4/5)' }, (c) => {
      const m = c.conditions.mob, S = [...film.current.querySelectorAll('section')];
      Object.assign(scene, { trio: m ? 0 : 1, v: m ? 0.5 : 0.495 });
      const h = innerHeight, haut = S.map((s) => s.offsetTop / h), total = film.current.offsetHeight / h - 1;
      const tl = gsap.timeline({ defaults: { ease: 'sine.inOut' }, scrollTrigger: { trigger: film.current, start: 'top top', end: 'bottom bottom', scrub: true, invalidateOnRefresh: true, onUpdate: (s) => {
        const u = s.progress * total; barre.current.style.transform = `scaleY(${s.progress})`;
        setSorti(u > 0.45); setNote(Math.max(0, Math.min(2, Math.floor((u - haut[2] - 0.45) / 0.85))));
      } } });
      const [, A, B, C, D] = haut;
      tl.set({}, {}, total);
      tl.fromTo('[data-ouverture]', { opacity: 1 }, { opacity: 0, duration: 0.3, ease: 'none', immediateRender: false }, 0.06);
      // le nom s'en va, la photo du milieu pousse les deux autres
      tl.to(scene, { motsFin: 1, duration: 0.6, ease: 'none' }, 0.1);
      tl.to(scene, { trio: 0, vg: m ? 0 : 1, sx: m ? 0 : 0.36, h: m ? 0.86 : 0.78, v: m ? 0.57 : 0.45, ry: -0.3, duration: 0.8 }, 0.2);
      // on tourne autour du verre, de très près
      tl.to(scene, { h: m ? 0.62 : 0.56, v: m ? 0.62 : 0.5, ry: 0.32, duration: B - A - 0.35, ease: 'none' }, A + 0.05);
      // le bouchon se lève, puis la caméra va voir chaque matière
      tl.to(scene, { h: m ? 1.02 : 0.9, v: m ? 0.56 : 0.42, ry: 0, duration: 0.55 }, B - 0.4);
      tl.to(scene, { bouchon: 1, duration: 0.45 }, B - 0.1);
      tl.to(scene, { foc: 1, duration: 0.5 }, B + 0.45).to(scene, { note: 1, duration: 0.5 }, B + 1.1).to(scene, { note: 2, duration: 0.5 }, B + 1.95);
      // retour au flacon, bouchon posé
      tl.set(scene, { v: m ? 0.55 : 0.53, h: m ? 1.12 : 1.2, sx: 0, sy: m ? -0.06 : 0.2 }, B + 1.2);
      tl.to(scene, { foc: 0, bouchon: 0, vg: 0, vb: m ? 0 : 1, duration: 0.7 }, C - 0.75);
      // la fiche : le flacon s'écarte
      tl.to(scene, { sx: m ? 0 : -0.4, h: m ? 1.12 : 0.82, v: m ? 0.66 : 0.45, sy: 0, ry: 0.22, vb: 0, vd: m ? 0 : 1, duration: 0.8 }, D - 0.8);
    });
    return () => { mm.revert(); };
  }, []);

  const versNote = (i) => { const s = film.current.querySelectorAll('section')[2]; window.__lenis?.scrollTo ? window.__lenis.scrollTo(s.offsetTop + innerHeight * (0.95 + i * 0.85), { duration: 1.1 }) : scrollTo(0, s.offsetTop + innerHeight * (0.95 + i * 0.85)); };
  const i = PARFUMS.findIndex((q) => q.id === parfum), pas = (d) => choisir(PARFUMS[(i + d + 3) % 3].id);

  return (
    <>
      <h1 className="sr-only">{MARQUE}, maison de parfum. Trois eaux de parfum : Obsidienne, Solaire et Brume.</h1>
      <div ref={film} className="film tourne relative">
        {/* Ouverture */}
        <section data-ouverture className="voile trois flex h-svh flex-col justify-end pb-[max(22px,env(safe-area-inset-bottom))] md:pb-10" style={fond}>
          {sans3d && <img src={fichier('images/trio.webp')} alt="" className="absolute inset-0 -z-20 h-full w-full object-cover max-md:hidden" />}
          <div className="large ouverture flex flex-col gap-4 md:flex-row md:items-end md:justify-between">
            <Titre as="p" joue={pret} delai={0.95} className="titre max-w-[8.5em] text-[clamp(36px,3.5vw,54px)] md:text-ivoire">L’invisible laisse une empreinte.</Titre>
            <motion.div initial={{ opacity: 0 }} animate={{ opacity: pret ? 1 : 0 }} transition={{ duration: 0.9, delay: pret ? 1.5 : 0 }} className="flex flex-col gap-4 md:w-[27vw] md:items-end md:text-ivoire">
              <p className="note-ouverture max-w-[20em] md:text-right">Obsidienne, Solaire, Brume. Trois eaux de parfum, dès 85 €.</p>
              <Aimant className="max-md:w-full"><Lien href="/collection" className="btn btn-champagne w-full">Découvrir la collection</Lien></Aimant>
            </motion.div>
          </div>
        </section>

        {/* 1. La découverte */}
        <section className="h-[230svh]"><div className="voile sticky top-0 flex h-svh items-end pb-14 md:items-center md:pb-0" style={fond}><div className="large">
          <div className="max-w-[31rem]"><Titre className="text-[clamp(38px,5.4vw,78px)]">Du verre, et presque rien autour.</Titre>
            <Fondu delai={0.25}><p className="mt-5 max-w-[27em]">Un bloc épais, une étiquette de papier, un bouchon noir strié. La lumière entre d’un côté et ressort colorée de l’autre.</p></Fondu></div>
        </div></div></section>

        {/* 2. La composition */}
        <section className="h-[400svh]"><div className="voile sticky top-0 flex h-svh items-end pb-10 md:items-center md:pb-0" style={fond}><div className="large">
          <div className="max-w-[25rem]">
            <h2 className="sr-only">La composition de {p.nom}</h2>
            <div className="mb-5 md:mb-9"><Choix label="Notes du parfum" valeur={note} onChange={versNote} options={['Tête', 'Cœur', 'Fond'].map((t, v) => ({ v, t }))} /></div>
            <p className="titre text-[clamp(42px,5.6vw,82px)]"><Glissant cle={parfum + note}>{p.notes[note].nom}</Glissant></p>
            <div className="mt-3 h-[3.2em] max-w-[24em]"><AnimatePresence mode="wait"><motion.p key={parfum + note} initial={{ opacity: 0, y: 10 }} animate={{ opacity: 1, y: 0 }} exit={{ opacity: 0 }} transition={{ duration: 0.35 }}>{p.notes[note].texte}</motion.p></AnimatePresence></div>
          </div>
        </div></div></section>

        {/* 3. Les trois mondes */}
        <section className="h-[210svh]" id="mondes"><div className="voile centre sticky top-0 flex h-svh flex-col justify-end pb-9 md:pb-12" style={fond}><div className="large flex flex-col items-center gap-5 text-center">
          <h2 className="titre text-[clamp(50px,8vw,118px)] leading-[.95]"><Glissant cle={parfum} className="nomp">{p.nom}</Glissant></h2>
          <div className="h-[1.6em] overflow-hidden"><Glissant cle={parfum} d={0.06}>{p.phrase}</Glissant></div>
          <div className="flex w-full items-center justify-center gap-1">
            <button type="button" className="rond" aria-label="Parfum précédent" onClick={() => pas(-1)}><Icone n="gauche" /></button>
            <Choix label="Choisir un parfum" valeur={parfum} onChange={choisir} options={PARFUMS.map((q) => ({ v: q.id, t: q.nom }))} className="max-sm:text-[15px] max-sm:[&_button]:px-[13px]" />
            <button type="button" className="rond" aria-label="Parfum suivant" onClick={() => pas(1)}><Icone n="droite" /></button>
          </div>
        </div></div></section>

        {/* 4. L'achat */}
        <section className="h-[150svh]"><div className="voile droite sticky top-0 flex h-svh items-end pb-7 md:items-center md:pb-0" style={fond}><div className="large flex md:justify-end">
          <div className="panneau w-full md:w-[430px]">
            <div className="flex items-start justify-between"><h2 className="nomp text-[clamp(38px,4.8vw,66px)]">{p.nom}</h2><Favori id={parfum} /></div>
            <p className="mt-1">{p.court}</p>
            <div className="my-5 flex flex-wrap items-center justify-between gap-4 md:my-8"><ChoixFormat valeur={format} onChange={setFormat} /><Prix valeur={p.prix[format]} className="text-[27px]" /></div>
            <Ajouter id={parfum} format={format} className="btn btn-champagne w-full" />
            <Lien href={`/parfums/${parfum}`} className="lien trait mt-3">Voir {p.nom} en détail</Lien>
          </div>
        </div></div></section>

        <div aria-hidden="true" className="pointer-events-none fixed right-[14px] top-1/2 z-20 h-[120px] w-px -translate-y-1/2 md:right-6" style={{ background: 'var(--trait)' }}><div ref={barre} className="h-full w-full origin-top" style={{ background: 'var(--encre)', transform: 'scaleY(0)' }} /></div>
      </div>
      <div data-fin3d className="relative z-30">
        <Galerie />
        <section className="nuit py-[clamp(90px,14vw,190px)]"><div className="large grid gap-10 md:grid-cols-[1.25fr_1fr] md:items-end">
          <Titre className="text-[clamp(42px,6.4vw,96px)]">Un parfum est un lieu où l’on revient.</Titre>
          <Fondu><p className="max-w-[28em] text-[19px]">Un bois encore tiède, un mur en plein soleil, un jardin sous la brume. Chaque {MARQUE} commence par un endroit précis.</p><Lien href="/maison" className="btn btn-trait mt-8">Découvrir la maison</Lien></Fondu>
        </div></section>
        <Pied />
      </div>
    </>
  );
}

const VUES = [
  ['obsidienne', 'matiere', 'Ambre et bois brûlé'], ['obsidienne', 'face', 'Obsidienne'], ['solaire', 'matiere', 'Bergamote au soleil'],
  ['solaire', 'face', 'Solaire'], ['brume', 'matiere', 'Iris sous la rosée'], ['brume', 'face', 'Brume'],
];
function Galerie() {
  const [n, setN] = useState(1), [r, aller] = useGlisse(setN);
  useEffect(() => { const t = setTimeout(() => { const e = r.current; if (e) e.scrollLeft = e.children[1].offsetLeft + e.children[1].offsetWidth / 2 - e.clientWidth / 2; }, 60); return () => clearTimeout(t); }, []);
  return (
    <section className="plein overflow-hidden pb-[clamp(70px,9vw,130px)] pt-[clamp(80px,10vw,150px)]" aria-label="Galerie">
      <div className="large"><Titre className="max-w-[11em] text-[clamp(38px,5.4vw,78px)]">Regardez de plus près.</Titre></div>
      <div ref={r} tabIndex={0} role="group" aria-label="Images à faire glisser" onKeyDown={(e) => { if (e.key === 'ArrowRight') { e.preventDefault(); aller(n + 1); } if (e.key === 'ArrowLeft') { e.preventDefault(); aller(n - 1); } }} className="glisse mt-12 gap-[3vw] px-[14vw] md:gap-6 md:px-[36vw]">
        {VUES.map(([id, vue, t]) => (
          <figure key={id + vue} className="w-[72vw] max-w-[430px] md:w-[28vw]" style={{ transform: 'scale(calc(1 - var(--a, 0) * .12))', transition: 'transform .1s linear' }}>
            <div className="etiq filet aspect-[3/4] bg-noir/5"><img src={image(id, vue)} alt={`${parId(id).nom} : ${t}`} loading="lazy" width="900" height="1200" draggable="false" className="h-full w-full object-cover" style={{ transform: 'scale(1.16) translateX(calc(var(--d, 0) * -5%))' }} /></div>
          </figure>))}
      </div>
      <div className="large mt-8 flex items-center justify-between"><p className="titre text-[24px]"><Glissant cle={n}>{VUES[n][2]}</Glissant></p><div className="flex"><button type="button" className="rond" aria-label="Image précédente" disabled={n === 0} onClick={() => aller(n - 1)}><Icone n="gauche" /></button><button type="button" className="rond" aria-label="Image suivante" disabled={n === VUES.length - 1} onClick={() => aller(n + 1)}><Icone n="droite" /></button></div></div>
    </section>
  );
}
