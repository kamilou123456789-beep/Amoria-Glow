'use client';
import { useEffect, useRef, useState } from 'react';
import gsap from 'gsap';
import { AnimatePresence, motion } from 'motion/react';
import { useBoutique } from '../lib/boutique';
import { scene, REPOS } from '../lib/scene';
import { PARFUMS, parId } from '../lib/parfums';
import { calme, image } from '../lib/chemin';
import { Titre, Fondu, Lien, Icone, Prix, ChoixFormat, Ajouter, Favori } from '../ui/base';
import { useTourner } from '../ui/tourner';
import { Pied } from '../ui/Cadre';
import { Glissant } from './Accueil';

export const Plis = ({ items }) => <div className="border-t border-current/20">{items.map(([q, r]) => <details key={q} name="plis" className="border-b border-current/20"><summary className="titre flex min-h-[72px] cursor-pointer items-center justify-between gap-6 py-4 text-[clamp(21px,2vw,27px)]">{q}<span className="plus flex-none"><Icone n="plus" /></span></summary><p className="max-w-[38em] pb-7">{r}</p></details>)}</div>;

export default function Produit({ id }) {
  const p = parId(id), film = useRef(), achat = useRef(), suite = useRef(), [format, setFormat] = useState(50), [barre, setBarre] = useState(false);
  const suivant = PARFUMS[(PARFUMS.indexOf(p) + 1) % 3];
  useTourner(film);
  useEffect(() => { useBoutique.getState().choisir(id); }, [id]);
  useEffect(() => {
    Object.assign(scene, REPOS, { mots: 0 });
    const mm = gsap.matchMedia(film);
    mm.add({ mob: '(max-aspect-ratio: 4/5)', large: '(min-aspect-ratio: 4/5)' }, (c) => {
      const m = c.conditions.mob;
      Object.assign(scene, { sx: m ? 0 : -0.4, h: m ? 1.12 : 0.84, v: m ? 0.66 : 0.45, ry: 0.2, vd: m ? 0 : 1 });
      gsap.timeline({ defaults: { ease: 'sine.inOut' }, scrollTrigger: { trigger: film.current, start: 'top top', end: 'bottom bottom', scrub: true } })
        .to(scene, { sx: m ? 0 : 0.36, h: m ? 1.1 : 0.92, v: m ? 0.68 : 0.42, ry: -0.18, bouchon: 1, vd: 0, vg: m ? 0 : 1, duration: 1 }, 0.1).to(scene, { h: m ? 1.05 : 0.86, ry: 0.12, duration: 0.7, ease: 'none' });
    });
    const vu = { a: false, b: false }, o = new IntersectionObserver((l) => { l.forEach((e) => { if (e.target === achat.current) vu.a = !e.isIntersecting && e.boundingClientRect.top < 0; else vu.b = e.isIntersecting || e.boundingClientRect.top < 0; }); setBarre(vu.a && !vu.b); }); o.observe(achat.current); o.observe(suite.current);
    return () => { mm.revert(); o.disconnect(); };
  }, []);
  return (
    <>
      <div ref={film} className="film tourne relative">
        <section style={{ '--fond': p.fond }} className="voile droite flex min-h-svh items-end pb-7 pt-[46svh] md:items-center md:py-28"><div className="large flex md:justify-end">
          <div className="panneau w-full md:w-[450px]">
            <div className="flex items-start justify-between gap-4"><h1 className="text-[clamp(44px,6vw,86px)]"><Glissant cle={id} className="nomp">{p.nom}</Glissant></h1><Favori id={id} className="mt-1" /></div>
            <p className="mt-1 md:mt-3 md:text-[19px]">{p.phrase}</p>
            <p className="mt-3 hidden md:block">{p.texte}</p>
            <div className="my-5 flex flex-wrap items-center justify-between gap-4 md:my-8"><ChoixFormat valeur={format} onChange={setFormat} /><Prix valeur={p.prix[format]} className="text-[27px]" /></div>
            <div ref={achat}><Ajouter id={id} format={format} className="btn btn-champagne w-full" /></div>
            <p className="mt-3 text-[15px] opacity-80">Livraison offerte dès 100 €. Boutique de démonstration.</p>
          </div>
        </div></section>
        <section className="h-[190svh]"><div style={{ '--fond': p.fond }} className="voile sticky top-0 flex h-svh items-end pb-[104px] md:items-center md:pb-0"><div className="large"><div className="max-w-[24rem]">
          <Titre className="text-[clamp(34px,4.4vw,62px)]">Ce qu’on sent, dans l’ordre.</Titre>
          <dl className="mt-6 grid gap-4 md:mt-9 md:gap-6">{p.notes.map((n) => <div key={n.rang} className="grid grid-cols-[64px_1fr] gap-x-4"><dt className="pt-[3px] opacity-80">{n.rang}</dt><dd><span className="titre text-[24px]">{n.nom}</span><span className="block max-md:text-[15px]">{n.texte}</span></dd></div>)}</dl>
        </div></div></div></section>
      </div>
      <div data-fin3d className="relative z-30">
        <section className="plein py-[clamp(80px,11vw,160px)]"><div className="large grid gap-14 md:grid-cols-[1fr_1.1fr] md:gap-24">
          <div className="etiq filet mx-auto aspect-[3/4] w-[min(440px,82vw)]"><img src={image(id, 'matiere')} alt={`Les matières de ${p.nom} : ${p.court.toLowerCase()}`} width="900" height="1200" loading="lazy" className="h-full w-full object-cover" /></div>
          <div className="self-center"><Titre className="mb-9 text-[clamp(34px,4.4vw,62px)]">Le porter, le garder.</Titre>
            <Plis items={[['Quand et où le porter', `${p.moment} Deux ou trois pressions suffisent.`], ['Quel format choisir', '30 ml pour essayer ou voyager. 50 ml pour tous les jours. 100 ml si vous savez déjà.'], ['Conservation', 'À l’abri du soleil et de la chaleur, bouchon posé. Oui, il est beau près d’une fenêtre, mais la lumière l’abîme.'], ['Livraison et retours', '6 €, offerte dès 100 €. Le parcours de commande est une démonstration : aucun colis ne part.']]} />
          </div></div></section>
        <div ref={suite} />
        <Lien href={`/parfums/${suivant.id}`} className="group nuit block overflow-hidden py-[clamp(70px,10vw,150px)]"><div className="large flex items-end justify-between gap-6"><span><span className="block pb-3 text-ivoire/75">Le suivant</span><span className="titre nomp block text-[clamp(50px,10vw,150px)] leading-none transition-transform duration-700 ease-pose group-hover:translate-x-4">{suivant.nom}</span></span><span className="pb-3 text-champagne transition-transform duration-700 ease-pose group-hover:translate-x-3"><Icone n="droite" t={44} /></span></div></Lien>
        <Pied />
      </div>
      <AnimatePresence>{barre && <motion.div initial={{ y: '130%' }} animate={{ y: 0 }} exit={{ y: '130%' }} transition={{ type: 'spring', stiffness: 300, damping: 32 }} className="fixed inset-x-3 bottom-[max(12px,env(safe-area-inset-bottom))] z-40 mx-auto max-w-[560px]"><div className="verre flex items-center justify-between gap-3 rounded-full py-2 pl-6 pr-2" style={{ color: 'var(--encre)' }}><span className="min-w-0"><span className="titre block truncate text-[20px] leading-tight">{p.nom}</span><span className="text-[15px]">{format} ml, {p.prix[format]} €</span></span><Ajouter id={id} format={format} className="btn btn-plein !min-h-[48px] !px-6">Ajouter</Ajouter></div></motion.div>}</AnimatePresence>
    </>
  );
}
