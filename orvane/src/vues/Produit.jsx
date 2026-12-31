'use client';
import { useEffect, useRef, useState } from 'react';
import gsap from 'gsap';
import { AnimatePresence, motion } from 'motion/react';
import { useBoutique } from '../lib/boutique';
import { scene, REPOS } from '../lib/scene';
import { PARFUMS, COFFRET, parId, euros } from '../lib/parfums';
import { fichier, image } from '../lib/chemin';
import { Titre, Fondu, Lien, Icone, Prix, ChoixFormat, Ajouter, Favori, Choix, useAller } from '../ui/base';
import { useLoupe } from '../ui/gestes';
import { useTourner } from '../ui/tourner';
import { Pied } from '../ui/Cadre';
import { Glissant } from './Accueil';

export const Plis = ({ items }) => <div className="border-t border-current/20">{items.map(([q, r]) => <details key={q} name="plis" className="border-b border-current/20"><summary className="titre flex min-h-[72px] cursor-pointer items-center justify-between gap-6 py-4 text-[clamp(21px,2vw,27px)]">{q}<span className="plus flex-none"><Icone n="plus" /></span></summary><p className="max-w-[38em] pb-7">{r}</p></details>)}</div>;

// Notes dont la matière est visible dans la photo : la caméra peut s'en approcher
const DANS_LA_PHOTO = { obsidienne: [1, 0, 1], solaire: [1, 1, 0], brume: [0, 1, 0] };

/* Les autres parfums et le coffret : une rangée à glisser sur téléphone */
export function Ailleurs({ sauf }) {
  const L = PARFUMS.filter((p) => p.id !== sauf);
  return (
    <section className="nuit overflow-hidden py-[clamp(60px,8vw,110px)]">
      <div className="large flex flex-wrap items-end justify-between gap-x-8 gap-y-2"><Titre className="text-[clamp(36px,4.8vw,68px)]">{L.length < 3 ? 'D’autres lieux.' : 'Un par un.'}</Titre><Lien href="/collection" className="lien trait">Comparer les parfums</Lien></div>
      <div className="glisse-libre mx-auto mt-8 w-full gap-3 px-[max(20px,calc(50vw-640px))] md:!grid md:grid-cols-[1fr_1fr_1.12fr] md:gap-5 md:!overflow-visible md:px-[max(48px,calc(50vw-640px))]">
        {L.map((p) => (
          <Lien key={p.id} href={`/parfums/${p.id}`} className="group etiq relative flex h-[430px] w-[74vw] max-w-[420px] flex-col justify-end p-6 md:h-[500px] md:!w-auto md:!max-w-none" style={{ background: p.fond, color: p.sombre ? '#F5F1E9' : '#111' }}>
            <img src={image(p.id, 'n1')} alt="" loading="lazy" decoding="async" className="ombre absolute -right-6 top-6 h-[150px] w-[190px] object-contain transition-transform duration-[1100ms] ease-pose group-hover:-translate-x-6 group-hover:rotate-6" />
            <img src={image(p.id, 'n2')} alt="" loading="lazy" decoding="async" className="ombre absolute -left-8 bottom-[120px] h-[140px] w-[170px] object-contain transition-transform duration-[1100ms] ease-pose group-hover:translate-x-5 group-hover:-rotate-6" />
            <img src={image(p.id, 'seul')} alt={`Flacon ${p.nom}`} loading="lazy" decoding="async" width="460" height="892" className="ombre absolute left-1/2 top-7 h-[62%] w-auto -translate-x-1/2 transition-transform duration-[1100ms] ease-pose group-hover:scale-[1.05]" />
            <span className="relative flex items-baseline justify-between gap-3"><span className="nomp titre text-[36px]">{p.nom}</span><span>{euros(p.prix[50])}</span></span><span className="relative text-[15px]">{p.court}</span>
          </Lien>))}
        {L.length < 3 && <Lien href="/coffret" className="group etiq relative flex h-[430px] w-[74vw] max-w-[420px] flex-col justify-end bg-[#E9E1D1] p-6 text-noir md:h-[500px] md:!w-auto md:!max-w-none">
          <img src={fichier('images/coffret.webp')} alt="Le coffret découverte ouvert" loading="lazy" decoding="async" width="1091" height="614" className="absolute left-[5%] top-[17%] w-[90%] transition-transform duration-[1100ms] ease-pose group-hover:scale-[1.05]" style={{ filter: 'drop-shadow(0 22px 18px rgb(40 30 16 / .32))' }} />
          <span className="relative flex items-baseline justify-between gap-3"><span className="titre text-[30px]">{COFFRET.nom}</span><span>{euros(COFFRET.prix.coffret)}</span></span><span className="relative text-[15px]">Les trois parfums, en flacons de 10 ml</span>
        </Lien>}
      </div>
    </section>
  );
}

export default function Produit({ id }) {
  const p = parId(id), film = useRef(), achat = useRef(), suite = useRef(), aller = useAller(), [format, setFormat] = useState(50), [barre, setBarre] = useState(false), [note, setNote] = useState(-1);
  const [pres, loupe] = useLoupe(film), sans3d = useBoutique((s) => s.sans3d), fond = { '--fond': p.fond };
  useTourner(film);
  useEffect(() => { useBoutique.getState().choisir(id); setNote(-1); }, [id]);
  useEffect(() => { const va = note >= 0 && DANS_LA_PHOTO[id][note]; if (va) scene.note = note; gsap.to(scene, { foc: va ? 1 : 0, duration: 0.01, overwrite: 'auto' }); }, [note, id]);
  useEffect(() => {
    Object.assign(scene, REPOS, { mots: 0 });
    const mm = gsap.matchMedia(film);
    mm.add({ mob: '(max-aspect-ratio: 4/5)', large: '(min-aspect-ratio: 4/5)' }, (c) => {
      const m = c.conditions.mob;
      Object.assign(scene, { sx: 0, fx: 0, vl: m ? 0 : 1, h: m ? 1.22 : 0.94, v: m ? 0.735 : 0.47, ry: 0.12, vg: m ? 0 : 1, vd: m ? 0 : 1 });
      gsap.timeline({ defaults: { ease: 'sine.inOut' }, scrollTrigger: { trigger: film.current, start: 'top top', end: 'bottom bottom', scrub: true, onUpdate: (s) => s.progress > 0.2 && setNote(-1) } })
        .to(scene, { sx: m ? 0 : 0.36, h: m ? 1.08 : 0.9, v: m ? 0.62 : 0.42, ry: -0.18, bouchon: 1, vd: 0, vl: 0, duration: 1 }, 0.1).to(scene, { h: m ? 0.98 : 0.82, ry: 0.14, duration: 0.5, ease: 'none' });
    });
    // la barre d'achat apparaît quand le bouton est passé au-dessus de l'écran, et s'efface devant les autres parfums
    const vu = { a: true, b: false }, voir = (k, el, marge) => { const o = new IntersectionObserver(([e]) => { vu[k] = e.isIntersecting; setBarre(!vu.a && !vu.b); }, { rootMargin: marge }); o.observe(el); return o; };
    const oa = voir('a', achat.current, '0px 0px 100000px 0px'), ob = voir('b', suite.current, '100000px 0px 0px 0px');
    return () => { mm.revert(); oa.disconnect(); ob.disconnect(); };
  }, []);
  const basc = (i) => setNote((n) => (n === i ? -1 : i));
  return (
    <>
      <div ref={film} className="film tourne relative" data-pres={pres ? 1 : 0}>
        <section style={fond} className="fiche voile droite relative flex min-h-svh flex-col justify-end pb-5 pt-[41svh] md:justify-center md:pb-10 md:pt-[104px]">
          <div className="large !max-w-[1400px] md:grid md:!w-[calc(100%-72px)] md:grid-cols-[minmax(250px,1fr)_36vw_minmax(290px,1fr)] md:items-center">
            {/* À gauche : les matières */}
            <ul className="panneau hidden md:grid md:gap-[clamp(10px,2.4svh,26px)]" aria-label={`Les notes de ${p.nom}`}>{p.notes.map((n, i) => (
              <motion.li key={id + i} initial={{ opacity: 0, x: -46 }} animate={{ opacity: 1, x: 0 }} transition={{ duration: 0.9, delay: 0.25 + i * 0.12, ease: [0.16, 1, 0.3, 1] }}>
                <button type="button" aria-pressed={note === i} onClick={() => basc(i)} className="matiere group grid w-full grid-cols-[clamp(96px,9.4vw,142px)_1fr] items-center gap-5 text-left">
                  <img src={image(id, 'n' + i)} alt={n.image} decoding="async" className="ombre h-[clamp(84px,16.5svh,150px)] w-full object-contain" />
                  <span className="max-w-[212px]"><span className="block text-[15px] opacity-80">Note de {n.rang.toLowerCase()}</span><span className="titre mt-1 block text-[clamp(23px,2vw,30px)]">{n.nom}</span><span className="mt-1 block text-[15px] leading-snug opacity-90">{n.texte}</span></span>
                </button></motion.li>))}</ul>

            {/* Au centre : le flacon, et le passage d'un parfum à l'autre */}
            <div className="milieu hidden h-[calc(100svh-150px)] flex-col items-center justify-end gap-2 md:flex">
              <div className="flex items-center gap-2" style={{ color: 'var(--encre)' }}><div className="verre rounded-full"><Choix label="Passer à un autre parfum" valeur={id} onChange={(v) => aller(`/parfums/${v}`)} options={PARFUMS.map((q) => ({ v: q.id, t: q.nom }))} /></div>{!sans3d && <button type="button" className="rond verre" aria-label="Approcher le flacon" title="Approcher le flacon" onClick={() => loupe(true)}><Icone n="zoom" /></button>}</div>
            </div>

            {/* À droite : choisir */}
            <div className="panneau w-full md:justify-self-end md:pl-4 lg:max-w-[400px]">
              <div className="flex items-start justify-between gap-3"><h1 className="text-[clamp(46px,4.7vw,78px)] max-md:-mb-1"><Glissant cle={id} className="titre nomp">{p.nom}</Glissant></h1><div className="flex md:mt-2">{!sans3d && <button type="button" className="rond md:!hidden" aria-label="Approcher le flacon" onClick={() => loupe(true)}><Icone n="zoom" /></button>}<Favori id={id} /></div></div>
              {/* Téléphone : les trois matières juste sous le nom */}
              <ul className="mt-1 grid grid-cols-3 gap-2 md:hidden" aria-label={`Les notes de ${p.nom}`}>{p.notes.map((n, i) => (
                <motion.li key={id + i} initial={{ opacity: 0, y: 26, scale: 0.86 }} animate={{ opacity: 1, y: 0, scale: 1 }} transition={{ duration: 0.75, delay: 0.12 + i * 0.09, ease: [0.16, 1, 0.3, 1] }}>
                  <button type="button" aria-pressed={note === i} onClick={() => basc(i)} className="matiere flex w-full flex-col items-center text-center"><img src={image(id, 'n' + i)} alt={n.image} decoding="async" className="ombre h-[clamp(64px,10svh,92px)] w-full object-contain" /><span className="mt-1 block text-[15px] font-medium leading-tight">{n.nom}</span></button></motion.li>))}</ul>
              <div className="mt-2 min-h-[3.1em] md:mt-3 md:min-h-0 md:text-[19px]"><AnimatePresence mode="wait" initial={false}><motion.p key={id + note} initial={{ opacity: 0, y: 8 }} animate={{ opacity: 1, y: 0 }} exit={{ opacity: 0 }} transition={{ duration: 0.25 }}>{note < 0 ? p.phrase : <><span className="md:hidden">Note de {p.notes[note].rang.toLowerCase()}. {p.notes[note].texte}</span><span className="hidden md:inline">{p.phrase}</span></>}</motion.p></AnimatePresence></div>
              <p className="petit-paysage mt-3 hidden md:block">{p.texte}</p>
              <div className="ligne-prix my-3 flex flex-wrap items-center justify-between gap-3 md:my-7"><ChoixFormat valeur={format} onChange={setFormat} /><Prix valeur={p.prix[format]} className="text-[28px]" /></div>
              <div ref={achat}><Ajouter id={id} format={format} className="btn btn-champagne w-full" bloc="!block w-full" /></div>
              <p className="petit-paysage mt-3 text-[15px] opacity-80 max-md:hidden">Livraison offerte dès 100 €. Boutique de démonstration.</p>
            </div>
          </div>
        </section>
        <section className="h-[150svh]"><div style={fond} className="voile sticky top-0 flex h-svh items-end pb-[96px] md:items-center md:pb-0"><div className="large"><div className="max-w-[27rem]">
          <Titre key={id} className="text-[clamp(29px,3.3vw,48px)] !leading-[1.08]">{p.texte}</Titre>
          <Fondu delai={0.3}><p className="mt-4 md:mt-6">{p.moment}</p></Fondu>
        </div></div></div></section>
        <AnimatePresence>{pres && <motion.div initial={{ opacity: 0, y: 20 }} animate={{ opacity: 1, y: 0 }} exit={{ opacity: 0, y: 20 }} transition={{ duration: 0.35 }} className="pointer-events-none fixed inset-x-0 bottom-[max(22px,env(safe-area-inset-bottom))] z-30 flex justify-center"><button type="button" onClick={() => loupe(false)} className="verre pointer-events-auto flex min-h-[50px] items-center gap-2 rounded-full pl-6 pr-4" style={{ color: 'var(--encre)' }}>Reculer <Icone n="croix" t={18} /></button></motion.div>}</AnimatePresence>
      </div>
      <div data-fin3d className="relative z-30">
        <section className="plein py-[clamp(60px,8vw,120px)]"><div className="large grid gap-10 md:grid-cols-[1fr_1.15fr] md:gap-20">
          <div className="etiq filet mx-auto aspect-[4/5] w-full max-w-[460px] md:aspect-[3/4]"><img src={image(id, 'matiere')} alt={`Les matières de ${p.nom} : ${p.court.toLowerCase()}`} width="900" height="1200" loading="lazy" decoding="async" className="h-full w-full object-cover" /></div>
          <div className="self-center"><Titre className="mb-6 text-[clamp(34px,4.4vw,62px)]">Le porter, le garder.</Titre>
            <Plis items={[['Quand et où le porter', `${p.moment} Deux ou trois pressions suffisent.`], ['Quel format choisir', '30 ml pour voyager ou découvrir. 50 ml pour tous les jours. 100 ml quand il est devenu le vôtre.'], ['Conservation', 'À l’abri du soleil et de la chaleur, bouchon posé.'], ['Livraison et retours', '6 €, offerte dès 100 €. Le parcours de commande est une démonstration : aucun colis ne part.']]} />
          </div></div></section>
        <div ref={suite} />
        <Ailleurs sauf={id} />
        <Pied />
      </div>
      <AnimatePresence>{barre && !pres && <motion.div initial={{ y: '130%' }} animate={{ y: 0 }} exit={{ y: '130%' }} transition={{ type: 'spring', stiffness: 300, damping: 32 }} className="fixed inset-x-3 bottom-[max(12px,env(safe-area-inset-bottom))] z-40 mx-auto max-w-[560px]"><div className="verre flex items-center justify-between gap-3 rounded-full py-2 pl-3 pr-2" style={{ color: 'var(--encre)', '--verre': p.sombre ? 'rgb(28 26 24 / .9)' : 'rgb(250 246 238 / .9)' }}><span className="flex min-w-0 items-center gap-3"><img src={image(id, 'mini')} alt="" width="36" height="48" className="h-12 w-9 rounded-[3px] object-cover" /><span className="min-w-0"><span className="titre block truncate text-[20px] leading-tight">{p.nom}</span><span className="text-[15px]">{format} ml, {euros(p.prix[format])}</span></span></span><Ajouter id={id} format={format} className="btn btn-plein !min-h-[48px] !px-6">Ajouter</Ajouter></div></motion.div>}</AnimatePresence>
    </>
  );
}
