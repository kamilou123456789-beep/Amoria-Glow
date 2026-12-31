'use client';
import { useEffect, useRef, useState } from 'react';
import { AnimatePresence, motion } from 'motion/react';
import { useBoutique } from '../lib/boutique';
import { PARFUMS, parId } from '../lib/parfums';
import { image } from '../lib/chemin';
import { Titre, Lien, Icone, Prix, ChoixFormat, Ajouter } from '../ui/base';
import { Pied } from '../ui/Cadre';

const O = 'obsidienne', S = 'solaire', B = 'brume', COURBE = [0.16, 1, 0.3, 1];
// Chaque réponse penche vers un parfum, un peu vers un autre, et laisse une phrase pour l'explication finale.
const Q = [
  { q: 'Quelle heure vous appartient ?', genre: 'photo', poids: 1.5, r: [
    { t: 'L’aube', img: [B, 'matiere'], v: { [B]: 2, [S]: 0.5 }, dit: 'Votre heure est l’aube, quand tout est encore calme' },
    { t: 'Plein midi', img: [S, 'matiere'], v: { [S]: 2, [B]: 0.3 }, dit: 'Votre heure est midi, quand la lumière ne cache rien' },
    { t: 'La nuit', img: [O, 'matiere'], v: { [O]: 2, [B]: 0.3 }, dit: 'Votre heure est la nuit, quand les contours s’effacent' }] },
  { q: 'Que garderiez-vous contre vous ?', genre: 'objet', poids: 1, r: [
    { t: 'Un cuir patiné', img: [O, 'n1'], v: { [O]: 2 }, dit: 'vous cherchez la chaleur d’un cuir' },
    { t: 'Un coton blanc', img: [S, 'n2'], v: { [S]: 2, [B]: 0.5 }, dit: 'vous cherchez la douceur nette d’un coton' },
    { t: 'Un pétale d’iris', img: [B, 'n1'], v: { [B]: 2, [S]: 0.4 }, dit: 'vous cherchez la fraîcheur poudrée d’un pétale' }] },
  { q: 'Vous entrez. Que se dit-on ?', genre: 'mot', poids: 1.1, r: [
    { t: 'Quelle lumière.', v: { [S]: 2 }, dit: 'Vous aimez qu’on se sente bien dès que vous arrivez' },
    { t: 'Qui est-ce ?', v: { [O]: 2 }, dit: 'Vous préférez intriguer plutôt que tout dire' },
    { t: 'On respire.', v: { [B]: 2, [S]: 0.3 }, dit: 'Vous apaisez une pièce sans élever la voix' }] },
  { q: 'Jusqu’où votre parfum parle-t-il ?', genre: 'cercle', poids: 0.9, r: [
    { t: 'À fleur de peau', c: 1, v: { [B]: 2, [S]: 0.6 }, dit: 'votre parfum reste une confidence, tout près de la peau' },
    { t: 'À portée de main', c: 2, v: { [S]: 2, [B]: 0.6, [O]: 0.4 }, dit: 'votre parfum se remarque quand on s’approche' },
    { t: 'Après votre départ', c: 3, v: { [O]: 2, [S]: 0.3 }, dit: 'votre parfum reste dans la pièce quand vous la quittez' }] },
];
const POURQUOI = {
  [O]: 'Obsidienne vous ressemble : son bois fumé ouvre la porte, son cuir vous suit, son ambre reste après vous.',
  [S]: 'Solaire vous ressemble : sa bergamote entre avec le jour, sa fleur d’oranger sourit, son musc reste doux jusqu’au soir.',
  [B]: 'Brume vous ressemble : son thé blanc ralentit l’instant, son iris le poudre, son santal l’enveloppe.',
};
export function verdict(rep) {
  const n = { [O]: 0, [S]: 0, [B]: 0 }; rep.forEach((r, i) => Object.entries(Q[i].r[r].v).forEach(([k, v]) => { n[k] += v * Q[i].poids; }));
  const [un, deux] = Object.entries(n).sort((a, b) => b[1] - a[1]).map(([k]) => k), d = rep.map((r, i) => Q[i].r[r].dit);
  return { id: un, second: n[deux] > n[un] * 0.55 ? deux : null, texte: `${d[0]}, et ${d[1]}. ${d[2]}, et ${d[3]}.` };
}

export default function Quiz() {
  const rep = useBoutique((s) => s.quiz), [choix, setChoix] = useState(-1), t = useRef(), etape = rep.length, q = Q[etape], haut = useRef();
  useEffect(() => () => clearTimeout(t.current), []);
  useEffect(() => { if (etape) haut.current?.focus({ preventScroll: true }); }, [etape]);
  const poser = (quiz) => { useBoutique.setState({ quiz }); setChoix(-1); window.__lenis ? window.__lenis.scrollTo(0, { immediate: true }) : scrollTo(0, 0); };
  const repondre = (i) => { if (choix >= 0) return; setChoix(i); t.current = setTimeout(() => poser([...rep, i]), 520); };
  if (etape >= Q.length) return <Resultat rep={rep} refaire={() => poser([])} />;
  return (
    <><section className="nuit relative flex min-h-svh flex-col overflow-hidden pb-[max(20px,env(safe-area-inset-bottom))] pt-[92px] md:pb-10 md:pt-[108px]">
      <div className="large flex flex-1 flex-col">
        <h1 className="sr-only">Trouver mon parfum, en quatre questions</h1>
        <div className="flex gap-2" role="progressbar" aria-label="Avancement" aria-valuemin={1} aria-valuemax={4} aria-valuenow={etape + 1}>{Q.map((_, i) => <span key={i} className="h-[2px] flex-1 overflow-hidden bg-ivoire/25"><motion.span className="block h-full origin-left bg-champagne" initial={false} animate={{ scaleX: i < etape || (i === etape && choix >= 0) ? 1 : 0 }} transition={{ duration: 0.6, ease: COURBE }} /></span>)}</div>
        <div ref={haut} tabIndex={-1} className="mt-5 outline-none md:mt-8" aria-live="polite"><Titre key={etape} joue className="max-w-[12em] text-[clamp(36px,5.2vw,76px)] md:max-w-none">{q.q}</Titre></div>
        <AnimatePresence mode="wait">
          <motion.div key={etape} exit={{ opacity: 0, transition: { duration: 0.22 } }} className="mt-5 grid flex-1 gap-3 md:mt-9 md:grid-cols-3 md:gap-5">
            {q.r.map((r, i) => (
              <motion.button key={r.t} type="button" aria-pressed={choix === i} onClick={() => repondre(i)} initial={{ opacity: 0, y: 60 }} animate={{ opacity: choix >= 0 && choix !== i ? 0.3 : 1, y: 0, scale: choix === i ? 1.02 : 1 }} transition={{ duration: 0.8, delay: choix >= 0 ? 0 : 0.16 + i * 0.09, ease: COURBE }}
                className={'reponse group relative min-h-[132px] overflow-hidden rounded-[4px] text-left md:min-h-[46svh] ' + (q.genre === 'mot' ? 'border border-ivoire/30' : q.genre === 'photo' ? '' : 'bg-ivoire text-noir')}>
                {q.genre === 'photo' && <><img src={image(r.img[0], r.img[1])} alt="" className="absolute inset-0 h-full w-full object-cover transition-transform duration-[1200ms] ease-pose group-hover:scale-[1.06]" /><span className="absolute inset-0 bg-[linear-gradient(to_top,rgb(12_9_6/.82),rgb(12_9_6/.12)_70%)]" /></>}
                {q.genre === 'objet' && <img src={image(r.img[0], r.img[1])} alt="" className="ombre absolute bottom-3 right-4 top-3 h-[calc(100%-24px)] w-[44%] object-contain transition-transform duration-[900ms] ease-pose group-hover:-rotate-3 group-hover:scale-[1.07] md:inset-x-[14%] md:top-[9%] md:h-[60%] md:w-[72%]" />}
                {q.genre === 'cercle' && <svg viewBox="0 0 200 200" aria-hidden="true" className="absolute -right-16 top-1/2 h-[165%] -translate-y-1/2 text-noir md:inset-x-0 md:top-[6%] md:mx-auto md:h-[62%] md:translate-y-0">{[1, 2, 3].map((k) => <circle key={k} cx="100" cy="100" r={12 + k * 26} fill="none" stroke={k <= r.c ? '#C5A572' : 'rgb(17 17 17 / .14)'} strokeWidth={k <= r.c ? 2.5 : 1} className="onde" style={{ '--r': `${k * 0.25}s` }} />)}<circle cx="100" cy="100" r="9" fill="currentColor" /></svg>}
                <span className={'titre absolute bottom-4 left-5 md:bottom-7 md:left-7 ' + (q.genre === 'mot' ? '!bottom-auto right-5 top-1/2 -translate-y-1/2 text-center text-[clamp(32px,3.4vw,52px)] italic md:left-6 md:right-6' : 'max-w-[5.6em] leading-[1.02] md:max-w-[7em] text-[clamp(27px,2.6vw,40px)]')}>{r.t}</span>
              </motion.button>))}
          </motion.div>
        </AnimatePresence>
        <div className="mt-3 flex min-h-[46px] items-center justify-between md:mt-6"><button type="button" className="lien !inline-flex items-center gap-2" style={{ visibility: etape ? 'visible' : 'hidden' }} onClick={() => poser(rep.slice(0, -1))}><Icone n="gauche" t={18} />Question précédente</button><Lien href="/collection" className="lien">Tout voir</Lien></div>
      </div>
    </section></>
  );
}

function Resultat({ rep, refaire }) {
  const { id, second, texte } = verdict(rep), p = parId(id), [format, setFormat] = useState(50), D = 1.25, large = typeof innerWidth !== 'undefined' && innerWidth >= 768 && innerWidth / innerHeight > 0.8, ou = large ? '27% 50%' : '50% 40%';
  useEffect(() => { useBoutique.getState().choisir(id); }, [id]);
  const vient = (d) => ({ initial: { opacity: 0, y: 22 }, animate: { opacity: 1, y: 0 }, transition: { duration: 0.8, delay: D + d, ease: COURBE } });
  return (
    <>
      <section className={(p.sombre ? 'nuit ' : '') + 'relative min-h-svh overflow-hidden'} data-article={id} style={{ background: '#111', color: p.sombre ? '#F5F1E9' : '#111', '--encre': p.sombre ? '#F5F1E9' : '#111', '--trait': p.sombre ? 'rgb(245 241 233 / .3)' : 'rgb(17 17 17 / .22)' }}>
        {/* Les matières se rejoignent, la lumière jaillit, le décor s'ouvre, le flacon se lève */}
        <motion.div className="absolute inset-0" style={{ background: p.fond }} initial={{ clipPath: `circle(0% at ${ou})` }} animate={{ clipPath: `circle(160% at ${ou})` }} transition={{ duration: 1.25, delay: 0.78, ease: [0.77, 0, 0.175, 1] }}>
          <motion.img src={image(id, 'photo')} alt="" initial={{ scale: 1.25 }} animate={{ scale: 1 }} transition={{ duration: 2.4, delay: 0.78, ease: COURBE }} className="absolute inset-0 h-full w-full object-cover object-[50%_30%] opacity-70 blur-[14px] md:opacity-60" /><div className="absolute inset-0" style={{ background: `linear-gradient(to top, ${p.fond} 34%, transparent 82%)` }} /></motion.div>
        <motion.div aria-hidden="true" style={{ left: ou.split(' ')[0], top: ou.split(' ')[1] }} className="eclair absolute h-[120vmax] w-[120vmax] -translate-x-1/2 -translate-y-1/2" initial={{ opacity: 0, scale: 0.1 }} animate={{ opacity: [0, 1, 0], scale: [0.1, 0.8, 1.2] }} transition={{ duration: 0.95, delay: 0.62, times: [0, 0.3, 1] }} />
        <div className="large relative grid min-h-svh content-end gap-x-14 pb-[max(22px,env(safe-area-inset-bottom))] pt-[84px] md:grid-cols-[1fr_1fr] md:content-center md:pb-12 md:pt-[100px]">
          <div className="relative mx-auto h-[min(37svh,360px)] w-full max-w-[520px] md:h-[min(74svh,700px)]">
            {[0, 1, 2].map((i) => <motion.img key={i} src={image(id, 'n' + i)} alt={p.notes[i].image} className={'ombre absolute z-20 object-contain ' + ['left-[1%] top-[14%] w-[27%]', 'right-[0%] top-[24%] w-[29%]', 'left-[5%] bottom-[4%] w-[27%]'][i]} style={{ maxHeight: '34%' }}
              initial={{ opacity: 0, scale: 0.5, x: ['-60vw', '60vw', '-40vw'][i], y: ['-30vh', '-20vh', '50vh'][i], rotate: [-50, 60, 40][i] }} animate={{ opacity: [0, 1, 1, 1], scale: [0.5, 1.15, 0.4, 1], x: [['-60vw', '60vw', '-40vw'][i], ['120%', '-120%', '110%'][i], ['130%', '-130%', '120%'][i], '0%'], y: [['-30vh', '-20vh', '50vh'][i], ['60%', '30%', '-90%'][i], ['60%', '30%', '-90%'][i], '0%'], rotate: [[-50, 60, 40][i], 0, 10, 0] }} transition={{ duration: 2, times: [0, 0.32, 0.42, 1], ease: ['easeOut', 'linear', COURBE] }} />)}
            <motion.div className="absolute inset-0 z-10 flex items-end justify-center" initial={{ clipPath: 'inset(100% -20% -10% -20%)', y: 60 }} animate={{ clipPath: 'inset(-10% -20% -10% -20%)', y: 0 }} transition={{ duration: 1.3, delay: 0.95, ease: COURBE }}><span className="relative block h-full"><img data-flacon src={image(id, 'seul')} alt={`Le flacon ${p.nom}`} width="460" height="892" className="ombre h-full w-auto max-w-none" /><span aria-hidden="true" className="balai absolute inset-0" style={{ '--m': `url(${typeof document === 'undefined' ? '' : new URL(image(id, 'seul'), document.baseURI).href})` }}><i /></span></span></motion.div>
          </div>
          <div className="self-center max-md:mt-4">
            <motion.p {...vient(0)}>Votre parfum</motion.p>
            <Titre as="h1" joue delai={D + 0.05} className="titre nomp text-[clamp(56px,9vw,132px)] !leading-[.95]">{p.nom}</Titre>
            <motion.p {...vient(0.3)} className="mt-3 max-w-[34em] md:text-[18px]">{texte}</motion.p>
            <motion.p {...vient(0.42)} className="mt-3 max-w-[34em] font-medium md:text-[18px]">{POURQUOI[id]}</motion.p>
            <motion.div {...vient(0.54)}><div className="mb-4 mt-5 flex flex-wrap items-center justify-between gap-3 md:max-w-[440px]"><ChoixFormat valeur={format} onChange={setFormat} /><Prix valeur={p.prix[format]} className="text-[27px]" /></div>
              <div className="md:max-w-[440px]"><Ajouter id={id} format={format} className="btn btn-champagne w-full" bloc="!block w-full" /></div>
              <div className="mt-2 flex flex-wrap gap-x-7"><Lien href={`/parfums/${id}`} className="lien trait">Découvrir {p.nom}</Lien><button type="button" className="lien trait" onClick={refaire}>Recommencer</button></div>
              {second && <p className="mt-3 max-w-[34em] border-t pt-3 text-[15px]" style={{ borderColor: 'var(--trait)' }}>Une part de vous penche aussi vers <Lien href={`/parfums/${second}`} className="underline underline-offset-4">{parId(second).nom}</Lien>. Le <Lien href="/coffret" className="underline underline-offset-4">coffret découverte</Lien> réunit les trois.</p>}</motion.div>
          </div>
        </div>
      </section>
      <Pied />
    </>
  );
}
