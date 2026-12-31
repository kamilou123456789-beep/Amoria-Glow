'use client';
import { useEffect, useRef, useState } from 'react';
import gsap from 'gsap';
import { AnimatePresence, motion, useScroll, useTransform } from 'motion/react';
import { useBoutique } from '../lib/boutique';
import { scene, REPOS } from '../lib/scene';
import { PARFUMS, MARQUE, parId } from '../lib/parfums';
import { image, fichier } from '../lib/chemin';
import { Titre, Fondu, Lien, Signe, Choix } from '../ui/base';
import { Page, Champ, useFormulaire } from './Boutique';
import { Plis } from './Produit';
import { Pied } from '../ui/Cadre';
import { volPanier } from '../ui/signature';

function Lente({ src, alt, className = '' }) {
  const r = useRef(), { scrollYProgress } = useScroll({ target: r, offset: ['start end', 'end start'] }), y = useTransform(scrollYProgress, [0, 1], ['-7%', '7%']);
  return <div ref={r} className={'etiq ' + className}><motion.img src={src} alt={alt} loading="lazy" width="900" height="1200" style={{ y, scale: 1.17 }} className="h-full w-full object-cover" /></div>;
}
export function Maison() {
  const r = useRef(), { scrollYProgress } = useScroll({ target: r, offset: ['start start', 'end end'] });
  const clip = useTransform(scrollYProgress, (v) => { const q = 1 - Math.min(1, v / 0.8), k = q * q * (3 - 2 * q); return `inset(${24 * k}vh calc((100vw - 46vh) / 2 * ${k}))`; });
  const e = useTransform(scrollYProgress, [0, 0.9], [1.25, 1]), o = useTransform(scrollYProgress, [0, 0.22], [1, 0]);
  return (
    <>
      {/* L'étiquette s'ouvre sur le décor */}
      <div ref={r} className="nuit h-[230svh]"><div className="sticky top-0 grid h-svh place-items-center overflow-hidden">
        <motion.div style={{ clipPath: clip }} className="absolute inset-0"><motion.img src={fichier('images/trio.webp')} alt="Les flacons Obsidienne, Solaire et Brume dans leurs trois décors" width="2400" height="1600" style={{ scale: e }} className="h-full w-full object-cover" /></motion.div>
        <motion.div style={{ opacity: o }} className="absolute inset-x-0 bottom-[5svh] text-center"><h1 className="titre text-[clamp(42px,6vw,88px)]">La maison</h1></motion.div>
      </div></div>
      <section className="plein py-[clamp(80px,12vw,170px)]"><div className="large grid gap-14 md:grid-cols-[1fr_1fr] md:items-center md:gap-24">
        <div><Titre className="text-[clamp(36px,4.8vw,68px)]">D’abord, la lumière.</Titre><Fondu><p className="mt-6 max-w-[31em] text-[19px]">Le verre est épais pour qu’elle ait le temps de se colorer. Brun à la tombée du jour, jaune à midi, gris clair au petit matin.</p><p className="mt-4 max-w-[34em]">Autour, le moins possible : une étiquette de papier au filet doré, une bague en laiton, un bouchon noir strié qui tient bien dans la main.</p></Fondu></div>
        <Lente src={image('solaire', 'face')} alt="Le flacon Solaire devant un mur au soleil" className="mx-auto aspect-[3/4] w-[min(460px,84vw)]" />
      </div></section>
      <section className="nuit py-[clamp(80px,12vw,170px)]"><div className="large grid gap-14 md:grid-cols-[1fr_1fr] md:items-center md:gap-24">
        <Lente src={image('obsidienne', 'matiere')} alt="Des éclats d’ambre sur un bois brûlé, au pied du flacon" className="mx-auto aspect-[3/4] w-[min(460px,84vw)] max-md:order-last" />
        <div><Titre className="text-[clamp(36px,4.8vw,68px)]">Trois matières, pas trente.</Titre><Fondu><p className="mt-6 max-w-[31em] text-[19px]">Une pour l’arrivée, une pour le cœur, une pour ce qui reste. Chacune se reconnaît. Rien n’est là pour faire joli sur la liste.</p><Lien href="/collection" className="btn btn-champagne mt-9">Voir les trois parfums</Lien></Fondu></div>
      </div></section>
      <section className="plein py-[clamp(90px,13vw,190px)]"><div className="large"><Titre className="max-w-[13em] text-[clamp(40px,6.6vw,104px)]">Vous partez. Il reste un peu de vous dans la pièce.</Titre><p className="mt-10 max-w-[34em] text-noir/70">{MARQUE} est une maison imaginaire, créée par KAMS Web Digital pour montrer son savoir-faire.</p></div></section>
      <Pied />
    </>
  );
}
export const QUESTIONS = [
  ['Peut-on vraiment commander ?', 'Non. ORVANE est une marque inventée pour montrer ce que KAMS Web Digital sait construire. Le panier, les favoris et la commande marchent, mais rien n’est débité ni expédié.'],
  ['Quel format choisir ?', '30 ml pour essayer ou voyager, 50 ml pour un usage quotidien, 100 ml si vous savez déjà que c’est le vôtre. Le prix change avec le format, le parfum reste le même.'],
  ['Je n’arrive pas à choisir.', 'Répondez aux quatre questions de « Trouver mon parfum », ou prenez le coffret découverte : les trois parfums en flacons de 10 ml.'],
  ['Comment le porter ?', 'Sur une peau hydratée, au cou et aux poignets, sans frotter. Deux ou trois pressions suffisent.'],
  ['Combien coûte la livraison ?', 'Dans cette démonstration : 6 €, et offerte dès 100 € d’achat. Le calcul se fait tout seul dans le panier.'],
  ['Mon panier est-il conservé ?', 'Oui, sur cet appareil, avec vos favoris. Vous pouvez fermer la page et revenir. Rien n’est envoyé ailleurs.'],
  ['L’animation rame sur mon téléphone.', 'Le site s’allège tout seul quand il sent que l’appareil peine. Vous pouvez aussi toucher « Alléger l’animation » en bas de page. Juste à côté, « Animation du coffret » coupe celle de l’ajout au panier.'],
];
export function Faq() { return <Page><div className="large grid gap-12 md:grid-cols-[1fr_1.4fr] md:gap-20"><div><Titre as="h1" className="text-[clamp(42px,6vw,86px)]">Vos questions</Titre><Fondu><p className="mt-6">Une autre question ?</p><Lien href="/contact" className="lien trait">Écrivez-nous</Lien></Fondu></div><Plis items={QUESTIONS} /></div></Page>; }

export function Contact() {
  const [ok, setOk] = useState(''), f = useFormulaire(['nom', 'email', 'message'], (v) => { setOk(v.nom.trim().split(' ')[0]); window.__lenis?.scrollTo(0); });
  return (
    <Page><div className="large grid gap-12 md:grid-cols-[1fr_1.15fr] md:gap-24"><div><Titre as="h1" key={ok} className="text-[clamp(42px,6vw,86px)]">{ok ? `C’est noté, ${ok}.` : 'Écrivez-nous.'}</Titre><p className="mt-6 max-w-[26em]">{ok ? 'Votre message est bien rempli, mais ce site est une démonstration : il n’a été envoyé à personne.' : 'Un doute entre deux parfums, une question sur un format ? Dites-nous tout. Ce formulaire est une démonstration.'}</p>{ok && <button type="button" className="lien trait mt-4" onClick={() => setOk('')}>Revenir au formulaire</button>}</div>
      <form {...f.props} hidden={!!ok} className="grid gap-3">{f.piege}<Champ f={f} n="nom" label="Votre nom" autoComplete="name" /><Champ f={f} n="email" label="Votre e-mail" type="email" inputMode="email" autoComplete="email" /><Champ f={f} n="message" label="Votre message" long rows={5} /><button className="btn btn-plein mt-3">Envoyer le message</button></form></div></Page>
  );
}
const LEGAL = {
  'mentions-legales': ['Mentions légales', [['Ce site', 'ORVANE est une marque fictive. Ce site est une démonstration réalisée par KAMS Web Digital. Aucun produit n’est en vente.'], ['Éditeur', '[À FOURNIR : nom ou raison sociale, adresse, SIRET, e-mail et téléphone de l’agence]'], ['Hébergeur', '[À FOURNIR : nom, adresse et téléphone de l’hébergeur]'], ['Images et modèles', 'Les photographies sont des images de synthèse fournies par l’agence. Cuir, coton, feuille de thé et copeaux de bois viennent de photographies Unsplash (licence Unsplash), dont le coton de Bernd Dittrich. Les coffrets sont des images de synthèse. Polices Cormorant Garamond et Hanken Grotesk, sous licence SIL Open Font.']]],
  confidentialite: ['Confidentialité', [['Ce que nous gardons', 'Rien sur un serveur. Votre panier, vos favoris, vos réponses au questionnaire, vos réglages d’animation et le résumé de votre dernière commande de démonstration (nom, ville, articles) sont enregistrés dans votre navigateur, sur cet appareil.'], ['Formulaires', 'Le formulaire de contact et l’adresse de livraison ne sont envoyés à personne. L’adresse disparaît quand vous quittez la page.'], ['Traceurs', 'Aucun cookie, aucune mesure d’audience, aucun service publicitaire. C’est pour cela qu’il n’y a pas de bandeau.'], ['Tout effacer', 'Videz les données de ce site dans les réglages de votre navigateur.']]],
  cgv: ['Conditions de vente', [['Démonstration', 'Ces conditions illustrent la page d’une vraie boutique. Aucune vente n’est conclue ici, aucun paiement n’est possible.'], ['Prix', 'Les prix affichés sont des exemples, en euros, toutes taxes comprises.'], ['Livraison', 'Exemple : 6 €, offerte dès 100 € d’achat.'], ['Rétractation', 'Dans une vraie boutique, le délai légal, les exceptions, l’adresse de retour et le formulaire type figureraient ici. À faire relire par un professionnel avant toute mise en vente.']]],
};
export function Legal({ page }) { const [t, L] = LEGAL[page]; return <Page><div className="large"><h1 className="text-[clamp(42px,6vw,86px)]">{t}</h1><div className="mt-12 grid gap-9">{L.map(([a, b]) => <section key={a} className="grid gap-2 border-t border-noir/15 pt-6 md:grid-cols-[1fr_2fr]"><h2 className="text-[26px]">{a}</h2><p className="max-w-[40em]">{b}</p></section>)}</div></div></Page>; }
export function Perdu() { return <Page><div className="large text-center"><Signe className="mx-auto h-28 text-champagne" /><Titre as="h1" className="mx-auto mt-10 max-w-[10em] text-[clamp(42px,6.4vw,92px)]">Cette page s’est évaporée.</Titre><Lien href="/" className="btn btn-plein mt-10">Revenir à l’accueil</Lien></div></Page>; }

/* Séquences à filmer : l'interface disparaît, la caméra joue seule */
const S = scene, chg = (id) => () => useBoutique.getState().choisir(id), ha = () => { const b = document.getElementById('monde').getBoundingClientRect(); return b.width / b.height < 0.8; };
const SEQ = [
  { t: 'La révélation', d: 'Le nom monte derrière les flacons, puis une photo pousse les autres.', s: 9, p: 'solaire', f: (tl) => { const m = ha(); Object.assign(S, { trio: m ? 0 : 1, h: m ? 0.9 : 1, ry: -0.25, flou: 4 }); tl.to(S, { flou: 0, ry: 0, h: 1, duration: 2.4, ease: 'power2.out' }, 0).to(S, { mots: 1, duration: 2.6, ease: 'none' }, 0.7).to(S, { trio: 0, h: 0.6, v: 0.47, ry: 0.3, duration: 4, ease: 'sine.inOut' }, 4.4).to(S, { motsFin: 1, duration: 1.4, ease: 'none' }, 4.2); } },
  { t: 'Le bouchon', d: 'La caméra remonte le long du verre et le bouchon se lève.', s: 9, p: 'obsidienne', f: (tl) => { Object.assign(S, { h: 0.3, v: 0.62, ry: -0.3 }); tl.to(S, { v: 0.3, h: 0.5, ry: 0.15, duration: 4.4, ease: 'sine.inOut' }, 0).to(S, { bouchon: 1, duration: 1.6, ease: 'power2.inOut' }, 4).to(S, { h: 0.95, v: 0.46, ry: 0, duration: 3.6, ease: 'sine.inOut' }, 5.2); } },
  { t: 'Les trois mondes', d: 'Obsidienne, Solaire, Brume : trois décors, une lame de lumière entre chacun.', s: 12, p: 'obsidienne', f: (tl) => { Object.assign(S, { h: 0.95 }); tl.to(S, { h: 0.75, ry: 0.2, duration: 3.6, ease: 'sine.inOut' }, 0).add(chg('solaire'), 3.6).to(S, { h: 0.95, ry: -0.15, duration: 1.5, ease: 'sine.inOut' }, 3.6).to(S, { h: 0.75, ry: 0.2, duration: 2.5, ease: 'sine.inOut' }, 5.1).add(chg('brume'), 7.6).to(S, { h: 0.95, ry: -0.15, duration: 1.5, ease: 'sine.inOut' }, 7.6).to(S, { h: 0.7, ry: 0.15, duration: 2.8, ease: 'sine.inOut' }, 9.1); } },
  { t: 'Les matières', d: 'De la bergamote à la fleur d’oranger, puis le flacon entier.', s: 11, p: 'solaire', f: (tl) => { const m = ha(); Object.assign(S, { u: 0.13, v: 0.68, h: 0.3, sx: m ? 0 : 0.1 }); tl.to(S, { h: 0.36, duration: 2.4, ease: 'none' }, 0).to(S, { u: 0.86, duration: 2.2, ease: 'sine.inOut' }, 2.4).to(S, { h: 0.3, duration: 2, ease: 'none' }, 4.6).to(S, { u: 0.5, v: 0.5, h: 0.92, sx: 0, duration: 3.6, ease: 'sine.inOut' }, 6.8); } },
  { t: 'Le coffret', d: 'Le flacon entre dans son écrin noir, un reflet d’or passe, le coffret s’envole.', s: 7, p: 'obsidienne', f: (tl) => { Object.assign(S, { h: ha() ? 1.05 : 0.95, ry: -0.25 }); tl.to(S, { ry: 0, h: ha() ? 1.15 : 1, duration: 2.4, ease: 'sine.inOut' }, 0).add(() => volPanier(document.querySelector('[data-sac]'), 'obsidienne', 50, true), 2.6).to(S, { ry: 0.2, h: 0.9, duration: 2.6, ease: 'sine.inOut' }, 4.3); } },
  { t: 'La lumière', d: 'Très près du verre, un tour lent. Pour un texte par-dessus.', s: 10, p: 'obsidienne', f: (tl) => { Object.assign(S, { h: 0.4, v: 0.5, ry: -0.38 }); tl.to(S, { ry: 0.38, v: 0.56, duration: 9.8, ease: 'sine.inOut' }, 0); } },
];
export function Sequences() {
  const [joue, setJoue] = useState(-1), [aide, setAide] = useState(false), [cadre, setCadre] = useState('plein'), tl = useRef(), fond = parId(useBoutique((s) => s.parfum)).fond;
  const repos = () => { const m = innerWidth / innerHeight < 0.8; Object.assign(scene, REPOS, { mots: 0, sx: m ? 0 : 0.4, h: m ? 1.12 : 0.86, v: m ? 0.66 : 0.45, ry: 0.2, vg: m ? 0 : 1 }); };
  const fin = () => { tl.current?.kill(); setJoue(-1); setAide(false); useBoutique.setState({ tournage: false }); repos(); window.__lenis?.start(); };
  useEffect(() => { repos(); const k = (e) => e.key === 'Escape' && fin(); addEventListener('keydown', k); return () => { removeEventListener('keydown', k); tl.current?.kill(); useBoutique.setState({ tournage: false }); document.getElementById('monde').style.cssText += ';left:0;right:0;width:auto'; window.__lenis?.start(); }; }, []);
  useEffect(() => { const m = document.getElementById('monde'), v = cadre === 'vertical' && joue >= 0; m.style.left = v ? 'calc(50% - 28.125vh)' : '0'; m.style.right = v ? 'calc(50% - 28.125vh)' : '0'; document.body.style.background = v ? '#000' : ''; dispatchEvent(new Event('resize')); }, [cadre, joue]);
  const lancer = (i) => { const q = SEQ[i]; tl.current?.kill(); scrollTo(0, 0); window.__lenis?.scrollTo(0, { immediate: true }); window.__lenis?.stop(); useBoutique.setState({ tournage: true, parfum: q.p }); Object.assign(scene, REPOS, { mots: 0, tirer: 0, vit: 0, px: 0, py: 0 }); setJoue(i); setAide(true); setTimeout(() => setAide(false), 1300);
    tl.current = gsap.timeline({ delay: 1.7, onComplete: () => { tl.current = gsap.delayedCall(1.6, fin); } }); q.f(tl.current); tl.current.set({}, {}, q.s); };
  return (
    <div className="film relative min-h-svh">
      {joue < 0 ? <section style={{ '--fond': fond }} className="voile flex min-h-svh items-end pb-10 pt-[46svh] md:items-center md:py-28"><div className="large"><div className="panneau md:max-w-[520px]"><Titre as="h1" className="text-[clamp(38px,5vw,72px)]">Séquences à filmer</Titre><p className="mt-3 max-w-[30em]">Lancez l’enregistrement d’écran, touchez une séquence : l’interface disparaît et la caméra joue seule. Touchez l’écran pour arrêter.</p>
        <div className="mt-5 max-md:hidden"><Choix label="Cadre" valeur={cadre} onChange={setCadre} options={[{ v: 'plein', t: 'Plein écran' }, { v: 'vertical', t: 'Vertical 9:16' }]} /></div>
        <ul className="mt-6 border-t" style={{ borderColor: 'var(--trait)' }}>{SEQ.map((q, i) => <li key={q.t} className="border-b" style={{ borderColor: 'var(--trait)' }}><button type="button" onClick={() => lancer(i)} className="group flex w-full items-center justify-between gap-4 py-4 text-left"><span><span className="titre block text-[26px]">{q.t}</span><span className="block text-[15px]">{q.d}</span></span><span className="flex-none tabular-nums">{q.s} s</span></button></li>)}</ul></div></div></section>
        : <button type="button" aria-label="Arrêter la séquence" onClick={fin} className="fixed inset-0 z-50 cursor-none"><AnimatePresence>{aide && <motion.span exit={{ opacity: 0 }} className="absolute inset-x-0 bottom-12 text-center">Touchez l’écran pour arrêter</motion.span>}</AnimatePresence></button>}
    </div>
  );
}
