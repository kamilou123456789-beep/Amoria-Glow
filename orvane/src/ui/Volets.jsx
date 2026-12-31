'use client';
import { useEffect, useMemo, useRef, useState } from 'react';
import { usePathname } from 'next/navigation';
import { AnimatePresence, motion } from 'motion/react';
import { useBoutique, compte, FRANCO } from '../lib/boutique';
import { PARFUMS, FORMATS, article, contenance, euros } from '../lib/parfums';
import { image } from '../lib/chemin';
import { Icone, Lien, Logo, Prix, Reglage } from './base';

function Volet({ nom, label, className, children }) {
  const panneau = useBoutique((s) => s.panneau), fermer = useBoutique((s) => s.fermer), d = useRef(), feuille = useRef();
  const ouvert = panneau === nom;
  useEffect(() => {
    const el = d.current; let t;
    if (ouvert) { if (!el.open) el.showModal(); t = requestAnimationFrame(() => requestAnimationFrame(() => (el.dataset.ouvert = '1'))); window.__lenis?.stop(); return () => cancelAnimationFrame(t); }
    if (el.open) { el.dataset.ouvert = '0'; t = setTimeout(() => el.close(), 520); if (!useBoutique.getState().panneau) window.__lenis?.start(); }
    return () => clearTimeout(t);
  }, [ouvert]);
  // sur téléphone, le panier se referme en le tirant vers le bas
  const tir = useRef(null);
  const poignee = { onPointerDown: (e) => { tir.current = { y: e.clientY, t: e.timeStamp }; e.currentTarget.setPointerCapture(e.pointerId); feuille.current.style.transition = 'none'; }, onPointerMove: (e) => { if (tir.current) feuille.current.style.transform = `translateY(${Math.max(0, e.clientY - tir.current.y)}px)`; }, onPointerUp: (e) => { const g = tir.current; if (!g) return; tir.current = null; const dy = e.clientY - g.y, v = dy / Math.max(1, e.timeStamp - g.t); feuille.current.style.cssText = ''; if (dy > 130 || (dy > 24 && v > 0.55)) fermer(); } };
  return (
    <dialog ref={d} className="volet" aria-label={label} onCancel={(e) => { e.preventDefault(); fermer(); }} onClick={(e) => e.target === d.current && fermer()} data-lenis-prevent>
      <div ref={feuille} className={'feuille ' + className}>{children(ouvert, poignee)}</div>
    </dialog>
  );
}
const Fermer = ({ className = '' }) => { const f = useBoutique((s) => s.fermer); return <button type="button" className={'rond ' + className} aria-label="Fermer" onClick={f}><Icone n="croix" /></button>; };

export function Quantite({ l }) {
  const q = useBoutique((s) => s.quantite), n = article(l.id).nom + (l.id === 'coffret' ? '' : ` ${l.format} ml`);
  return (
    <div className="inline-flex items-center rounded-full shadow-[inset_0_0_0_1px_rgb(17_17_17/.18)]">
      <button type="button" className="rond !h-11 !w-11" aria-label={`Retirer un ${n}`} onClick={() => q(l.id, l.format, l.q - 1)}><Icone n="moins" t={16} /></button>
      <span className="w-6 text-center tabular-nums" aria-live="polite">{l.q}</span>
      <button type="button" className="rond !h-11 !w-11" aria-label={`Ajouter un ${n}`} disabled={l.q >= 9} onClick={() => q(l.id, l.format, l.q + 1)}><Icone n="plus" t={16} /></button>
    </div>
  );
}
export function Lignes({ lignes, fige }) {
  return (
    <ul>
      <AnimatePresence initial={false}>{lignes.map((l) => { const p = article(l.id); return (
        <motion.li key={l.id + l.format} layout exit={{ opacity: 0, height: 0, overflow: 'hidden' }} transition={{ duration: 0.4, ease: [0.16, 1, 0.3, 1] }} className="flex gap-5 border-b border-noir/15 py-5">
          <div className="etiq h-[112px] w-[84px] flex-none bg-noir/5"><img src={image(l.id, 'mini')} alt="" width="84" height="112" className="h-full w-full object-cover" /></div>
          <div className="flex min-w-0 flex-1 flex-col"><div className="flex justify-between gap-3"><p className="titre text-[22px]">{p.nom}</p><p className="tabular-nums">{euros(p.prix[l.format] * l.q)}</p></div><p className="text-noir/70">{contenance(l)}</p>
            <div className="mt-auto pt-2">{fige ? <p className="text-noir/70">Quantité : {l.q}</p> : <Quantite l={l} />}</div></div>
        </motion.li>); })}</AnimatePresence>
    </ul>
  );
}
export function Totaux({ panier }) {
  const c = compte(panier);
  return (
    <dl className="grid grid-cols-[1fr_auto] gap-y-1">
      <dt className="text-noir/70">Sous-total</dt><dd className="text-right tabular-nums">{euros(c.sous)}</dd>
      <dt className="text-noir/70">Livraison</dt><dd className="text-right">{c.port ? euros(c.port) : 'Offerte'}</dd>
      <dt className="titre pt-3 text-[24px]">Total</dt><dd className="titre pt-3 text-right text-[24px]"><Prix valeur={c.total} /></dd>
    </dl>
  );
}

function Panier() {
  const panier = useBoutique((s) => s.panier), fermer = useBoutique((s) => s.fermer), c = compte(panier), manque = FRANCO - c.sous;
  return (
    <Volet nom="panier" label="Panier" className="f-droite">{(_, poignee) => <>
      <div className="touch-none pb-1 pt-3 sm:hidden" {...poignee}><span className="mx-auto block h-[5px] w-11 rounded-full bg-noir/25" /></div>
      <div className="flex items-center justify-between py-3 pl-7 pr-4 sm:pt-6"><h2 className="text-[30px]">Panier{c.articles ? `, ${c.articles}` : ''}</h2><Fermer /></div>
      {panier.length ? <>
        <div className="flex-1 overflow-y-auto overscroll-contain px-7"><Lignes lignes={panier} /></div>
        <div className="border-t border-noir/15 px-7 pb-[max(24px,env(safe-area-inset-bottom))] pt-5">
          <p className="mb-2 text-[15px] text-noir/70">{manque > 0 ? `Plus que ${euros(manque)} pour la livraison offerte.` : 'La livraison est offerte.'}</p>
          <div className="mb-5 h-[2px] bg-noir/12"><motion.div className="h-full origin-left bg-champagne" animate={{ scaleX: Math.min(1, c.sous / FRANCO) }} transition={{ duration: 0.8, ease: [0.16, 1, 0.3, 1] }} /></div>
          <Totaux panier={panier} />
          <Lien href="/commande" onClick={fermer} className="btn btn-plein mt-5 w-full">Passer la commande</Lien>
          <p className="mt-3 text-center text-[15px] text-noir/70">Boutique de démonstration : aucun paiement.</p>
          <div className="flex justify-center"><Reglage className="text-noir/70" /></div>
        </div>
      </> : <div className="flex flex-1 flex-col items-start justify-center gap-6 px-7"><p className="titre text-[34px]">Rien ici pour le moment.</p><p className="text-noir/70">Trois parfums et leur coffret vous attendent.</p><Lien href="/collection" onClick={fermer} className="btn btn-plein">Voir la collection</Lien><Lien href="/parfum-ideal" onClick={fermer} className="lien trait">Trouver mon parfum</Lien><Reglage className="mt-4 text-noir/70" /></div>}
    </>}</Volet>
  );
}

const PAGES = [
  { t: 'La collection', h: '/collection', m: 'parfums catalogue acheter boutique comparer comparateur' }, { t: 'Trouver mon parfum', h: '/parfum-ideal', m: 'questionnaire quiz conseil choisir ideal aide' }, { t: 'Le coffret découverte', h: '/coffret', m: 'coffret decouverte essai 10 ml cadeau trois' }, { t: 'La maison', h: '/maison', m: 'histoire marque flacon étiquette papier verre' },
  { t: 'Questions fréquentes', h: '/faq', m: 'faq livraison retour aide format tenue' }, { t: 'Nous écrire', h: '/contact', m: 'contact message adresse' }, { t: 'Vos favoris', h: '/favoris', m: 'coeur liste envie' },
];
const plat = (s) => s.normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[’']/g, ' ').toLowerCase();
function Recherche() {
  const [q, setQ] = useState(''), fermer = useBoutique((s) => s.fermer), champ = useRef();
  const res = useMemo(() => {
    const m = plat(q).split(/\s+/).filter(Boolean), ok = (t) => m.every((x) => plat(t).includes(x));
    return { p: PARFUMS.filter((p) => ok([p.nom, p.phrase, p.texte, p.moment, p.famille, p.instant, ...p.notes.map((n) => n.nom + ' ' + n.texte), p.sombre ? 'nuit soir' : 'jour', ...FORMATS.map((f) => f + ' ml')].join(' '))), g: m.length ? PAGES.filter((g) => ok(g.t + ' ' + g.m)) : PAGES };
  }, [q]);
  return (
    <Volet nom="recherche" label="Recherche" className="f-haut">{(ouvert) => <Interne ouvert={ouvert} champ={champ}>
      <div className="large flex items-center gap-3 pt-5"><Icone n="loupe" /><input ref={champ} id="recherche" type="search" autoComplete="off" enterKeyHint="search" value={q} onChange={(e) => setQ(e.target.value)} aria-label="Rechercher un parfum, une note, une page" placeholder="Iris, cuir, soir…" className="titre min-w-0 flex-1 bg-transparent py-4 text-[clamp(26px,5vw,46px)] outline-none placeholder:text-noir/45" /><Fermer /></div>
      <div className="large overflow-y-auto pb-10 pt-3" aria-live="polite">
        {res.p.length > 0 && <ul className="border-t border-noir/15">{res.p.map((p) => <li key={p.id} className="border-b border-noir/15"><Lien href={`/parfums/${p.id}`} onClick={fermer} className="group flex items-center gap-5 py-3"><img src={image(p.id, 'mini')} alt="" width="60" height="80" className="etiq h-20 w-[60px] object-cover" /><span className="min-w-0 flex-1"><span className="titre block text-[26px] transition-transform duration-500 ease-pose group-hover:translate-x-2">{p.nom}</span><span className="text-noir/70">{p.court}</span></span><span className="tabular-nums">{euros(p.prix[50])}</span></Lien></li>)}</ul>}
        {res.g.length > 0 && <ul className="flex flex-wrap gap-x-8 pt-5">{res.g.map((g) => <li key={g.h}><Lien href={g.h} onClick={fermer} className="lien">{g.t}</Lien></li>)}</ul>}
        {!res.p.length && !res.g.length && <p className="titre py-10 text-[28px]">Rien pour « {q} ». Essayez une note, comme iris ou ambre.</p>}
      </div>
    </Interne>}</Volet>
  );
}
function Interne({ ouvert, champ, children }) { useEffect(() => { if (ouvert) champ.current?.focus(); }, [ouvert]); return children; }

function Menu() {
  const fermer = useBoutique((s) => s.fermer), ch = usePathname();
  const L = [['Accueil', '/'], ['Collection', '/collection'], ['Trouver mon parfum', '/parfum-ideal'], ['Maison', '/maison'], ['Questions', '/faq'], ['Contact', '/contact'], ['Séquences', '/sequences']];
  return (
    <Volet nom="menu" label="Menu" className="f-menu">{(ouvert) => <>
      <div className="flex items-center justify-between px-6 pt-5"><Logo className="h-[18px]" /><Fermer /></div>
      <nav className="flex flex-1 flex-col justify-center px-8" aria-label="Menu principal">{L.map(([t, h], i) => <Lien key={h} href={h} onClick={fermer} aria-current={ch === h || ch === h + '/' ? 'page' : undefined} className="titre overflow-hidden py-[6px] text-[clamp(32px,9.4vw,56px)] aria-[current=page]:text-champagne"><motion.span className="block" animate={{ y: ouvert ? 0 : '110%' }} transition={{ duration: 0.8, ease: [0.16, 1, 0.3, 1], delay: ouvert ? 0.25 + i * 0.05 : 0 }}>{t}</motion.span></Lien>)}</nav>
      <div className="px-8 pb-[max(28px,env(safe-area-inset-bottom))]"><Lien href="/favoris" onClick={fermer} className="lien trait">Vos favoris</Lien></div>
    </>}</Volet>
  );
}
export default function Volets() { return <><Panier /><Recherche /><Menu /></>; }
