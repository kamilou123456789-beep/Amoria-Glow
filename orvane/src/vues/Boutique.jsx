'use client';
import { useEffect, useMemo, useRef, useState } from 'react';
import { motion } from 'motion/react';
import { useBoutique, compte } from '../lib/boutique';
import { PARFUMS, parId, euros } from '../lib/parfums';
import { image } from '../lib/chemin';
import { Titre, Fondu, Lien, Icone, Prix, ChoixFormat, Choix, Ajouter, Favori, useGlisse, useAller } from '../ui/base';
import { Lignes, Totaux } from '../ui/Volets';
import { Pied } from '../ui/Cadre';
import { Glissant } from './Accueil';

export const Page = ({ children, className = '' }) => <><div className={'plein min-h-[78svh] pb-28 pt-[clamp(120px,14vw,190px)] ' + className}>{children}</div><Pied /></>;

export function Collection() {
  const [n, setN] = useState(1), [format, setFormat] = useState(50), [r, aller] = useGlisse(setN), p = PARFUMS[n];
  const large = () => matchMedia('(min-width: 700px) and (min-aspect-ratio: 4/5)').matches, choisir = (i) => (large() ? setN((i + 3) % 3) : aller(i));
  useEffect(() => { const t = setTimeout(() => { const e = r.current; if (e && !large()) e.scrollLeft = e.children[1].offsetLeft + e.children[1].offsetWidth / 2 - e.clientWidth / 2; }, 60); return () => clearTimeout(t); }, []);
  return (
    <Page className="!pb-0 !pt-[clamp(100px,9vw,128px)]">
      <div className="large"><Titre as="h1" className="text-[clamp(44px,6vw,88px)]">Trois lieux où entrer.</Titre></div>
      <div ref={r} role="group" aria-label="Les trois parfums" className="glisse mt-8 gap-3 px-[11vw] md:!cursor-default md:gap-0 md:!overflow-hidden md:px-0">
        {PARFUMS.map((q, i) => (
          <Lien key={q.id} href={`/parfums/${q.id}`} draggable="false" aria-label={`Voir ${q.nom}, ${q.court.toLowerCase()}`} onPointerEnter={(e) => e.pointerType === 'mouse' && large() && setN(i)} onFocus={() => large() && setN(i)}
            onClick={(e) => { if (i !== n) { e.preventDefault(); choisir(i); } }} className="panneau-photo group relative block h-[min(62svh,560px)] w-[78vw] overflow-hidden md:h-[min(72svh,760px)] md:w-0" style={{ '--f': i === n ? 1.75 : 1 }}>
            <img src={image(q.id, 'photo')} alt={`Flacon ${q.nom} : ${q.court.toLowerCase()}`} width="768" height="1536" draggable="false" className="h-full w-full object-cover object-[50%_42%] transition-transform duration-[1200ms] ease-pose" style={{ transform: i === n ? 'scale(1)' : 'scale(1.06)' }} />
          </Lien>))}
      </div>
      <div className="large grid items-end gap-x-10 gap-y-6 pb-20 pt-8 md:grid-cols-[1fr_auto_1fr]">
        <div><h2 className="text-[clamp(44px,5.4vw,80px)]"><Glissant cle={p.id} className="nomp">{p.nom}</Glissant></h2><Glissant cle={p.id} d={0.05}>{p.court}</Glissant></div>
        <div className="flex items-center gap-1 max-md:justify-between"><div className="flex"><button type="button" className="rond" aria-label="Parfum précédent" onClick={() => choisir((n + 2) % 3)}><Icone n="gauche" /></button><button type="button" className="rond" aria-label="Parfum suivant" onClick={() => choisir((n + 1) % 3)}><Icone n="droite" /></button></div><Favori id={p.id} /></div>
        <div className="flex flex-col gap-5 md:items-end"><div className="flex w-full items-center justify-between gap-5 md:w-auto"><ChoixFormat valeur={format} onChange={setFormat} /><Prix valeur={p.prix[format]} className="text-[27px]" /></div><Ajouter id={p.id} format={format} className="btn btn-plein w-full md:w-[320px]" /></div>
      </div>
      <Trouver />
    </Page>
  );
}
function Trouver() {
  const [v, setV] = useState('obsidienne'), p = parId(v);
  return (
    <section className="nuit py-[clamp(80px,11vw,160px)]"><div className="large grid gap-12 md:grid-cols-[1fr_1fr] md:items-center">
      <div><Titre className="max-w-[9em] text-[clamp(38px,5vw,72px)]">Vous hésitez ? Partez du moment.</Titre>
        <div className="mt-9"><Choix label="Moment de la journée" valeur={v} onChange={setV} options={[{ v: 'solaire', t: 'Matin' }, { v: 'brume', t: 'Journée' }, { v: 'obsidienne', t: 'Soir' }]} /></div>
        <p className="titre mt-10 text-[clamp(28px,3vw,42px)]"><Glissant cle={v} className="nomp">{p.nom}</Glissant></p><p className="mt-2 min-h-[4.7em] max-w-[27em]">{p.texte}</p><Lien href={`/parfums/${v}`} className="btn btn-champagne mt-6">Découvrir {p.nom}</Lien></div>
      <div className="etiq relative mx-auto aspect-[3/4] w-[min(430px,80vw)]">{PARFUMS.map((q) => <motion.img key={q.id} src={image(q.id, 'photo')} alt={q.id === v ? `${q.nom} et ses matières` : ''} loading="lazy" width="900" height="1200" className="absolute inset-0 h-full w-full object-cover" initial={false} animate={{ clipPath: q.id === v ? 'inset(0% 0% 0% 0%)' : 'inset(100% 0% 0% 0%)', scale: q.id === v ? 1 : 1.12, zIndex: q.id === v ? 2 : 1 }} transition={{ duration: 0.95, ease: [0.77, 0, 0.175, 1], zIndex: { duration: 0 } }} />)}</div>
    </div></section>
  );
}

export function Favoris() {
  const favoris = useBoutique((s) => s.favoris), [format, setFormat] = useState(50);
  return (
    <Page><div className="large"><Titre as="h1" className="text-[clamp(42px,6.4vw,92px)]">Vos favoris</Titre>
      {favoris.length ? <><div className="mt-8"><ChoixFormat valeur={format} onChange={setFormat} /></div><ul className="mt-8 border-t border-noir/15">{favoris.map((id) => { const p = parId(id); return (
        <li key={id} className="grid grid-cols-[96px_1fr] items-center gap-x-6 gap-y-4 border-b border-noir/15 py-6 md:grid-cols-[130px_1fr_auto_auto]"><Lien href={`/parfums/${id}`} aria-label={`Voir ${p.nom}`} className="etiq aspect-[3/4]"><img src={image(id)} alt="" className="h-full w-full object-cover" /></Lien><div className="flex items-start justify-between"><div><h2 className="nomp text-[clamp(30px,3.6vw,52px)]">{p.nom}</h2><p className="text-noir/70">{p.court}</p><p className="mt-1"><Prix valeur={p.prix[format]} /></p></div></div><div className="flex items-center gap-2 max-md:col-span-2"><Ajouter id={id} format={format} className="btn btn-plein max-md:flex-1" /><Favori id={id} /></div></li>); })}</ul></>
        : <Fondu className="mt-8"><p className="max-w-[30em]">Touchez le cœur d’un parfum pour le retrouver ici. La liste reste sur cet appareil.</p><Lien href="/collection" className="btn btn-plein mt-8">Voir la collection</Lien></Fondu>}
    </div></Page>
  );
}

/* Formulaires : vérifiés à la sortie du champ, puis à l'envoi */
const REGLES = {
  nom: (v) => (v.trim().length < 2 ? 'Indiquez votre nom.' : ''), email: (v) => (/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(v.trim()) ? '' : 'Il manque quelque chose, par exemple nom@domaine.fr.'),
  adresse: (v) => (v.trim().length < 5 ? 'Indiquez le numéro et la rue.' : ''), cp: (v) => (/^\d{5}$/.test(v.trim()) ? '' : 'Cinq chiffres, comme 69001.'), ville: (v) => (v.trim().length < 2 ? 'Indiquez la ville.' : ''),
  message: (v) => (v.trim().length < 10 ? 'Écrivez au moins une phrase.' : ''),
};
export function useFormulaire(noms, envoyer) {
  const [v, setV] = useState(() => Object.fromEntries(noms.map((n) => [n, (globalThis.__saisie || {})[n] || '']))), [e, setE] = useState({}), f = useRef(), piege = useRef();
  // la saisie en cours ne vit que sur cette page (l'aperçu s'en sert pour la rendre après une mise à jour)
  useEffect(() => { window.__saisie = v; }, [v]); useEffect(() => () => { window.__saisie = null; }, []);
  const champ = (n) => ({ id: 'c-' + n, name: n, value: v[n], maxLength: n === 'message' ? 1200 : 90, className: 'champ', required: true, 'aria-invalid': !!e[n], 'aria-describedby': 'e-' + n, onChange: (x) => { const t = x.target.value; setV((o) => ({ ...o, [n]: t })); if (e[n]) setE((o) => ({ ...o, [n]: REGLES[n](t) })); }, onBlur: () => v[n] && setE((o) => ({ ...o, [n]: REGLES[n](v[n]) })) });
  const onSubmit = (x) => { x.preventDefault(); if (piege.current?.value) return; const er = Object.fromEntries(noms.map((n) => [n, REGLES[n](v[n])])); setE(er); const p = noms.find((n) => er[n]); if (p) return f.current.querySelector(`#c-${p}`).focus(); envoyer(v); };
  return { champ, e, props: { ref: f, onSubmit, noValidate: true }, piege: <input ref={piege} name="site" tabIndex={-1} autoComplete="off" aria-hidden="true" className="absolute -left-[9999px]" /> };
}
export const Champ = ({ f, n, label, long, ...r }) => { const T = long ? 'textarea' : 'input'; return <div><label htmlFor={'c-' + n} className="block text-[15px]">{label}</label><T {...f.champ(n)} {...r} /><p id={'e-' + n} role="alert" className="erreur">{f.e[n]}</p></div>; };

export function Commande() {
  const { panier, valider } = useBoutique(), aller = useAller(), [env, setEnv] = useState(false), [pas, setPas] = useState(0), client = useRef();
  const f = useFormulaire(['nom', 'email', 'adresse', 'cp', 'ville'], (v) => { client.current = v; setPas(1); window.__lenis?.scrollTo(0); });
  const finir = () => { if (env) return; setEnv(true); setTimeout(() => { valider({ nom: client.current.nom.trim(), ville: client.current.ville.trim() }); aller('/commande/confirmation'); }, 500); };
  if (!panier.length && !env) return <Page><div className="large"><Titre as="h1" className="text-[clamp(42px,6.4vw,92px)]">Votre panier est vide.</Titre><Lien href="/collection" className="btn btn-plein mt-10">Voir la collection</Lien></div></Page>;
  return (
    <Page><div className="large grid gap-14 md:grid-cols-[1.15fr_1fr] md:gap-24">
      <div><Titre key={pas} as="h1" className="text-[clamp(38px,5.4vw,76px)]">{pas ? 'Tout est juste ?' : 'Où l’envoyer ?'}</Titre>
        <div className="mb-10 mt-7 h-[2px] bg-noir/12" role="progressbar" aria-label="Avancement de la commande" aria-valuemin={0} aria-valuemax={2} aria-valuenow={pas + 1}><motion.div className="h-full origin-left bg-champagne" initial={false} animate={{ scaleX: pas ? 1 : 0.5 }} transition={{ duration: 0.8, ease: [0.16, 1, 0.3, 1] }} /></div>
        <form {...f.props} hidden={pas === 1} className="grid gap-3">{f.piege}
          <Champ f={f} n="nom" label="Nom complet" autoComplete="name" /><Champ f={f} n="email" label="E-mail" type="email" inputMode="email" autoComplete="email" /><Champ f={f} n="adresse" label="Adresse" autoComplete="street-address" />
          <div className="grid grid-cols-[130px_1fr] gap-6"><Champ f={f} n="cp" label="Code postal" inputMode="numeric" autoComplete="postal-code" /><Champ f={f} n="ville" label="Ville" autoComplete="address-level2" /></div>
          <button className="btn btn-plein mt-3">Continuer</button></form>
        {pas === 1 && <Fondu><p className="text-[19px]">{client.current.nom}<br />{client.current.adresse}<br />{client.current.cp} {client.current.ville}<br />{client.current.email}</p><button type="button" className="lien trait mt-2" onClick={() => setPas(0)}>Modifier</button>
          <p className="mt-8 border-l-0 bg-champagne/25 p-6">Ici s’arrête la démonstration : aucune carte n’est demandée, rien ne sera débité ni expédié. Votre adresse reste sur cette page et disparaît quand vous la quittez.</p>
          <button type="button" className="btn btn-champagne mt-7 w-full" disabled={env} onClick={finir}>{env ? 'Un instant…' : 'Valider la commande de démonstration'}</button></Fondu>}
      </div>
      <aside aria-label="Votre panier" className="md:sticky md:top-28 md:self-start"><Lignes lignes={panier} fige={pas === 1} /><div className="pt-6"><Totaux panier={panier} /></div></aside>
    </div></Page>
  );
}
export function Confirmation() {
  const c = useBoutique((s) => s.commande);
  if (!c) return <Page><div className="large"><Titre as="h1" className="text-[clamp(42px,6.4vw,92px)]">Aucune commande ici.</Titre><Lien href="/collection" className="btn btn-plein mt-10">Voir la collection</Lien></div></Page>;
  return (
    <Page><div className="large grid gap-14 md:grid-cols-[1fr_1fr] md:items-center md:gap-24">
      <div><Titre as="h1" className="text-[clamp(42px,6.4vw,92px)]">{`Merci, ${c.client.nom.split(' ')[0]}.`}</Titre><Fondu delai={0.3}><p className="mt-6 max-w-[28em] text-[19px]">Votre commande <strong className="font-semibold">{c.numero}</strong> est enregistrée dans cette démonstration. Rien n’a été débité, et aucun colis ne partira vers {c.client.ville}.</p>
        <div className="mt-8"><Lignes lignes={c.lignes} fige /></div><p className="titre flex justify-between pt-5 text-[26px]"><span>Total</span><span>{euros(c.total)}</span></p><Lien href="/" className="btn btn-plein mt-9">Revenir à l’accueil</Lien></Fondu></div>
      <motion.div className="etiq mx-auto aspect-[3/4] w-[min(460px,84vw)]" initial={{ clipPath: 'inset(100% 0% 0% 0%)' }} animate={{ clipPath: 'inset(0% 0% 0% 0%)' }} transition={{ duration: 1.3, ease: [0.77, 0, 0.175, 1], delay: 0.35 }}><img src={image(c.lignes[0].id, 'photo')} alt="" className="h-full w-full object-cover" /></motion.div>
    </div></Page>
  );
}
