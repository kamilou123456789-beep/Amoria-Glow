'use client';
import { useEffect, useMemo, useRef, useState } from 'react';
import { AnimatePresence, motion } from 'motion/react';
import { useBoutique, compte } from '../lib/boutique';
import { PARFUMS, TRAITS, parId, euros } from '../lib/parfums';
import { image, calme } from '../lib/chemin';
import { Titre, Fondu, Lien, Icone, Prix, ChoixFormat, Choix, Ajouter, Favori, useGlisse, useAller } from '../ui/base';
import { Lignes, Totaux } from '../ui/Volets';
import { Pied } from '../ui/Cadre';
import { Glissant } from './Accueil';
import Coffret from './Coffret';

export const Page = ({ children, className = '' }) => <><div className={'plein min-h-[78svh] pb-28 pt-[clamp(120px,14vw,190px)] ' + className}>{children}</div><Pied /></>;

const grand = () => matchMedia('(min-width: 700px) and (min-aspect-ratio: 4/5)').matches;

/* Les trois parfums, toujours visibles : on sait où on est et où sont les autres */
const Trois = ({ n, choisir }) => (
  <div role="group" aria-label="Choisir un parfum" className="grid grid-cols-3 gap-2 md:w-[400px] md:gap-3">{PARFUMS.map((q, i) => (
    <button key={q.id} type="button" aria-pressed={i === n} aria-label={`Voir ${q.nom}`} onClick={() => choisir(i)} className="vignette"><img src={image(q.id, 'mini')} alt="" width="240" height="240" draggable="false" /><span>{q.nom}</span></button>))}</div>
);

export function Collection() {
  const { parfum, choisir: retenir } = useBoutique(), n = PARFUMS.findIndex((q) => q.id === parfum), p = PARFUMS[n], pose = useRef(false), scene = useRef();
  const [format, setFormat] = useState(50), [r, vers] = useGlisse((i) => pose.current && !grand() && retenir(PARFUMS[i].id));
  const choisir = (i) => { i = (i + 3) % 3; grand() ? retenir(PARFUMS[i].id) : vers(i); };
  // on arrive sur le dernier parfum regardé
  useEffect(() => { const t = setTimeout(() => { const e = r.current, c = e?.children[n]; if (c && !grand()) e.scrollLeft = c.offsetLeft + c.offsetWidth / 2 - e.clientWidth / 2; setTimeout(() => { pose.current = true; }, 120); }, 60); return () => clearTimeout(t); }, []);
  // la barre du haut prend le ton du décor tant qu'il passe dessous
  useEffect(() => { const o = new IntersectionObserver(([e]) => useBoutique.setState({ decor: e.isIntersecting }), { rootMargin: '0px 0px -92% 0px' }); o.observe(scene.current); return () => { o.disconnect(); useBoutique.setState({ decor: false }); }; }, []);
  return (
    <Page className="!pb-0 !pt-0">
      <div ref={scene} data-article={p.id} data-sombre={p.sombre ? 1 : 0} className="univers relative isolate overflow-hidden pt-[clamp(88px,8vw,116px)]" style={{ '--fond': p.fond }}>
        <div className="large relative z-10 flex flex-wrap items-end justify-between gap-x-10"><Titre as="h1" className="text-[clamp(42px,5.4vw,80px)]">La collection</Titre><p className="pt-1 md:hidden">Trois parfums, glissez pour changer.</p><Lien href="/parfum-ideal" className="lien trait max-md:!hidden">Trouver mon parfum</Lien></div>
        {/* Chaque flacon est posé dans le décor de sa photo : le décor change avec lui */}
        <div className="relative mt-2 md:mt-0">
          <div aria-hidden="true" className="decors">{PARFUMS.map((q, i) => <motion.div key={q.id} initial={false} animate={{ opacity: i === n ? 1 : 0, scale: i === n ? 1 : 1.07 }} transition={{ duration: 1, ease: [0.22, 1, 0.36, 1] }} style={{ zIndex: i === n ? 1 : 0 }}><img src={image(q.id, 'flou')} alt="" className="flou" /><img src={image(q.id, 'decor')} alt="" fetchPriority={i === n ? 'high' : 'low'} decoding="async" className="net" /></motion.div>)}</div>
          <div ref={r} role="group" aria-label="Les trois parfums" className="glisse relative z-10 px-[21vw] pt-3 max-md:overflow-y-hidden md:!cursor-default md:!overflow-visible md:px-[max(48px,calc(50vw-600px))]">
            {PARFUMS.map((q, i) => { const oui = i === n; return (
              <Lien key={q.id} href={`/parfums/${q.id}`} draggable="false" aria-label={`${q.nom}, ${q.court.toLowerCase()}, ${euros(q.prix[50])} en 50 ml`} onPointerEnter={(e) => e.pointerType === 'mouse' && grand() && retenir(q.id)} onFocus={() => grand() && retenir(q.id)}
                onClick={(e) => { if (!oui) { e.preventDefault(); choisir(i); } }} className={'relative block h-[min(48svh,430px)] w-[58vw] md:h-[min(50svh,540px)] md:w-1/3 ' + (oui ? 'z-10' : '')}>
                <motion.span className="absolute inset-0 block origin-bottom" initial={false} animate={{ scale: oui ? 1 : 0.72, opacity: oui ? 1 : 0.86, y: oui ? 0 : -14 }} transition={{ duration: 0.9, ease: [0.16, 1, 0.3, 1] }}>
                  <span className="pied absolute bottom-[-2.4%] left-1/2 h-[8%] w-[min(100%,330px)] -translate-x-1/2" />
                  <img data-flacon={oui ? '' : undefined} src={image(q.id, 'seul')} alt="" width="460" height="892" draggable="false" fetchPriority={oui ? 'high' : undefined} className="absolute bottom-0 left-1/2 h-[94%] w-auto max-w-none -translate-x-1/2" />
                </motion.span>
              </Lien>); })}
          </div>
          <button type="button" className="rond verre !absolute left-3 top-[52%] z-20 md:!hidden" aria-label="Parfum précédent" onClick={() => choisir(n + 2)}><Icone n="gauche" /></button><button type="button" className="rond verre !absolute right-3 top-[52%] z-20 md:!hidden" aria-label="Parfum suivant" onClick={() => choisir(n + 1)}><Icone n="droite" /></button>
        </div>
        <div className="large relative z-10 grid items-end gap-x-10 gap-y-4 pb-[clamp(40px,5vw,72px)] pt-7 [&>*]:min-w-0 md:grid-cols-[1fr_auto_1fr] md:pt-12">
          <div className="md:order-2"><Trois n={n} choisir={choisir} /></div>
          <div className="flex items-end justify-between gap-4 md:order-1"><div><h2 className="text-[clamp(44px,5vw,74px)]"><Glissant cle={p.id} className="titre nomp">{p.nom}</Glissant></h2><Glissant cle={p.id} d={0.05}>{p.court}</Glissant></div><Favori id={p.id} /></div>
          <div className="flex flex-col gap-4 md:order-3 md:items-end"><div className="ligne-prix flex w-full items-center justify-between gap-3 md:w-auto md:gap-5"><ChoixFormat valeur={format} onChange={setFormat} /><Prix valeur={p.prix[format]} className="text-[27px]" /></div><Ajouter id={p.id} format={format} className="btn btn-plein w-full md:w-[320px]" bloc="max-md:!block" /><div className="flex w-full justify-between md:-mt-2 md:justify-end"><Lien href={`/parfums/${p.id}`} className="lien trait whitespace-nowrap"><span className="max-md:hidden">Entrer dans l’univers {p.nom}</span><span className="md:hidden">L’univers {p.nom}</span></Lien><Lien href="/parfum-ideal" className="lien whitespace-nowrap md:!hidden">Lequel choisir ?</Lien></div></div>
        </div>
      </div>
      <Comparateur />
      <Coffret titre="Ou les trois à la fois." />
    </Page>
  );
}

/* Comparer : deux photos superposées, un curseur au milieu, et les faits en face à face */
function Comparateur() {
  const [d, setD] = useState(['obsidienne', 'solaire']), [x, setX] = useState(50), [format, setFormat] = useState(50), [A, B] = d.map(parId), touche = useRef(false), cadre = useRef();
  const changer = (k, v) => setD((o) => (o[1 - k] === v ? [o[1], o[0]] : k ? [o[0], v] : [v, o[1]]));
  // à la première vue, le curseur bouge seul pour montrer qu'il se déplace
  useEffect(() => {
    let raf = 0; const o = new IntersectionObserver(([e]) => { if (!e.isIntersecting) return; o.disconnect(); if (calme()) return; const t0 = performance.now(); const f = (t) => { const k = (t - t0) / 2400; if (k >= 1 || touche.current) { if (!touche.current) setX(50); return; } setX(50 + Math.sin(k * Math.PI * 2) * 24 * (1 - k * 0.4)); raf = requestAnimationFrame(f); }; raf = requestAnimationFrame(f); }, { threshold: 0.55 });
    o.observe(cadre.current); return () => { o.disconnect(); cancelAnimationFrame(raf); };
  }, []);
  const O = PARFUMS.map((q) => ({ v: q.id, t: q.nom }));
  return (
    <section id="comparer" className="nuit py-[clamp(60px,8vw,120px)]"><div className="large">
      <Titre className="text-[clamp(38px,5vw,72px)]">Côte à côte.</Titre>
      <div className="mt-7 grid gap-8 md:mt-10 md:grid-cols-[1fr_1.12fr] md:gap-16">
        <div ref={cadre} className="etiq relative aspect-[4/5] w-full select-none md:aspect-auto md:min-h-[620px]" style={{ '--c': x + '%' }}>
          {[B, A].map((q, k) => <div key={k} className="absolute inset-0" style={k ? { clipPath: 'inset(0 calc(100% - var(--c)) 0 0)' } : undefined}><AnimatePresence initial={false}><motion.img key={q.id} src={image(q.id, 'photo')} alt={`Flacon ${q.nom}`} loading="lazy" decoding="async" width="1024" height="2048" initial={{ opacity: 0, scale: 1.08 }} animate={{ opacity: 1, scale: 1 }} exit={{ opacity: 0 }} transition={{ duration: 0.7, ease: [0.16, 1, 0.3, 1] }} className="absolute inset-0 h-full w-full object-cover object-[50%_43%]" /></AnimatePresence></div>)}
          <div aria-hidden="true" className="absolute inset-y-0 w-px bg-champagne" style={{ left: 'var(--c)' }}><span className="absolute left-1/2 top-1/2 grid h-[52px] w-[52px] -translate-x-1/2 -translate-y-1/2 place-items-center rounded-full bg-ivoire text-noir shadow-[0_8px_24px_rgb(0_0_0/.35)]"><Icone n="balance" /></span></div>
          <input type="range" min="0" max="100" step="1" value={Math.round(x)} aria-label={`Comparer ${A.nom} et ${B.nom}`} onPointerDown={() => { touche.current = true; }} onKeyDown={() => { touche.current = true; }} onChange={(e) => { touche.current = true; setX(+e.target.value); }} className="curseur absolute inset-0 h-full w-full cursor-ew-resize opacity-0" />
        </div>
        <div className="self-center">
          <div className="grid gap-3 lg:grid-cols-2 lg:gap-5">{[0, 1].map((k) => <Choix key={k} label={k ? 'Parfum de droite' : 'Parfum de gauche'} valeur={d[k]} onChange={(v) => changer(k, v)} options={O} className="!flex text-[15px] [&_button]:flex-1 [&_button]:!px-1" />)}</div>
          <div className="mt-7 grid grid-cols-2 gap-x-5 border-b border-ivoire/20 pb-5">{[A, B].map((q, k) => <div key={k}><p className="titre flex items-center gap-3 text-[clamp(27px,2.8vw,40px)]"><span aria-hidden="true" className={'h-3 w-3 flex-none rounded-full ' + (k ? 'border-2 border-ivoire' : 'bg-champagne')} /><Glissant cle={q.id} className="titre nomp">{q.nom}</Glissant></p><Glissant cle={q.id} d={0.04} className="text-[15px]">{`${q.famille}. ${q.instant}.`}</Glissant></div>)}</div>
          {TRAITS.map(([g, dr], i) => (
            <div key={g} className="flex items-center gap-4 border-b border-ivoire/20 py-[15px]"><span className="w-[74px] flex-none text-[15px]">{g}</span><div className="relative h-px flex-1 bg-ivoire/35">{[B, A].map((q, k) => <motion.span key={k} className={'absolute top-1/2 -ml-[8px] -mt-[8px] h-4 w-4 rounded-full ' + (k ? 'bg-champagne' : 'border-2 border-ivoire bg-noir')} initial={false} animate={{ left: `${q.traits[i] * 100}%` }} transition={{ type: 'spring', stiffness: 120, damping: 18 }} />)}</div><span className="w-[66px] flex-none text-right text-[15px]">{dr}</span></div>))}
          <div className="grid grid-cols-3 gap-2 border-b border-ivoire/20 py-4">{[0, 1, 2].map((i) => <div key={i} className="text-center"><p className="text-[15px] text-ivoire/75">{A.notes[i].rang}</p><div className="mt-1 grid grid-cols-2 items-center gap-1">{[A, B].map((q, k) => <AnimatePresence key={k} mode="popLayout" initial={false}><motion.img key={q.id} src={image(q.id, 'n' + i)} alt="" loading="lazy" className="h-[52px] w-full object-contain md:h-[64px]" initial={{ opacity: 0, scale: 0.6, rotate: -16 }} animate={{ opacity: 1, scale: 1, rotate: 0 }} exit={{ opacity: 0, scale: 0.7 }} transition={{ duration: 0.5, delay: i * 0.05, ease: [0.16, 1, 0.3, 1] }} /></AnimatePresence>)}</div><p className="mt-1 text-[15px] leading-tight">{A.notes[i].nom}<span className="text-ivoire/60"> / </span>{B.notes[i].nom}</p></div>)}</div>
          <div className="mt-5 flex justify-center md:justify-start"><ChoixFormat valeur={format} onChange={setFormat} /></div>
          <div className="mt-5 grid grid-cols-2 gap-5">{[A, B].map((q, k) => <div key={k} data-article={q.id}><Prix valeur={q.prix[format]} className="text-[26px]" /><Ajouter id={q.id} format={format} className={'btn mt-3 w-full !px-3 ' + (k ? 'btn-trait' : 'btn-champagne')} bloc="!block w-full">Ajouter</Ajouter><Lien href={`/parfums/${q.id}`} className="lien trait mt-2 text-[15px]">Voir {q.nom}</Lien></div>)}</div>
        </div>
      </div></div>
    </section>
  );
}

export function Favoris() {
  const favoris = useBoutique((s) => s.favoris), [format, setFormat] = useState(50);
  return (
    <Page><div className="large"><Titre as="h1" className="text-[clamp(42px,6.4vw,92px)]">Vos favoris</Titre>
      {favoris.length ? <><div className="mt-8"><ChoixFormat valeur={format} onChange={setFormat} /></div><ul className="mt-8 border-t border-noir/15">{favoris.map((id) => { const p = parId(id); return (
        <li key={id} data-article={id} className="grid grid-cols-[96px_1fr] items-center gap-x-6 gap-y-4 border-b border-noir/15 py-6 md:grid-cols-[130px_1fr_auto_auto]"><Lien href={`/parfums/${id}`} aria-label={`Voir ${p.nom}`} className="etiq aspect-[3/4]"><img data-flacon src={image(id)} alt="" className="h-full w-full object-cover" /></Lien><div className="flex items-start justify-between"><div><h2 className="titre nomp text-[clamp(30px,3.6vw,52px)]">{p.nom}</h2><p className="text-noir/70">{p.court}</p><p className="mt-1"><Prix valeur={p.prix[format]} /></p></div></div><div className="flex items-center gap-2 max-md:col-span-2"><Ajouter id={id} format={format} className="btn btn-plein max-md:w-full" bloc="max-md:flex-1" /><Favori id={id} /></div></li>); })}</ul></>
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
      <motion.div className="etiq mx-auto aspect-[3/4] w-[min(460px,84vw)]" initial={{ clipPath: 'inset(100% 0% 0% 0%)' }} animate={{ clipPath: 'inset(0% 0% 0% 0%)' }} transition={{ duration: 1.3, ease: [0.77, 0, 0.175, 1], delay: 0.35 }}><img src={image(c.lignes[0].id === 'coffret' ? 'solaire' : c.lignes[0].id, 'photo')} alt="" className="h-full w-full object-cover" /></motion.div>
    </div></Page>
  );
}
