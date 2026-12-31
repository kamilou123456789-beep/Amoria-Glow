'use client';
import { useRef } from 'react';
import { motion, useScroll, useTransform } from 'motion/react';
import { COFFRET, PARFUMS } from '../lib/parfums';
import { fichier } from '../lib/chemin';
import { Titre, Fondu, Lien, Prix, Ajouter } from '../ui/base';

export default function Coffret({ titre = 'Les trois, avant de choisir.', page }) {
  const r = useRef(), { scrollYProgress: v } = useScroll({ target: r, offset: ['start end', 'end start'] }), y = useTransform(v, [0, 1], [44, -44]), s = useTransform(v, [0, 0.55], [0.9, 1]);
  return (
    <section ref={r} id="coffret" className="plein overflow-hidden !bg-[#E9E1D1] py-[clamp(64px,8vw,120px)]" data-article="coffret">
      <div className="large grid items-center gap-9 md:grid-cols-[1.45fr_1fr] md:gap-16">
        <motion.div style={{ y, scale: s }}><img data-flacon src={fichier('images/coffret.webp')} alt="Un coffret noir à filet doré, ouvert sur trois petits flacons : Obsidienne, Solaire et Brume" width="1091" height="614" loading={page ? 'eager' : 'lazy'} decoding="async" className="h-auto w-full" style={{ filter: 'drop-shadow(0 34px 30px rgb(40 30 16 / .34))' }} /></motion.div>
        <div>
          <Titre as={page ? 'h1' : 'h2'} className="text-[clamp(38px,4.6vw,66px)]">{titre}</Titre>
          <Fondu><p className="mt-4 max-w-[27em]">{PARFUMS.map((p) => p.nom).join(', ').replace(/, (\w+)$/, ' et $1')}, en trois flacons de 10 ml, dans l’écrin noir de la maison. Portez chacun une journée entière, puis choisissez le vôtre.</p>
            <div className="mb-5 mt-7 flex items-baseline justify-between gap-4 border-t border-noir/20 pt-5"><span className="titre text-[24px]">{COFFRET.nom}</span><Prix valeur={COFFRET.prix.coffret} className="text-[27px]" /></div>
            <Ajouter id="coffret" format="coffret" className="btn btn-plein w-full" bloc="!block w-full">Ajouter le coffret</Ajouter>
            <Lien href={page ? '/collection' : '/parfum-ideal'} className="lien trait mt-3">{page ? 'Voir les trois parfums' : 'Ou trouver mon parfum en quatre questions'}</Lien></Fondu>
        </div>
      </div>
    </section>
  );
}
