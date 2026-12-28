{
const $ = (s, p = document) => p.querySelector(s), $$ = (s, p = document) => [...p.querySelectorAll(s)];
// h : hauteur de la photo ; c : taille du mot ; hm, cm, xm : sur téléphone
const COUPES = [
  { id: 'carre', mot: 'carré', nom: 'Le carré net', txt: 'Une ligne droite, au millimètre. Se recoiffe d’un geste.', prix: '1 h, 62 €', mur: '#D8C8CB', h: '88vh', c: '40vw', hm: '78vh', tm: '19vh', cm: '41vw', w: 681, ht: 1500, alt: 'Femme de dos, carré court et net, robe argentée' },
  { id: 'long', mot: 'long', nom: 'Le long dégradé', txt: 'On garde la longueur, on enlève le poids. Ça bouge.', prix: '1 h, 62 €', mur: '#CFC9C1', h: '90vh', c: '42vw', hm: '62vh', tm: '19vh', cm: '49vw', w: 1015, ht: 1500, alt: 'Longs cheveux châtains lancés dans le mouvement' },
  { id: 'flou', mot: 'flou', nom: 'Le carré flou', txt: 'Des pointes qui rebiquent, sans brushing à refaire le matin.', prix: '1 h, 62 €', mur: '#E8E0D4', h: '84vh', c: '48vw', hm: '45vh', tm: '21vh', cm: '55vw', w: 1481, ht: 1392, alt: 'Profil d’une femme, carré court aux pointes souples, robe corail' },
  { id: 'blond', mot: 'blond', nom: 'Le blond posé', txt: 'Un balayage à la main, clair là où le soleil tombe.', prix: '2 h 30, 130 €', mur: '#DDE3E4', h: '86vh', c: '40vw', hm: '49vh', tm: '19vh', cm: '41vw', w: 1440, ht: 1430, alt: 'Femme blonde, cheveux au vent, yeux fermés' }
];
const defile = $('#defile');
$('.mots').innerHTML = COUPES.map(c => `<span style="--c:${c.c};--cm:${c.cm}">${c.mot}</span>`).join('');
$('.corps').innerHTML = COUPES.map(c => `<img src="images/${c.id}.webp" width="${c.w}" height="${c.ht}" style="--h:${c.h};--hm:${c.hm};--tm:${c.tm}" alt="${c.alt}">`).join('');
$('.vignettes').innerHTML = COUPES.map((c, i) => `<button style="--c:${c.mur}" aria-label="${c.nom}" data-i="${i}"><img src="images/${c.id}.webp" alt=""></button>`).join('');
let n = 0;
function coupe(k) {
  k = (k + COUPES.length) % COUPES.length; n = k; const c = COUPES[k];
  for (const l of [$$('.mots span'), $$('.corps img')]) l.forEach((e, i) => { e.style.setProperty('--d', Math.sign(i - k)); e.classList.toggle('on', i === k); e.toggleAttribute('aria-hidden', i !== k); });
  defile.style.setProperty('--mur', c.mur);
  $('h1', defile).textContent = c.nom; $('.fiche p').textContent = c.txt; $('.prix').textContent = c.prix;
  $$('.vignettes button').forEach((b, i) => b.setAttribute('aria-pressed', i === k));
}
$('.vignettes').addEventListener('click', e => { const b = e.target.closest('button'); if (b) coupe(+b.dataset.i); });
let x0 = null;
defile.addEventListener('pointerdown', e => x0 = e.target.closest('button') ? null : e.clientX);
addEventListener('pointerup', e => { if (x0 !== null && Math.abs(e.clientX - x0) > 45) coupe(n + (e.clientX < x0 ? 1 : -1)); x0 = null; });
coupe(0);

/* Nuit : l'heure choisie règle la lumière */
const nuit = $('#nuit'), h = $('#h');
function heure() {
  const v = +h.value; nuit.style.setProperty('--s', ((v - 10) / 11).toFixed(2));
  $('#hh').textContent = `${v} h`; h.setAttribute('aria-valuetext', `${v} heures`); $('.heure .plein').textContent = `Réserver à ${v} h`;
  $('h1', nuit).textContent = v < 13 ? 'Le matin vous va bien.' : v < 18 ? 'Le jour vous va bien.' : 'Le soir vous va bien.';
}
h.addEventListener('input', heure); heure();
nuit.addEventListener('pointermove', e => { if (e.pointerType === 'mouse') { nuit.style.setProperty('--px', e.clientX / innerWidth * 100 + '%'); nuit.style.setProperty('--py', e.clientY / innerHeight * 100 + '%'); } });

/* Ticket : numéro d'exemple */
let num = 27;
$('.prendre').addEventListener('click', e => {
  const p = $('.papier'); p.classList.remove('sort');
  p.innerHTML = `<span>Deux Doigts</span><strong>A${num++}</strong><span>3 personnes avant vous,<br>environ 45 min.</span><small>Exemple&nbsp;: aucune vraie file d’attente.</small>`;
  p.offsetHeight; p.classList.add('sort'); $('.borne').classList.add('pris'); e.target.textContent = 'Reprendre un ticket';
});

/* Sélecteur */
function vue(v) {
  document.body.dataset.vue = v; $$('article').forEach(a => a.hidden = a.id !== v);
  $$('.choix button').forEach((b, i) => { const o = b.dataset.v === v; b.setAttribute('aria-pressed', o); if (o) $('.choix').style.setProperty('--n', i); });
}
$('.choix').addEventListener('click', e => { const b = e.target.closest('button'); if (b) { vue(b.dataset.v); history.replaceState(null, '', '#' + b.dataset.v); } });
const lien = () => { const v = location.hash.slice(1); if (['defile', 'nuit', 'ticket'].includes(v)) vue(v); };
addEventListener('hashchange', lien); lien();
addEventListener('keydown', e => { if (document.body.dataset.vue === 'defile' && /^Arrow(Left|Right)$/.test(e.key)) coupe(n + (e.key === 'ArrowRight' ? 1 : -1)); });
let t; document.addEventListener('click', e => { if (!e.target.closest('[data-demo]')) return; const i = $('.info'); i.textContent = 'Maquette : la réservation sera branchée sur l’ambiance que tu choisis.'; i.classList.add('on'); clearTimeout(t); t = setTimeout(() => i.classList.remove('on'), 2600); });
}
