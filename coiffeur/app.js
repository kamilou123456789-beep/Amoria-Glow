(() => {
/* ---------- À régler pour le client ---------- */
// h : hauteur de la photo ; c : taille du mot ; hm, tm, cm : hauteur, départ et mot sur téléphone
const COUPES = [
  { id: 'carre', mot: 'carré', nom: 'Le carré net', txt: 'Une ligne droite, au millimètre. Se recoiffe d’un geste.', presta: 'longueur', mur: '#D8C8CB', h: '88vh', c: '40vw', hm: '78vh', tm: '19vh', cm: '41vw', w: 681, ht: 1500, alt: 'Femme de dos, carré court et net, robe argentée' },
  { id: 'long', mot: 'long', nom: 'Le long dégradé', txt: 'On garde la longueur, on enlève le poids. Ça bouge.', presta: 'entretien', mur: '#CFC9C1', h: '90vh', c: '42vw', hm: '62vh', tm: '19vh', cm: '49vw', w: 1015, ht: 1500, alt: 'Longs cheveux châtains lancés dans le mouvement' },
  { id: 'flou', mot: 'flou', nom: 'Le carré flou', txt: 'Des pointes qui rebiquent, sans brushing à refaire le matin.', presta: 'longueur', mur: '#E8E0D4', h: '84vh', c: '48vw', hm: '45vh', tm: '21vh', cm: '55vw', w: 1458, ht: 1392, alt: 'Profil d’une femme, carré court aux pointes souples, robe corail' },
  { id: 'blond', mot: 'blond', nom: 'Le blond posé', txt: 'Un balayage à la main, clair là où le soleil tombe.', presta: 'balayage', mur: '#DDE3E4', h: '86vh', c: '40vw', hm: '49vh', tm: '19vh', cm: '41vw', w: 1440, ht: 1430, alt: 'Femme blonde, cheveux au vent, yeux fermés' }
];
// y : hauteur de la ligne sur la photo, en % ; presta : tarif correspondant
const ARRETS = [
  { id: 'pointes', nom: 'Juste les pointes', y: 93, presta: 'entretien' },
  { id: 'poitrine', nom: 'À la poitrine', y: 80, presta: 'longueur' },
  { id: 'epaules', nom: 'Aux épaules', y: 66, presta: 'longueur' },
  { id: 'menton', nom: 'Au menton', y: 59.5, presta: 'longueur' }
];
const PRESTAS = [
  { id: 'entretien', nom: 'Entretien', min: 45, prix: 48, detail: 'La forme reste, on rafraîchit. Shampoing et séchage compris.', coupe: true },
  { id: 'longueur', nom: 'Changement de longueur', min: 60, prix: 62, detail: 'Pour changer de tête. On décide ensemble au miroir.', coupe: true },
  { id: 'court', nom: 'Coupe courte', min: 30, prix: 36, detail: 'Vos cheveux sont déjà courts, à la tondeuse ou aux ciseaux.' },
  { id: 'brushing', nom: 'Brushing', min: 40, prix: 35, detail: 'Shampoing compris, sans coupe.' },
  { id: 'racines', nom: 'Couleur racines', min: 90, prix: 65, detail: 'Pose, temps de pause, rinçage et séchage.' },
  { id: 'balayage', nom: 'Balayage', min: 150, prix: 130, detail: 'Posé à la main, patine et séchage compris.' }
];
const HORAIRES = { 2: [10, 19], 3: [10, 19], 4: [10, 19], 5: [10, 20], 6: [9, 18] }; // 0 = dimanche
const FERIES = ['1-1', '1-5', '8-5', '14-7', '15-8', '1-11', '11-11', '25-12']; // jours fixes ; ajouter les fermetures du salon

const $ = (s, p = document) => p.querySelector(s), $$ = (s, p = document) => [...p.querySelectorAll(s)];
const borne = (v, a, b) => Math.min(b, Math.max(a, v));
const calme = matchMedia('(prefers-reduced-motion:reduce)');
const duree = m => m < 60 ? `${m} min` : `${Math.floor(m / 60)} h${m % 60 ? ' ' + String(m % 60).padStart(2, '0') : ''}`;
const presta = id => PRESTAS.find(p => p.id === id);
const prix = p => `${duree(p.min)}, ${p.prix} €`;

/* ---------- L'ouverture et le défilé, pilotés par le défilement ---------- */
const OUVERTURE = 1.25, PAS = .75;                 // en écrans
const defile = $('.defile'), scene = $('.scene'), f1 = $('.f1'), f2 = $('.f2'), entree = $('.entree'), corps = $('.corps'), fiche = $('.fiche');
$('.mots').innerHTML = COUPES.map(c => `<span style="--c:${c.c};--cm:${c.cm}">${c.mot}</span>`).join('');
corps.innerHTML = COUPES.map((c, i) => `<img src="images/${c.id}.webp" srcset="images/${c.id}-s.webp ${Math.round(c.w * 840 / c.ht)}w, images/${c.id}.webp ${c.w}w" sizes="${Math.round(c.w / c.ht * 88)}vh" width="${c.w}" height="${c.ht}" style="--h:${c.h};--hm:${c.hm};--tm:${c.tm}" alt="${c.alt}" decoding="async"${i ? ' fetchpriority="low"' : ''}>`).join('');
$('.vignettes').innerHTML = COUPES.map((c, i) => `<button style="--c:${c.mur}" aria-label="${c.nom}" data-i="${i}"><img src="images/${c.id}-s.webp" width="66" height="80" alt=""></button>`).join('');
let n = -1;
function montre(k) {
  if (k === n) return; n = k; const c = COUPES[k];
  for (const l of [$$('.mots span'), $$('img', corps)]) l.forEach((e, i) => { e.style.setProperty('--d', Math.sign(i - k)); e.classList.toggle('on', i === k); i === k ? e.removeAttribute('aria-hidden') : e.setAttribute('aria-hidden', true); });
  scene.style.setProperty('--mur', c.mur);
  $('h2', fiche).textContent = c.nom; $('p', fiche).textContent = c.txt; $('.prix-c').textContent = prix(presta(c.presta));
  $$('.vignettes button').forEach((b, i) => i === k ? b.setAttribute('aria-current', true) : b.removeAttribute('aria-current'));
}
const haut = () => scene.clientHeight;
const lisse = (a, b, x) => { x = borne((x - a) / (b - a), 0, 1); return x * x * (3 - 2 * x); };
let q = 0, but = 0, tourne = false, avant = 0;
function peint() {
  const a = borne(q / 1.05, 0, 1), t = lisse(0, .62, a), s = lisse(.38, 1, a), fini = a >= 1;
  if (calme.matches) { f1.style.transform = f2.style.transform = ''; f1.style.opacity = f2.style.opacity = a < .5 ? 1 : 0; }
  else {                                           // la fente s'ouvre par la gauche, puis les deux morceaux partent
    const o = .22 + t * 13;
    f1.style.transform = `translateY(${-s * 118}%) rotate(${o}deg)`;
    f2.style.transform = `translateY(${s * 112}%) rotate(${-o * .8}deg)`;
    corps.style.transform = fini ? '' : `translateY(${(1 - lisse(.1, 1, a)) * 16}%)`;
  }
  f1.style.visibility = f2.style.visibility = fini ? 'hidden' : '';
  entree.style.opacity = 1 - lisse(0, .22, a); entree.style.visibility = a > .24 ? 'hidden' : '';
  const v = lisse(.72, .98, a); fiche.style.opacity = $('.vignettes').style.opacity = v; fiche.inert = $('.vignettes').inert = v < .5;
  montre(borne(Math.round((q - OUVERTURE) / PAS), 0, COUPES.length - 1));
}
function image(t) {
  const dt = Math.min((t - avant) / 1000, .05); avant = t;
  q += (but - q) * (calme.matches ? 1 : 1 - Math.exp(-dt * 11));
  if (Math.abs(but - q) < .0006) q = but;
  peint();
  if (q !== but) requestAnimationFrame(image); else tourne = false;
}
function suit() {
  but = borne(scrollY / haut(), 0, 4);
  if (!tourne && but !== q) { tourne = true; avant = performance.now(); requestAnimationFrame(image); }
}
addEventListener('scroll', suit, { passive: true }); addEventListener('resize', suit);
const va = k => scrollTo({ top: (OUVERTURE + PAS * borne(k, 0, COUPES.length - 1)) * haut(), behavior: calme.matches ? 'auto' : 'smooth' });
$('.vignettes').addEventListener('click', e => { const b = e.target.closest('button'); if (b) va(+b.dataset.i); });
// glisser sur le côté pour changer de coupe
let x0 = null, y0 = 0;
scene.addEventListener('pointerdown', e => { x0 = q > 1 && !e.target.closest('button') ? e.clientX : null; y0 = e.clientY; });
const finGlisse = e => { if (x0 === null) return; const d = e.clientX - x0; x0 = null; if (Math.abs(d) > 45 && Math.abs(d) > Math.abs(e.clientY - y0) * 1.4) va(n + (d < 0 ? 1 : -1)); };
addEventListener('pointerup', finGlisse); addEventListener('pointercancel', () => x0 = null);
q = but = borne(scrollY / haut(), 0, 4); peint();

/* ---------- Où on s'arrête ---------- */
let arret = 'epaules';
const photo = $('.photo');
$('.ou').insertAdjacentHTML('beforeend', ARRETS.map(a => `<label><input type="radio" name="ou" value="${a.id}" ${a.id === arret ? 'checked' : ''}>${a.nom}</label>`).join(''));
function ligne() {
  const a = ARRETS.find(x => x.id === arret), W = photo.clientWidth, H = photo.clientHeight, ih = Math.max(H, W * 1657 / 1100);
  const pos = parseFloat(getComputedStyle($('img', photo)).objectPosition.split(' ')[1]) / 100;
  const y = borne((H - ih) * pos + ih * a.y / 100, 0, H - 14);     // la photo est recadrée : la ligne suit
  photo.style.setProperty('--y', y + 'px'); photo.style.setProperty('--ty', y + 'px');
  $('#bilan').textContent = prix(presta(a.presta));
}
$('.ou').addEventListener('change', e => { arret = e.target.value; ligne(); });
new ResizeObserver(ligne).observe(photo);

/* ---------- Tarifs ---------- */
$('#prix').innerHTML = PRESTAS.map(p => `<li><button data-rdv="${p.id}"><strong>${p.nom}</strong><small>${p.detail}</small><span>${duree(p.min)}</span><b>${p.prix} €</b></button></li>`).join('');

/* ---------- Rendez-vous ---------- */
const rdv = $('#rdv'), form = $('form', rdv), choix = $('#presta'), merci = $('.merci'), vignette = $('.style');
choix.innerHTML = PRESTAS.map(p => `<option value="${p.id}">${p.nom}, ${prix(p)}</option>`).join('');
$('#ou-rdv').innerHTML = [...ARRETS, { id: '', nom: 'À voir ensemble' }].map(a => `<label><input type="radio" name="fin" value="${a.id}">${a.nom}</label>`).join('');
let style = null;
const fin = v => { $(`[name=fin][value="${v}"]`).checked = true; };
const majOu = () => $('#bloc-ou').hidden = !presta(choix.value).coupe;
$('#ou-rdv').addEventListener('change', e => { const a = ARRETS.find(x => x.id === e.target.value); if (a) { choix.value = a.presta; heures(); } });
choix.addEventListener('change', () => { const a = ARRETS.find(x => x.id === $('[name=fin]:checked').value); if (a && a.presta !== choix.value) fin(''); majOu(); heures(); });
$('button', vignette).addEventListener('click', () => { style = null; vignette.hidden = true; choix.focus(); });
const jours = [];
for (let d = new Date(), i = 1; jours.length < 5; i++) { const j = new Date(d.getFullYear(), d.getMonth(), d.getDate() + i); if (HORAIRES[j.getDay()] && !FERIES.includes(`${j.getDate()}-${j.getMonth() + 1}`)) jours.push(j); }
$('#jours').innerHTML = jours.map((j, i) => `<label><input type="radio" name="jour" value="${i}" ${i ? '' : 'checked'}><span>${j.toLocaleDateString('fr-FR', { weekday: 'short' }).replace('.', '')}<br>${j.getDate()}</span></label>`).join('');
const jourChoisi = () => jours[+$('[name=jour]:checked').value];
function heures() {
  const garde = $('[name=heure]:checked')?.value, [o, f] = HORAIRES[jourChoisi().getDay()], fin = f * 60 - presta(choix.value).min, l = [];
  for (let m = o * 60; m <= fin; m += 90) l.push(`${Math.floor(m / 60)} h${m % 60 ? ' ' + m % 60 : ''}`);
  $('#heures').innerHTML = l.map(h => `<label><input type="radio" name="heure" value="${h}" ${h === garde ? 'checked' : ''}>${h}</label>`).join('');
}
$('#jours').addEventListener('change', heures);
$('#heures').addEventListener('change', () => $('#e-heure').textContent = '');

function ouvre(id, s, ou = '') {
  style = s; vignette.hidden = !s;
  if (s) { $('img', vignette).src = `images/${s.id}-s.webp`; $('p', vignette).textContent = s.nom; }
  choix.value = id || 'entretien'; fin(ou);
  form.hidden = false; merci.hidden = true; majOu(); heures();
  rdv.style.transform = ''; rdv.showModal(); rdv.scrollTop = 0;
}
document.addEventListener('click', ev => {
  const b = ev.target.closest('[data-rdv],[data-coupe],[data-longueur]'); if (!b) return;
  if ('coupe' in b.dataset) ouvre(COUPES[n].presta, COUPES[n]);
  else if ('longueur' in b.dataset) ouvre(ARRETS.find(a => a.id === arret).presta, null, arret);
  else ouvre(b.dataset.rdv, null);
});
$('.fermer').onclick = $('[data-fin]').onclick = () => rdv.close();
rdv.addEventListener('click', ev => {
  if (ev.target !== rdv) return;
  const r = rdv.getBoundingClientRect();
  if (ev.clientX < r.left || ev.clientX > r.right || ev.clientY < r.top || ev.clientY > r.bottom) rdv.close();
});
// sur téléphone, le panneau se tire vers le bas pour se fermer
const poignee = $('.poignee'); let tire = null;
poignee.addEventListener('pointerdown', ev => { poignee.setPointerCapture(ev.pointerId); tire = { y: ev.clientY, d: 0, v: 0, t: ev.timeStamp }; rdv.style.transition = 'none'; });
poignee.addEventListener('pointermove', ev => {
  if (!tire) return; const d = ev.clientY - tire.y, dt = Math.max(1, ev.timeStamp - tire.t);
  tire.v = (d - tire.d) / dt; tire.d = d; tire.t = ev.timeStamp;
  rdv.style.transform = `translateY(${d > 0 ? d : d * .15}px)`;
});
const lacheP = () => { if (!tire) return; const { d, v } = tire; tire = null; rdv.style.transition = ''; rdv.offsetHeight; rdv.style.transform = ''; if (d + v * 180 > 170) rdv.close(); };
poignee.addEventListener('pointerup', lacheP); poignee.addEventListener('pointercancel', lacheP);

const regles = {
  nom: v => v.trim().length < 2 ? 'Écrivez votre prénom et votre nom.' : '',
  mail: v => /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(v.trim()) ? '' : 'Vérifiez l’e-mail, par exemple nom@exemple.fr.'
};
function verifie(id) { const c = $('#' + id), m = regles[id](c.value); $('#e-' + id).textContent = m; c.setAttribute('aria-invalid', !!m); return !m; }
for (const id in regles) $('#' + id).addEventListener('input', () => { if ($('#' + id).getAttribute('aria-invalid') === 'true') verifie(id); });
// en quittant un champ rempli, jamais pendant la frappe ni sur un champ vide
for (const id in regles) $('#' + id).addEventListener('blur', ev => { if (ev.target.value.trim()) verifie(id); });
form.addEventListener('submit', ev => {
  ev.preventDefault();
  const h = $('[name=heure]:checked');
  $('#e-heure').textContent = h ? '' : 'Choisissez une heure.';
  const ok = Object.keys(regles).map(verifie);
  if (!h) return $('#heures input').focus();
  if (ok.includes(false)) return $('[aria-invalid=true]', form).focus();
  if (form.site.value) return;
  const p = presta(choix.value), j = jourChoisi().toLocaleDateString('fr-FR', { weekday: 'long', day: 'numeric', month: 'long' });
  const a = p.coupe && ARRETS.find(x => x.id === $('[name=fin]:checked').value);
  // Vrai site : envoyer ici la demande au salon.
  $('#recap').textContent = `${$('#nom').value.trim()}, ${j} à ${h.value}. ${p.nom}, ${prix(p)}.` + (style ? ` Style : ${style.nom.toLowerCase()}.` : '') + (a ? ` On s’arrête : ${a.nom.toLowerCase()}.` : '');
  form.hidden = true; merci.hidden = false; rdv.scrollTop = 0; merci.focus();
});

// le menu montre la partie affichée
const liens = $$('.barre nav a');
const situe = new IntersectionObserver(l => l.forEach(x => {
  const a = liens.find(m => m.hash === (x.target === defile ? '#coupes' : '#' + x.target.id));
  if (x.isIntersecting) a.setAttribute('aria-current', 'location'); else a.removeAttribute('aria-current');
}), { rootMargin: '-45% 0px -54%' });
[defile, $('#tarifs'), $('#venir')].forEach(s => situe.observe(s));
})();
