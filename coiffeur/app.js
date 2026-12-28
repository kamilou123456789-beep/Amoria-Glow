(() => {
/* ---------- À régler pour le client ---------- */
const TOTAL = 60;            // longueur de la chevelure affichée, en cm
const MAXI = 45;             // au plus, on enlève 45 cm
const REPERES = [[20, 'Menton'], [31, 'Épaules'], [44, 'Omoplates'], [58, 'Taille']];
const PRESTAS = [
  { id: 'entretien', nom: 'Entretien', min: 45, prix: 48, detail: 'Jusqu’à 5 cm. Shampoing, coupe et séchage compris.', coupe: true },
  { id: 'longueur', nom: 'Changement de longueur', min: 60, prix: 62, detail: 'Plus de 5 cm. On prend le temps de la première mèche.', coupe: true },
  { id: 'court', nom: 'Coupe courte', min: 30, prix: 36, detail: 'Vos cheveux sont déjà courts, à la tondeuse ou aux ciseaux.' },
  { id: 'brushing', nom: 'Brushing', min: 40, prix: 35, detail: 'Shampoing compris, sans coupe.' },
  { id: 'racines', nom: 'Couleur racines', min: 90, prix: 65, detail: 'Pose, temps de pause, rinçage et séchage.' },
  { id: 'balayage', nom: 'Balayage', min: 150, prix: 130, detail: 'Posé à la main, patine et séchage compris.' }
];
const COULEURS = [
  ['cuivre', 'Cuivre', 'Lumineux, mais il s’estompe vite. Comptez une patine toutes les 5 à 6 semaines.'],
  ['chatain', 'Châtain', 'Le plus tranquille. Si vous êtes proche de cette base, les racines se fondent.'],
  ['blond', 'Blond', 'Le plus exigeant pour la fibre. En partant du brun, il faut souvent plusieurs séances.'],
  ['noir', 'Noir', 'Une brillance de miroir. Difficile à enlever ensuite, on en parle avant.'],
  ['argent', 'Argent', 'Idéal pour accompagner des cheveux blancs plutôt que les cacher.']
];
const HORAIRES = { 2: [10, 19], 3: [10, 19], 4: [10, 19], 5: [10, 20], 6: [9, 18] }; // 0 = dimanche
const FERIES = ['1-1', '1-5', '8-5', '14-7', '15-8', '1-11', '11-11', '25-12']; // jours fixes ; ajouter les fermetures du salon

const $ = (s, p = document) => p.querySelector(s), $$ = (s, p = document) => [...p.querySelectorAll(s)];
const borne = (v, a, b) => Math.min(b, Math.max(a, v));
const calme = matchMedia('(prefers-reduced-motion:reduce)');
const duree = m => m < 60 ? `${m} min` : `${Math.floor(m / 60)} h${m % 60 ? ' ' + String(m % 60).padStart(2, '0') : ''}`;
const presta = id => PRESTAS.find(p => p.id === id);
const prestaCoupe = cm => presta(cm > 5 ? 'longueur' : 'entretien');

let cm = 0, etape = 0, texture = 'ondules';

/* ---------- Chevelure ---------- */
const scene = $('.scene'), toile = $('#cheveux'), ligne = $('.ligne'), regle = $('.regle'), histoire = $('.histoire');
const petit = matchMedia('(max-width:900px)').matches;
const C = creerCheveux(toile, { nombre: petit ? 4200 : 8500 });
const boite = { cx: 0, l: 0, h: 0, y0: -16 };
const but = { long: 1, meche: 1 };
if (!C) { toile.hidden = true; $('.repli').hidden = false; }
$('.regle').innerHTML = REPERES.map(r => `<span>${r[1]}</span>`).join('');

const yDe = c => boite.y0 + (c / TOTAL) * boite.h * TEXTURES[texture].tasse;

function mesure() {
  const w = scene.clientWidth, h = scene.clientHeight, couche = w <= 1000 && h <= 500, tel = w <= 900 && !couche;
  boite.l = tel ? Math.min(w * .6, 420) : Math.min(w * .35, 620);
  boite.cx = tel ? w * .42 : couche ? w * .74 : w * .685;
  boite.h = tel ? h * .545 : h * .90;
  if (C) {
    C.taille(w, h, Math.min(devicePixelRatio || 1, 2));
    C.etat.boite = [boite.cx, boite.l, boite.h, boite.y0];
    C.etat.ep = tel ? 1.5 : 1.8;
  }
  const bord = boite.cx + boite.l * .54;
  regle.style.left = Math.min(bord + (tel ? 6 : 26), w - 112) + 'px';
  const g = boite.cx - boite.l * .6, d = tel ? w - 14 : Math.min(bord + 250, w - 16);
  ligne.style.left = g + 'px'; ligne.style.width = d - g + 'px';
  poseReperes(); poseLigne(TOTAL - cm); reveille();
}
function poseReperes() { $$('span', regle).forEach((s, i) => s.style.top = yDe(REPERES[i][0]) + 'px'); }
function poseLigne(reste) { ligne.style.transform = `translateY(${yDe(Math.min(reste, TOTAL - 1))}px)`; cacheRepere(reste); }
function cacheRepere(reste) { $$('span', regle).forEach((s, i) => s.style.opacity = Math.abs(yDe(REPERES[i][0]) - yDe(reste)) < 36 ? 0 : 1); }

function coupe(long, meche) {            // longueurs voulues, de 0 à 1
  if (!C) return;
  const e = C.etat;
  if (long < e.long - .002 || meche < e.meche - .002) {
    e.avantLong = Math.max(e.long, long); e.avantMeche = Math.max(e.meche, meche);
    e.long = Math.min(e.long, long); e.meche = Math.min(e.meche, meche);
    e.chute = calme.matches ? 9 : 0;
  }
  but.long = long; but.meche = meche;
  if (calme.matches) { e.long = long; e.meche = meche; }
  reveille();
}

let vu = true, tourne = false, dernier = 0;
function reveille() { if (C && !tourne && vu && !document.hidden) { tourne = true; dernier = performance.now(); requestAnimationFrame(image); } }
const teinteBut = { v: TEINTES.cuivre };
function image(t) {
  const dt = Math.min((t - dernier) / 1000, .05), e = C.etat; dernier = t;
  const suit = (a, b, v) => a + (b - a) * (1 - Math.exp(-v * dt));
  const v = calme.matches ? 1e3 : 7;
  e.long = Math.abs(but.long - e.long) < .001 ? but.long : suit(e.long, but.long, v * .8);
  e.meche = Math.abs(but.meche - e.meche) < .001 ? but.meche : suit(e.meche, but.meche, v * .8);
  const tx = TEXTURES[texture];
  for (const k of ['onde', 'tours', 'tasse']) e[k] = suit(e[k], tx[k], v);
  for (const k in e.teinte) for (let i = 0; i < 3; i++) e.teinte[k][i] = suit(e.teinte[k][i], teinteBut.v[k][i], v);
  if (e.chute < 2) e.chute += dt;
  e.doigt[2] = suit(e.doigt[2], 0, 4);
  if (!calme.matches) e.temps += dt;
  C.dessine();
  if (vu && !document.hidden && !(calme.matches && t > finCalme)) requestAnimationFrame(image); else tourne = false;
}
let finCalme = 0;
calme.addEventListener('change', reveille);
const relance = () => { finCalme = performance.now() + 400; reveille(); };
document.addEventListener('visibilitychange', relance);
new IntersectionObserver(([x]) => { vu = x.isIntersecting; relance(); }).observe(scene);

// la main qui passe dans les cheveux
let px = null;
scene.addEventListener('pointermove', ev => {
  if (!C || calme.matches) return;
  const y = ev.clientY - scene.getBoundingClientRect().top, d = C.etat.doigt;
  if (px !== null) d[2] = borne(d[2] + (ev.clientX - px) * .35, -70, 70);
  px = ev.clientX; d[0] = ev.clientX; d[1] = y;
});
scene.addEventListener('pointerleave', () => px = null);

/* ---------- La ligne de coupe ---------- */
function dit(n) { return n === 0 ? 'Tirez pour couper' : `−\u202F${n} cm`; }
function ou(n) {
  const reste = TOTAL - n;
  if (reste >= 56) return 'à la taille'; if (reste >= 49) return 'sous les omoplates'; if (reste >= 40) return 'aux omoplates';
  if (reste >= 34) return 'sous les épaules'; if (reste >= 28) return 'aux épaules'; if (reste >= 23) return 'au-dessus des épaules'; return 'au menton';
}
function affiche(n) {
  $('.prise span').textContent = dit(n);
  ligne.setAttribute('aria-valuenow', n);
  ligne.setAttribute('aria-valuetext', n ? `${n} centimètre${n > 1 ? 's' : ''} en moins, ${ou(n)}` : '0 centimètre');
  const p = prestaCoupe(n);
  $('#bilan').innerHTML = `<b>${n ? `${n} cm en moins, ${ou(n)}` : 'Juste les pointes\u00A0?'}</b><span>${duree(p.min)}, ${p.prix} €</span>`;
}
function choisit(n, coupeVraiment = true) {
  cm = borne(Math.round(n), 0, MAXI);
  affiche(cm); poseLigne(TOTAL - cm);
  if (C) C.etat.apercu = 1e5;
  if (coupeVraiment && etape === 0) { const l = cm ? 1 - cm / TOTAL : 1; coupe(l, l); }
  relance();
}
let prise = null;
ligne.addEventListener('pointerdown', ev => {
  if (ev.button) return;
  ligne.setPointerCapture(ev.pointerId);
  const y = ev.clientY - scene.getBoundingClientRect().top;
  prise = { decale: y - yDe(Math.min(TOTAL - cm, TOTAL - 1)), n: cm };
});
ligne.addEventListener('pointermove', ev => {
  if (!prise) return;
  const y = ev.clientY - scene.getBoundingClientRect().top - prise.decale;
  let reste = (y - boite.y0) / (boite.h * TEXTURES[texture].tasse) * TOTAL;
  const bas = TOTAL - 1, haut = TOTAL - MAXI;           // au bout, ça résiste
  const vuReste = reste > bas ? bas + (reste - bas) * .2 : reste < haut ? haut - (haut - reste) * .2 : reste;
  ligne.style.transform = `translateY(${yDe(vuReste)}px)`;
  prise.n = reste >= bas - .4 ? 0 : borne(Math.round(TOTAL - reste), 0, MAXI);
  affiche(prise.n); cacheRepere(vuReste);
  if (C) { C.etat.apercu = yDe(vuReste); const l = prise.n ? 1 - prise.n / TOTAL : 1; if (l > but.long) coupe(l, l); }
  relance();
});
const lache = () => { if (prise) { const n = prise.n; prise = null; choisit(n); } };
ligne.addEventListener('pointerup', lache); ligne.addEventListener('pointercancel', lache);
// sans glisser : toucher les cheveux à la bonne hauteur
const surCheveux = ev => etape === 0 && Math.abs(ev.clientX - boite.cx) < boite.l * .56;
toile.addEventListener('pointermove', ev => toile.classList.toggle('touche', surCheveux(ev)));
toile.addEventListener('click', ev => {
  if (!surCheveux(ev)) return;
  const y = ev.clientY - scene.getBoundingClientRect().top;
  choisit(TOTAL - (y - boite.y0) / (boite.h * TEXTURES[texture].tasse) * TOTAL);
});
ligne.addEventListener('keydown', ev => {
  const pas = { ArrowUp: 1, ArrowRight: 1, ArrowDown: -1, ArrowLeft: -1, PageUp: 5, PageDown: -5 }[ev.key];
  if (pas) choisit(cm + pas); else if (ev.key === 'Home') choisit(0); else if (ev.key === 'End') choisit(MAXI); else return;
  ev.preventDefault();
});
$$('[name=tx]').forEach((r, i) => {
  const met = () => { texture = r.value; $('.textures').style.setProperty('--n', i); poseReperes(); poseLigne(TOTAL - cm); relance(); };
  r.addEventListener('change', met); if (r.checked) met();
});

/* ---------- L'histoire au défilement ---------- */
const volets = $$('.volet');
function defile() {
  const r = histoire.getBoundingClientRect(), course = r.height - innerHeight;
  const p = borne(-r.top / course, 0, 1), n = p < .14 ? 0 : p < .42 ? 1 : p < .70 ? 2 : 3;
  if (n === etape) return;
  etape = n;
  volets.forEach((v, i) => { v.classList.toggle('actif', i === n); v.classList.toggle('avant', i < n); });
  regle.classList.toggle('cache', n > 0);
  const voulu = cm || 6, l = 1 - voulu / TOTAL;
  ligne.hidden = n > 1; ligne.style.pointerEvents = n ? 'none' : ''; ligne.tabIndex = n ? -1 : 0;
  if (C) C.etat.apercu = n === 1 ? yDe(TOTAL - voulu) : 1e5;
  $('.prise span').textContent = dit(n ? voulu : cm); poseLigne(TOTAL - (n ? voulu : cm));
  if (n === 0) { const m = cm ? 1 - cm / TOTAL : 1; coupe(m, m); }
  if (n === 1) coupe(1, 1);
  if (n === 2) coupe(1, l);
  if (n === 3) coupe(l, l);
  relance();
}
addEventListener('scroll', defile, { passive: true });
// en descendant, le deuxième doigt rejoint le premier
const accueil = $('.accueil');
addEventListener('scroll', () => { if (!calme.matches && scrollY < innerHeight * 1.2) accueil.style.setProperty('--p', borne(scrollY / innerHeight * 1.6, 0, 1).toFixed(3)); }, { passive: true });
let large = 0;
addEventListener('resize', () => { if (innerWidth !== large || !petit) { large = innerWidth; mesure(); relance(); } });

/* ---------- Tarifs et teintes ---------- */
$('#prix').innerHTML = PRESTAS.map(p => `<li><button data-rdv="${p.id}"><strong>${p.nom}</strong><span>${duree(p.min)}</span><b>${p.prix} €</b><small>${p.detail}</small></button></li>`).join('');
$('#bandes').innerHTML = COULEURS.map(([id, nom, txt], i) => `<button data-teinte="${id}" aria-pressed="${!i}"><img src="images/${id}.webp" width="1100" height="900" loading="lazy" alt=""><div><strong>${nom}</strong><span>${txt}</span></div></button>`).join('');
$('#bandes').addEventListener('click', ev => {
  const b = ev.target.closest('button'); if (!b) return;
  $$('#bandes button').forEach(x => x.setAttribute('aria-pressed', x === b));
  teinteBut.v = TEINTES[b.dataset.teinte]; relance();
});

/* ---------- Rendez-vous ---------- */
const rdv = $('#rdv'), form = $('form', rdv), choix = $('#presta'), merci = $('.merci');
choix.innerHTML = PRESTAS.map(p => `<option value="${p.id}">${p.nom}, ${duree(p.min)}, ${p.prix} €</option>`).join('');
let cmRdv = 0;
function majCm() {
  const p = presta(choix.value);
  $('#bloc-cm').hidden = !p.coupe;
  $('#cm-rdv').textContent = cmRdv ? `${cmRdv} cm` : 'À voir ensemble';
}
choix.addEventListener('change', () => {
  if (choix.value === 'longueur' && cmRdv <= 5) cmRdv = 6;
  if (choix.value === 'entretien' && cmRdv > 5) cmRdv = 5;
  majCm(); heures();
});
$('.cm').addEventListener('click', ev => {
  const b = ev.target.closest('button'); if (!b) return;
  cmRdv = borne(cmRdv + +b.dataset.pas, 0, MAXI); choix.value = prestaCoupe(cmRdv).id; majCm(); heures();
});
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

function ouvre(id) {
  cmRdv = cm;
  choix.value = id || prestaCoupe(cm).id;
  if (id === 'longueur' && cmRdv <= 5) cmRdv = 6;
  if (id === 'entretien' && cmRdv > 5) cmRdv = 5;
  form.hidden = false; merci.hidden = true; majCm(); heures();
  rdv.style.transform = ''; rdv.showModal(); rdv.scrollTop = 0;
}
document.addEventListener('click', ev => { const b = ev.target.closest('[data-rdv]'); if (b) ouvre(b.dataset.rdv); });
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
  // Vrai site : envoyer ici la demande au salon.
  $('#recap').textContent = `${$('#nom').value.trim()}, ${j} à ${h.value}. ${p.nom}, ${duree(p.min)}, ${p.prix} €.` + (p.coupe && cmRdv ? ` À couper : ${cmRdv} cm, pas plus.` : '');
  form.hidden = true; merci.hidden = false; rdv.scrollTop = 0; merci.focus();
});

// le menu montre la partie affichée
const liens = $$('.barre nav a');
const situe = new IntersectionObserver(l => l.forEach(x => {
  const a = liens.find(n => n.hash === '#' + x.target.id);
  if (x.isIntersecting) a.setAttribute('aria-current', 'location'); else a.removeAttribute('aria-current');
}), { rootMargin: '-45% 0px -54%' });
liens.forEach(a => situe.observe($(a.hash)));

mesure(); defile(); relance();
document.fonts?.ready.then(relance);
})();
