// État de la mise en scène. GSAP écrit dedans, la boucle WebGL lit dedans : React n'est jamais re-rendu à chaque image.
// Les positions sont en fraction de la photo (0 à 1). `h` est la hauteur visible : 1 = la photo entière.
export const scene = {
  trio: 0,             // 1 : les trois photos côte à côte ; 0 : une seule
  u: 0.5, v: 0.5, h: 1, // point visé et cadrage
  sx: 0, sy: 0,        // où ce point tombe à l'écran, de -1 à 1
  ry: 0, rx: 0,        // rotation du flacon, en radians
  s: 1,                // taille du flacon seul
  bouchon: 0,          // 0 posé, 1 levé
  foc: 0, note: 0,     // 1 : la caméra va voir la matière de la note (0 tête, 1 cœur, 2 fond)
  flou: 0,             // décor flou
  vg: 0, vd: 0, vb: 0, // fondu sous le texte : à gauche, à droite, en bas
  vl: 0,               // largeur du fondu : 0 la moitié de l'écran, 1 les côtés seulement
  fx: 0.36,            // où tombe la matière quand la caméra va la voir (grand écran)
  zoom: 0, zu: 0.5, zv: 0.5, // loupe : 1 = tout près, au point zu, zv
  sur: -1,             // photo survolée dans l'ouverture
  glis: 0,             // glissé horizontal en cours, de -1 à 1
  vite: 0,             // vitesse du défilement, pour la profondeur
  absent: false,       // le flacon est parti dans son coffret
  ecran: null,         // place du flacon à l'écran, en pixels
  mots: 0, motsFin: 0, // arrivée et départ des lettres ORVANE
  tirer: 0, vit: 0, tenu: false, // rotation au doigt
  px: 0, py: 0,        // pointeur, de -1 à 1
};
export const REPOS = { trio: 0, u: 0.5, v: 0.5, h: 1, sx: 0, sy: 0, ry: 0, rx: 0, s: 1, bouchon: 0, foc: 0, note: 0, flou: 0, vg: 0, vd: 0, vb: 0, vl: 0, fx: 0.36, zoom: 0, sur: -1, glis: 0, motsFin: 0 };
// Où se trouve chaque matière dans la photo : [u, v, hauteur visible]
export const MATIERES = {
  obsidienne: [[0.84, 0.3, 0.42], [0.36, 0.67, 0.34], [0.17, 0.74, 0.34]],
  solaire: [[0.13, 0.67, 0.36], [0.86, 0.68, 0.34], [0.5, 0.8, 0.42]],
  brume: [[0.75, 0.13, 0.46], [0.85, 0.72, 0.38], [0.2, 0.62, 0.4]],
};
// Géométrie relevée sur chaque photo (512 x 1024) : corps et bouchon, pour donner du volume au flacon.
export const GABARIT = {
  obsidienne: { corps: [100.5, 307, 411, 752], bouchon: [171.5, 149, 335.5, 279.5] },
  solaire: { corps: [105.5, 308, 414.5, 749], bouchon: [175, 150.5, 342, 281] },
  brume: { corps: [110.5, 309, 416.5, 751], bouchon: [181, 151.5, 346, 281] },
};
export const DECOUPE = [80, 140, 432, 764]; // zone de la photo couverte par la couche du flacon
