// Changer le nom de la maison : MARQUE ici, et le dessin des lettres dans logo.json.
export const MARQUE = 'ORVANE';
export const FORMATS = [30, 50, 100];

// Prix : le 50 ml est le prix de référence (149, 129, 139). Le 30 ml vaut 50 € de moins, le 100 ml 70 € de plus.
const grille = (p) => ({ 30: p - 50, 50: p, 100: p + 70 });

export const PARFUMS = [
  {
    id: 'obsidienne', nom: 'Obsidienne', court: 'Bois fumé, cuir, ambre', famille: 'Boisé ambré',
    prix: grille(149),
    phrase: 'L’éclat noir d’un feu qui veille.',
    texte: 'Le bois fumé s’élève, sec et profond. Le cuir l’enveloppe, souple comme un gant. Puis l’ambre s’installe, lent et doré, et prolonge la nuit.',
    notes: [
      { rang: 'Tête', nom: 'Bois fumé', texte: 'Une braise sous la cendre. Le sillage s’ouvre, sombre et net.', image: 'Un éclat de bois brûlé, traversé par une lumière dorée' },
      { rang: 'Cœur', nom: 'Cuir', texte: 'Une peau souple et chaude, taillée comme un vêtement.', image: 'Un rouleau de cuir cognac' },
      { rang: 'Fond', nom: 'Ambre', texte: 'Une résine dorée qui garde la chaleur contre la peau.', image: 'Des cristaux d’ambre brut' },
    ],
    moment: 'Le soir, au creux du cou ou sur une étoffe de laine.', instant: 'La nuit',
    traits: [0.92, 0.9, 0.86],
    sombre: true, fond: '#171009', eclat: '#e08a2e',
  },
  {
    id: 'solaire', nom: 'Solaire', court: 'Bergamote, fleur d’oranger, musc', famille: 'Floral hespéridé',
    prix: grille(129),
    phrase: 'Midi, sous l’ombre claire d’un oranger.',
    texte: 'La bergamote éclate, vive et lumineuse. La fleur d’oranger s’ouvre, blanche, à peine miellée. Un musc velouté retient la lumière sur la peau.',
    notes: [
      { rang: 'Tête', nom: 'Bergamote', texte: 'Un zeste étincelant, vif comme le premier rayon.', image: 'Une bergamote entière et une autre tranchée' },
      { rang: 'Cœur', nom: 'Fleur d’oranger', texte: 'Un pétale blanc, solaire, d’une douceur miellée.', image: 'Une fleur d’oranger et sa feuille' },
      { rang: 'Fond', nom: 'Musc', texte: 'Un nuage de coton, net et velouté, tout près de la peau.', image: 'Une fleur de coton, pour la douceur du musc' },
    ],
    moment: 'Dès le matin, sur la nuque et les poignets.', instant: 'Midi',
    traits: [0.34, 0.1, 0.52],
    sombre: false, fond: '#EBDCC0', eclat: '#f2c437',
  },
  {
    id: 'brume', nom: 'Brume', court: 'Thé blanc, iris, bois de santal', famille: 'Floral boisé poudré',
    prix: grille(139),
    phrase: 'L’aube, quand le jardin retient son souffle.',
    texte: 'Un thé blanc à peine infusé, clair comme la première heure. L’iris dépose son voile poudré. Le santal, crémeux, referme le tout avec la douceur d’une soie.',
    notes: [
      { rang: 'Tête', nom: 'Thé blanc', texte: 'Une vapeur claire, posée sur la peau comme une rosée.', image: 'Un bourgeon de thé et ses jeunes feuilles perlées d’eau' },
      { rang: 'Cœur', nom: 'Iris', texte: 'La matière la plus précieuse : poudrée, fraîche, infiniment douce.', image: 'Un iris mauve couvert de rosée' },
      { rang: 'Fond', nom: 'Bois de santal', texte: 'Un bois crémeux, enveloppant, qui apaise tout le reste.', image: 'Des copeaux de bois blond' },
    ],
    moment: 'Toute la journée, sur la peau ou une chemise blanche.', instant: 'L’aube',
    traits: [0.3, 0.42, 0.3],
    sombre: true, fond: '#4F5665', eclat: '#cfd6ea',
  },
];
// Le coffret : un article à prix unique, au même titre qu'un parfum dans le panier
export const COFFRET = { id: 'coffret', nom: 'Coffret découverte', court: 'Obsidienne, Solaire et Brume, trois flacons de 10 ml', prix: { coffret: 59 } };
// Repères de la maison pour le comparateur, de 0 à 1 : une impression, pas une mesure
export const TRAITS = [['Frais', 'Chaud'], ['Lumineux', 'Sombre'], ['Intime', 'Présent']];

export const parId = (id) => PARFUMS.find((p) => p.id === id);
export const article = (id) => (id === 'coffret' ? COFFRET : parId(id));
export const contenance = (l) => (l.id === 'coffret' ? 'Trois eaux de parfum, 10 ml chacune' : `Eau de parfum, ${l.format} ml`);
export const euros = (n) => `${n.toLocaleString('fr-FR')} €`;
