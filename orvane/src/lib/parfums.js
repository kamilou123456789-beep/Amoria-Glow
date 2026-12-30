// Changer le nom de la maison : MARQUE ici, et le dessin des lettres dans logo.json.
export const MARQUE = 'ORVANE';
export const FORMATS = [30, 50, 100];

export const PARFUMS = [
  {
    id: 'obsidienne', nom: 'Obsidienne', court: 'Bois fumé, cuir, ambre',
    prix: { 30: 99, 50: 149, 100: 219 },
    phrase: 'La nuit, quand le feu vient de s’éteindre.',
    texte: 'Un bois qui a brûlé, un cuir resté près de l’âtre, puis l’ambre, longtemps après.',
    notes: [
      { rang: 'Tête', nom: 'Bois fumé', texte: 'Sec et sombre. Il ouvre, puis il s’efface.' },
      { rang: 'Cœur', nom: 'Cuir', texte: 'Souple, un peu animal, chaud contre la peau.' },
      { rang: 'Fond', nom: 'Ambre', texte: 'Résineux et doux. C’est lui qui reste.' },
    ],
    moment: 'Le soir, sur une laine ou dans le cou.',
    sombre: true, fond: '#171009', eclat: '#e08a2e',
  },
  {
    id: 'solaire', nom: 'Solaire', court: 'Bergamote, fleur d’oranger, musc',
    prix: { 30: 85, 50: 129, 100: 189 },
    phrase: 'Un mur blanc à midi, et l’ombre d’un oranger.',
    texte: 'Le zeste d’abord, la fleur ensuite, puis un musc propre, comme un drap séché dehors.',
    notes: [
      { rang: 'Tête', nom: 'Bergamote', texte: 'Un zeste vif, presque amer. Il réveille.' },
      { rang: 'Cœur', nom: 'Fleur d’oranger', texte: 'Blanche et miellée, cueillie au matin.' },
      { rang: 'Fond', nom: 'Musc', texte: 'Doux et net. L’odeur d’une peau au soleil.' },
    ],
    moment: 'Le matin, sur la nuque et les poignets.',
    sombre: false, fond: '#EBDCC0', eclat: '#f2c437',
  },
  {
    id: 'brume', nom: 'Brume', court: 'Thé blanc, iris, bois de santal',
    prix: { 30: 92, 50: 139, 100: 199 },
    phrase: 'Un jardin à l’aube, avant que quelqu’un parle.',
    texte: 'La vapeur d’un thé, la poudre de l’iris, et le santal, lisse comme une rampe usée.',
    notes: [
      { rang: 'Tête', nom: 'Thé blanc', texte: 'Clair, à peine infusé. Une vapeur.' },
      { rang: 'Cœur', nom: 'Iris', texte: 'Poudré et frais, avec un goût de racine.' },
      { rang: 'Fond', nom: 'Bois de santal', texte: 'Crémeux et calme. Il tient tout le reste.' },
    ],
    moment: 'Toute la journée, sur une chemise.',
    sombre: true, fond: '#4F5665', eclat: '#cfd6ea',
  },
];
export const parId = (id) => PARFUMS.find((p) => p.id === id);
export const euros = (n) => `${n.toLocaleString('fr-FR')} €`;
