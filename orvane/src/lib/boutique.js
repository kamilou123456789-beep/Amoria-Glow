'use client';
import { create } from 'zustand';
import { persist, createJSONStorage } from 'zustand/middleware';
import { article } from './parfums';

// Rien n'est écrit avant d'avoir relu ce qui était enregistré, sinon le panier serait effacé au chargement.
let relu = false;
const memoire = createJSONStorage(() => ({
  getItem: (k) => { try { return localStorage.getItem(k); } catch { return null; } },
  setItem: (k, v) => { if (relu) try { localStorage.setItem(k, v); } catch {} },
  removeItem: (k) => { try { localStorage.removeItem(k); } catch {} },
}));

export const useBoutique = create(persist((set, get) => ({
  panier: [], favoris: [], commande: null, allege: false,
  signature: true,        // le flacon rejoint son coffret à l'ajout au panier
  quiz: [],               // réponses au questionnaire olfactif
  parfum: 'solaire',
  panneau: null,          // 'panier' | 'recherche' | 'menu' | null
  pret: false,            // la 3D a dessiné sa première image
  sans3d: false,          // WebGL absent
  fige: false,            // la 3D s'arrête un instant pendant l'animation du coffret
  decor: false,           // le décor de la collection passe sous la barre du haut
  tournage: false,        // séquences : l'interface disparaît
  ouvrir: (panneau) => set({ panneau }),
  fermer: () => set({ panneau: null }),
  choisir: (parfum) => set({ parfum }),
  ajouter: (id, format, q = 1) => set(({ panier }) => {
    const i = panier.findIndex((l) => l.id === id && l.format === format);
    return { panier: i < 0 ? [...panier, { id, format, q }] : panier.map((l, j) => (j === i ? { ...l, q: Math.min(9, l.q + q) } : l)) };
  }),
  quantite: (id, format, q) => set(({ panier }) => ({ panier: panier.flatMap((l) => (l.id === id && l.format === format ? (q > 0 ? [{ ...l, q: Math.min(9, q) }] : []) : [l])) })),
  favori: (id) => set(({ favoris }) => ({ favoris: favoris.includes(id) ? favoris.filter((f) => f !== id) : [...favoris, id] })),
  valider: (client) => {
    const { panier } = get();
    set({ commande: { numero: 'DEMO-' + Math.random().toString(36).slice(2, 7).toUpperCase(), lignes: panier, client, total: compte(panier).total }, panier: [] });
  },
}), {
  name: 'orvane', version: 1, skipHydration: true, storage: memoire, onRehydrateStorage: () => () => { relu = true; },
  partialize: ({ panier, favoris, commande, allege, signature, quiz }) => ({ panier, favoris, commande, allege, signature, quiz }),
}));

export const FRANCO = 100, PORT = 6;
export function compte(panier) {
  const articles = panier.reduce((s, l) => s + l.q, 0);
  const sous = panier.reduce((s, l) => s + l.q * article(l.id).prix[l.format], 0);
  const port = !articles || sous >= FRANCO ? 0 : PORT;
  return { articles, sous, port, total: sous + port };
}
