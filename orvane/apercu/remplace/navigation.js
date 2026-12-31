// Aperçu en une seule page : l'adresse est gardée dans le # (ex. #parfums-solaire).
import { useMemo, useSyncExternalStore } from 'react';
const PAGES = ['collection', 'coffret', 'parfum-ideal', 'maison', 'faq', 'contact', 'favoris', 'commande', 'sequences', 'mentions-legales', 'confidentialite', 'cgv'];
export const versHash = (h) => (h.replace(/^\/|\/$/g, '') || 'accueil').replace('parfums/', 'parfums-').replace('commande/confirmation', 'commande-confirmation');
export const versChemin = (h) => { h = h.replace(/^#/, ''); if (!h || h === 'accueil') return '/'; if (h.startsWith('parfums-')) return '/parfums/' + h.slice(8); if (h === 'commande-confirmation') return '/commande/confirmation'; return PAGES.includes(h) ? '/' + h : '/introuvable'; };
let ici = typeof location === 'undefined' ? '/' : versChemin(location.hash);
const abo = (f) => { const g = () => { if (['#contenu'].includes(location.hash)) return; ici = versChemin(location.hash); f(); }; addEventListener('hashchange', g); return () => removeEventListener('hashchange', g); };
export const usePathname = () => useSyncExternalStore(abo, () => ici);
export const useRouter = () => useMemo(() => ({ push: (h) => { location.hash = versHash(h); } }), []);
