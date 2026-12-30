// Dans l'aperçu en une page, les fichiers sont à côté de la page et non à la racine.
export const fichier = (f) => (process.env.NEXT_PUBLIC_BASE || '/') + f;
export const image = (parfum, vue = 'face') => fichier(`images/${parfum}-${vue}.webp`);
export const calme = () => typeof matchMedia !== 'undefined' && matchMedia('(prefers-reduced-motion: reduce)').matches;
