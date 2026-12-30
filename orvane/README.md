# ORVANE

Boutique de démonstration pour une maison de parfum inventée. Réalisée par KAMS Web Digital.
Rien n'est vendu : pas de paiement, pas d'envoi de message, pas de mesure d'audience.

## Lancer

```bash
npm install
npm run dev      # http://localhost:3000
npm run build    # site statique complet dans out/
npm run apercu   # version d'aperçu en une page dans apercu/sortie/
```

## Où changer quoi

| Pour changer | Fichier |
|---|---|
| Noms, prix, formats, notes, textes d'un parfum | `src/lib/parfums.js` |
| Règles du panier et de la livraison | `src/lib/boutique.js` |
| Questions, contact, pages légales, séquences | `src/vues/Pages.jsx` |
| Film de l'accueil (rythme, cadrages) | `src/vues/Accueil.jsx` |
| Couleurs et lettres | `src/app/globals.css` |

Prix fournis : 50 ml. Les prix 30 ml et 100 ml, la livraison à 6 € et sa gratuité dès 100 € sont des exemples.

## Comment les photos bougent

Chaque photo est séparée en quatre couches dans `public/images/` : le décor, son relief, le flacon et le bouchon.
La scène WebGL (`src/scene/`) les replace exactement comme sur la photo, puis ajoute la profondeur, la lumière et le bouchon qui se lève.
Le flacon n'est pas redessiné. Deux choses ne sont pas sur les photos et ont été reconstituées : le vaporisateur doré sous le bouchon et le décor caché derrière le flacon.

Sans WebGL, le site affiche les photos fixes et la boutique marche pareil. Avec « réduire les animations », le film devient une suite d'images calmes.

## Séquences à filmer

La page `/sequences` joue cinq plans sans interface, en plein écran ou en vertical 9:16. Lancer l'enregistrement d'écran, toucher une séquence, toucher l'écran pour arrêter.

## Avant une vraie mise en ligne

- Remplir les champs `[À FOURNIR]` des pages légales et les faire relire.
- Le site est en `noindex` : le retirer dans `src/app/layout.jsx`.
- Brancher un vrai paiement et un vrai envoi de message.
- Vérifier le nom : « Orvane » est déjà utilisé par de petites marques de parfum à l'étranger.
