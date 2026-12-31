// Fabrique une version en une page (dossier apercu/sortie), à partir des mêmes sources que le site Next.
import { build } from 'esbuild';
import { execSync } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
const S = 'apercu/sortie'; fs.rmSync(S, { recursive: true, force: true }); fs.mkdirSync(S + '/images', { recursive: true });
const r = (n) => path.resolve('apercu/remplace', n);
await build({ entryPoints: { app: 'apercu/entree.jsx' }, bundle: true, minify: true, format: 'esm', splitting: true, outdir: S, chunkNames: 'm-[hash]', jsx: 'automatic', target: 'es2022',
  alias: { 'next/link': r('link.jsx'), 'next/navigation': r('navigation.js'), 'next/dynamic': r('dynamic.jsx') },
  define: { 'process.env.NODE_ENV': '"production"', 'process.env.NEXT_PUBLIC_BASE': '"./"' } });
execSync(`npx @tailwindcss/cli -i src/app/globals.css -o ${S}/brut.css --minify`, { stdio: 'pipe' });
await build({ entryPoints: [S + '/brut.css'], bundle: true, minify: true, outfile: S + '/app.css', loader: { '.woff2': 'file', '.woff': 'empty' }, assetNames: '[name]',
  plugins: [{ name: 'polices', setup(b) { b.onResolve({ filter: /^\.\/files\// }, (a) => { const f = path.basename(a.path), d = f.startsWith('hanken') ? '@fontsource-variable/hanken-grotesk' : '@fontsource/cormorant-garamond'; return f.endsWith('woff2') && /-latin-(wght|\d)/.test(f) ? { path: path.resolve('node_modules', d, 'files', f) } : { path: a.path, external: true }; }); } }] });
fs.rmSync(S + '/brut.css');
for (const f of fs.readdirSync('public/images')) if (f.endsWith('.webp')) fs.copyFileSync('public/images/' + f, `${S}/images/${f}`);
fs.writeFileSync(S + '/index.html', `<!DOCTYPE html>
<html lang="fr"><head><meta charset="utf-8"><title>ORVANE, maison de parfum</title>
<meta name="claude:search" content="Site de démonstration ORVANE par KAMS Web Digital : maison de parfum fictive, trois flacons photographiés qui prennent vie au défilement (profondeur, lumière, bouchon qui se lève), collection Obsidienne, Solaire, Brume, fiches en trois colonnes, comparateur, questionnaire olfactif, coffret découverte, animation du coffret à l’ajout au panier, favoris et commande de démonstration.">
<meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover"><meta name="robots" content="noindex"><link rel="stylesheet" href="app.css"></head>
<body><div id="racine"><p style="display:grid;place-items:center;height:90vh;font:500 34px 'Cormorant Garamond',serif;letter-spacing:.16em">ORVANE</p></div><script type="module" src="app.js"></script></body></html>`);
console.log(fs.readdirSync(S).map((f) => f + ' ' + (fs.statSync(S + '/' + f).size >> 10) + ' ko').join('\n'));
