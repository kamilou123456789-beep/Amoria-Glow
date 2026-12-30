/** Site entièrement statique : le dossier `out` se dépose tel quel sur Netlify ou Vercel. */
export default { output: 'export', trailingSlash: true, images: { unoptimized: true }, reactStrictMode: false };
