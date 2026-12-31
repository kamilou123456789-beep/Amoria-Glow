import { PARFUMS } from '../lib/parfums';
export const dynamic = 'force-static';
const site = process.env.NEXT_PUBLIC_SITE || 'https://orvane.example';
export default function sitemap() { return ['', 'collection/', 'coffret/', 'parfum-ideal/', ...PARFUMS.map((p) => `parfums/${p.id}/`), 'maison/', 'faq/', 'contact/'].map((u) => ({ url: `${site}/${u}` })); }
