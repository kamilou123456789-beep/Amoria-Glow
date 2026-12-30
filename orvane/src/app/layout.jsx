import './globals.css';
import Cadre from '../ui/Cadre';
// Adresse du site en ligne : à renseigner avant la mise en ligne (variable NEXT_PUBLIC_SITE).
const site = process.env.NEXT_PUBLIC_SITE || 'https://orvane.example';
export const metadata = {
  metadataBase: new URL(site), title: 'ORVANE, maison de parfum',
  description: 'Trois eaux de parfum : Obsidienne, Solaire et Brume, en 30, 50 et 100 ml.',
  openGraph: { siteName: 'ORVANE', locale: 'fr_FR', type: 'website', images: ['/images/partage.jpg'] },
  twitter: { card: 'summary_large_image' }, robots: { index: false, follow: false }, icons: { icon: '/icone.svg', apple: '/icone-180.png' },
};
export const viewport = { themeColor: '#F5F1E9', width: 'device-width', initialScale: 1, viewportFit: 'cover' };
export default function RootLayout({ children }) { return <html lang="fr"><body><noscript><style>{'[style*="opacity:0"],.masque>span{opacity:1!important;transform:none!important}'}</style></noscript><Cadre>{children}</Cadre></body></html>; }
