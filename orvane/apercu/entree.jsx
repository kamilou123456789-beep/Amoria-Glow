import { createRoot } from 'react-dom/client';
import { usePathname } from 'next/navigation';
import Cadre from '../src/ui/Cadre';
import Accueil from '../src/vues/Accueil';
import Produit from '../src/vues/Produit';
import { Collection, Favoris, Commande, Confirmation } from '../src/vues/Boutique';
import { Maison, Faq, Contact, Legal, Sequences, Perdu } from '../src/vues/Pages';
import Quiz from '../src/vues/Quiz';
import { PageCoffret } from '../src/vues/PageCoffret';
import { parId } from '../src/lib/parfums';
const P = { '/': Accueil, '/collection': Collection, '/favoris': Favoris, '/coffret': PageCoffret, '/parfum-ideal': Quiz, '/commande': Commande, '/commande/confirmation': Confirmation, '/maison': Maison, '/faq': Faq, '/contact': Contact, '/sequences': Sequences };
function Page() {
  const c = usePathname(), id = c.startsWith('/parfums/') && c.slice(9), C = P[c];
  if (id && parId(id)) return <Produit key={id} id={id} />;
  if (['/mentions-legales', '/confidentialite', '/cgv'].includes(c)) return <Legal page={c.slice(1)} />;
  return C ? <C key={c} /> : <Perdu />;
}
const demarrer = (d) => { window.__saisie = d?.saisie || null; createRoot(document.getElementById('racine')).render(<Cadre><Page /></Cadre>); };
const hot = window.claude?.hot;
hot?.snapshot?.(() => ({ saisie: window.__saisie || null }));
if (hot?.ready) hot.ready(demarrer); else demarrer(hot?.data);
