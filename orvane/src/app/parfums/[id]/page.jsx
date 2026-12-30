import Produit from '../../../vues/Produit';
import { PARFUMS, parId } from '../../../lib/parfums';
export const dynamicParams = false;
export const generateStaticParams = () => PARFUMS.map(({ id }) => ({ id }));
export async function generateMetadata({ params }) { const p = parId((await params).id); return { title: { absolute: `${p.nom}, eau de parfum | ORVANE` }, description: `${p.court}. ${p.phrase} En 30, 50 et 100 ml, dès ${p.prix[30]} €.`, openGraph: { images: [`/images/${p.id}-partage.jpg`] } }; }
export default async function Page({ params }) { return <Produit id={(await params).id} />; }
