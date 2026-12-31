'use client';
import Coffret from './Coffret';
import { Ailleurs } from './Produit';
import { Pied } from '../ui/Cadre';
export function PageCoffret() { return <><div className="[&>section]:!pt-[clamp(110px,12vw,170px)]"><Coffret page titre="Trois parfums, un écrin." /></div><Ailleurs sauf="aucun" /><Pied /></>; }
