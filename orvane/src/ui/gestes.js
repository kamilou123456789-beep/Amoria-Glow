import { useEffect, useRef, useState } from 'react';
import { scene } from '../lib/scene';
import { PARFUMS } from '../lib/parfums';
import { useBoutique } from '../lib/boutique';

/* Changer de parfum en glissant le doigt : la photo voisine s'ouvre sous le doigt, puis se cale */
export function useBalayer(ref, onTouche) {
  const toc = useRef(onTouche); toc.current = onTouche;
  useEffect(() => {
    const el = ref.current; if (!el) return;
    let x = null, y = 0, t = 0, sens = 0, id, clic = false;
    const rang = () => PARFUMS.findIndex((p) => p.id === useBoutique.getState().parfum);
    const dn = (e) => { if (e.target.closest('a,button') || (e.pointerType === 'mouse' && e.button)) return; x = e.clientX; y = e.clientY; t = e.timeStamp; sens = 0; id = e.pointerId; clic = true; };
    const mv = (e) => {
      if (x === null || e.pointerId !== id) return; const dx = e.clientX - x, dy = e.clientY - y;
      if (!sens) { if (Math.hypot(dx, dy) < 9) return; clic = false; sens = Math.abs(dx) > Math.abs(dy) ? 1 : -1; if (sens < 0) { x = null; return; } }
      const i = rang(), mur = (dx < 0 && i === PARFUMS.length - 1) || (dx > 0 && i === 0), f = dx / innerWidth;
      scene.glis = mur ? 0 : Math.max(-1, Math.min(1, f)); scene.tirer = mur ? f * 0.9 : f * 0.35;
    };
    const up = (e) => {
      if (x === null) return; const dx = e.clientX - x, v = dx / Math.max(1, e.timeStamp - t), i = rang(); x = null; scene.glis = 0;
      if (clic) { if (e.type === 'pointerup') toc.current?.(e); return; }
      const n = i - Math.sign(dx); if ((Math.abs(dx) > innerWidth * 0.22 || Math.abs(v) > 0.45) && PARFUMS[n]) useBoutique.getState().choisir(PARFUMS[n].id);
    };
    el.addEventListener('pointerdown', dn); addEventListener('pointermove', mv); addEventListener('pointerup', up); addEventListener('pointercancel', up);
    return () => { scene.glis = 0; el.removeEventListener('pointerdown', dn); removeEventListener('pointermove', mv); removeEventListener('pointerup', up); removeEventListener('pointercancel', up); };
  }, []);
}

/* Loupe : un toucher approche le point visé, la souris ou le doigt promène la vue, un second toucher ressort */
export function useLoupe(ref) {
  const [oui, setOui] = useState(false), etat = useRef(false);
  const mettre = (v, px, py) => {
    const e = scene.ecran; if (v && !e) return;
    if (v) { const u = px === undefined ? 0.5 : e.u + (px - e.cx) / e.e, w = py === undefined ? 0.5 : e.v + (py - e.cy) / (e.e * 2); scene.zu = Math.min(0.86, Math.max(0.14, u)); scene.zv = Math.min(0.74, Math.max(0.16, w)); }
    scene.zoom = v ? 1 : 0; etat.current = v; setOui(v); v ? window.__lenis?.stop() : window.__lenis?.start();
  };
  useEffect(() => {
    const el = ref.current; let d = null, bouge = 0;
    const dn = (e) => { if (e.target.closest('a,button,input,.panneau')) return; d = { x: e.clientX, y: e.clientY, u: scene.zu, v: scene.zv, id: e.pointerId }; bouge = 0; };
    const mv = (e) => {
      if (etat.current && e.pointerType === 'mouse' && !d) { scene.zu = 0.2 + 0.6 * (e.clientX / innerWidth); scene.zv = 0.18 + 0.54 * (e.clientY / innerHeight); return; }
      if (!d || e.pointerId !== d.id) return; const dx = e.clientX - d.x, dy = e.clientY - d.y; bouge = Math.max(bouge, Math.hypot(dx, dy));
      if (etat.current && scene.ecran) { const z = scene.ecran.e; scene.zu = Math.min(0.9, Math.max(0.1, d.u - dx / z)); scene.zv = Math.min(0.8, Math.max(0.12, d.v - dy / (z * 2))); }
    };
    const up = (e) => { if (!d) return; d = null; if (bouge > 8 || e.type !== 'pointerup') return; if (etat.current) return mettre(false); const s = scene.ecran; if (s && e.clientX > s.x - 12 && e.clientX < s.x + s.l + 12 && e.clientY > s.y - 12 && e.clientY < s.y + s.h + 12) mettre(true, e.clientX, e.clientY); };
    const k = (e) => e.key === 'Escape' && etat.current && mettre(false);
    el.addEventListener('pointerdown', dn); addEventListener('pointermove', mv, { passive: true }); addEventListener('pointerup', up); addEventListener('pointercancel', up); addEventListener('keydown', k);
    return () => { scene.zoom = 0; if (etat.current) window.__lenis?.start(); el.removeEventListener('pointerdown', dn); removeEventListener('pointermove', mv); removeEventListener('pointerup', up); removeEventListener('pointercancel', up); removeEventListener('keydown', k); };
  }, []);
  return [oui, mettre];
}
