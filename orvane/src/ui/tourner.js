import { useEffect } from 'react';
import { scene } from '../lib/scene';
// Tourner le flacon au doigt ou à la souris. Le défilement vertical reste libre (touch-action: pan-y).
export function useTourner(ref) {
  useEffect(() => {
    const el = ref.current; if (!el) return;
    let x = null, y = 0, t = 0, sens = 0, id;
    const dn = (e) => { if (scene.zoom > 0.5 || e.target.closest('button,a,input,.panneau,[data-balaye]')) return; x = e.clientX; y = e.clientY; t = e.timeStamp; sens = 0; id = e.pointerId; };
    const mv = (e) => {
      if (x === null || e.pointerId !== id) return;
      const dx = e.clientX - x, dy = e.clientY - y;
      if (!sens) { if (Math.hypot(dx, dy) < 8) return; sens = Math.abs(dx) > Math.abs(dy) ? 1 : -1; if (sens < 0) { x = null; return; } scene.tenu = true; scene.vit = 0; el.classList.add('cursor-grabbing'); }
      const k = 1.5 / Math.min(innerWidth, 700), dt = Math.max(1, e.timeStamp - t) / 1000;
      scene.tirer += dx * k; scene.vit = scene.vit * 0.6 + ((dx * k) / dt) * 0.4; scene.vit = Math.max(-3, Math.min(3, scene.vit));
      x = e.clientX; y = e.clientY; t = e.timeStamp;
    };
    const up = () => { x = null; scene.tenu = false; el.classList.remove('cursor-grabbing'); };
    el.addEventListener('pointerdown', dn); addEventListener('pointermove', mv); addEventListener('pointerup', up); addEventListener('pointercancel', up);
    return () => { up(); el.removeEventListener('pointerdown', dn); removeEventListener('pointermove', mv); removeEventListener('pointerup', up); removeEventListener('pointercancel', up); };
  }, []);
}
