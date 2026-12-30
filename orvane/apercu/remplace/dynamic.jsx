import { lazy, Suspense } from 'react';
export default (f) => { const C = lazy(f); return (p) => <Suspense fallback={null}><C {...p} /></Suspense>; };
