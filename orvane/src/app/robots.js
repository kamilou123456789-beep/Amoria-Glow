export const dynamic = 'force-static';
// Démonstration : pas d'indexation. Pour une vraie marque, autoriser et retirer `robots` du layout.
export default function robots() { return { rules: { userAgent: '*', disallow: '/' } }; }
