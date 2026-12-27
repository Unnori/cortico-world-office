import { copyFileSync, mkdirSync } from 'node:fs';

// pnpm rejects CDN URLs in transitive dependencies. Ship the official ESM build verbatim.
const entry = import.meta.resolve('xlsx');
const out = new URL('../vendor/sheetjs/', import.meta.url);
mkdirSync(out, { recursive: true });
copyFileSync(new URL(entry), new URL('xlsx.mjs', out));
copyFileSync(new URL('types/index.d.ts', entry), new URL('xlsx.d.mts', out));
copyFileSync(new URL('LICENSE', entry), new URL('LICENSE', out));
