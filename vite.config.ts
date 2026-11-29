import { defineConfig } from 'vite';
import { existsSync, readFileSync, readdirSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';

export default defineConfig({
  base: './',
  cacheDir: process.env.CLEARCELL_CACHE_DIR ?? path.join(tmpdir(), 'clearcell-vite-cache'),
  build: {
    outDir: process.env.CLEARCELL_BUILD_DIR ?? path.join(tmpdir(), 'clearcell-vite-build'),
    emptyOutDir: process.env.CLEARCELL_BUILD_DIR !== undefined,
    chunkSizeWarningLimit: 10000,
  },
  server: { port: 5190, strictPort: true },
  plugins: [{
    name: 'bundled-dependency-notices',
    generateBundle() {
      this.emitFile({ type: 'asset', fileName: 'LICENSE.txt', source: readFileSync(new URL('./docs/LICENSE', import.meta.url), 'utf8') });
      const roots = new Set<string>();
      for (const id of this.getModuleIds()) {
        const offset = id.lastIndexOf('/node_modules/');
        if (offset < 0) continue;
        const parts = id.slice(offset + 14).split('/');
        const name = parts[0].startsWith('@') ? parts.slice(0, 2).join('/') : parts[0];
        roots.add(id.slice(0, offset + 14) + name);
      }
      const notices: string[] = ['Clearcell bundled third-party notices\n'];
      for (const root of [...roots].sort()) {
        if (!existsSync(path.join(root, 'package.json'))) continue;
        const meta = JSON.parse(readFileSync(path.join(root, 'package.json'), 'utf8'));
        notices.push(`\n${'='.repeat(72)}\n${meta.name} ${meta.version}\nDeclared license: ${JSON.stringify(meta.license ?? meta.licenses ?? 'See package source')}\n`);
        for (const filename of readdirSync(root)) {
          if (/^(licen[cs]e|notice|copyright)(\.[^.]+)?$/i.test(filename)) {
            try { notices.push(readFileSync(path.join(root, filename), 'utf8')); } catch { /* Some packages use a license directory. */ }
          }
        }
      }
      this.emitFile({ type: 'asset', fileName: 'THIRD_PARTY_NOTICES.txt', source: notices.join('\n') });
    },
  }],
});
