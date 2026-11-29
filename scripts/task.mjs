import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const project = realpathSync(fileURLToPath(new URL('..', import.meta.url)));
const [task, ...args] = process.argv.slice(2);
const checkoutId = createHash('sha256').update(project).digest('hex').slice(0, 12);
const root = process.env.CLEARCELL_TEMP_DIR || path.join(tmpdir(), `clearcell-${checkoutId}`);
if (!path.isAbsolute(root)) throw new Error('CLEARCELL_TEMP_DIR must be an absolute path.');
function requireExternal(directory) {
  if (directory === project || directory.startsWith(project + path.sep)) {
    throw new Error('Clearcell build output must be outside the source checkout.');
  }
}
requireExternal(path.resolve(root));
mkdirSync(root, { recursive: true, mode: 0o700 });
const scratch = realpathSync(root);
requireExternal(scratch);

const env = {
  ...process.env,
  CLEARCELL_BUILD_DIR: path.join(scratch, 'dist'),
  CLEARCELL_CACHE_DIR: path.join(scratch, 'vite-cache'),
  CLEARCELL_RELEASE_DIR: path.join(scratch, 'release'),
  PLAYWRIGHT_BROWSERS_PATH: process.env.PLAYWRIGHT_BROWSERS_PATH ?? path.join(scratch, 'browsers'),
};

function run(program, parameters = []) {
  const result = spawnSync(process.execPath, [path.join(project, program), ...parameters], {
    cwd: project, env, stdio: 'inherit',
  });
  if (result.error) throw result.error;
  if (result.status !== 0) throw new Error(`${program} exited with ${result.status ?? result.signal}.`);
}

switch (task) {
  case 'build':
    run('node_modules/typescript/bin/tsc', ['--noEmit']);
    run('node_modules/vite/bin/vite.js', ['build', ...args]);
    console.log(`Browser build: ${env.CLEARCELL_BUILD_DIR}`);
    break;
  case 'dev':
    run('node_modules/vite/bin/vite.js', ['--host', '127.0.0.1', ...args]);
    break;
  case 'preview':
    run('node_modules/vite/bin/vite.js', ['preview', '--host', '127.0.0.1', ...args]);
    break;
  case 'test':
    run('node_modules/vitest/vitest.mjs', ['run', '--dir', 'tests', ...args]);
    break;
  case 'desktop':
    run('node_modules/electron/cli.js', ['.', ...args]);
    break;
  case 'test:desktop': {
    const profile = mkdtempSync(path.join(scratch, 'desktop-test-'));
    try {
      env.CLEARCELL_SMOKE_PROFILE = profile;
      run('node_modules/electron/cli.js', ['tests/desktop-smoke.cjs', ...args]);
    } finally {
      rmSync(profile, { recursive: true, force: true, maxRetries: 4, retryDelay: 200 });
    }
    break;
  }
  case 'test:package':
    run('tests/packaged-smoke.mjs', args);
    break;
  case 'install:browsers':
    run('node_modules/playwright/cli.js', ['install', '--only-shell', ...args]);
    break;
  case 'test:browser':
    run('tests/browser-smoke.mjs', args);
    break;
  case 'package': {
    const renderer = env.CLEARCELL_BUILD_DIR;
    if (!existsSync(path.join(renderer, 'index.html'))) throw new Error('Build the browser app before packaging.');
    const { build } = JSON.parse(readFileSync(path.join(project, 'package.json'), 'utf8'));
    const configDir = mkdtempSync(path.join(scratch, 'electron-builder-'));
    const configFile = path.join(configDir, 'config.json');
    try {
      writeFileSync(configFile, JSON.stringify({
        ...build,
        directories: { output: env.CLEARCELL_RELEASE_DIR },
        extraResources: [{ from: renderer, to: 'renderer' }],
      }));
      run('node_modules/electron-builder/cli.js', ['--config', configFile, ...args]);
    } finally {
      rmSync(configDir, { recursive: true, force: true });
    }
    console.log(`Desktop packages: ${env.CLEARCELL_RELEASE_DIR}`);
    break;
  }
  default:
    throw new Error(`Unknown Clearcell task ${task ?? ''}.`);
}
