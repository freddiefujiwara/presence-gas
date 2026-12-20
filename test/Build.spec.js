import { createRequire } from 'node:module';
import { describe, expect, it, vi } from 'vitest';

const require = createRequire(import.meta.url);
const { build, runIfMain } = require('../build.js');

describe('build', () => {
  it('strips export markers and copies the manifest', () => {
    const files = new Map([
      ['/repo/src/Code.js', [
        'export function doGet() {}',
        'export const VALUE = 1;',
        'function helper() {}',
        'export { helper };',
        '',
      ].join('\n')],
      ['/repo/appsscript.json', '{"runtimeVersion":"V8"}'],
    ]);
    const fsModule = {
      mkdirSync: vi.fn(),
      readFileSync: (path) => files.get(path),
      writeFileSync: (path, contents) => files.set(path, contents),
      copyFileSync: (from, to) => files.set(to, files.get(from)),
    };
    const pathModule = { join: (...parts) => parts.join('/') };

    build({ rootDir: '/repo', fsModule, pathModule });

    expect(fsModule.mkdirSync).toHaveBeenCalledWith('/repo/dist', { recursive: true });
    expect(files.get('/repo/dist/Code.gs')).toBe([
      'function doGet() {}',
      'const VALUE = 1;',
      'function helper() {}',
      '',
    ].join('\n'));
    expect(files.get('/repo/dist/appsscript.json')).toBe('{"runtimeVersion":"V8"}');
  });

  it('runs only when invoked as the main module', () => {
    const buildFn = vi.fn();
    const main = {};
    expect(runIfMain({ main, current: main, buildFn })).toBe(true);
    expect(buildFn).toHaveBeenCalledTimes(1);
    expect(runIfMain({ main, current: {}, buildFn })).toBe(false);
    expect(buildFn).toHaveBeenCalledTimes(1);
  });
});
