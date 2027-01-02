import { describe, it } from 'node:test';
import assert from 'node:assert/strict';

// ---------- version sync ----------

describe('version sync', () => {
  it('package.json, manifest.json, index.ts, and package-lock.json all have the same version', async () => {
    const { readFileSync } = await import('fs');
    const { resolve: r } = await import('path');
    const root = r(import.meta.dirname, '..');

    const pkg = JSON.parse(readFileSync(r(root, 'package.json'), 'utf8'));
    const manifest = JSON.parse(readFileSync(r(root, 'manifest.json'), 'utf8'));
    const indexSrc = readFileSync(r(root, 'src', 'index.ts'), 'utf8');
    const lock = JSON.parse(readFileSync(r(root, 'package-lock.json'), 'utf8'));

    const indexMatch = indexSrc.match(/version:\s*'([^']+)'/);
    assert.ok(indexMatch, 'Could not find version string in index.ts');

    assert.equal(pkg.version, manifest.version, 'package.json and manifest.json versions must match');
    assert.equal(pkg.version, indexMatch[1], 'package.json and index.ts versions must match');
    // The lockfile carries the version in two places (root and the "" package
    // entry); a bump that misses either would ship a mismatched .dxt.
    assert.equal(pkg.version, lock.version, 'package.json and package-lock.json versions must match');
    assert.equal(pkg.version, lock.packages['']?.version, 'package.json and package-lock.json root package versions must match');
  });

  it('every README npx pin names the package.json version', async () => {
    const { readFileSync } = await import('fs');
    const { resolve: r } = await import('path');
    const root = r(import.meta.dirname, '..');

    const pkg = JSON.parse(readFileSync(r(root, 'package.json'), 'utf8'));
    const readme = readFileSync(r(root, 'README.md'), 'utf8');

    const pins = [...readme.matchAll(/fastmail-mcp@v([0-9A-Za-z.-]+)/g)].map((m) => m[1]);
    assert.ok(pins.length > 0, 'Could not find a fastmail-mcp@v<version> pin in README.md');
    for (const pin of pins) {
      assert.equal(pin, pkg.version, 'every README fastmail-mcp@v pin must match package.json');
    }
  });
});
