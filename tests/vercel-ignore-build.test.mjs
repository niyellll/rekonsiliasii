import test from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync, spawnSync } from 'node:child_process';
import { mkdtempSync, mkdirSync, writeFileSync, renameSync, rmSync, readFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

const script = fileURLToPath(new URL('../scripts/vercel-ignore-build.mjs', import.meta.url));
function fixture(t) {
  const cwd = mkdtempSync(join(tmpdir(), 'build-filter-'));
  t.after(() => rmSync(cwd, { recursive: true, force: true }));
  const git = (...args) => execFileSync('git', args, { cwd, encoding: 'utf8', stdio: ['ignore', 'pipe', 'pipe'] }).trim();
  git('init', '--quiet');
  git('config', 'user.name', 'Build Filter Test');
  git('config', 'user.email', 'build-filter@example.invalid');
  const write = (file, content = file) => { mkdirSync(dirname(join(cwd, file)), { recursive: true }); writeFileSync(join(cwd, file), content); };
  const commit = () => { git('add', '--all'); git('commit', '--quiet', '--allow-empty', '-m', 'fixture'); return git('rev-parse', 'HEAD'); };
  write('index.html', 'base');
  write('README.md', 'base');
  const base = commit();
  const run = (previous = base, current = git('rev-parse', 'HEAD'), extra = {}) => spawnSync(process.execPath, [script], {
    cwd, env: { ...process.env, VERCEL_GIT_PREVIOUS_SHA: previous, VERCEL_GIT_COMMIT_SHA: current, ...extra }, encoding: 'utf8',
  });
  return { cwd, git, write, commit, base, run };
}

test('deployment config invokes the tested filter', () => {
  const config = JSON.parse(readFileSync(new URL('../vercel.json', import.meta.url), 'utf8'));
  assert.equal(config.ignoreCommand, 'node scripts/vercel-ignore-build.mjs');
});
test('documentation-only changes skip', t => {
  const f = fixture(t); f.write('README.md', 'updated'); f.write('docs/nested/usage.md'); f.commit();
  assert.equal(f.run().status, 0);
});
test('distinct commits with identical trees skip', t => {
  const f = fixture(t); f.commit(); assert.equal(f.run().status, 0);
});
test('same-SHA redeploy still builds', t => {
  const f = fixture(t); assert.equal(f.run().status, 1);
});
test('first build and missing/invalid history build', t => {
  const f = fixture(t);
  for (const ref of ['', '0'.repeat(40), '--bad-ref']) assert.equal(f.run(ref).status, 1);
  assert.equal(f.run(f.base, '').status, 1);
});
for (const file of ['index.html', 'app/page.tsx', 'lib/db.ts', 'api/index.js', 'public/logo.svg', 'package-lock.json', 'vercel.json', 'scripts/build.js', 'tests/check.test.mjs', 'schema.sql', 'docs/data.json', 'app/help.md', 'docs/tricky\nname.md']) {
  test(`non-documentation change builds: ${JSON.stringify(file)}`, t => {
    const f = fixture(t); f.write(file, 'changed'); f.commit(); assert.equal(f.run().status, 1);
  });
}
test('compares every commit since the last deployment, not only the last docs commit', t => {
  const f = fixture(t); f.write('index.html', 'runtime'); f.commit(); f.write('README.md', 'docs'); f.commit();
  assert.equal(f.run().status, 1);
});
test('renaming runtime code to documentation still builds', t => {
  const f = fixture(t); renameSync(join(f.cwd, 'index.html'), join(f.cwd, 'CHANGELOG.md')); f.commit();
  assert.equal(f.run().status, 1);
});
test('deleting runtime code builds', t => {
  const f = fixture(t); rmSync(join(f.cwd, 'index.html')); f.commit(); assert.equal(f.run().status, 1);
});
test('Git command failure builds', t => {
  const f = fixture(t); f.write('README.md', 'docs'); f.commit(); assert.equal(f.run(undefined, undefined, { PATH: '' }).status, 1);
});
