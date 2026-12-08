// Vercel: exit 0 skips the build; exit 1 continues it.
// Compare against the last successful deployment, not HEAD^: several commits
// may have landed since production last built. Uncertainty always builds.
import { execFileSync } from 'node:child_process';

function build(reason) {
  console.log(`[build-filter] Build: ${reason}`);
  process.exit(1);
}

const previous = process.env.VERCEL_GIT_PREVIOUS_SHA;
const current = process.env.VERCEL_GIT_COMMIT_SHA;
const sha = /^[a-f0-9]{40,64}$/i;
if (!sha.test(previous || '') || !sha.test(current || '')) build('missing Git SHAs');
// Keep intentional same-commit redeploys (for environment/config changes).
if (previous === current) build('same-commit redeploy');

let changed;
try {
  for (const ref of [previous, current]) {
    execFileSync('git', ['cat-file', '-e', `${ref}^{commit}`], { stdio: 'pipe' });
  }
  changed = execFileSync('git', [
    'diff', '--no-ext-diff', '--no-renames', '--name-only', '-z', previous, current, '--',
  ], { encoding: 'utf8', maxBuffer: 16 * 1024 * 1024 }).split('\0').filter(Boolean);
} catch {
  build('Git history unavailable or comparison failed');
}

// A narrow documentation allowlist, never a runtime-file allowlist. New file
// types, tests, lockfiles, deployment config, SQL, and build scripts all build.
const documentation = /^(?:README\.md|CHANGELOG\.md|CONTRIBUTING\.md|docs\/[^\0\r\n]+\.md)$/;
if (changed.some(file => !documentation.test(file))) build('non-documentation changes');
console.log('[build-filter] Skip: documentation-only or identical source trees');
process.exit(0);
