// Packs every package whose version is not on npm yet, dependencies first:
//
//   node scripts/pack-unpublished.mjs <out-dir>
//
// The files are named 01-…tgz, 02-…tgz: publishing them in name order never
// puts a package on npm before the ones it needs. pnpm does the packing, since
// it is what turns `workspace:^` into a real version range. Run it after a
// build: the packages ship their dist/.
import { execFileSync } from 'node:child_process';
import {
  existsSync,
  mkdirSync,
  mkdtempSync,
  readdirSync,
  readFileSync,
  renameSync,
  rmdirSync,
} from 'node:fs';
import { join, resolve } from 'node:path';

const REGISTRY =
  process.env.NPM_REGISTRY?.replace(/\/$/, '') ?? 'https://registry.npmjs.org';
const root = resolve(import.meta.dirname, '..');
const outArg = process.argv[2];
if (!outArg) throw new Error('usage: pack-unpublished.mjs <out-dir>');
const out = resolve(outArg);
mkdirSync(out, { recursive: true });
if (readdirSync(out).length) throw new Error(`${out} is not empty`);

const packages = new Map();
for (const dir of readdirSync(join(root, 'packages'))) {
  const file = join(root, 'packages', dir, 'package.json');
  if (!existsSync(file)) continue;
  const manifest = JSON.parse(readFileSync(file, 'utf8'));
  if (!manifest.private) {
    packages.set(manifest.name, { dir: join(root, 'packages', dir), manifest });
  }
}

/** Every package after the ones it depends on. */
function inOrder() {
  const order = [];
  const state = new Map();
  const visit = (name) => {
    if (state.get(name) === 'done') return;
    if (state.get(name) === 'open') throw new Error(`cycle through ${name}`);
    state.set(name, 'open');
    const { dependencies, peerDependencies, optionalDependencies } =
      packages.get(name).manifest;
    for (const dep of Object.keys({
      ...dependencies,
      ...peerDependencies,
      ...optionalDependencies,
    })) {
      if (packages.has(dep)) visit(dep);
    }
    state.set(name, 'done');
    order.push(name);
  };
  for (const name of [...packages.keys()].sort()) visit(name);
  return order;
}

/** Anything but a clear yes or no stops the run: a registry that is down must
 *  not read as "nothing is published". */
async function isPublished(name, version) {
  const url = `${REGISTRY}/${name.replace('/', '%2f')}`;
  const response = await fetch(url, {
    headers: { accept: 'application/vnd.npm.install-v1+json' },
  });
  if (response.status === 404) return false;
  if (!response.ok) throw new Error(`${url}: HTTP ${response.status}`);
  return version in (await response.json()).versions;
}

let count = 0;
for (const name of inOrder()) {
  const { dir, manifest } = packages.get(name);
  const id = `${name}@${manifest.version}`;
  if (await isPublished(name, manifest.version)) {
    console.log(`on npm   ${id}`);
    continue;
  }
  if (!existsSync(join(dir, 'dist'))) {
    throw new Error(`${id} has no dist/: build first`);
  }
  const scratch = mkdtempSync(join(out, '.pack-'));
  execFileSync('pnpm', ['pack', '--pack-destination', scratch], {
    cwd: dir,
    stdio: ['ignore', 'ignore', 'inherit'],
  });
  const [tarball] = readdirSync(scratch);
  const number = String(++count).padStart(2, '0');
  renameSync(join(scratch, tarball), join(out, `${number}-${tarball}`));
  rmdirSync(scratch);
  console.log(`packed   ${id}`);
}
console.log(`${count} to publish`);
