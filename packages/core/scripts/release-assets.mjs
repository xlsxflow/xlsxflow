// Collects what a GitHub Release carries for a version that is on npm: the published tarball, the signed
// SLSA provenance npm keeps for it, its CHANGELOG section, and the commit it was built from.
//   node scripts/release-assets.mjs 1.3.1 out
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';

const [version, dir] = process.argv.slice(2);
if (!/^\d+\.\d+\.\d+$/.test(version ?? '') || !dir) throw new Error('Usage: release-assets.mjs <version> <folder>');
const NPM = 'https://registry.npmjs.org';

// npm takes some minutes to serve a new version
async function get(url) {
  for (const end = Date.now() + 15 * 60_000; ; await new Promise(r => setTimeout(r, 15_000))) {
    const res = await fetch(url).catch(() => undefined);
    if (res?.ok) return res;
    if (Date.now() > end) throw new Error(`${url} answered ${res?.status ?? 'nothing'} for 15 minutes.`);
  }
}

const { dist } = await (await get(`${NPM}/@xlsxflow%2fcore/${version}`)).json();
const { attestations } = await (await get(`${NPM}/-/npm/v1/attestations/@xlsxflow%2fcore@${version}`)).json();
const tarball = new Uint8Array(await (await get(dist.tarball)).arrayBuffer());
const sha512 = createHash('sha512').update(tarball).digest();
if (dist.integrity !== `sha512-${sha512.toString('base64')}`) throw new Error('The tarball does not match its checksum on npm.');

const { bundle } = attestations.find(a => a.predicateType === 'https://slsa.dev/provenance/v1');
const statement = JSON.parse(Buffer.from(bundle.dsseEnvelope.payload, 'base64').toString());
if (statement.subject[0].digest.sha512 !== sha512.toString('hex')) throw new Error('The provenance is for another file.');
const commit = statement.predicate.buildDefinition.resolvedDependencies[0].digest.gitCommit;
if (!/^[0-9a-f]{40}$/.test(commit)) throw new Error('The provenance names no commit.');

const changelog = readFileSync(new URL('../CHANGELOG.md', import.meta.url), 'utf8').replace(/\r\n/g, '\n');
const notes = changelog.split(/^## /m).find(s => s.startsWith(`${version}\n`))?.slice(version.length).trim();
if (!notes) throw new Error(`CHANGELOG.md has no section for ${version}.`);

const name = `xlsxflow-core-${version}.tgz`;
mkdirSync(dir, { recursive: true });
writeFileSync(`${dir}/${name}`, tarball);
writeFileSync(`${dir}/${name}.intoto.jsonl`, JSON.stringify(bundle) + '\n');
writeFileSync(`${dir}/commit`, commit);
writeFileSync(`${dir}/notes.md`, `${notes}

---

\`${name}\` is the file on npm. Its \`.intoto.jsonl\` is signed proof that this repository's release workflow built it. To check it:

\`\`\`bash
gh attestation verify ${name} --bundle ${name}.intoto.jsonl --digest-alg sha512 --repo xlsxflow/xlsxflow
\`\`\`
`);
console.log(`${name}, ${tarball.length} bytes, built from ${commit}`);
