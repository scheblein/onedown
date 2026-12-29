import { existsSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';

const root = resolve(import.meta.dirname, '..');
const pkg = JSON.parse(readFileSync(resolve(root, 'package.json'), 'utf8'));
const manifests = [
  { file: 'manifest.xml', baseUrl: 'https://scheblein.github.io/onedown/' },
  { file: 'manifest.dev.xml', baseUrl: 'https://localhost:3000/' },
];

const UUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

function checkXmlWellFormed(xml, filename) {
  // Lightweight tag-balance validator (handles declarations, self-closing tags, attributes with quotes)
  const stripped = xml
    .replace(/<\?[\s\S]*?\?>/g, '')
    .replace(/<!--[\s\S]*?-->/g, '');
  const tagRe = /<\/?([a-zA-Z0-9_:.-]+)(?:\s+(?:[^>"']|"[^"]*"|'[^']*')*)?\s*\/?>/g;
  const stack = [];
  let match;
  while ((match = tagRe.exec(stripped)) !== null) {
    const full = match[0];
    const name = match[1];
    const isSelfClosing = full.endsWith('/>');
    const isClose = full.startsWith('</');
    if (isClose) {
      const top = stack.pop();
      if (top !== name) {
        throw new Error(`${filename}: mismatched closing tag </${name}> (expected </${top ?? 'none'}>)`);
      }
    } else if (!isSelfClosing) {
      stack.push(name);
    }
  }
  if (stack.length > 0) {
    throw new Error(`${filename}: unclosed XML tags: ${stack.join(', ')}`);
  }
}

function collectMatches(text, regex) {
  const results = [];
  let match;
  while ((match = regex.exec(text)) !== null) {
    results.push(match[1]);
  }
  return results;
}

const errors = [];
const seenIds = new Map();

for (const { file, baseUrl } of manifests) {
  const fullPath = resolve(root, file);
  if (!existsSync(fullPath)) {
    errors.push(`Missing manifest file: ${file}`);
    continue;
  }

  const xml = readFileSync(fullPath, 'utf8');
  try {
    checkXmlWellFormed(xml, file);
  } catch (err) {
    errors.push(err.message);
    continue;
  }

  // UUID check & uniqueness across manifests
  const idMatch = xml.match(/<Id>([^<]+)<\/Id>/);
  if (!idMatch || !UUID_RE.test(idMatch[1].trim())) {
    errors.push(`${file}: invalid or missing <Id> UUID`);
  } else {
    const id = idMatch[1].trim().toLowerCase();
    if (seenIds.has(id)) {
      errors.push(`${file}: duplicate <Id> ${id} (already used in ${seenIds.get(id)})`);
    }
    seenIds.set(id, file);
  }

  // Version check aligned with package.json (e.g., 1.0.0.0 starts with 1.0.0.)
  const versionMatch = xml.match(/<Version>([^<]+)<\/Version>/);
  const expectedPrefix = `${pkg.version}.`;
  if (!versionMatch || !versionMatch[1].trim().startsWith(expectedPrefix)) {
    errors.push(
      `${file}: <Version> "${versionMatch?.[1] ?? 'missing'}" does not match package.json version "${pkg.version}" (expected prefix "${expectedPrefix}")`
    );
  }

  // Host checks
  if (!/<Host\s+Name="Notebook"\s*\/>/.test(xml)) {
    errors.push(`${file}: missing <Host Name="Notebook"/> in base manifest`);
  }
  if (!/<Host\s+xsi:type="Notebook">/.test(xml)) {
    errors.push(`${file}: missing <Host xsi:type="Notebook"> in VersionOverrides`);
  }
  if (!/<Set\s+Name="OneNoteApi"\s+MinVersion="1\.1"\s*\/>/.test(xml)) {
    errors.push(`${file}: missing OneNoteApi MinVersion="1.1" requirement`);
  }
  if (!/<Permissions>ReadWriteDocument<\/Permissions>/.test(xml)) {
    errors.push(`${file}: missing <Permissions>ReadWriteDocument</Permissions>`);
  }

  // Ensure all DefaultValue URLs are HTTPS
  const urls = collectMatches(xml, /DefaultValue="(https?:\/\/[^"]+)"/g);
  for (const url of urls) {
    if (!url.startsWith('https://')) {
      errors.push(`${file}: non-HTTPS URL found: ${url}`);
    }
    if (url.startsWith(baseUrl)) {
      const relPath = url.slice(baseUrl.length);
      if (relPath.startsWith('assets/')) {
        const assetPath = resolve(root, 'public', relPath);
        if (!existsSync(assetPath)) {
          errors.push(`${file}: referenced asset does not exist: public/${relPath}`);
        }
      } else if (relPath.endsWith('.html')) {
        const htmlPath = resolve(root, relPath);
        if (!existsSync(htmlPath)) {
          errors.push(`${file}: referenced HTML entry does not exist: ${relPath}`);
        }
      }
    }
  }

  // Verify all resid references exist in <Resources>
  const resourceIds = new Set(
    collectMatches(xml, /<bt:(?:Image|Url|String)\s+id="([^"]+)"/g)
  );
  const resRefs = collectMatches(xml, /resid="([^"]+)"/g);
  for (const ref of resRefs) {
    if (!resourceIds.has(ref)) {
      errors.push(`${file}: unresolved resid reference "${ref}"`);
    }
  }

  // Verify ExecuteFunction has matching FunctionFile
  if (/<Action\s+xsi:type="ExecuteFunction">/.test(xml) && !/<FunctionFile\s+resid="[^"]+"\s*\/>/.test(xml)) {
    errors.push(`${file}: ExecuteFunction requires a <FunctionFile> declaration`);
  }

  console.log(`Validated ${file}: ID=${idMatch?.[1]}, URLs=${urls.length}, resources=${resourceIds.size}`);
}

if (errors.length > 0) {
  console.error('\nManifest validation failed:');
  for (const err of errors) {
    console.error(`  - ${err}`);
  }
  process.exit(1);
}

console.log('All manifests valid.');
