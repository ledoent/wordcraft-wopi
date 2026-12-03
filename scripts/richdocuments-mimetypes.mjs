#!/usr/bin/env node
// Print the mimetypes a richdocuments release may ask discovery about, as the JSON fixture that
// tests/unit/discovery.test.ts checks src/mimetypes.ts against. richdocuments hardcodes them as
// constants in lib/Capabilities.php; this reads those constants at a release tag.
//   node scripts/richdocuments-mimetypes.mjs v12.0.2 > tests/fixtures/richdocuments-12.0.2-mimetypes.json
const tag = process.argv[2];
if (!/^v\d+\.\d+\.\d+$/.test(tag ?? '')) {
  console.error('usage: richdocuments-mimetypes.mjs <tag, e.g. v12.0.2>');
  process.exit(2);
}
const url = `https://raw.githubusercontent.com/nextcloud/richdocuments/${tag}/lib/Capabilities.php`;
const res = await fetch(url);
if (!res.ok) throw new Error(`${url}: HTTP ${res.status}`);
const php = await res.text();

const out = { source: `nextcloud/richdocuments ${tag} lib/Capabilities.php (mimetype constants only)` };
for (const name of ['MIMETYPES', 'MIMETYPES_MSOFFICE', 'MIMETYPES_OPTIONAL', 'SECURE_VIEW_ADDITIONAL_MIMES']) {
  const body = new RegExp(`const ${name} = \\[([\\s\\S]*?)\\];`).exec(php)?.[1];
  if (body === undefined) throw new Error(`${tag}: no ${name} constant in lib/Capabilities.php`);
  // Strip comments, then take every quoted string.
  const values = [...body.replace(/\/\/.*$/gm, '').matchAll(/'([^']+)'/g)].map((m) => m[1]);
  if (values.length === 0) throw new Error(`${tag}: ${name} is empty`);
  out[name] = values;
}
process.stdout.write(`${JSON.stringify(out, null, 2)}\n`);
