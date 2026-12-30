// Prints what a `supabase db query` call returned: one line per row, or the error.
// Usage: supabase db query ... 2>&1 | node show.js
// It exits with 1 when the call failed, so a script can stop on it.
const raw = require('node:fs').readFileSync(0, 'utf8');
const lines = raw.split(/\r?\n/);
const start = lines.findIndex((line) => line.startsWith('{'));

function fail(text) {
  console.log(text);
  process.exit(1);
}

if (start < 0) fail(raw.trim());

let out;
try {
  out = JSON.parse(lines.slice(start).join('\n'));
} catch {
  fail(raw.trim());
}

if (out._tag === 'Error') {
  let message = (out.error && out.error.message) || JSON.stringify(out.error);
  const inner = message.indexOf('{');
  if (inner >= 0) {
    try {
      message = JSON.parse(message.slice(inner)).message || message;
    } catch {
      // The API cut the text off. Show what there is.
    }
  }
  fail('ERROR ' + message.trim());
}

const rows = out.rows || [];
if (rows.length === 0) console.log('(no rows)');
for (const row of rows) console.log(JSON.stringify(row));
