import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';

const html=readFileSync(new URL('../index.html',import.meta.url),'utf8');
const picker=html.match(/<input\b[^>]*\bid="pick"[^>]*>/)?.[0];
assert.ok(picker,'file picker exists');
assert.match(picker,/\btype="file"/);
const accept=picker.match(/\baccept="([^"]*)"/)?.[1].split(',');
assert.deepEqual(accept,[
  '.xlsx',
  '.csv',
  'text/csv',
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
], 'Android gets explicit MIME types without wildcard or unrelated file types');
assert.doesNotMatch(picker,/\bmultiple\b/,'one file at a time');
console.log('Android file chooser accepts only the XLSX and CSV extensions and MIME types');
