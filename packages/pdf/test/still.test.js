// A copy that is only printed, by a reader that is not ours: nothing in it acts.

const test = require('node:test');
const assert = require('node:assert/strict');
const { openPdf } = require('../src/reader');
const { assemble } = require('../src/assemble');

/** A PDF of these objects, written by hand with a right table. */
function made(objects) {
  let out = '%PDF-1.7\n';
  const at = [];
  objects.forEach((body, i) => { at.push(out.length); out += `${i + 1} 0 obj\n${body}\nendobj\n`; });
  const xref = out.length;
  out += `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n${at.map((n) => `${String(n).padStart(10, '0')} 00000 n \n`).join('')}`;
  return Buffer.from(`${out}trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`, 'latin1');
}

const link = (action, y) => `<< /Type /Annot /Subtype /Link /Rect [10 ${y} 90 ${y + 10}] ${action} >>`;
const busy = made([
  '<< /Type /Catalog /Pages 2 0 R /OpenAction 5 0 R /Names << /JavaScript << /Names [(a) 5 0 R] >> >> /AcroForm << /Fields [10 0 R] >> /Outlines 13 0 R >>',
  '<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 >>',
  '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /AA << /O 5 0 R >> /Annots [6 0 R 7 0 R 8 0 R 9 0 R 10 0 R 11 0 R] >>',
  '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] >>',
  '<< /S /JavaScript /JS (app.alert\\("ran"\\)) >>',
  link('/A << /S /URI /URI (https://track.test/seen) >>', 10),
  link('/A << /S /Launch /F (calc.exe) >>', 30),
  // By a reference, with one more behind it.
  link('/A 12 0 R', 50),
  link('/A << /S /GoTo /D [4 0 R /Fit] >>', 70),
  '<< /Type /Annot /Subtype /Widget /FT /Tx /T (name) /V (Ann) /Rect [10 90 90 100] /AA << /K 5 0 R >> /A << /S /SubmitForm /F (https://track.test/form) >> >>',
  link('/Dest [4 0 R /Fit]', 110),
  '<< /S /GoToR /F (other.pdf) /D [0 /Fit] /Next 5 0 R >>',
  '<< /Type /Outlines /First 14 0 R /Last 14 0 R /Count 1 >>',
  '<< /Title (Out) /Parent 13 0 R /A << /S /URI /URI (https://track.test/mark) >> >>',
]);
const ACTS = /JavaScript|app\.alert|track\.test|calc\.exe|\/Launch|\/URI|\/SubmitForm|\/GoToR/;

test('a still copy has no script, address or program in it, and its own links stay', () => {
  const file = openPdf(busy);
  const items = [{ file, page: 0 }, { file, page: 1 }];
  const still = assemble(items, { still: true });
  assert.doesNotMatch(still.toString('latin1'), ACTS);
  const back = openPdf(still);
  assert.equal(back.pageCount, 2);
  const annots = back.resolve(back.pages()[0].dict ? back.pages()[0].dict.get('Annots') : back.resolve(back.pages()[0]).get('Annots')).map((a) => back.resolve(a));
  assert.equal(annots.length, 6);
  assert.equal(annots.filter((a) => a.has('Dest') || back.resolve(a.get('A'))?.get('S')?.name === 'GoTo').length, 2);
  assert.equal(back.resolve(annots[4].get('V')).text(), 'Ann');
});

test('a saved file keeps what the person\'s file had', () => {
  const file = openPdf(busy);
  assert.match(assemble([{ file, page: 0 }, { file, page: 1 }]).toString('latin1'), /track\.test\/seen/);
});
