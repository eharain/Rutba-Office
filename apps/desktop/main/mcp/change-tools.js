// Change an existing document, workbook or presentation and save it as a new
// file. The original is only read. What is refused is refused before anything
// is written, the changes are made in memory one after another, and the new
// file is written once, never over a file that is there.

import fs from 'node:fs';
import path from 'node:path';
import { OoxmlPackage } from '@rutba/ooxml/package';
import { Document } from '@rutba/ooxml/document';
import { isEncryptedPackage } from '@rutba/office-formats/crypt';
import { resolveIn } from './access.js';
import { changeDocument, WORD_CHANGES } from './change-word.js';
import { changeWorkbook, SHEET_CHANGES } from './change-sheet.js';
import { changePresentation, SLIDE_CHANGES } from './change-slides.js';

/** The largest file changed, as bytes on the disk. */
export const CHANGE_MAX_BYTES = 50 * 1024 * 1024;

/** A password to change the file, however it is stored; a bare "read only recommended" is not one. */
const PASSWORD = /\s(?:\w+:)?(?:password|hash|hashValue|hashData|algorithmName|cryptAlgorithmSid|reservationPassword)="/;

const hasPasswordToChange = (xml, element) => {
  const m = new RegExp('<(?:\\w+:)?' + element + '\\b[^>]*>').exec(xml);
  return Boolean(m && PASSWORD.test(m[0]));
};
const textOf = (pkg, part) => (pkg.has(part) ? pkg.text(part) : '');

function markedFinal(pkg) {
  const custom = textOf(pkg, 'docProps/custom.xml');
  const mark = /<property\b[^>]*\bname="_MarkAsFinal"[^>]*>([\s\S]*?)<\/property>/.exec(custom);
  if (mark && /<vt:bool>\s*(?:true|1)\s*<\/vt:bool>/.test(mark[1])) return true;
  return /<(?:\w+:)?contentStatus\b[^>]*>\s*Final\s*</i.test(textOf(pkg, 'docProps/core.xml'));
}

const KINDS = {
  document: {
    ext: '.docx',
    macro: '.docm',
    changes: WORD_CHANGES,
    run: changeDocument,
    fields: {
      replace_words: ['find', 'with', 'occurrence', 'match_case'],
      fill_field: ['field', 'value'],
      add_paragraphs: ['paragraphs', 'after_heading'],
      add_list_items: ['items', 'after_heading'],
      add_table_rows: ['table', 'rows'],
    },
    locked(pkg, bytes) {
      if (hasPasswordToChange(textOf(pkg, 'word/settings.xml'), 'writeProtection')) return true;
      const lock = Document.open(bytes).documentProtection();
      return Boolean(lock && lock.enforced && lock.edit !== 'trackedChanges' && lock.edit !== 'none');
    },
  },
  workbook: {
    ext: '.xlsx',
    macro: '.xlsm',
    changes: SHEET_CHANGES,
    run: changeWorkbook,
    fields: { set_cell: ['sheet', 'cell', 'value'], add_rows: ['sheet', 'rows', 'column'], add_sheet: ['name', 'rows'] },
    locked: (pkg) => hasPasswordToChange(textOf(pkg, 'xl/workbook.xml'), 'fileSharing'),
  },
  presentation: {
    ext: '.pptx',
    macro: '.pptm',
    changes: SLIDE_CHANGES,
    run: changePresentation,
    fields: { replace_words: ['find', 'with', 'slide', 'match_case'] },
    locked: (pkg) => hasPasswordToChange(textOf(pkg, 'ppt/presentation.xml'), 'modifyVerifier'),
  },
};

/** The file's bytes, once everything that makes a file one not to change has been asked. */
export function readToChange(file, kind) {
  const { ext, macro, locked } = KINDS[kind];
  const name = path.basename(file);
  const given = path.extname(file).toLowerCase();
  if (given === macro) throw new Error(`${name} holds macros, and a file with macros is not changed here.`);
  if (given !== ext) throw new Error(`The file to change must end in ${ext}.`);
  const stat = fs.statSync(file);
  if (!stat.isFile()) throw new Error(`${name} is not a file.`);
  if (stat.size > CHANGE_MAX_BYTES) throw new Error(`${name} is larger than ${CHANGE_MAX_BYTES / 1024 / 1024} MB, which is as large as is changed here.`);
  const bytes = fs.readFileSync(file);
  if (isEncryptedPackage(bytes)) throw new Error(`${name} has a password, so it is not changed here.`);
  let pkg;
  try {
    pkg = OoxmlPackage.read(bytes);
    pkg.text(pkg.mainDocument());
  } catch {
    throw new Error(`${name} is not a ${ext} file that can be read.`);
  }
  const parts = pkg.partNames();
  if (parts.some((p) => p.startsWith('_xmlsignatures/'))) throw new Error(`${name} is signed, and a changed copy would no longer hold the signature, so none is made.`);
  if (parts.some((p) => /vbaProject\.bin$/i.test(p))) throw new Error(`${name} holds macros, and a file with macros is not changed here.`);
  if (markedFinal(pkg)) throw new Error(`${name} is marked as final, so it is not changed here.`);
  if (locked(pkg, bytes)) throw new Error(`${name} is locked for editing, so it is not changed here.`);
  return bytes;
}

/** A new file written once: one that appeared since it was looked for is left as it is. */
export function writeOnce(file, bytes) {
  fs.mkdirSync(path.dirname(file), { recursive: true });
  let handle;
  try {
    handle = fs.openSync(file, 'wx');
  } catch (err) {
    if (err.code === 'EEXIST') throw new Error(`${path.basename(file)} appeared meanwhile, and the AI tools never overwrite a file. Nothing was written. Choose another name.`);
    throw err;
  }
  try {
    fs.writeFileSync(handle, bytes);
  } catch (err) {
    fs.closeSync(handle);
    fs.rmSync(file, { force: true });
    throw err;
  }
  fs.closeSync(handle);
}

const PLACES = { replace_words: 'place', fill_field: 'place', add_paragraphs: 'paragraph', add_list_items: 'item', add_table_rows: 'row', set_cell: 'cell', add_rows: 'row', add_sheet: 'sheet' };

/**
 * A field a change does not take is refused: a misspelt "occurrence" or
 * "table" left unread would change every place, or the wrong table.
 */
function knownFields(changes, fields) {
  changes.forEach((c, i) => {
    if (!Object.hasOwn(fields, c?.do)) return;
    const odd = Object.keys(c).find((k) => k !== 'do' && c[k] !== undefined && !fields[c.do].includes(k));
    if (odd === undefined) return;
    throw new Error(`Change ${i + 1} (${c.do}): there is no "${odd}" here: ${c.do} takes ${fields[c.do].join(', ')}.`);
  });
}

function change(kind) {
  return async (args, folders, made) => {
    const { ext, run, fields } = KINDS[kind];
    if (!Array.isArray(args.changes) || !args.changes.length) throw new Error('Give "changes" as a list with at least one change in it.');
    const source = resolveIn(folders, args.path);
    const target = made(args.to, [ext]);
    const bytes = readToChange(source, kind);
    let out;
    try {
      knownFields(args.changes, fields);
      out = run(bytes, args.changes);
    } catch (err) {
      // The reason may quote the file (a sheet's name, the words looked for): the caller is told, the log is not.
      const which = /^Change \d+(?: \(\w+\))?/.exec(err.message)?.[0];
      throw Object.assign(new Error(err.message), { forLog: `${which ?? 'The changes'} could not be made.` });
    }
    writeOnce(target, out.bytes);
    const lines = out.counts.map((c, i) => `Change ${i + 1} (${c.do}): ${c.places} ${PLACES[c.do]}${c.places === 1 ? '' : 's'}`);
    const notes = out.notes.length ? `\nWhat could not be kept or should be known:\n${out.notes.join('\n')}` : '';
    return { content: [{ type: 'text', text: `Saved as ${target}. The original was not changed.\n${lines.join('\n')}${notes}` }] };
  };
}

/** Each kind of file: its extension and the changes it takes, for the tools' definitions (tools.js). */
export const CHANGE_KINDS = KINDS;

export const CHANGE_HANDLERS = {
  change_document: change('document'),
  change_workbook: change('workbook'),
  change_presentation: change('presentation'),
};
