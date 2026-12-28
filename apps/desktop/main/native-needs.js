// What an add-on's native files need of the computer (B270).
//
// ONNX Runtime, in the speech engine, is built with Microsoft's Visual C++
// and asks Windows for its runtime (MSVCP140.dll and three more). A freshly
// installed Windows does not have it, and all Windows says is "The specified
// module could not be found", naming the file that asked and not the one that
// is missing. The names a native file asks for are written in the file, so
// they are read there, and looked for where Windows would look.

import fs from 'node:fs';
import path from 'node:path';

/** The Visual C++ runtime's own files, by name. */
export const isRuntimeFile = (name) => /^(?:msvcp|vcruntime|concrt|vccorlib)\d+(?:_\w+)?\.dll$/i.test(name);

/**
 * The libraries a Windows program file asks for as it is loaded (its import
 * table; what it asks for later, if ever, is another table and not counted).
 * Only the parts needed are read: the files are tens of megabytes.
 * @param {string} file
 * @returns {string[]}
 */
export function importsOf(file) {
  const fd = fs.openSync(file, 'r');
  try {
    const at = (offset, length) => {
      const b = Buffer.alloc(length);
      return b.subarray(0, fs.readSync(fd, b, 0, length, offset));
    };
    const start = at(0, 64);
    if (start.length < 64 || start.toString('latin1', 0, 2) !== 'MZ') throw new Error('not a Windows program file');
    const pe = start.readUInt32LE(0x3c);
    const head = at(pe, 24);
    if (head.toString('latin1', 0, 4) !== 'PE\0\0') throw new Error('not a Windows program file');
    const optional = at(pe + 24, head.readUInt16LE(20));
    const table = optional.readUInt32LE((optional.readUInt16LE(0) === 0x20b ? 112 : 96) + 8);
    if (!table) return [];
    const count = head.readUInt16LE(6);
    const rows = at(pe + 24 + optional.length, count * 40);
    const sections = Array.from({ length: count }, (_, i) => ({ from: rows.readUInt32LE(i * 40 + 12), size: rows.readUInt32LE(i * 40 + 16), raw: rows.readUInt32LE(i * 40 + 20) }));
    const offsetOf = (address) => {
      const s = sections.find((x) => address >= x.from && address < x.from + x.size);
      if (!s) throw new Error('not a whole program file');
      return address - s.from + s.raw;
    };
    const names = [];
    for (let row = offsetOf(table); ; row += 20) {
      const name = at(row, 20).readUInt32LE(12);
      if (!name) return names;
      const text = at(offsetOf(name), 260);
      names.push(text.toString('latin1', 0, text.indexOf(0)));
    }
  } finally {
    fs.closeSync(fd);
  }
}

/** Where Windows looks for a library besides the folder of the file that asks: its own folders, Office's, and the PATH's on a drive (a share may take seconds to answer). */
export function windowsLooksIn(env = process.env) {
  const root = env.SystemRoot || env.windir || 'C:\\Windows';
  const listed = Object.entries(env).find(([k]) => k.toUpperCase() === 'PATH')?.[1] || '';
  return [path.join(root, 'System32'), root, path.dirname(process.execPath), ...listed.split(path.delimiter).filter((d) => /^[a-z]:[\\/]/i.test(d))];
}

/**
 * The Visual C++ runtime files an add-on asks for, each with the folder of
 * the file that asks. A file that cannot be read is passed over: whether it
 * loads is then found by loading it.
 * @param {string} dir      the add-on's folder
 * @param {string[]} files  its files, as its manifest names them
 * @returns {{ name: string, beside: string }[]}
 */
export function runtimeNeeds(dir, files) {
  const needs = new Map();
  for (const f of files.filter((x) => /\.(?:node|dll)$/i.test(x))) {
    const file = path.join(dir, ...f.split('/'));
    let names = [];
    try {
      names = importsOf(file);
    } catch {
      continue;
    }
    for (const name of names.filter(isRuntimeFile)) needs.set(`${path.dirname(file)}|${name.toLowerCase()}`, { name, beside: path.dirname(file) });
  }
  return [...needs.values()];
}

/** The names among `needs` that are nowhere Windows would look, each once. */
export function runtimeMissing(needs, folders = windowsLooksIn()) {
  const gone = needs.filter((n) => ![n.beside, ...folders].some((d) => fs.existsSync(path.join(d, n.name))));
  return [...new Set(gone.map((n) => n.name))];
}
