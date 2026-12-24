// The picture tools of the AI tools (apps/desktop/main/mcp/picture-tools.js):
// finding pictures, a smaller set in a new folder, a sheet of small copies,
// and a changed copy of one picture. What must hold: nothing in a Locker
// folder is found, counted or read; the originals are never written to and
// no file is written over; the camera's details stay out of a copy unless
// asked for, and the answer says which; a picture too large, a damaged one
// and a long set end in a clear answer; and the app that is not installed
// is named plainly.

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { createRequire } from 'node:module';

import { createTools } from '../apps/desktop/main/mcp/tools.js';
import { MODE_KEY, FOLDERS_KEY, readLog, newFileIn } from '../apps/desktop/main/mcp/access.js';
import { pictureHandlers, detailsLine, PICTURE_LIMITS } from '../apps/desktop/main/mcp/picture-tools.js';
import { lockerWatch, isLockerName, LOCKER_MARKS } from '../apps/desktop/main/mcp/locker-marks.js';
import { isLockerOwn, OPEN_DIR } from '../apps/desktop/main/extras/locker/rules.js';
import { FOLDER_KEYS } from '../apps/desktop/main/extras/locker/keys.js';
import { LOADED_KEY, TOOL_PACK } from '../apps/desktop/main/pack-tools.js';
import { createPicturesService, SHEET } from '../apps/desktop/main/pictures.js';
import { createImageService } from '../apps/desktop/main/image.js';
import { createPictureHost } from '@rutba/imaging/work';
import { encodeJpeg, decodeJpeg } from '../packages/imaging/src/codecs/jpeg.js';
import { encodePng, decodePng } from '@rutba/imaging/png';
import { readMetadata, jpegWithExif } from '@rutba/imaging/exif';
import { cameraBlock, THUMB, tiffBlock } from './exif-fixtures.js';

const { openPdf } = createRequire(import.meta.url)('@rutba/pdf/reader');

const host = createPictureHost({ threads: 2 });
const dirs = [];
test.after(async () => {
  await host.close();
  for (const d of dirs) fs.rmSync(d, { recursive: true, force: true });
});

const textOf = (r) => r.content.map((c) => c.text).join('\n');
const has = (bytes, part) => Buffer.from(bytes).includes(Buffer.from(part));

function flat(width, height, colour = [200, 60, 40]) {
  const rgba = new Uint8Array(width * height * 4);
  for (let i = 0; i < width * height; i++) rgba.set([colour[0], colour[1], colour[2], 255], i * 4);
  return rgba;
}
/** Red over the left half, blue over the right: which way up a copy stands can be read from it. */
function halves(width, height) {
  const rgba = new Uint8Array(width * height * 4);
  for (let y = 0; y < height; y++) for (let x = 0; x < width; x++) rgba.set(x < width / 2 ? [220, 30, 30, 255] : [30, 30, 220, 255], (y * width + x) * 4);
  return rgba;
}
const jpeg = (width, height, colour) => encodeJpeg(flat(width, height, colour), width, height, { quality: 90 });
const png = (width, height, colour) => encodePng(flat(width, height, colour), width, height);
/** A photo taken with the camera on its side: stored 64 by 48, shown turned a quarter clockwise, with a place and a small picture in its details. */
const sidePhoto = () => jpegWithExif(encodeJpeg(halves(64, 48), 64, 48, { quality: 92 }), cameraBlock());

/**
 * A profile with a folder where new files may be made (`work`) and one that
 * is only read (`read`), and the tools over them with both apps' services.
 */
function setup({ ocr = null, services = true, loaded = null } = {}) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-pictures-'));
  dirs.push(dir);
  const work = path.join(dir, 'work');
  const read = path.join(dir, 'read-only');
  fs.mkdirSync(work);
  fs.mkdirSync(read);
  const settings = { [MODE_KEY]: 'always', [FOLDERS_KEY]: [work, { path: read, step: 'read' }], ...(loaded ? { [LOADED_KEY]: loaded } : {}) };
  const pictures = createPicturesService({ host });
  const image = createImageService({ host });
  const tools = createTools({
    settings: () => settings,
    dataDir: dir,
    ocr,
    pictures: async () => (services ? pictures : null),
    image: async () => (services ? image : null),
  });
  const put = (name, bytes, folder = work) => {
    const file = path.join(folder, name);
    fs.mkdirSync(path.dirname(file), { recursive: true });
    fs.writeFileSync(file, bytes);
    return file;
  };
  return { dir, work, read, tools, put, pictures, image };
}
/** Every file below a folder, by its path from there. */
function below(dir, at = '') {
  return fs.readdirSync(path.join(dir, at), { withFileTypes: true }).flatMap((e) => (e.isDirectory() ? below(dir, path.join(at, e.name)) : [path.join(at, e.name)])).sort();
}

test('the names the tools know a Locker folder by are the Locker\'s own', () => {
  assert.ok(LOCKER_MARKS.includes(FOLDER_KEYS));
  assert.ok(isLockerName(OPEN_DIR));
  const names = [FOLDER_KEYS, OPEN_DIR, '.rutbalocker', '.rutbalocker-keys', '.rlocker-old', 'holiday.jpg.rlock', 'big.mov.rlock.d', `.rl-${'0a'.repeat(12)}.part`,
    'holiday.jpg', '.rl-short.part', 'rlock', '.rutba', 'notes.rlock.txt', '.rutbalocker.txt', 'Pictures'];
  for (const name of names) assert.equal(isLockerName(name), isLockerOwn(name), name);
  for (const mark of LOCKER_MARKS) assert.equal(isLockerOwn(mark), true, mark);
});

test('a folder is the Locker\'s by its own marks, and so is everything below it', () => {
  const { work, put } = setup();
  put('plain/a.png', png(4, 4));
  put('safe/.rutbalocker-keys', '{}');
  put('safe/deep/deeper/a.png', png(4, 4));
  put('open/.rutbalocker', '{}');
  put('open/a.png', png(4, 4));
  const watch = lockerWatch();
  assert.equal(watch.within(path.join(work, 'plain')), false);
  assert.equal(watch.within(path.join(work, 'safe')), true);
  assert.equal(watch.within(path.join(work, 'safe', 'deep', 'deeper')), true);
  assert.equal(watch.within(path.join(work, 'open')), true);
  assert.equal(watch.within(path.join(work, 'plain', '.rutba-open')), true);
  assert.equal(watch.holds(path.join(work, 'plain', 'a.png')), false);
  assert.equal(watch.holds(path.join(work, 'plain', 'a.png.rlock')), true);
  assert.equal(watch.holds(path.join(work, 'safe', 'deep', 'deeper', 'a.png')), true);
});

test('pictures are found by name and by day, the newest first, each with its facts', async () => {
  const { tools, work, put } = setup();
  put('holiday/side.jpg', sidePhoto());
  const old = put('holiday/beach one.png', png(30, 20));
  fs.utimesSync(old, new Date(2024, 5, 1, 12, 0, 0), new Date(2024, 5, 1, 12, 0, 0));
  put('notes.txt', 'not a picture');
  put('.hidden/secret.png', png(5, 5));

  const all = textOf(await tools.call('find_pictures', {}));
  assert.match(all, /^2 pictures were found, the newest first\.$/m);
  const lines = all.split('\n');
  assert.equal(lines[1], `${path.join(work, 'holiday', 'side.jpg')}\tJPEG\t48 by 64\t${Math.max(1, Math.round(sidePhoto().length / 1024))} KB\ttaken 2026-10-27 09:15\tholds a place`);
  assert.match(lines[2], /beach one\.png\tPNG\t30 by 20\t1 KB\tfile dated 2024-06-01 12:00$/);
  assert.doesNotMatch(all, /secret|notes\.txt/);

  assert.match(textOf(await tools.call('find_pictures', { name: 'beach' })), /^1 picture was found/);
  assert.match(textOf(await tools.call('find_pictures', { name: '*.JPG' })), /side\.jpg/);
  assert.match(textOf(await tools.call('find_pictures', { name: 's?de.*' })), /side\.jpg/);
  assert.match(textOf(await tools.call('find_pictures', { name: '*e*n*' })), /beach one\.png/, 'the last star gone back to');
  for (const name of ['side.jp?g', '?side.jpg', '*.jp', '[s]*.jpg', 'side+*']) {
    assert.equal(textOf(await tools.call('find_pictures', { name })), 'No pictures were found.', name);
  }
  put(`holiday/${'a'.repeat(120)}.gif`, png(5, 5));
  const asked = Date.now();
  assert.equal(textOf(await tools.call('find_pictures', { name: `${'*a'.repeat(40)}*b` })), 'No pictures were found.');
  assert.ok(Date.now() - asked < 5000, 'many stars take no time');
  fs.rmSync(path.join(work, 'holiday', `${'a'.repeat(120)}.gif`));
  assert.match(textOf(await tools.call('find_pictures', { name: 'one beach', folder: 'holiday' })), /beach one\.png/);
  assert.equal(textOf(await tools.call('find_pictures', { name: 'mountain' })), 'No pictures were found.');
  const day = textOf(await tools.call('find_pictures', { from_day: '2026-10-27', to_day: '2026-10-27' }));
  assert.match(day, /^1 picture was found/);
  assert.match(day, /side\.jpg/);
  assert.equal(textOf(await tools.call('find_pictures', { to_day: '2023-12-31' })), 'No pictures were found.');
  const one = textOf(await tools.call('find_pictures', { limit: 1 }));
  assert.match(one, /^2 pictures were found; the newest 1 are listed\.$/m);
  assert.equal(one.split('\n').length, 2);

  for (const [args, said] of [[{ from_day: 'last week' }, /from_day is a day written as/], [{ from_day: '2026-10-28', to_day: '2026-10-27' }, /from_day is later than to_day/], [{ limit: 0 }, /limit is a whole number from 1 to 200/], [{ folder: '..' }, /outside them/]]) {
    const r = await tools.call('find_pictures', args);
    assert.equal(r.isError, true, JSON.stringify(args));
    assert.match(textOf(r), said);
  }
});

test('nothing in a Locker folder is found or counted, locked or open, however deep it lies', async () => {
  const { tools, work, read, put } = setup();
  put('family/one.png', png(8, 8));
  // A Locker folder inside a folder the tools may read, standing open: its pictures lie plain.
  put('family/private/.rutbalocker-keys', '{}');
  put('family/private/.rutbalocker', '{}');
  put('family/private/passport.jpg', sidePhoto());
  put('family/private/scans/deeper/letter.png', png(8, 8));
  // One with only its rules file, one locked, and the Locker's own folders of plain and old copies.
  put('family/rules-only/.rutbalocker', '{}');
  put('family/rules-only/card.png', png(8, 8));
  put('family/locked.jpg.rlock', 'sealed');
  put('family/.rutba-open/plain-copy.png', png(8, 8));
  put('family/.rlocker-old/older.png', png(8, 8));
  put('vault/.rutbalocker-keys', '{}', read);
  put('vault/id.png', png(8, 8), read);

  const all = textOf(await tools.call('find_pictures', {}));
  assert.equal(all, `1 picture was found, the newest first.\n${[path.join(work, 'family', 'one.png'), 'PNG', '8 by 8', '1 KB'].join('\t')}\tfile dated ${all.split('file dated ')[1]}`);
  assert.doesNotMatch(all, /passport|letter|card|plain-copy|older|locked|vault|id\.png|Locker/);
  assert.equal(textOf(await tools.call('find_pictures', { name: 'passport' })), 'No pictures were found.');

  // Named outright, a Locker folder and a file in one are refused, and nothing is made.
  const before = below(work);
  const refusals = [
    ['find_pictures', { folder: 'family/private' }, /private is a Locker folder, and the picture tools read nothing there\./],
    ['find_pictures', { folder: 'family/private/scans' }, /scans is a Locker folder/],
    ['find_pictures', { folder: path.join(read, 'vault') }, /vault is a Locker folder/],
    ['copy_pictures_resized', { pictures: ['family/one.png', 'family/private/passport.jpg'], to_folder: 'small', longest_side: 32 }, /passport\.jpg is in a Locker folder, and the picture tools read nothing there\./],
    ['copy_pictures_resized', { folder: 'family/rules-only', to_folder: 'small', longest_side: 32 }, /rules-only is a Locker folder/],
    ['copy_pictures_resized', { folder: 'family', to_folder: 'family/private/small', longest_side: 32 }, /make nothing in a Locker folder/],
    ['make_contact_sheet', { pictures: ['family/.rutba-open/plain-copy.png'], to: 'sheet.pdf' }, /plain-copy\.png is in a Locker folder/],
    ['make_contact_sheet', { folder: 'family', to: 'family/private/sheet.pdf' }, /make nothing in a Locker folder/],
    ['resize_picture', { path: 'family/private/passport.jpg', to: 'p.jpg', width: 10 }, /passport\.jpg is in a Locker folder/],
    ['convert_picture', { path: 'family/one.png', to: 'family/rules-only/one.jpg' }, /make nothing in a Locker folder/],
    ['turn_picture', { path: path.join(read, 'vault', 'id.png'), to: 't.png', turn: 90 }, /id\.png is in a Locker folder/],
  ];
  for (const [name, args, said] of refusals) {
    const r = await tools.call(name, args);
    assert.equal(r.isError, true, `${name} ${JSON.stringify(args)}`);
    assert.match(textOf(r), said);
  }
  assert.deepEqual(below(work), before, 'a refusal writes nothing');

  // A set taken from the folder holds only what is not the Locker's.
  const copied = textOf(await tools.call('copy_pictures_resized', { folder: 'family', to_folder: 'small', longest_side: 32 }));
  assert.match(copied, /^Copied 1 picture into /);
  assert.deepEqual(fs.readdirSync(path.join(work, 'small')), ['one.png']);
});

test('when the folder the tools may read lies inside a Locker folder, nothing in it is found', async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-pictures-'));
  dirs.push(dir);
  const inside = path.join(dir, 'safe', 'photos');
  fs.mkdirSync(inside, { recursive: true });
  fs.writeFileSync(path.join(dir, 'safe', '.rutbalocker-keys'), '{}');
  fs.writeFileSync(path.join(inside, 'a.png'), png(8, 8));
  const pictures = createPicturesService({ host });
  const tools = createTools({ settings: () => ({ [MODE_KEY]: 'always', [FOLDERS_KEY]: [inside] }), dataDir: dir, pictures: async () => pictures });
  assert.equal(textOf(await tools.call('find_pictures', {})), 'No pictures were found.');
  const r = await tools.call('make_contact_sheet', { pictures: ['a.png'], to: 'sheet.pdf' });
  assert.equal(r.isError, true);
  assert.match(textOf(r), /a\.png is in a Locker folder/);
  assert.deepEqual(fs.readdirSync(inside), ['a.png']);
});

test('pictures are found by the words in them when Text recognition is there, and said plainly when it is not', async () => {
  const seen = [];
  const ocr = {
    available: async () => true,
    // The stand-in reads a picture by its width: the PNG it is handed is the picture, made ready for reading.
    recognize: async ({ image, languages }) => {
      const pic = decodePng(image);
      seen.push({ width: pic.width, languages });
      if (pic.width === 13) throw new Error('unreadable');
      return { text: pic.width === 40 ? 'Invoice 2041\nTotal due 310.00' : 'Boarding pass' };
    },
  };
  const { tools, put } = setup({ ocr });
  put('scans/invoice.png', png(40, 30));
  put('scans/pass.jpg', jpeg(24, 16));
  put('scans/blank.png', png(13, 13));
  const found = textOf(await tools.call('find_pictures', { words: 'invoice TOTAL', languages: ['eng', 'urd'] }));
  assert.match(found, /^1 picture was found, the newest first\.$/m);
  assert.match(found, /invoice\.png/);
  assert.doesNotMatch(found, /pass\.jpg|blank\.png\t/);
  assert.match(found, /^The words were read in 2 pictures, the newest first\.$/m);
  assert.match(found, /^1 picture could not be read for words\.$/m);
  assert.deepEqual(seen.map((s) => s.width).sort((a, b) => a - b), [13, 24, 40]);
  assert.deepEqual(seen[0].languages, ['eng', 'urd']);
  assert.doesNotMatch(found, /Invoice 2041|310\.00/, 'the words read are not given back by a search');

  const none = setup();
  none.put('a.png', png(8, 8));
  const r = await none.tools.call('find_pictures', { words: 'invoice' });
  assert.equal(r.isError, true);
  assert.match(textOf(r), /needs Text recognition, which is not installed on this computer\. Add it in Rutba Office with Add or remove apps\. Nothing was looked for\./);
});

test('only so many pictures are read for words in one call, and the answer says how many were not', async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-pictures-'));
  dirs.push(dir);
  for (let i = 0; i < 5; i++) fs.writeFileSync(path.join(dir, `p${i}.png`), png(8 + i, 8));
  const pictures = createPicturesService({ host });
  let read = 0;
  const handlers = pictureHandlers({ pictures: async () => pictures, ocr: { available: async () => true, recognize: async () => ({ text: `word ${++read}` }) }, limits: { words: 3 } });
  const said = textOf(await handlers.find_pictures({ words: 'word' }, [dir]));
  assert.equal(read, 3);
  assert.match(said, /^3 pictures were found/);
  assert.match(said, /^2 more pictures fit the rest of what was asked and were not read for words: one call reads 3 at most, for a limited time\. Narrow it by date, name or folder and ask again\.$/m);
});

test('a smaller set: copies stand upright in a new folder, the originals as they were, the details left out unless asked for', async () => {
  const { tools, work, read, put } = setup();
  const photo = put('trip/side.jpg', sidePhoto());
  const plain = put('trip/plain.png', png(100, 40));
  const originals = [photo, plain].map((f) => fs.readFileSync(f));

  const said = textOf(await tools.call('copy_pictures_resized', { folder: 'trip', to_folder: 'out/small', longest_side: 32 }));
  assert.equal(said, [
    `Copied 2 pictures into ${path.join(work, 'out', 'small')}, each inside 32 pixels on its longer side and upright. The originals are as they were.`,
    '1 original held camera details, 1 of them the place the photo was taken: none of it is in the copies.',
  ].join('\n'));
  assert.deepEqual(fs.readdirSync(path.join(work, 'out', 'small')).sort(), ['plain.png', 'side.jpg']);
  const copy = fs.readFileSync(path.join(work, 'out', 'small', 'side.jpg'));
  const pic = decodeJpeg(copy);
  assert.deepEqual([pic.width, pic.height], [24, 32], 'taken on its side, it stands upright');
  // The left of the stored picture is the top of the upright one: red above, blue below.
  const at = (x, y) => [...pic.rgba.slice((y * pic.width + x) * 4, (y * pic.width + x) * 4 + 3)];
  assert.ok(at(12, 4)[0] > 150 && at(12, 4)[2] < 100, `the top is red: ${at(12, 4)}`);
  assert.ok(at(12, 28)[2] > 150 && at(12, 28)[0] < 100, `the foot is blue: ${at(12, 28)}`);
  assert.equal(has(copy, 'Rutba'), false, 'no maker');
  assert.equal(has(copy, 'Test Phone 7'), false, 'no model');
  assert.equal(has(copy, 'Exif'), false, 'no details at all');
  assert.equal(has(copy, THUMB), false, 'no small picture');
  const small = decodePng(fs.readFileSync(path.join(work, 'out', 'small', 'plain.png')));
  assert.deepEqual([small.width, small.height], [32, 13]);
  assert.deepEqual([photo, plain].map((f) => fs.readFileSync(f)), originals, 'the originals are as they were');

  const camera = textOf(await tools.call('copy_pictures_resized', { pictures: [photo], to_folder: 'out/camera', longest_side: 32, details: 'camera' }));
  assert.match(camera, /^1 original held camera details, which are in the copies\. The place the photo was taken, held by 1, was left out\. The small picture inside the details is not carried\.$/m);
  const kept = fs.readFileSync(path.join(work, 'out', 'camera', 'side.jpg'));
  const meta = readMetadata(kept);
  assert.equal(meta.exif.make, 'Rutba');
  assert.equal(meta.exif.latitude ?? null, null, 'no place');
  assert.equal(has(kept, THUMB), false);
  assert.ok((meta.exif.orientation ?? 1) === 1, 'upright pixels are not turned a second time');
  assert.deepEqual([decodeJpeg(kept).width, decodeJpeg(kept).height], [24, 32]);

  const all = textOf(await tools.call('copy_pictures_resized', { pictures: [photo], to_folder: 'out/all', longest_side: 32, details: 'all', format: 'jpeg' }));
  assert.match(all, /which are in the copies\. The place the photo was taken is in 1 copy\. The small picture inside the details is not carried\.$/m);
  const whole = fs.readFileSync(path.join(work, 'out', 'all', 'side.jpg'));
  assert.ok(Math.abs(readMetadata(whole).exif.latitude - 51.507) < 0.001, 'the place is there when asked for');
  assert.equal(has(whole, THUMB), false, 'the small picture is never carried');

  const asPng = textOf(await tools.call('copy_pictures_resized', { pictures: [photo], to_folder: 'out/png', longest_side: 32, details: 'all', format: 'png' }));
  assert.match(asPng, /which are in the copies\. The place the photo was taken is in 1 copy\./);
  assert.deepEqual(fs.readdirSync(path.join(work, 'out', 'png')), ['side.png']);
  const pngCopy = fs.readFileSync(path.join(work, 'out', 'png', 'side.png'));
  assert.equal(readMetadata(pngCopy).exif.model, 'Test Phone 7', 'a PNG holds the details too');
  assert.equal(has(pngCopy, THUMB), false);
  assert.deepEqual([decodePng(pngCopy).width, decodePng(pngCopy).height], [24, 32]);

  // Where new files may not be made, and what is asked wrongly: nothing is made.
  const before = below(work);
  for (const [args, said2] of [
    [{ folder: 'trip', to_folder: path.join(read, 'small'), longest_side: 32 }, /may only read|read only|Read only/i],
    [{ folder: 'trip', to_folder: '../elsewhere', longest_side: 32 }, /outside them/],
    [{ folder: 'trip', to_folder: 'x', longest_side: 5 }, /longest_side is a whole number from 16 to 20000/],
    [{ folder: 'trip', to_folder: 'x', longest_side: 32, details: 'everything' }, /details is none/],
    [{ folder: 'trip', to_folder: 'x', longest_side: 32, format: 'gif' }, /format is same/],
    [{ folder: 'trip', pictures: [photo], to_folder: 'x', longest_side: 32 }, /one of the two/],
    [{ to_folder: 'x', longest_side: 32 }, /one of the two/],
    [{ folder: 'out', to_folder: 'x', longest_side: 32 }, /There are no pictures in that folder/],
  ]) {
    const r = await tools.call('copy_pictures_resized', args);
    assert.equal(r.isError, true, JSON.stringify(args));
    assert.match(textOf(r), said2);
  }
  assert.deepEqual(below(work), before);
  assert.deepEqual(fs.readdirSync(read), []);
});

test('a copy that is already there is left as it is, and asking again does the rest', async () => {
  const { tools, work, put } = setup();
  put('set/a.png', png(40, 40));
  put('set/b.png', png(40, 40));
  put('set/a.jpg', jpeg(40, 40));
  const mine = put('out/a.png', 'my own file');
  const said = textOf(await tools.call('copy_pictures_resized', { folder: 'set', to_folder: 'out', longest_side: 16 }));
  assert.match(said, /^Copied 2 pictures into /);
  assert.match(said, /^1 copy was already there and left as it is, since nothing is written over: a\.png\.$/m);
  assert.equal(fs.readFileSync(mine, 'utf8'), 'my own file');
  const again = textOf(await tools.call('copy_pictures_resized', { folder: 'set', to_folder: 'out', longest_side: 16 }));
  assert.match(again, /^No picture was copied\.$/m);
  assert.match(again, /^3 copies were already there and left as they are/m);

  // Two pictures whose copies would bear one name get names of their own.
  const both = textOf(await tools.call('copy_pictures_resized', { folder: 'set', to_folder: 'jpegs', longest_side: 16, format: 'jpeg' }));
  assert.match(both, /^Copied 3 pictures/);
  assert.deepEqual(fs.readdirSync(path.join(work, 'jpegs')).sort(), ['a (2).jpg', 'a.jpg', 'b.jpg']);
});

test('a damaged picture and one too large are refused by name, and the rest of a set is still done', async () => {
  const { tools, work, put } = setup();
  put('set/good.png', png(40, 40));
  const whole = jpeg(64, 64);
  put('set/torn.jpg', whole.slice(0, Math.floor(whole.length / 2)));
  put('set/not-a-picture.png', 'these are words, not a picture');
  // A PNG that says it is 30000 by 30000: its first bytes are enough to refuse it.
  const huge = Buffer.from(png(4, 4));
  huge.writeUInt32BE(30000, 16);
  huge.writeUInt32BE(30000, 20);
  put('set/vast.png', huge);

  const said = textOf(await tools.call('copy_pictures_resized', { folder: 'set', to_folder: 'out', longest_side: 16 }));
  assert.match(said, /^Copied 1 picture into /);
  assert.match(said, /^3 pictures could not be copied: /m);
  assert.match(said, /: not-a-picture\.png \(This file is not a picture Rutba Office knows\.\), torn\.jpg \(This JPEG picture is damaged: a part of it is cut short\.\), vast\.png \(/, 'named in the order of the set');
  assert.match(said, /vast\.png \(This PNG picture is 30000 × 30000 pixels, larger than the 64 megapixels/);
  assert.deepEqual(fs.readdirSync(path.join(work, 'out')), ['good.png']);

  const before = below(work);
  for (const [name, said2] of [['vast.png', /larger than the 64 megapixels/], ['torn.jpg', /./], ['not-a-picture.png', /./]]) {
    const r = await tools.call('resize_picture', { path: `set/${name}`, to: `made/${name}.jpg`, width: 10 });
    assert.equal(r.isError, true, name);
    assert.match(textOf(r), said2);
    assert.match(textOf(r), / Nothing was made\.$/);
  }
  assert.deepEqual(below(work), before, 'no file and no folder is left by a refusal');
  assert.equal(fs.existsSync(path.join(work, 'made')), false);

  const sheet = await tools.call('make_contact_sheet', { pictures: ['set/torn.jpg', 'set/not-a-picture.png'], to: 'none.pdf' });
  assert.equal(sheet.isError, true);
  assert.match(textOf(sheet), /^None of the pictures could be read, so no sheet was made: torn\.jpg \(/);
  assert.equal(fs.existsSync(path.join(work, 'none.pdf')), false);
});

test('several hundred pictures: more than a call takes is refused with the count, and a long set is done in parts', async () => {
  const { tools, work, put } = setup();
  const one = png(24, 24);
  for (let i = 0; i < 320; i++) put(`many/p${String(i).padStart(3, '0')}.png`, one);

  const many = Array.from({ length: PICTURE_LIMITS.set + 1 }, (_, i) => `many/p${String(i % 320).padStart(3, '0')}.png`);
  const tooMany = await tools.call('copy_pictures_resized', { pictures: many, to_folder: 'out', longest_side: 16 });
  assert.equal(tooMany.isError, true);
  assert.match(textOf(tooMany), /^501 pictures were named, and a set is copied 500 at most in one call\. Nothing was made\. Ask again with part of the set: by date, by name or by folder\.$/);
  const sheet = await tools.call('make_contact_sheet', { folder: 'many', to: 'sheet.pdf' });
  assert.equal(sheet.isError, true);
  assert.match(textOf(sheet), /^That folder holds 320 pictures, and a sheet shows 120 at most in one call\. Nothing was made\./);
  assert.deepEqual(fs.readdirSync(work), ['many']);

  // The window's clock goes on ticking while the set is worked: the pixels are in threads of their own.
  let longest = 0;
  let last = Date.now();
  const tick = setInterval(() => {
    longest = Math.max(longest, Date.now() - last);
    last = Date.now();
  }, 10);
  const began = Date.now();
  const said = textOf(await tools.call('copy_pictures_resized', { folder: 'many', to_folder: 'out', longest_side: 16 }));
  clearInterval(tick);
  const took = Date.now() - began;
  assert.match(said, /^Copied 320 pictures into /);
  assert.equal(fs.readdirSync(path.join(work, 'out')).length, 320);
  assert.ok(longest < Math.max(250, took / 3), `the asking thread was never held for long: ${longest} ms of ${took}`);
  const found = textOf(await tools.call('find_pictures', { folder: 'many', limit: 3 }));
  assert.match(found, /^320 pictures were found; the newest 3 are listed\.$/m);

  // With no time to start more than the first few, the answer says what is left, and asking again goes on from there.
  const pictures = createPicturesService({ host });
  const handlers = pictureHandlers({ pictures: async () => pictures, limits: { startMs: -1, atOnce: 1 } });
  const made = (given, extensions) => newFileIn([work], given, extensions, []);
  const part = textOf(await handlers.copy_pictures_resized({ folder: 'many', to_folder: 'part', longest_side: 16 }, [work], made));
  assert.match(part, /^No picture was copied\.\n320 pictures are still to do: one call works for a limited time\. Ask again with the same pictures and folder, and the rest are copied; those already there are left as they are\.$/);
  assert.equal(fs.existsSync(path.join(work, 'part')), false, 'a folder nothing came to be in is taken away again');
});

test('a sheet of small copies: a PDF with every picture and its name, an unreadable one as an empty frame', async () => {
  const { tools, work, put } = setup();
  for (let i = 0; i < 23; i++) put(`set/p${String(i).padStart(2, '0')}.png`, png(30 + i, 20, [10 * i, 100, 200]));
  put('set/side.jpg', sidePhoto());
  put('set/torn.png', 'not a picture');
  put('set/نقشہ.png', png(20, 20));
  const originals = below(path.join(work, 'set')).map((f) => fs.readFileSync(path.join(work, 'set', f)));

  const said = textOf(await tools.call('make_contact_sheet', { folder: 'set', to: 'sheets/all.pdf', title: 'Trip' }));
  assert.equal(said.split('\n')[0], `Made ${path.join(work, 'sheets', 'all.pdf')}: 25 pictures on 2 pages, each with its file name. The pictures themselves are as they were.`);
  assert.match(said, /^1 picture could not be read and stands as an empty frame: torn\.png \(/m);
  const pdf = openPdf(fs.readFileSync(path.join(work, 'sheets', 'all.pdf')));
  assert.equal(pdf.pageCount, Math.ceil(26 / (SHEET.across * SHEET.down)));
  assert.deepEqual(below(path.join(work, 'set')).map((f) => fs.readFileSync(path.join(work, 'set', f))), originals);

  const over = await tools.call('make_contact_sheet', { folder: 'set', to: 'sheets/all.pdf' });
  assert.equal(over.isError, true);
  assert.match(textOf(over), /already exists, and the AI tools never overwrite a file/);
  const wrong = await tools.call('make_contact_sheet', { folder: 'set', to: 'sheets/all.docx' });
  assert.equal(wrong.isError, true);
  assert.match(textOf(wrong), /must end in \.pdf/);
});

test('a contact sheet that cannot be written whole leaves no file and no new folder (B230)', async (t) => {
  const { tools, work, put } = setup();
  put('set/a.png', png(20, 20));
  const real = fs.writeFileSync;
  let part = false;
  // The disk fills after the first bytes.
  t.mock.method(fs, 'writeFileSync', (to, bytes, ...more) => {
    if (typeof to !== 'number' && !String(to).endsWith('all.pdf')) return real(to, bytes, ...more);
    real(to, Buffer.from(bytes).subarray(0, 10), ...more);
    part = true;
    throw Object.assign(new Error('ENOSPC: no space left on device, write'), { code: 'ENOSPC' });
  });
  const said = await tools.call('make_contact_sheet', { folder: 'set', to: 'sheets/all.pdf' });
  t.mock.restoreAll();
  assert.equal(part, true, 'some of it was written');
  assert.equal(said.isError, true);
  assert.equal(fs.existsSync(path.join(work, 'sheets')), false);
  assert.deepEqual(fs.readdirSync(path.join(work, 'set')), ['a.png']);
});

test('a changed copy of one picture: resized, cropped, turned, in another format, always a new file', async () => {
  const { tools, work, read, put } = setup();
  const photo = put('side.jpg', sidePhoto());
  const original = fs.readFileSync(photo);
  const kb = (file) => `${Math.max(1, Math.round(fs.statSync(file).size / 1024))} KB`;

  const resized = textOf(await tools.call('resize_picture', { path: 'side.jpg', to: 'made/half.png', width: 24 }));
  assert.equal(resized, [
    `Made ${path.join(work, 'made', 'half.png')}: PNG, 24 by 32 pixels, ${kb(path.join(work, 'made', 'half.png'))}.`,
    'From side.jpg: JPEG, 48 by 64 pixels as it stands upright. The original is as it was.',
    'The camera\'s details were left out of the copy, and so was the place the photo was taken.',
  ].join('\n'));
  const half = decodePng(fs.readFileSync(path.join(work, 'made', 'half.png')));
  assert.deepEqual([half.width, half.height], [24, 32]);

  const cropped = textOf(await tools.call('crop_picture', { path: 'side.jpg', to: 'made/top.jpg', x: 0, y: 0, width: 48, height: 20, details: 'camera' }));
  assert.match(cropped, /^Made .*top\.jpg: JPEG, 48 by 20 pixels, /);
  assert.match(cropped, /^The camera's details are in the copy; the place the photo was taken was left out\. The small picture inside the details is not carried\.$/m);
  const top = fs.readFileSync(path.join(work, 'made', 'top.jpg'));
  const topPic = decodeJpeg(top);
  assert.ok(topPic.rgba[0] > 150 && topPic.rgba[2] < 100, 'the top of the upright picture is the red half');
  assert.equal(readMetadata(top).exif.make, 'Rutba');
  assert.equal(readMetadata(top).exif.latitude ?? null, null);
  assert.equal(has(top, THUMB), false);

  const turned = textOf(await tools.call('turn_picture', { path: 'side.jpg', to: 'made/turned.bmp', turn: 90, details: 'all' }));
  assert.match(turned, /^Made .*turned\.bmp: BMP, 64 by 48 pixels, /);
  assert.match(turned, /^A BMP picture holds no camera details, so none are in the copy\.$/m);

  const converted = textOf(await tools.call('convert_picture', { path: 'side.jpg', to: 'made/same.tif', details: 'all' }));
  assert.match(converted, /^Made .*same\.tif: TIFF, 48 by 64 pixels, /);
  const kept = textOf(await tools.call('convert_picture', { path: 'side.jpg', to: 'made/whole.jpg', details: 'all', quality: 70 }));
  assert.match(kept, /^The camera's details are in the copy, with the place the photo was taken\. The small picture inside the details is not carried\.$/m);
  const whole = fs.readFileSync(path.join(work, 'made', 'whole.jpg'));
  assert.ok(Math.abs(readMetadata(whole).exif.longitude + 0.1278) < 0.001);
  assert.equal(has(whole, THUMB), false);
  const plain = put('plain.png', png(10, 10));
  assert.match(textOf(await tools.call('convert_picture', { path: plain, to: 'made/plain.jpg' })), /^The original held no camera details\.$/m);
  assert.deepEqual(fs.readFileSync(photo), original, 'the original is as it was');

  const before = below(work);
  const mine = path.join(work, 'made', 'half.png');
  const mineBytes = fs.readFileSync(mine);
  for (const [name, args, said] of [
    ['resize_picture', { path: 'side.jpg', to: 'made/half.png', width: 10 }, /half\.png already exists, and the AI tools never overwrite a file/],
    ['convert_picture', { path: 'side.jpg', to: 'side.jpg' }, /already exists/],
    ['convert_picture', { path: 'side.jpg', to: path.join(read, 'copy.jpg') }, /copy\.jpg|read/i],
    ['convert_picture', { path: 'side.jpg', to: 'made/x.gif' }, /must end in/],
    ['convert_picture', { path: 'side.jpg', to: '../x.jpg' }, /outside them/],
    ['convert_picture', { path: 'missing.jpg', to: 'made/m.jpg' }, /./],
    ['resize_picture', { path: 'side.jpg', to: 'made/r.jpg' }, /Give the new width, the new height, both, or longest_side\./],
    ['resize_picture', { path: 'side.jpg', to: 'made/r.jpg', width: 10, longest_side: 10 }, /Give longest_side alone/],
    ['resize_picture', { path: 'side.jpg', to: 'made/r.jpg', width: 0 }, /width is a whole number from 1 to 20000/],
    ['crop_picture', { path: 'side.jpg', to: 'made/c.jpg', x: 40, y: 0, width: 20, height: 20 }, /Nothing was made\.$/],
    ['crop_picture', { path: 'side.jpg', to: 'made/c.jpg', x: 0, y: 0, width: 20 }, /height is a whole number/],
    ['turn_picture', { path: 'side.jpg', to: 'made/t.jpg', turn: 45 }, /turn is 90, 180 or 270/],
    ['convert_picture', { path: 'side.jpg', to: 'made/q.jpg', quality: 0 }, /quality is a whole number from 1 to 100/],
    ['convert_picture', { path: 'side.jpg', to: 'made/d.jpg', details: 'place' }, /details is none/],
  ]) {
    const r = await tools.call(name, args);
    assert.equal(r.isError, true, `${name} ${JSON.stringify(args)}`);
    assert.match(textOf(r), said, `${name} ${JSON.stringify(args)}`);
  }
  assert.deepEqual(below(work), before, 'a refusal writes nothing');
  assert.deepEqual(fs.readFileSync(mine), mineBytes);
  assert.deepEqual(fs.readdirSync(read), []);
});

test('the app that is not installed is named plainly, and its tools are not offered', async () => {
  const bare = setup({ services: false });
  bare.put('a.png', png(8, 8));
  for (const [name, args, app] of [
    ['find_pictures', {}, 'Pictures'], ['copy_pictures_resized', { folder: '.', to_folder: 'x', longest_side: 32 }, 'Pictures'], ['make_contact_sheet', { folder: '.', to: 'x.pdf' }, 'Pictures'],
    ['resize_picture', { path: 'a.png', to: 'b.png', width: 4 }, 'Image'], ['crop_picture', { path: 'a.png', to: 'b.png', x: 0, y: 0, width: 4, height: 4 }, 'Image'],
    ['turn_picture', { path: 'a.png', to: 'b.png', turn: 90 }, 'Image'], ['convert_picture', { path: 'a.png', to: 'b.jpg' }, 'Image'],
  ]) {
    const r = await bare.tools.call(name, args);
    assert.equal(r.isError, true, name);
    assert.equal(textOf(r), `${app} is not installed on this computer. Add it in Rutba Office with Add or remove apps.`);
    assert.equal(TOOL_PACK[name], app.toLowerCase());
  }
  assert.deepEqual(fs.readdirSync(bare.work), ['a.png']);

  const without = setup({ loaded: ['ai', 'word', 'image'] });
  without.put('a.png', png(8, 8));
  const offered = (await without.tools.list()).map((t) => t.name);
  assert.ok(offered.includes('resize_picture') && offered.includes('convert_picture'));
  assert.ok(!offered.includes('find_pictures') && !offered.includes('make_contact_sheet') && !offered.includes('copy_pictures_resized'));
  const r = await without.tools.call('find_pictures', {});
  assert.equal(r.isError, true);
  assert.match(textOf(r), /^The tool find_pictures is not offered: the app it works with is not installed in Rutba Office on this computer\.$/);
});

test('the log names the files a call used and nothing of what is in them', async () => {
  const { tools, dir, work, put } = setup();
  put('set/side.jpg', sidePhoto());
  await tools.call('copy_pictures_resized', { pictures: ['set/side.jpg'], to_folder: 'out', longest_side: 16, details: 'all' });
  await tools.call('find_pictures', { name: 'side', from_day: '2026-01-01' });
  await tools.call('convert_picture', { path: 'set/side.jpg', to: 'c.png' });
  const log = readLog(dir);
  assert.equal(log.length, 3);
  const written = JSON.stringify(log);
  assert.match(written, /copy_pictures_resized/);
  assert.match(written, /side\.jpg/);
  assert.doesNotMatch(written, /Test Phone 7|Rutba"|51\.50|0\.127|GPS|2026:10:27/, 'none of the photo\'s details');
  assert.ok(fs.existsSync(path.join(work, 'out', 'side.jpg')));
});

test('the words about the details say what was there and what was kept', () => {
  assert.equal(detailsLine({ camera: false, place: false }, { camera: false, place: false }, 'jpeg', 'all'), 'The original held no camera details.');
  assert.equal(detailsLine({ camera: true, place: false }, { camera: false, place: false }, 'jpeg', 'none'), 'The camera\'s details were left out of the copy.');
  assert.equal(detailsLine({ camera: true, place: false }, { camera: true, place: false }, 'jpeg', 'all'), 'The camera\'s details are in the copy. The small picture inside the details is not carried.');
});

test('a person\'s name among the camera\'s details: the tool says beforehand that it is kept, and the answer says when a copy holds one', async () => {
  const { tools, work, put } = setup();
  const NAME = 'Those details hold a person\'s name (who took the photo, who owns the camera, or its copyright line), and the name is in the copy.';
  const signed = put('signed.jpg', jpegWithExif(encodeJpeg(halves(64, 48), 64, 48, { quality: 92 }), tiffBlock({ ifd0: [[0x010f, 2, 'Rutba'], [0x013b, 2, 'Ann Example']] })));
  const photo = put('side.jpg', sidePhoto());

  // Every tool that takes details says so where the AI app reads what the choice means.
  const listed = (await tools.list()).filter((t) => t.inputSchema?.properties?.details);
  assert.ok(listed.length >= 5, `the tools that keep details: ${listed.map((t) => t.name)}`);
  for (const t of listed) assert.match(t.inputSchema.properties.details.description, /can hold a person's name .*the name stays in the copy/, t.name);

  const kept = textOf(await tools.call('resize_picture', { path: signed, to: 'made/kept.jpg', width: 32, details: 'camera' }));
  assert.ok(kept.split('\n').pop().endsWith(`The small picture inside the details is not carried. ${NAME}`), kept);
  assert.ok(has(fs.readFileSync(path.join(work, 'made', 'kept.jpg')), 'Ann Example'), 'and it is so');
  const left = textOf(await tools.call('resize_picture', { path: signed, to: 'made/left.jpg', width: 32 }));
  assert.doesNotMatch(left, /person's name/);
  assert.equal(has(fs.readFileSync(path.join(work, 'made', 'left.jpg')), 'Ann Example'), false);
  assert.doesNotMatch(textOf(await tools.call('resize_picture', { path: photo, to: 'made/nobody.jpg', width: 32, details: 'all' })), /person's name/, 'details that name nobody');

  const set = textOf(await tools.call('copy_pictures_resized', { pictures: [signed, photo], to_folder: 'out/named', longest_side: 32, details: 'camera' }));
  assert.match(set, /The small picture inside the details is not carried\. The details of 1 copy hold a person's name \(who took the photo, who owns the camera, or its copyright line\), and the name is in that copy\.$/m);
  assert.doesNotMatch(textOf(await tools.call('copy_pictures_resized', { pictures: [signed, photo], to_folder: 'out/bare', longest_side: 32 })), /person's name/);
});
