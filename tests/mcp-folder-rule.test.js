// The folder rule of the AI tools, held for each tool that names a file:
// nothing in a Locker folder is listed, read, made or changed, by its name or
// by where a link leads (mcp/locker-marks.js, through mcp/access.js
// resolveIn). The picture tools hold the same rule in their own words
// (tests/mcp-pictures.test.js). A tool that takes a file and has no case here
// fails the first test, so one added later cannot be missed.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { createTools, TOOL_LIST, READERS } from '../apps/desktop/main/mcp/tools.js';
import { createReachTools, REACH_TOOL_LIST } from '../apps/desktop/main/mcp/reach-tools.js';
import { MODE_KEY, FOLDERS_KEY, resolveIn, newFileIn, foldersOf } from '../apps/desktop/main/mcp/access.js';
import { RECORDER_KEY } from '../apps/desktop/main/mcp/reach.js';
import { renderPdf } from '@rutba/doc-view/export/pdf';
import { openDocx } from '@rutba/doc-view/backends/ooxml';

const textOf = (r) => (r?.content || []).map((c) => c.text).join('\n');

/** Two folders the tools may use, each with a Locker folder standing open in it, and a link in one that leads into the other's. */
async function setup() {
  const dir = fs.realpathSync.native(fs.mkdtempSync(path.join(os.tmpdir(), 'rutba-rule-')));
  const work = path.join(dir, 'work');
  const other = path.join(dir, 'other');
  const put = (name, bytes = 'x', root = work) => {
    const file = path.join(root, name);
    fs.mkdirSync(path.dirname(file), { recursive: true });
    fs.writeFileSync(file, bytes);
    return file;
  };
  const settings = { [MODE_KEY]: 'always', [FOLDERS_KEY]: [work, other] };
  let reached = 0;
  const tools = createTools({
    settings: () => settings, dataDir: dir, renderPdf, openDocx,
    ocr: { recognize: async () => { reached += 1; return { text: 'words in the picture' }; } },
    pictureToPng: async (file) => { reached += 1; return fs.readFileSync(file); },
  });
  fs.mkdirSync(work);
  fs.mkdirSync(other);
  // Plain files, made by the tools themselves.
  assert.equal((await tools.call('create_document', { path: 'plain.docx', title: 'Plain', blocks: [{ type: 'paragraph', text: 'Plain words' }] })).isError, undefined);
  assert.equal((await tools.call('create_workbook', { path: 'plain.xlsx', sheets: [{ name: 'Data', rows: [['a', 1]] }] })).isError, undefined);
  assert.equal((await tools.call('create_presentation', { path: 'plain.pptx', title: 'Plain', slides: [{ title: 'One', points: ['a'] }] })).isError, undefined);
  assert.equal((await tools.call('export_pdf', { path: 'plain.docx', to: 'plain.pdf' })).isError, undefined);
  put('plain.txt', 'plain words');
  put('plain.png', 'png');
  // A Locker folder standing open: its marks at the top, its files plain, copies of the plain files among them.
  put('private/.rutbalocker-keys', '{}');
  put('private/.rutbalocker', '{}');
  put('private/secret.txt', 'secret words');
  put('private/deeper/secret.txt', 'secret words');
  put('private/secret.png', 'png');
  for (const kind of ['docx', 'xlsx', 'pptx', 'pdf']) fs.copyFileSync(path.join(work, `plain.${kind}`), path.join(work, 'private', `secret.${kind}`));
  // The Locker's own things beside plain files: a locked file, one half written, its folder of plain copies.
  put('letter.txt.rlock', 'sealed');
  put('.rl-0123456789abcdef01234567.part', 'half');
  put('.rutba-open/copy.txt', 'plain copy');
  // A Locker folder in the other folder, and a link in the first that leads into it.
  put('vault/.rutbalocker', '{}', other);
  put('vault/linked.txt', 'secret words', other);
  fs.copyFileSync(path.join(work, 'plain.docx'), path.join(other, 'vault', 'linked.docx'));
  fs.symlinkSync(path.join(other, 'vault'), path.join(work, 'way-in'), 'junction');
  const before = () => fs.readdirSync(dir, { recursive: true }).map(String).sort().join('\n');
  return { dir, work, other, tools, put, settings, before, reached: () => reached };
}

const SAYS = /Locker folder/;

/** Each case is refused for the Locker folder, and nothing on the disk changes. */
async function refusedAll(ctx, name, cases) {
  const was = ctx.before();
  for (const args of cases) {
    const r = await ctx.tools.call(name, args);
    assert.equal(r.isError, true, `${name} ${JSON.stringify(args)}: ${textOf(r)}`);
    assert.match(textOf(r), SAYS, `${name} ${JSON.stringify(args)}`);
    assert.doesNotMatch(textOf(r), /secret words/);
  }
  assert.equal(ctx.before(), was, `${name} made or took away nothing`);
}

// The tools that name a file, and where each one is held.
const HELD = {
  list_files: 'here', read_file: 'here', read_text_in_picture: 'here',
  create_document: 'here', create_workbook: 'here', create_presentation: 'here', create_from_template: 'here',
  export_pdf: 'here', combine_pdf_pages: 'here',
  change_document: 'here', change_workbook: 'here', change_presentation: 'here',
  send_message: 'here', create_draft: 'here', create_reply: 'here', recorder_start: 'here',
  find_pictures: 'mcp-pictures', copy_pictures_resized: 'mcp-pictures', make_contact_sheet: 'mcp-pictures',
  resize_picture: 'mcp-pictures', crop_picture: 'mcp-pictures', turn_picture: 'mcp-pictures', convert_picture: 'mcp-pictures',
  make_video: 'mcp-video',
};
// The names a file tool takes a file or a folder by. The tools for mail and the rest (reach-tools.js) take a file only to
// attach it, and the Recorder a folder to record into: "folder" and "to" there are a mail folder and a person.
const FILE_FIELDS = ['path', 'to', 'folder', 'to_folder', 'files', 'pictures', 'clips'];
const REACH_FILE_FIELDS = ['path', 'attachments', 'files', 'clips', 'to_folder'];

test('every tool that takes a file or a folder has its case for the Locker rule', () => {
  const taking = (list, fields) => list.filter((t) => Object.keys(t.inputSchema?.properties || {}).some((k) => fields.includes(k))).map((t) => t.name);
  const takes = [...taking(TOOL_LIST, FILE_FIELDS), ...taking(REACH_TOOL_LIST, REACH_FILE_FIELDS), 'recorder_start'];
  assert.ok(REACH_TOOL_LIST.find((t) => t.name === 'recorder_start').inputSchema.properties.folder, 'the Recorder takes the folder it records into');
  for (const name of takes) assert.ok(HELD[name], `${name} takes a file or a folder: hold it to the Locker rule in this file, and name it in HELD`);
  for (const name of Object.keys(HELD)) assert.ok(takes.includes(name), `${name} is named in HELD and takes no file`);
});

test('list_files lists nothing of a Locker folder, and refuses one named outright', async () => {
  const ctx = await setup();
  const all = textOf(await ctx.tools.call('list_files', {}));
  assert.match(all, /plain\.docx/);
  assert.match(all, /plain\.txt/);
  assert.doesNotMatch(all, /secret|private|copy\.txt|rlock|\.part|way-in|linked/);
  assert.match(textOf(await ctx.tools.call('list_files', { folder: ctx.other })), /^No documents/, 'the other folder holds only its Locker folder');
  await refusedAll(ctx, 'list_files', [{ folder: 'private' }, { folder: 'private/deeper' }, { folder: 'way-in' }, { folder: path.join(ctx.other, 'vault') }, { folder: '.rutba-open' }]);
});

test('list_files lists nothing when the folder it was given lies in a Locker folder', async () => {
  const ctx = await setup();
  ctx.settings[FOLDERS_KEY] = [path.join(ctx.work, 'private', 'deeper')];
  const r = await ctx.tools.call('list_files', {});
  assert.equal(r.isError, true);
  assert.match(textOf(r), SAYS);
});

test('read_file reads nothing in a Locker folder', async () => {
  const ctx = await setup();
  assert.equal(textOf(await ctx.tools.call('read_file', { path: 'plain.txt' })), 'plain words');
  await refusedAll(ctx, 'read_file', [
    { path: 'private/secret.txt' }, { path: 'private/deeper/secret.txt' }, { path: 'private/secret.docx' }, { path: 'private/.rutbalocker' },
    { path: 'way-in/linked.txt' }, { path: path.join(ctx.other, 'vault', 'linked.txt') }, { path: 'letter.txt.rlock' }, { path: '.rutba-open/copy.txt' },
    { path: '.rl-0123456789abcdef01234567.part' }, { path: 'private/not-there.txt' },
  ]);
});

test('read_text_in_picture reads no picture in a Locker folder', async () => {
  const ctx = await setup();
  assert.equal(textOf(await ctx.tools.call('read_text_in_picture', { path: 'plain.png' })), 'words in the picture');
  const reached = ctx.reached();
  await refusedAll(ctx, 'read_text_in_picture', [{ path: 'private/secret.png' }, { path: path.join(ctx.work, 'private', 'secret.png') }]);
  assert.equal(ctx.reached(), reached, 'the picture was not opened');
});

for (const [name, args] of [
  ['create_document', { title: 'New', blocks: [{ type: 'paragraph', text: 'x' }] }],
  ['create_workbook', { sheets: [{ name: 'Data', rows: [['a']] }] }],
  ['create_presentation', { title: 'New', slides: [{ title: 'One', points: ['a'] }] }],
  ['create_from_template', { template: 'word-letter' }],
]) {
  const ext = { create_document: 'docx', create_workbook: 'xlsx', create_presentation: 'pptx', create_from_template: 'docx' }[name];
  test(`${name} makes nothing in a Locker folder`, async () => {
    const ctx = await setup();
    assert.equal((await ctx.tools.call(name, { ...args, path: `made.${ext}` })).isError, undefined, 'made in a plain folder');
    await refusedAll(ctx, name, [
      { ...args, path: `private/new.${ext}` }, { ...args, path: `private/deeper/new.${ext}` }, { ...args, path: `private/new-folder/new.${ext}` },
      { ...args, path: `way-in/new.${ext}` }, { ...args, path: path.join(ctx.other, 'vault', `new.${ext}`) }, { ...args, path: `.rutba-open/new.${ext}` },
    ]);
  });
}

test('export_pdf reads no document in a Locker folder and makes no PDF in one', async () => {
  const ctx = await setup();
  await refusedAll(ctx, 'export_pdf', [
    { path: 'private/secret.docx', to: 'out.pdf' }, { path: 'way-in/linked.docx', to: 'out.pdf' },
    { path: 'plain.docx', to: 'private/out.pdf' }, { path: 'plain.docx', to: 'way-in/out.pdf' },
  ]);
});

test('combine_pdf_pages reads no PDF in a Locker folder and makes none in one', async () => {
  const ctx = await setup();
  assert.equal((await ctx.tools.call('combine_pdf_pages', { files: [{ path: 'plain.pdf' }], to: 'both.pdf' })).isError, undefined);
  await refusedAll(ctx, 'combine_pdf_pages', [
    { files: [{ path: 'plain.pdf' }, { path: 'private/secret.pdf' }], to: 'out.pdf' },
    { files: [{ path: 'plain.pdf' }], to: 'private/out.pdf' }, { files: [{ path: 'plain.pdf' }], to: 'way-in/out.pdf' },
  ]);
});

for (const [name, ext, changes] of [
  ['change_document', 'docx', [{ do: 'replace_words', find: 'Plain', with: 'Changed' }]],
  ['change_workbook', 'xlsx', [{ do: 'set_cell', sheet: 'Data', cell: 'A1', value: 9 }]],
  ['change_presentation', 'pptx', [{ do: 'replace_words', find: 'Plain', with: 'Changed' }]],
]) {
  test(`${name} changes nothing from a Locker folder and makes no copy in one`, async () => {
    const ctx = await setup();
    const fine = await ctx.tools.call(name, { path: `plain.${ext}`, to: `changed.${ext}`, changes });
    assert.equal(fine.isError, undefined, textOf(fine));
    await refusedAll(ctx, name, [
      { path: `private/secret.${ext}`, to: `out.${ext}`, changes },
      { path: `plain.${ext}`, to: `private/out.${ext}`, changes }, { path: `plain.${ext}`, to: `way-in/out.${ext}`, changes },
    ]);
  });
}

/** The mail tools as the running Office joins them to the folders (ai-tools.js): a file to attach is named through resolveIn. */
function mailWorld(ctx) {
  const settings = { get: (k, f) => ({ 'mail.accounts': [{ id: 'a1', email: 'me@home.example', name: 'Me', ai: 'act' }], [RECORDER_KEY]: 'prepare' }[k] ?? f), set: () => {}, all: () => ctx.settings };
  const drafts = [];
  const sent = [];
  const mail = {
    accounts: () => settings.get('mail.accounts'),
    archives: () => [],
    saveDraft: async (args) => { drafts.push(args); return { id: 'd1' }; },
    send: async (args) => { sent.push(args); return { messageId: 's1' }; },
    readRecipients: ({ lines }) => ({ bad: [], lines }),
    addressLines: ({ lists }) => lists.map(() => ''),
    message: async () => ({ id: 'm1', accountId: 'a1', folder: 'INBOX', subject: 'Hello', from: [{ address: 'you@there.example' }], to: [{ address: 'me@home.example' }], text: 'Their words' }),
    draft: async () => ({ id: 'd1', accountId: 'a1', to: 'you@there.example', subject: 'Hello', text: 'Mine', attachments: [] }),
    replyTo: async ({ text }) => ({ to: 'you@there.example', cc: '', subject: 'Re: Hello', text, inReplyTo: '<m1@there.example>', references: [] }),
  };
  const folders = () => foldersOf(ctx.settings);
  const made = () => foldersOf(ctx.settings, 'prepare');
  let started = 0;
  const tools = createReachTools({
    settings, mail, confirm: { ask: async () => { throw new Error('asked'); } },
    recorder: { ask: async (op) => { if (op === 'start') started += 1; return {}; } },
    files: { readable: (given) => resolveIn(folders(), given), writable: (given) => resolveIn(made(), given || made()[0]) },
    readers: READERS,
  });
  return { tools, drafts, sent, started: () => started };
}

test('the mail tools attach no file from a Locker folder', async () => {
  const ctx = await setup();
  const m = mailWorld(ctx);
  const from = [path.join(ctx.work, 'private', 'secret.txt'), path.join(ctx.work, 'way-in', 'linked.txt'), path.join(ctx.work, 'letter.txt.rlock')];
  for (const [name, args] of [
    ['send_message', { account: 'me@home.example', to: 'you@there.example', subject: 'Hello', text: 'Words' }],
    ['create_draft', { account: 'me@home.example', to: 'you@there.example', subject: 'Hello', text: 'Words' }],
    ['create_reply', { account: 'me@home.example', folder: 'INBOX', id: 'm1', text: 'Words' }],
  ]) {
    for (const file of from) {
      const { result } = await m.tools.call(name, { ...args, attachments: [file] });
      assert.equal(result.isError, true, `${name} ${file}: ${textOf(result)}`);
      assert.match(textOf(result), SAYS, `${name} ${file}`);
    }
  }
  assert.equal(m.drafts.length + m.sent.length, 0, 'nothing was kept or sent');
});

test('recorder_start records nothing into a Locker folder', async () => {
  const ctx = await setup();
  const m = mailWorld(ctx);
  for (const folder of [path.join(ctx.work, 'private'), path.join(ctx.work, 'way-in'), path.join(ctx.work, 'private', 'deeper')]) {
    const { result } = await m.tools.call('recorder_start', { source: 'screen:1', folder });
    assert.equal(result.isError, true, textOf(result));
    assert.match(textOf(result), SAYS);
  }
  assert.equal(m.started(), 0, 'no recording was started');
  assert.equal((await m.tools.call('recorder_start', { source: 'screen:1', folder: ctx.work })).result.isError, undefined, 'a plain folder is recorded into');
  assert.equal(m.started(), 1);
});

test('the rule itself: a name, a place and a link are each refused, and a new file in one says nothing is made there', async () => {
  const ctx = await setup();
  const folders = [ctx.work, ctx.other];
  assert.equal(resolveIn(folders, 'plain.txt'), path.join(ctx.work, 'plain.txt'));
  assert.throws(() => resolveIn(folders, 'private'), /private is a Locker folder, and the AI tools use nothing there\./);
  assert.throws(() => resolveIn(folders, 'private/secret.txt'), /secret\.txt is in a Locker folder, and the AI tools use nothing there\./);
  assert.throws(() => resolveIn(folders, 'way-in/linked.txt'), /linked\.txt is in a Locker folder/);
  assert.throws(() => newFileIn(folders, 'private/new.docx', ['.docx']), /The AI tools make nothing in a Locker folder\./);
  assert.throws(() => newFileIn([ctx.other], path.join(ctx.work, 'private', 'new.docx'), ['.docx'], [ctx.work]), /The AI tools make nothing in a Locker folder\./, 'said also of a folder set to Read only');
  assert.equal(newFileIn(folders, 'new.docx', ['.docx']), path.join(ctx.work, 'new.docx'));
});
