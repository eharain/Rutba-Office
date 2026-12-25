// Which pictures a message fetches: none as it opens, all but the hidden ones
// once it opens with Safety off, all of them once "show" is pressed.
import test from 'node:test';
import assert from 'node:assert/strict';
import { pictureState, holdHiddenPictures, HELD_MARK } from '../apps/desktop/renderer/apps/mail/pictures.js';
import { trackerReport } from '../apps/desktop/main/mail-insight.js';
import { bodyDocument } from '../apps/desktop/renderer/apps/mail/parts.js';
import { messagePrintBody, messagePrintHtml, remotePictureUrls } from '../apps/desktop/renderer/apps/mail/print.js';

/** What a browser would still ask the web for: a src, background or url() naming the address. */
const asks = (html, name) => new RegExp(`(\\s(src|srcset|background|poster|href|xlink:href)\\s*=\\s*["']?[^"'>]*${name}|url\\([^)]*${name})`, 'i').test(html);
const held = (html) => holdHiddenPictures(html);
const count = (html) => html.split(` ${HELD_MARK}`).length - 1;

test('which state a message is drawn in', () => {
  assert.equal(pictureState(), 'none');
  assert.equal(pictureState({ safety: false }), 'safe');
  assert.equal(pictureState({ safety: false, junk: true }), 'none', 'junk stays guarded');
  assert.equal(pictureState({ remote: true }), 'all');
  assert.equal(pictureState({ remote: true, junk: true }), 'all', '"show" is still asked for in Junk');
  assert.equal(pictureState({ remote: true, safety: false, guarded: true }), 'none');
});

test('a picture one pixel wide or high, or hidden by its own tag, is held; others are not', () => {
  for (const tag of [
    '<img src="http://t.example/a.png" width="1" height="1">',
    '<img src="http://t.example/a.png" width=0>',
    '<img height=1px src="http://t.example/a.png">',
    "<img src='http://t.example/a.png' style='width:1px; height:40px'>",
    '<img src="http://t.example/a.png" style="height : 0 !important">',
    '<img src="http://t.example/a.png" style="max-height:0px">',
    '<img src="http://t.example/a.png" style="display:none">',
    '<img src="http://t.example/a.png" style="/* */visibility: hidden">',
    '<img src="http://t.example/a.png" style="opacity:0.0">',
    '<img src="http://t.example/a.png" style="width&#58;1px">',
    '<input type="image" src="http://t.example/a.png" width="1">',
    '<img src="//t.example/a.png" width="1">',
    '<img src="&#104;ttp://t.example/a.png" width="1">',
  ]) {
    const out = held(tag);
    assert.equal(count(out), 1, tag);
    assert.ok(!/\ssrc\s*=/i.test(out), out);
  }
  for (const tag of [
    '<img src="http://t.example/a.png">',
    '<img src="http://t.example/a.png" width="240" height="160">',
    '<img src="http://t.example/a.png" width="1%">',
    '<img src="http://t.example/a.png" width="100%" style="border-width:1px; line-height:1px">',
    '<img src="http://t.example/a.png" style="opacity:0.5; width:10px">',
    '<img data-width="1" src="http://t.example/a.png">',
    '<img alt="width=1" src="http://t.example/a.png">',
    '<img src="cid:one" width="1">',
    '<img src="data:image/gif;base64,AAAA" width="1">',
    '<img src="rutba://blob/abc" width="1">',
    '<table><tr><td height="1" background="http://t.example/a.png">x</td></tr></table>',
  ]) assert.equal(held(tag), tag);
});

const PICTURE = '<img src="https://t.example/a.png" width="200" height="50">';

test('a picture hidden by the message\'s stylesheet, or by a box around it, is held (S63)', () => {
  for (const page of [
    '<style>.x{display:none}</style><img class="x" src="https://t.example/a.png">',
    '<style>#p{width:1px;height:1px}</style><img id="p" src="https://t.example/a.png">',
    `<div class="q">${PICTURE}</div><style>.q{visibility:hidden}</style>`,
    '<style>.x{display:none !important}</style><img class="x" style="display:block" src="https://t.example/a.png">',
    `<style>img[src*="t.example"]{display:none}</style>${PICTURE}`,
    `<style>.a .b{display:none}</style><div class="a"><span class="b">${PICTURE}</span></div>`,
    '<style>.x{displ\\61 y:none}</style><img class="x" src="https://t.example/a.png">',
    `<div style="display:none">${PICTURE}</div>`,
    `<div style="display:none"><table><tr><td><p>x</p>${PICTURE}</td></tr></table></div>`,
    `<div style="opacity:0">${PICTURE}</div>`,
    `<div style="width:0;height:0;overflow:hidden">${PICTURE}</div>`,
    `<div style="max-height:0px;overflow:hidden">${PICTURE}</div>`,
    `<div hidden>${PICTURE}</div>`,
    `<div style="display:none"></span>${PICTURE}</div>`,
  ]) {
    const out = held(page);
    assert.equal(count(out), 1, page);
    assert.ok(!/<img[^>]*\ssrc\s*=/i.test(out), out);
  }
});

test('a picture with no size is held when its address only counts who opened the message (S63)', () => {
  const out = held('<img src="https://t.example/open?id=5">');
  assert.equal(count(out), 1);
  assert.ok(!asks(out, 't.example'), out);
  for (const tag of ['<img src="https://t.example/logo.png">', '<img src="https://t.example/track/logo.png">', '<img src="https://t.example/i/abc">']) assert.equal(held(tag), tag);
});

test('a picture the reader would see stays, whatever is hidden near it (S63)', () => {
  for (const page of [
    PICTURE,
    `<div style="display:none">x</div>${PICTURE}`,
    `<style>.x{display:none}</style>${PICTURE}`,
    '<style>@media (max-width:600px){.x{display:none}}</style><img class="x" src="https://t.example/a.png">',
    '<style>.x{display:none}</style><img class="x" style="display:block" src="https://t.example/a.png">',
    '<style>.x{display:none}.x{display:block}</style><img class="x" src="https://t.example/a.png">',
    '<div style="visibility:hidden"><img style="visibility:visible" src="https://t.example/a.png"></div>',
    `<table><tr><td height="1" style="height:1px;overflow:hidden">${PICTURE}</td></tr></table>`,
    `<div style="font-size:0;line-height:0">${PICTURE}</div>`,
    `<div style="height:0;padding-bottom:50%;overflow:hidden">${PICTURE}</div>`,
    `<p style="display:none">x<div>${PICTURE}</div>`,
    `<ul><li style="display:none">x<li>${PICTURE}</ul>`,
    `<style>img{max-width:100%;height:auto}</style>${PICTURE}`,
    `<!--[if mso]><div style="display:none"><![endif]-->${PICTURE}`,
  ]) assert.equal(held(page), page);
});

test('every other way a hidden picture asks the web is held too', () => {
  const all = [
    '<img srcset="http://t.example/a.png 1x" width="1">',
    '<img src="http://t.example/a.png" src="http://t.example/b.png" width="1">',
    '<div style="display:none; background:url(http://t.example/a.png)">x</div>',
    '<div style="display:none;background-image:url(&quot;http://t.example/a.png&quot;)">x</div>',
    '<span style="visibility:hidden" background="http://t.example/a.png"></span>',
    '<svg><image width="1" height="1" href="http://t.example/a.png"/></svg>',
    '<picture><source srcset="http://t.example/a.png"><img src="cid:one" width="1"></picture>',
  ];
  for (const tag of all) assert.ok(!asks(held(tag), 't.example'), held(tag));
});

test('a tag written to be read two ways is held whichever way it is read', () => {
  const pixel = '<img src="http://t.example/p.png" width="1">';
  for (const page of [
    `<!-- a --!>${pixel}`,
    `<!-->${pixel}`,
    `<!--->${pixel}`,
    `<?x >${pixel}`,
    `</ >${pixel}`,
    `<style></style >${pixel}`,
    `<style><!--</style>${pixel}`,
    `<textarea></TEXTAREA\t>${pixel}`,
    `<svg><style>${pixel}</style></svg>`,
    `<svg><![CDATA[ > <!-- ]]></svg>${pixel}`,
    `<noscript><p title="</noscript>">${pixel}`,
    `<title></titlex></title>${pixel}`,
    `<a title='>'>${pixel}`,
    `<div ="x>${pixel}`,
    '<img/src="http://t.example/p.png"/width="1">',
    '<IMG\nSRC = http://t.example/p.png\nWIDTH = 1>',
    '<img alt="a>b" src="http://t.example/p.png" width="1">',
  ]) {
    const out = held(page);
    assert.ok(!/(^|[\s/])src\s*=/i.test(out), `${page} -> ${out}`);
  }
  // A tag the page ends inside is dropped by the browser, so nothing is touched.
  assert.equal(held('<img src="http://t.example/p.png" width="1" alt="'), '<img src="http://t.example/p.png" width="1" alt="');
});

test('a page made to be slow to read is read in good time', () => {
  for (const page of [
    '<!--'.repeat(200_000),
    '<style>'.repeat(100_000),
    '<title></titl'.repeat(50_000),
    `<img ${'a '.repeat(200_000)}>`,
    '<![CDATA['.repeat(100_000),
    `<img width=1 src=http://t.example/p.png style="${'/*'.repeat(100_000)}">`,
    `${'<img width=1 src=http://t.example/p.png>'.repeat(20_000)}`,
    `${'<div>'.repeat(200_000)}${PICTURE}`,
    `${'<div>'.repeat(50_000)}${'<p>'.repeat(50_000)}`,
    `${'<b>'.repeat(50_000)}${'</div>'.repeat(50_000)}`,
    `<style>${'.a .a .a .a .a .b{display:none}'.repeat(2_000)}</style>${'<div class="a">'.repeat(300)}${'<b class="b">'.repeat(3_000)}`,
    `<style>${'a{'.repeat(200_000)}</style>`,
    '<style></style>'.repeat(50_000),
  ]) {
    const at = Date.now();
    held(page);
    assert.ok(Date.now() - at < 3000, `${page.slice(0, 20)} took ${Date.now() - at} ms`);
  }
});

const MESSAGE = {
  html: '<p>Figures</p><img src="http://t.example/chart.png" width="240" height="160"><img src="https://t.example/dot.png" width="1" height="1">',
};

test('the pane: nothing as a message opens, hidden pictures held once Safety is off, all on "show"', () => {
  const none = bodyDocument(MESSAGE);
  assert.ok(!asks(none, 'chart') && !asks(none, 'dot'));
  assert.match(none, /img-src data: rutba:\/\/blob blob:;/);
  const safe = bodyDocument(MESSAGE, { safe: true });
  assert.ok(asks(safe, 'chart') && !asks(safe, 'dot'), safe);
  assert.equal(count(safe), 1);
  assert.match(safe, /img-src http: https: data: rutba:\/\/blob blob:;/);
  const all = bodyDocument(MESSAGE, { remote: true });
  assert.ok(asks(all, 'chart') && asks(all, 'dot'));
  // A tag left open takes the end of the page with it, as it does in the frame, and is still held.
  const open = bodyDocument({ html: '<img width="1" src="https://t.example/dot.png" x=' }, { safe: true });
  assert.ok(!asks(open, 'dot'), open);
});

test('printing follows the pane', () => {
  assert.deepEqual(remotePictureUrls(MESSAGE), ['http://t.example/chart.png', 'https://t.example/dot.png']);
  assert.deepEqual(remotePictureUrls(MESSAGE, { safe: true }), ['http://t.example/chart.png']);
  assert.ok(!asks(messagePrintBody(MESSAGE), 'chart'));
  const safe = messagePrintBody(MESSAGE, { safe: true });
  assert.ok(asks(safe, 'chart') && !asks(safe, 'dot'), safe);
  assert.ok(asks(messagePrintBody(MESSAGE, { remote: true }), 'dot'));
  const page = messagePrintHtml(MESSAGE, { safe: true });
  assert.ok(asks(page, 'chart') && !asks(page, 'dot'), page);
  // Decrypted and not signed by anyone trusted: nothing, whatever Safety says.
  const guarded = messagePrintHtml({ ...MESSAGE, smime: { encrypted: { status: 'decrypted' } } }, { safe: true, remote: true });
  assert.ok(!asks(guarded, 'chart') && !asks(guarded, 'dot'));
});

test('the tracking-pixel count reads only the picture\'s own width and height', () => {
  const pixels = (tag) => trackerReport({ html: tag }).hosts.reduce((n, h) => n + h.pixels, 0);
  for (const tag of [
    '<img src="http://t.example/a.png" width="600" height="200" style="border-width:1px">',
    '<img src="http://t.example/a.png" style="max-width:1px">',
    '<img src="http://t.example/a.png" style="min-width:0px; min-height:1px">',
    '<img src="http://t.example/a.png" style="line-height:1px">',
    '<img src="http://t.example/a.png" style="border-height: 0px; outline-width:1px">',
    '<img src="http://t.example/a.png" style="width:180px; height:1.5em">',
    '<img data-width="1" src="http://t.example/a.png" data-height="0">',
    '<img alt="width=1" src="http://t.example/a.png">',
    '<img src="http://t.example/a.png" width="180" height="100%">',
  ]) assert.equal(pixels(tag), 0, tag);
  for (const tag of [
    '<img src="http://t.example/a.png" width="1" height="1">',
    '<img src="http://t.example/a.png" width=0>',
    '<img height=1px src="http://t.example/a.png">',
    "<img src='http://t.example/a.png' style='width:1px; height:40px'>",
    '<img src="http://t.example/a.png" style="color:red; HEIGHT : 0px !important">',
    '<img src="http://t.example/a.png" style="height:0">',
  ]) assert.equal(pixels(tag), 1, tag);
});
