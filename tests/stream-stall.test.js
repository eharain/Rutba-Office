// A live stream's line that stops (B195), over a real connection to a server on
// this computer that leaves off reading: after a short stop the same connection
// goes on, with no burst and a key frame after what was dropped; after a long
// one it is closed and joined again, and a stream that was well begins again
// from the shortest wait. Nothing leaves this computer.
import test from 'node:test';
import assert from 'node:assert/strict';
import net from 'node:net';
import crypto from 'node:crypto';
import { Broadcast, RtmpPublisher, ChunkReader, chunkMessage, encodeAmf0, decodeAmf0 } from '../packages/stream/src/index.js';

const wait = (ms) => new Promise((r) => setTimeout(r, ms));

/** An ingest that answers a publisher and notes when it read each picture and sound. */
async function ingest() {
  const conns = [];
  const server = net.createServer((sock) => {
    const c = { sock, video: [], audio: [], open: true };
    conns.push(c);
    sock.on('error', () => {});
    sock.on('close', () => { c.open = false; });
    const reader = new ChunkReader();
    let buf = Buffer.alloc(0);
    let stage = 0;
    const say = (csid, body, streamId = 0) => sock.write(chunkMessage({ csid, type: 20, body, streamId, chunkSize: 128 }));
    sock.on('data', (d) => {
      buf = Buffer.concat([buf, d]);
      if (stage === 0) { if (buf.length < 1537) return; sock.write(Buffer.concat([Buffer.from([3]), crypto.randomBytes(1536), buf.subarray(1, 1537)])); buf = buf.subarray(1537); stage = 1; }
      if (stage === 1) { if (buf.length < 1536) return; buf = buf.subarray(1536); stage = 2; }
      const messages = reader.push(buf);
      buf = Buffer.alloc(0);
      for (const m of messages) {
        if (m.type === 20) {
          const [name, txn] = decodeAmf0(m.body);
          if (name === 'connect') say(3, encodeAmf0('_result', txn, null, { code: 'NetConnection.Connect.Success' }));
          else if (name === 'createStream') say(3, encodeAmf0('_result', txn, null, 1));
          else if (name === 'publish') say(5, encodeAmf0('onStatus', 0, null, { level: 'status', code: 'NetStream.Publish.Start' }), 1);
        } else if ((m.type === 9 || m.type === 8) && m.body[1] === 1) c[m.type === 9 ? 'video' : 'audio'].push({ ts: m.timestamp, at: performance.now(), key: (m.body[0] >> 4) === 1 });
      }
    });
  });
  await new Promise((r) => server.listen(0, '127.0.0.1', r));
  return { conns, url: `rtmp://127.0.0.1:${server.address().port}/live`, close: () => { for (const c of conns) c.sock.destroy(); server.close(); } };
}

/** A broadcast given pictures and sound as the window gives them, on a steady clock. */
function onAir(url, { stoppedMs, backoffMs } = {}) {
  const notes = [];
  const b = new Broadcast({ video: { width: 1280, height: 720, fps: 30, kbps: 6000 }, tickMs: 250, backoffMs, makePublisher: (o) => new RtmpPublisher({ ...o, stoppedMs }), onNote: (what) => notes.push(what) });
  b.add({ id: 'a', name: 'A', url, key: 'k' });
  const t0 = performance.now();
  let pictures = 0;
  let sounds = 0;
  b.send({ kind: 'video', config: true, timestamp: 0, data: new Uint8Array(40) });
  b.send({ kind: 'audio', config: true, timestamp: 0, data: new Uint8Array([0x11, 0x90]) });
  const timer = setInterval(() => {
    const t = performance.now() - t0;
    for (; pictures * 33.3 <= t; pictures += 1) b.send({ kind: 'video', key: pictures % 30 === 0, timestamp: pictures * 33.3, data: new Uint8Array(25000) });
    for (; sounds * 21.3 <= t; sounds += 1) b.send({ kind: 'audio', timestamp: sounds * 21.3, data: new Uint8Array(340) });
  }, 5);
  return { b, notes, end: () => { clearInterval(timer); b.close(); } };
}
const until = async (f, ms) => { const end = performance.now() + ms; while (!f()) { if (performance.now() > end) return false; await wait(10); } return true; };

test('a server that leaves off reading for four seconds: the same connection, no burst, a key frame after the gap', async () => {
  const server = await ingest();
  const air = onAir(server.url);
  try {
    assert.ok(await until(() => server.conns[0]?.video.length > 40, 10000), 'live');
    const c = server.conns[0];
    c.sock.pause();
    await wait(4000);
    // The system's own socket buffers go on taking for a while, longer on some computers, and only then does the line stop.
    await until(() => air.b.status().destinations[0].line === 'stopped', 4000);
    assert.equal(air.b.status().destinations[0].line, 'stopped');
    const back = performance.now();
    c.sock.resume();
    await wait(4000);
    assert.equal(server.conns.length, 1);
    // What this computer's own socket buffers held comes at once whatever is sent, so the count begins after it.
    const gap = c.video.findIndex((v, i) => i && v.ts - c.video[i - 1].ts > 200);
    assert.ok(gap > 0 && c.video[gap].key, 'old pictures let go, and a key frame is first');
    const after = c.video.slice(gap);
    const most = Math.max(...after.map((v) => after.filter((x) => x.at >= v.at && x.at < v.at + 1000).length)) / 30;
    assert.ok(most < 1.7, `${most} s of pictures in one second`);
    const level = c.video.at(-1).ts - c.audio.at(-1).ts;
    assert.ok(Math.abs(level) < 300, `sound and picture ${level} ms apart`);
    assert.ok(c.video.at(-1).at - back > 3500, 'still sent');
  } finally {
    air.end();
    server.close();
  }
});

test('a line stopped for long is closed and joined again, and one that was well begins from the shortest wait', async () => {
  const server = await ingest();
  const air = onAir(server.url, { stoppedMs: 1500, backoffMs: [50, 60000] });
  const realNow = Date.now;
  let ahead = 0;
  Date.now = () => realNow() + ahead;
  try {
    for (const n of [1, 2]) {
      assert.ok(await until(() => server.conns[n - 1]?.video.length > 20, 10000), `live, ${n}`);
      ahead += 61000; // live for a minute: it was well
      server.conns[n - 1].sock.pause();
      assert.ok(await until(() => server.conns[n]?.video.length > 20, 15000), `joined again, ${n}`);
      assert.ok(server.conns[n].video[0].key, 'a key frame first');
    }
    assert.ok(air.notes.includes('line stopped'));
    assert.equal(air.b.status().destinations[0].reconnects, 2);
  } finally {
    Date.now = realNow;
    air.end();
    server.close();
  }
});
