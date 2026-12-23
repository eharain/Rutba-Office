// The receiver Try it first sends to (S47): an RTMP server inside the program,
// so a broadcast can be tried the whole way, encoder and sender included, with
// nothing leaving the computer. Node only.
//
// It listens on this computer's own address, 127.0.0.1, on a port the system
// chooses, and only while something is being tried. It takes one stream, the
// one that gives the key made for this trial, and turns any other away. It
// keeps nothing of what it is sent: only how many pictures and pieces of sound
// came, how many bytes, and the pictures' own times.

import net from 'node:net';
import crypto from 'node:crypto';
import { encode as encodeAmf0, decode as decodeAmf0 } from './amf0.js';
import { ChunkReader, chunkMessage } from './rtmp.js';

const APP = 'try';
/** Longer than any picture's message; a caller that sends more before it has given the key is not our sender. */
const BEFORE_KEY = 64 * 1024;

const nothing = () => ({ pictures: 0, keyPictures: 0, soundPieces: 0, bytes: 0, first: null, last: null });

/**
 * Open it. `first` and `last` in what it has seen are the pictures' own times
 * in milliseconds, as they were stamped when they were taken: how late a piece
 * came in says nothing of how many were made.
 * @returns {Promise<{ url: string, key: string, seen: () => ReturnType<typeof nothing>, close: () => Promise<void> }>}
 */
export async function openReceiver() {
  const key = crypto.randomBytes(16).toString('hex');
  const seen = nothing();
  const callers = new Set();

  const server = net.createServer((sock) => {
    callers.add(sock);
    sock.on('close', () => callers.delete(sock));
    sock.on('error', () => {});
    let stage = 'hello';
    let held = Buffer.alloc(0);
    let before = 0;
    let taken = false;
    const reader = new ChunkReader();
    const answer = (csid, body, streamId = 0) => sock.write(chunkMessage({ csid, type: 20, body, streamId, chunkSize: 128 }));

    const command = (body) => {
      const [name, txn, , ...rest] = decodeAmf0(body);
      if (name === 'connect') answer(3, encodeAmf0('_result', txn, null, { level: 'status', code: 'NetConnection.Connect.Success' }));
      else if (name === 'createStream') answer(3, encodeAmf0('_result', txn, null, 1));
      else if (name === 'publish') {
        taken = rest[0] === key;
        answer(5, encodeAmf0('onStatus', 0, null, taken ? { level: 'status', code: 'NetStream.Publish.Start' } : { level: 'error', code: 'NetStream.Publish.BadName' }), 1);
        if (!taken) sock.end();
      }
    };
    const count = (m) => {
      if (m.type !== 8 && m.type !== 9) return;
      seen.bytes += m.body.length;
      if (m.body[1] === 0) return; // the encoder's configuration, not a picture or a sound
      if (m.type === 8) { seen.soundPieces += 1; return; }
      seen.pictures += 1;
      if (m.body[0] >> 4 === 1) seen.keyPictures += 1;
      seen.first ??= m.timestamp;
      seen.last = m.timestamp;
    };

    sock.on('data', (d) => {
      if (!taken) { before += d.length; if (before > BEFORE_KEY) { sock.destroy(); return; } }
      try {
        held = held.length ? Buffer.concat([held, d]) : d;
        if (stage === 'hello') {
          if (held.length < 1537) return;
          sock.write(Buffer.concat([Buffer.from([3]), crypto.randomBytes(1536), held.subarray(1, 1537)]));
          held = held.subarray(1537);
          stage = 'answered';
        }
        if (stage === 'answered') {
          if (held.length < 1536) return;
          held = held.subarray(1536);
          stage = 'open';
        }
        if (!held.length) return;
        const messages = reader.push(held);
        held = Buffer.alloc(0);
        for (const m of messages) {
          if (m.type === 20) command(m.body);
          else if (taken) count(m);
        }
      } catch { sock.destroy(); }
    });
  });

  await new Promise((resolve, reject) => {
    server.once('error', reject);
    server.listen(0, '127.0.0.1', () => { server.off('error', reject); resolve(); });
  });
  server.on('error', () => {});

  let closing = null;
  return {
    url: `rtmp://127.0.0.1:${server.address().port}/${APP}`,
    key,
    seen: () => ({ ...seen }),
    close: () => {
      closing ??= new Promise((resolve) => {
        server.close(() => resolve());
        for (const sock of callers) sock.destroy();
      });
      return closing;
    },
  };
}
