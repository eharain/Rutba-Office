// Stand-in encoders for the export's tests (S30): each video chunk's bytes are
// its frame's time, so a film's samples can be checked one by one.
import { audioSpecificConfig } from '../packages/media/src/mp4-write.js';
import { readMp4 } from '../packages/media/src/mp4-read.js';

export const AVCC = Uint8Array.of(1, 0x64, 0x00, 0x28, 0xff, 0xe1, 0x00, 0x04, 0x67, 0x64, 0x00, 0x28, 0x01, 0x00, 0x04, 0x68, 0xee, 0x3c, 0x80);
export const OTHER = Uint8Array.of(1, 0x64, 0x00, 0x28, 0xff, 0xe1, 0x00, 0x04, 0x67, 0x64, 0x00, 0x29, 0x01, 0x00, 0x04, 0x68, 0xee, 0x3c, 0x81);
const ASC = audioSpecificConfig(48000, 2);

/** Stand-in encoders: each chunk's bytes are its frame's time, so a film's samples can be checked one by one. */
export function kit({ description = AVCC, silentFrom = Infinity } = {}) {
  const seen = { frames: [], keys: [], flushes: 0 };
  class VideoEncoder {
    static async isConfigSupported(c) { return { supported: c.codec.startsWith('avc1.64') }; }
    constructor({ output }) { this.output = output; this.encodeQueueSize = 0; this.first = true; this.out = []; }
    addEventListener() {}
    configure(c) { this.config = c; }
    encode(frame, { keyFrame }) {
      const i = Math.round(frame.timestamp / (1e6 / 30));
      seen.frames.push(i);
      if (keyFrame) seen.keys.push(i);
      this.encodeQueueSize++;
      // A graphics encoder that takes frames and sends nothing back from here on.
      if (i >= silentFrom) return;
      const meta = this.first ? { decoderConfig: { codec: this.config.codec, description: description.buffer.slice(0) } } : undefined;
      this.first = false;
      const ts = frame.timestamp;
      const dur = frame.duration;
      setTimeout(() => {
        this.encodeQueueSize--;
        this.output({ byteLength: 8, timestamp: ts, duration: dur, type: keyFrame ? 'key' : 'delta', copyTo: (u8) => new DataView(u8.buffer, u8.byteOffset).setFloat64(0, ts) }, meta);
      }, 0);
    }
    async flush() {
      seen.flushes++;
      if (this.encodeQueueSize > 0 && seen.frames[seen.frames.length - 1] >= silentFrom) return new Promise(() => {});
      await new Promise((r) => setTimeout(r, 2));
    }
    close() {}
  }
  class VideoFrame { constructor(src, o) { this.timestamp = o.timestamp; this.duration = o.duration; } close() {} }
  class AudioEncoder {
    static async isConfigSupported(c) { return { supported: c.codec === 'mp4a.40.2' }; }
    constructor({ output }) { this.output = output; this.encodeQueueSize = 0; this.at = 0; }
    configure() {}
    encode(data) {
      for (let k = 0; k + 1024 <= data.numberOfFrames; k += 1024) {
        const ts = Math.round((this.at * 1e6) / 48000);
        this.at += 1024;
        this.output({ byteLength: 12, timestamp: ts, duration: Math.round(1024e6 / 48000), copyTo: (u8) => u8.fill(7) }, this.at === 1024 ? { decoderConfig: { description: ASC } } : undefined);
      }
    }
    async flush() {}
    close() {}
  }
  class AudioData { constructor(o) { Object.assign(this, o); } close() {} }
  return { seen, VideoEncoderCtor: VideoEncoder, VideoFrameCtor: VideoFrame, AudioEncoderCtor: AudioEncoder, AudioDataCtor: AudioData };
}

export const sound = (seconds) => {
  const n = Math.round(seconds * 48000);
  const ch = [new Float32Array(n), new Float32Array(n)];
  return { sampleRate: 48000, numberOfChannels: 2, length: n, duration: seconds, getChannelData: (c) => ch[c] };
};

/** Each video sample's frame time, read back from its bytes. */
export function framesIn(bytes) {
  const file = readMp4(bytes);
  const v = file.tracks.find((t) => t.kind === 'video');
  const a = file.tracks.find((t) => t.kind === 'audio');
  const dv = new DataView(bytes.buffer, bytes.byteOffset);
  return { file, v, a, times: v.samples.map((s) => dv.getFloat64(s.offset)) };
}

