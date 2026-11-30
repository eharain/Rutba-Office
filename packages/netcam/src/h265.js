// A camera's H.265 (HEVC) picture, from the RTP packets it arrives in (RFC
// 7798) to whole frames a decoder takes (B10).
//
// It is put together as the H.264 one is (h264.js): a NAL unit is one packet,
// several in one (an aggregation packet) or one cut across many (a
// fragmentation unit); frames are handed on as Annex B; nothing before the
// first key frame, nor after a gap until the next; and the parameter sets
// (VPS, SPS and PPS) last seen, from the SDP or the stream, are put in front
// of each key frame that lacks them, so a decoder can start at any key frame.
//
// H.265's key frames are its random access points (IRAP: BLA, IDR, CRA). The
// pictures that follow a CRA but lean on what came before it (RASL) cannot be
// shown when the decoder starts at that CRA, and are left out until the next.
//
// A stream that numbers its units for decoding out of order (DONL, which a
// camera announces with sprop-max-don-diff) is not read: the reader says so.
//
// Whether this computer can show H.265 at all is the window's to find out: it
// asks its decoder (renderer/studio/net-camera.js).

import { annexB, Bits } from './h264.js';

const MAX_NAL = 8 * 1024 * 1024;
const MAX_UNIT = 16 * 1024 * 1024;

const RASL_N = 8;
const RASL_R = 9;
const IRAP_FIRST = 16;
const IRAP_LAST = 23;
const CRA = 21;
const VPS = 32;
const SPS = 33;
const PPS = 34;
const AUD = 35;
const FD = 38;
const AP = 48;
const FU = 49;

const typeOf = (nal) => (nal[0] >> 1) & 0x3f;
const isVcl = (t) => t <= 31;
const isIrap = (t) => t >= IRAP_FIRST && t <= IRAP_LAST;

/** The parameter sets a camera names in its SDP (sprop-vps, sprop-sps, sprop-pps), as bytes, in that order. */
export function hevcSpropSets(track) {
  const out = [];
  for (const name of ['sprop-vps', 'sprop-sps', 'sprop-pps']) {
    for (const part of String(track?.fmtp?.[name] || '').split(',')) {
      const clean = part.trim();
      if (!clean || !/^[A-Za-z0-9+/]+=*$/.test(clean)) continue;
      const bytes = Buffer.from(clean, 'base64');
      if (bytes.length > 2) out.push(bytes);
    }
  }
  return out;
}

/** Whether a camera's H.265 stream is in a form read here: not when its units are numbered for decoding out of order. */
export function hevcReadable(track) {
  const diff = Number(track?.fmtp?.['sprop-max-don-diff'] || 0);
  return !(diff > 0);
}

/** The 32 compatibility flags, as ISO/IEC 14496-15 names them in a codec string: their bits in reverse order, in hex. */
function reversedHex(flags) {
  let v = 0;
  for (let i = 0; i < 32; i += 1) if (flags & (2 ** (31 - i))) v += 2 ** i;
  return v.toString(16).toUpperCase();
}

/**
 * What an H.265 sequence parameter set says about the picture: { codec, width,
 * height }. `codec` is the name a decoder is configured by, from the profile,
 * tier and level the set names ("hev1.1.6.L120.B0"); the size is 0 by 0 when
 * the set cannot be read that far; null when it is not a sequence parameter set.
 */
export function hevcInfo(sps) {
  if (!sps || sps.length < 15 || typeOf(sps) !== SPS) return null;
  let r;
  let codec;
  try {
    r = new Bits(sps, 2);
    r.bits(4);
    const subLayers = r.bits(3);
    r.bit();
    const space = r.bits(2);
    const tier = r.bit();
    const profile = r.bits(5);
    const compatible = r.bits(32);
    const constraints = [];
    for (let i = 0; i < 6; i += 1) constraints.push(r.bits(8));
    const level = r.bits(8);
    while (constraints.length && constraints[constraints.length - 1] === 0) constraints.pop();
    codec = ['hev1', `${space ? 'ABC'[space - 1] : ''}${profile}`, reversedHex(compatible), `${tier ? 'H' : 'L'}${level}`, ...(constraints.length ? constraints : [0]).map((b) => b.toString(16).toUpperCase())].join('.');
    // The sub-layers' profiles and levels, which say nothing about the size.
    const present = [];
    for (let i = 0; i < subLayers; i += 1) present.push([r.bit(), r.bit()]);
    if (subLayers > 0) for (let i = subLayers; i < 8; i += 1) r.bits(2);
    for (const [p, l] of present) {
      if (p) { r.bits(32); r.bits(32); r.bits(24); }
      if (l) r.bits(8);
    }
  } catch {
    return null;
  }
  const info = { codec, width: 0, height: 0 };
  try {
    r.ue();
    const chroma = r.ue();
    const separate = chroma === 3 ? r.bit() : 0;
    let width = r.ue();
    let height = r.ue();
    if (r.bit()) {
      const arrayType = separate ? 0 : chroma;
      const unitX = arrayType === 1 || arrayType === 2 ? 2 : 1;
      const unitY = arrayType === 1 ? 2 : 1;
      const [left, right, top, bottom] = [r.ue(), r.ue(), r.ue(), r.ue()];
      width -= unitX * (left + right);
      height -= unitY * (top + bottom);
    }
    if (width > 0 && height > 0 && width <= 16384 && height <= 16384) {
      info.width = width;
      info.height = height;
    }
  } catch {
    // The name alone is enough to start a decoder; it finds the size itself.
  }
  return info;
}

export class H265Assembler {
  #clock;
  #vps = null;
  #sps = null;
  #pps = null;
  #announced = '';
  #nals = [];
  #size = 0;
  #stamp = null;
  #pieces = null;
  #piecesSize = 0;
  #lastSequence = null;
  #waiting = true;
  #startedAtCra = false;
  #lastStamp = null;
  #extended = 0;

  /** `sets` are the parameter sets the camera named in its SDP; `clock` is the stream's (90000 for video). */
  constructor({ sets = [], clock = 90000 } = {}) {
    this.#clock = clock > 0 ? clock : 90000;
    for (const set of sets) this.#keep(set);
  }

  #keep(nal) {
    if (!nal?.length) return;
    const type = typeOf(nal);
    if (type === VPS) this.#vps = Buffer.from(nal);
    else if (type === SPS) this.#sps = Buffer.from(nal);
    else if (type === PPS) this.#pps = Buffer.from(nal);
  }

  #micros(stamp) {
    if (this.#lastStamp === null) this.#extended = 0;
    else this.#extended += (stamp - this.#lastStamp) | 0;
    this.#lastStamp = stamp;
    return Math.round((this.#extended * 1e6) / this.#clock);
  }

  #lose() {
    this.#nals = [];
    this.#size = 0;
    this.#pieces = null;
    this.#piecesSize = 0;
    this.#waiting = true;
  }

  #add(nal) {
    if (nal.length < 3 || nal.length > MAX_NAL) return;
    // The forbidden bit set, or a layer other than the base one: not a unit this decoder is given.
    if (nal[0] & 0x80 || ((nal[0] & 1) << 5 | nal[1] >> 3) !== 0) return;
    const type = typeOf(nal);
    if (type === AUD || type === FD || type >= AP) return;
    this.#keep(nal);
    this.#size += nal.length;
    if (this.#size > MAX_UNIT) {
      this.#lose();
      return;
    }
    this.#nals.push(nal);
  }

  #flush(out) {
    const nals = this.#nals;
    const stamp = this.#stamp;
    this.#nals = [];
    this.#size = 0;
    if (!nals.length) return;
    const vcl = nals.filter((n) => isVcl(typeOf(n)));
    if (!vcl.length) return;
    const key = vcl.some((n) => isIrap(typeOf(n)));
    if (this.#waiting && !key) return;
    // After the CRA a decoder started at, the pictures that lean on what came before it cannot be shown.
    if (!key && this.#startedAtCra && vcl.every((n) => typeOf(n) === RASL_N || typeOf(n) === RASL_R)) return;
    const timestamp = this.#micros(stamp);
    const unit = { timestamp, key, data: null };
    if (key) {
      const has = (t) => nals.some((n) => typeOf(n) === t);
      const head = [];
      for (const [t, set] of [[VPS, this.#vps], [SPS, this.#sps], [PPS, this.#pps]]) {
        if (has(t)) continue;
        if (!set) return;
        head.push(set);
      }
      const sets = [VPS, SPS, PPS].flatMap((t) => nals.filter((n) => typeOf(n) === t));
      const rest = nals.filter((n) => ![VPS, SPS, PPS].includes(typeOf(n)));
      unit.data = annexB([...head, ...sets, ...rest]);
      if (this.#waiting) this.#startedAtCra = vcl.some((n) => typeOf(n) === CRA);
      else this.#startedAtCra = false;
      this.#waiting = false;
      const info = hevcInfo(this.#sps);
      const told = this.#sps.toString('hex');
      if (info && told !== this.#announced) {
        this.#announced = told;
        unit.config = info;
      }
    } else unit.data = annexB(nals);
    out.push(unit);
  }

  /** One RTP packet in, the frames it finished out: as H264Assembler.push answers. */
  push(packet) {
    const out = [];
    if (!packet?.payload?.length) return out;
    if (this.#lastSequence !== null) {
      if (packet.sequence === this.#lastSequence) return out;
      if (packet.sequence !== ((this.#lastSequence + 1) & 0xffff)) this.#lose();
    }
    this.#lastSequence = packet.sequence;
    if (this.#stamp !== null && packet.timestamp !== this.#stamp) {
      this.#flush(out);
      this.#pieces = null;
      this.#piecesSize = 0;
    }
    this.#stamp = packet.timestamp;

    const payload = packet.payload;
    if (payload.length < 3) return out;
    const type = typeOf(payload);
    if (type < AP) this.#add(payload);
    else if (type === AP) {
      let at = 2;
      while (at + 2 <= payload.length) {
        const size = payload.readUInt16BE(at);
        at += 2;
        if (size === 0 || at + size > payload.length) break;
        this.#add(payload.subarray(at, at + size));
        at += size;
      }
    } else if (type === FU) {
      const start = Boolean(payload[2] & 0x80);
      const end = Boolean(payload[2] & 0x40);
      const piece = payload.subarray(3);
      if (start) {
        // The unit's own header, from the packet's with the unit's type put back.
        this.#pieces = [Buffer.from([(payload[0] & 0x81) | ((payload[2] & 0x3f) << 1), payload[1]]), piece];
        this.#piecesSize = 2 + piece.length;
      } else if (this.#pieces) {
        this.#pieces.push(piece);
        this.#piecesSize += piece.length;
        if (this.#piecesSize > MAX_NAL) this.#lose();
      }
      if (end && this.#pieces) {
        const whole = Buffer.concat(this.#pieces);
        this.#pieces = null;
        this.#piecesSize = 0;
        this.#add(whole);
      }
    }
    if (packet.marker) this.#flush(out);
    return out;
  }
}
