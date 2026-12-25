// A stand-in for the browser's WebRTC, for the checks of the group call
// (renderer/meeting/mesh.js) and of a meeting (meeting/meet-room.js): peer
// connections that find each other through the set-up they exchange, with a
// line beside sound and picture that opens when the answer arrives. Nothing
// leaves the process.

export function fakeRtc({ microphone = true, camera = true, prints = false } = {}) {
  /** What the checks set: whether an answered connection finds its way, and the figures a connection gives. */
  const line = { opens: true };
  // A set-up as a call between two reads it: the fingerprint of the connection's keys on a line of its own.
  const sdpOf = (kind, n) => `${kind}:${n}${prints ? `\r\na=fingerprint:sha-256 AB:${String(n).padStart(2, '0')}\r\n` : ''}`;
  const pcs = [];
  const asked = [];

  class Track {
    constructor(kind) { this.kind = kind; this.enabled = true; this.stopped = false; this.onended = null; }
    stop() { this.stopped = true; }
  }
  class Stream {
    constructor(tracks = []) { this.tracks = [...tracks]; }
    getTracks() { return this.tracks; }
    addTrack(t) { this.tracks.push(t); }
    removeTrack(t) { this.tracks = this.tracks.filter((x) => x !== t); }
    getAudioTracks() { return this.tracks.filter((t) => t.kind === 'audio'); }
    getVideoTracks() { return this.tracks.filter((t) => t.kind === 'video'); }
  }
  class Channel {
    constructor() { this.readyState = 'connecting'; this.other = null; this.sent = []; this.onopen = null; this.onmessage = null; }
    send(data) { this.sent.push(data); this.other?.onmessage?.({ data }); }
    /** Closed here, the other side hears of it, as a browser tells it. */
    close() { if (this.readyState === 'closed') return; this.readyState = 'closed'; if (this.other && this.other.readyState !== 'closed') { this.other.readyState = 'closed'; this.other.onclose?.(); } }
  }
  class PeerConnection {
    constructor(config) {
      Object.assign(this, { config, transceivers: [], localDescription: null, remoteDescription: null, candidates: [], closed: false, connectionState: 'new', channel: null, restarts: 0 });
      pcs.push(this);
      this.n = pcs.length;
    }
    addTransceiver(kind) {
      const tr = { receiver: { track: { kind } }, sender: { track: null, replaceTrack: async (t) => { tr.sender.track = t; }, parameters: { encodings: [{ active: true }] }, getParameters: () => structuredClone(tr.sender.parameters), setParameters: async (p) => { tr.sender.parameters = p; } }, direction: 'recvonly' };
      this.transceivers.push(tr);
      return tr;
    }
    getTransceivers() { return this.transceivers; }
    createDataChannel(label) { this.channel = new Channel(); this.channel.label = label; return this.channel; }
    restartIce() { this.restarts += 1; }
    async createOffer() { return { type: 'offer', sdp: sdpOf('offer', this.n) }; }
    async createAnswer() { return { type: 'answer', sdp: sdpOf('answer', this.n) }; }
    async setLocalDescription(d) { this.localDescription = d; }
    async setRemoteDescription(d) {
      this.remoteDescription = d;
      const other = pcs[parseInt(String(d.sdp).split(':')[1], 10) - 1];
      if (!other) throw new Error('a set-up from nobody');
      if (d.type === 'offer') {
        // The side that answers: the same two lines, and its end of the line beside them.
        if (!this.transceivers.length) { this.addTransceiver('audio'); this.addTransceiver('video'); }
        if (!other.channel) return;
        const mine = new Channel();
        mine.other = other.channel;
        other.channel.other = mine;
        this.channel = mine;
        this.ondatachannel?.({ channel: mine });
      } else if (line.opens) {
        other.open();
        this.open();
      }
    }
    open() {
      this.connectionState = 'connected';
      this.onconnectionstatechange?.();
      if (this.channel) { this.channel.readyState = 'open'; this.channel.onopen?.(); }
    }
    fail() { this.connectionState = 'failed'; this.onconnectionstatechange?.(); }
    quiet() { this.connectionState = 'disconnected'; this.onconnectionstatechange?.(); }
    /** The figures of this connection, set by a check: what it can send, what of it is lost, and what comes in. */
    async getStats() { return new Map((this.figures || []).map((s, i) => [i, s])); }
    async addIceCandidate(c) { this.candidates.push(c); }
    close() { this.closed = true; this.connectionState = 'closed'; this.channel?.close(); }
  }

  return {
    line,
    PeerConnection,
    MediaStream: Stream,
    Track,
    getUserMedia: async (c) => {
      asked.push(c);
      if (c.audio && !microphone) throw new Error('no microphone');
      if (c.video && !camera) throw new Error('no camera');
      return new Stream([new Track(c.audio ? 'audio' : 'video')]);
    },
    /** Every connection made, in order. */
    pcs,
    /** What was asked of the microphone and camera, in order. */
    asked,
  };
}
