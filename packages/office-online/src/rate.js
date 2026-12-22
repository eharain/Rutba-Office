// How often something may be tried, and by whom.

import net from 'node:net';

/** `take(key)` counts one try and says whether it is within `most` in `ms`. `full(key)` only looks. */
export function limiter({ most, ms, now = Date.now, holds = 20000 }) {
  const counted = new Map();
  const live = (key) => {
    const c = counted.get(key);
    return c && c.until > now() ? c : null;
  };
  return {
    full: (key) => (live(key)?.n || 0) >= most,
    take(key) {
      const c = live(key);
      if (c) return (c.n += 1) <= most;
      if (counted.size >= holds) {
        for (const [k, old] of counted) if (old.until <= now()) counted.delete(k);
        while (counted.size >= holds) counted.delete(counted.keys().next().value);
      }
      counted.delete(key);
      counted.set(key, { n: 1, until: now() + ms });
      return most > 0;
    },
  };
}

const plain = (address) => String(address || '').replace(/^::ffff:(?=\d+\.\d+\.\d+\.\d+$)/i, '').replace(/^\[|\]$/g, '');

/** The proxies whose word is taken for where a request came from: addresses, or `10.0.0.0/8`. */
export function trustedProxies(list = []) {
  const block = new net.BlockList();
  for (const said of list) {
    const [address, bits] = String(said).split('/');
    const kind = net.isIP(address);
    const width = kind === 4 ? 32 : 128;
    if (!kind || (bits !== undefined && !(/^\d+$/.test(bits) && Number(bits) <= width))) throw new Error(`Not the address of a proxy: ${said}`);
    block.addSubnet(address, bits === undefined ? width : Number(bits), kind === 4 ? 'ipv4' : 'ipv6');
  }
  return (from) => {
    const address = plain(from);
    const kind = net.isIP(address);
    return kind !== 0 && block.check(address, kind === 4 ? 'ipv4' : 'ipv6');
  };
}

/**
 * Where a request came from. What a proxy adds to `X-Forwarded-For` is read from the end, as far as the proxies are
 * ours: anything before that is what the other side says of itself. For IPv6 it is the network, since one computer has
 * as many addresses in it as it likes.
 */
export function addressOf(req, trusted = () => false) {
  let at = plain(req.socket?.remoteAddress);
  if (trusted(at)) {
    const said = String(req.headers['x-forwarded-for'] || '').split(',').map((s) => plain(s.trim())).filter(Boolean);
    while (said.length && trusted(at)) {
      const next = said.pop();
      if (!net.isIP(next)) break;
      at = next;
    }
  }
  if (net.isIP(at) !== 6) return at;
  const [head, tail = ''] = at.split('%')[0].split('::');
  const front = head ? head.split(':') : [];
  const back = tail ? tail.split(':') : [];
  const all = at.includes('::') ? [...front, ...Array(Math.max(0, 8 - front.length - back.length)).fill('0'), ...back] : front;
  return `${all.slice(0, 4).map((p) => (parseInt(p, 16) || 0).toString(16)).join(':')}::/64`;
}
