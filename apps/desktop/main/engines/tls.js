// How a linked database's encrypted connection is made. "Encrypted" with the
// certificate unchecked keeps out someone listening but not someone in the
// middle, so the certificate is checked, and a server with a certificate of
// its own, which is common on a person's own network, is the person's to accept.

/** The driver's TLS options for a link's settings. */
export function tlsOptions({ ssl = false, sslAnyCertificate = false } = {}) {
  return ssl ? { rejectUnauthorized: !sslAnyCertificate } : false;
}

const UNCHECKED = /self.signed|unable to verify|certificate|altnames|CERT_|DEPTH_ZERO/i;

/** A failed certificate check in words a person can act on, or null if it was something else. */
export function certificateProblem(err, host) {
  const text = `${err?.code || ''} ${err?.message || err}`;
  if (!UNCHECKED.test(text)) return null;
  return `The certificate of ${host} could not be checked, so nothing was sent to it. If this is your own server with its own certificate, turn on "Accept a certificate that cannot be checked" for this link.`;
}

/**
 * A server that offers no encrypted connection, where the link asks for one:
 * the driver's own words name the server's side only, so this says what to
 * do, or null if it was something else (B289).
 */
export function noEncryptionProblem(err, host) {
  if (err?.code !== 'HANDSHAKE_NO_SSL_SUPPORT' && !/server does not support (secure|SSL) connection/i.test(String(err?.message || err))) return null;
  return `${host} does not offer an encrypted connection, so nothing was sent to it. Turn encryption on at the server. If you trust the network between here and there, you can turn off "An encrypted connection (SSL)" instead, where the link is made, or under Password on a table already linked.`;
}

/** Is this address the computer Office itself runs on? Nobody on a network stands between the two. */
export const sameComputer = (host) => /^(localhost|127(\.\d{1,3}){3}|\[?::1\]?)$/i.test(String(host ?? '').trim());

/**
 * MySQL 8 signs a person in with a key of the server's when the connection is
 * not encrypted, and a key asked for over a network can be swapped on the way
 * for one that gives the password away. The driver refuses that, and on
 * another computer so does Office: this says what to do, or null if it was
 * something else.
 */
export function keyProblem(err, host) {
  if (err?.code !== 'PUBLIC_KEY_RETRIEVAL_NOT_ALLOWED') return null;
  return `${host} signs people in with a password that is only safe over an encrypted connection, so nothing was sent to it. Turn on "An encrypted connection (SSL)" where the link is made, or under Password on a table already linked. If it is your own server with its own certificate, turn on "Accept a certificate that cannot be checked" as well.`;
}
