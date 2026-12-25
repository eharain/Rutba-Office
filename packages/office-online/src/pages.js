// The pages themselves, and what the browser is told it may do with each thing
// it is sent. Nothing a person wrote is ever put into a page here: a page is
// the program, and everything of theirs is fetched by it. The one thing that
// came with a request is the way back, which src/callers.js has checked.

/** The program's own pages: its own scripts only, never in somebody else's frame. */
export const PAGE_CSP = [
  "default-src 'self'",
  "script-src 'self'",
  "style-src 'self' 'unsafe-inline'",
  "img-src 'self' data: blob:",
  "media-src 'self' blob:",
  "font-src 'self' data:",
  "connect-src 'self' data: blob:",
  "object-src 'none'",
  "frame-src 'self'",
  "worker-src 'self'",
  "base-uri 'none'",
  "form-action 'none'",
  "frame-ancestors 'none'",
].join('; ');

/** A worker's rules come with its own script: the desktop's, for the same workers. */
export const WORKER_CSP = {
  'image-worker.js': "default-src 'none'; script-src 'self'",
  'scripts-worker.js': "default-src 'none'; script-src 'self' 'unsafe-eval'",
  'pdfjs/pdf.worker.min.mjs': "default-src 'none'; script-src 'self' 'wasm-unsafe-eval'; connect-src 'self' data: blob:",
};

/** Something a person's file held: shown as a picture or a font, and if it is opened by itself, nothing in it runs. */
export const HELD_CSP = "default-src 'none'; style-src 'unsafe-inline'; img-src data:; font-src data:; sandbox";

/** A sheet laid out for paper: an origin of its own, no network, and one script line, ours. */
export const printCsp = (nonce) => `default-src 'none'; style-src 'unsafe-inline'; img-src data:; font-src data:; script-src 'nonce-${nonce}'; base-uri 'none'; form-action 'none'; frame-ancestors 'self'; sandbox allow-modals allow-scripts`;

const escape = (s) => String(s).replace(/[&<>"']/g, (c) => `&#${c.charCodeAt(0)};`);

const ICON = `data:image/svg+xml,${encodeURIComponent('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 32 32"><rect width="32" height="32" rx="7" fill="#2b5fd9"/><path d="M9 7h10l5 5v13H9z" fill="#fff"/><path d="M12 15h9M12 19h9" stroke="#2b5fd9" stroke-width="2"/></svg>')}`;

const page = ({ title, head = '', body }) => `<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="referrer" content="no-referrer">
<title>${escape(title)}</title>
<link rel="icon" href="${ICON}">
${head}
</head>
<body>
${body}
</body>
</html>
`;

/** The page of files. `from` is where the program's files are, for a page that is not beside them. */
export const startPage = (from = '') => page({
  title: 'Rutba Office',
  head: `<link rel="stylesheet" href="${from}online/start.css">`,
  body: `<div id="root"></div>\n<script type="module" src="${from}online/start.js"></script>`,
});

/** One script: the bridge makes the window's shell, and then brings in the program. `back` is an address src/callers.js let through. */
export const editPage = (back = null) => page({
  title: 'Rutba Office',
  head: '<link rel="stylesheet" href="app.css">\n<link rel="stylesheet" href="online/bridge.css">' + (back ? `\n<meta name="office-back" content="${escape(back)}">` : ''),
  body: '<div id="root"></div>\n<script type="module" src="online/bridge.js"></script>',
});

export const sourcePage = ({ version, source }) => page({
  title: 'Source code of Rutba Office',
  body: `<h1>Source code</h1>
<p>Rutba Office ${escape(version)} is free software under the GNU Affero General Public License, version 3 or later. It comes with no warranty.</p>
<p>The source code of the program running here: <a href="${escape(source)}" rel="noreferrer">${escape(source)}</a></p>
<p><a href="./">Your files</a></p>`,
});

export const messagePage = ({ title, message }) => page({ title, body: `<h1>${escape(title)}</h1>\n<p>${escape(message)}</p>` });

/** A page of the sign-in: a few words, and where to go from here. `home` is where the program is mounted. */
export const signInPage = ({ title, message, links = [], home = '' }) => page({
  title: `${title} - Rutba Office`,
  head: `<link rel="stylesheet" href="${escape(home)}/online/start.css">`,
  body: `<main class="on-start on-sign">
<h1>${escape(title)}</h1>
<p>${escape(message)}</p>
${links.map(({ href, text, main = false }) => `<p><a class="on-go${main ? ' primary' : ''}" href="${escape(href)}">${escape(text)}</a></p>`).join('\n')}
</main>`,
});

/** What a provider's sign-out page holds in a frame: nothing to see, and only that provider may hold it. */
export const goneCsp = (origin) => `default-src 'none'; frame-ancestors ${origin}`;

/** The laid out sheet with the line that opens the print window. The nonce is this answer's alone. */
export function printPage({ body, name }, nonce) {
  const html = String(body);
  const title = `<title>${escape(name)}</title>`;
  const named = /<title>[\s\S]*?<\/title>/i.test(html) ? html.replace(/<title>[\s\S]*?<\/title>/i, () => title) : html.replace(/<head[^>]*>/i, (m) => m + title);
  return `${named}<script nonce="${nonce}">addEventListener('load', () => print());</script>`;
}
