# Rutba Office in a browser

Rutba Office can be served to an ordinary browser tab. The windows are the same
ones the desktop program draws, and the documents are read, edited and written by
the same engine. What changes is what stands between them: on the desktop it is
Electron, and here it is HTTP.

Documents and Worksheets work this way. The other apps are not offered yet, and
the start page does not show them.

This page has two readers. The first half is the design, for people who work on
it. From [What the host supplies](#what-the-host-supplies) on, it is the written
interface for somebody who wants to run it over their own storage and their own
sign-in.

## Try it

```bash
npm run online
```

The command builds the windows and serves them at `http://127.0.0.1:8790`. Files
are kept in `~/Rutba Office Online`, and the server's own data in
`~/.rutba-office-online`. There is no sign-in, so it answers this computer only.
See [Listening elsewhere](#listening-elsewhere).

| Option | What it sets |
| --- | --- |
| `--files <folder>` | Where the files are |
| `--data <folder>` | Scratch, recovery copies and settings. One running server to a folder |
| `--port <number>` | The port, 8790 if left out |
| `--host <address>`, `--origin <address>`, `--parts <file>` | See [Listening elsewhere](#listening-elsewhere) |
| `--source <address>` | Where the source of the version being served is |

`npm run verify:online` opens the program in a hidden Chrome or Edge, edits real
files in it and compares what was saved.

## The parts

| Where | What |
| --- | --- |
| `packages/office-online` | The server as a library: HTTP, windows, the list of calls offered, limits, the development storage, and the browser's side |
| `apps/online` | The program: the library with the suite's engine, its built windows and the development storage |
| `apps/desktop/main/doc-worker.js` | The document engine's own thread on the desktop. Online it is a process |
| `packages/office-shell/src/contract.js` | Every call a window can make. Both places answer the same list |

```
 browser tab                        server                         engine process
 -----------                        ------                         --------------
 the suite's windows                windows, limits, tokens        one per person
 rutbaOffice (bridge)  -- HTTP -->  policy: what is offered  -->   doc-worker.js
                       <- events -  storage, leases, identity <--  documents.js
```

### The window's side

A window calls `globalThis.rutbaOffice`. The desktop's preload script supplies it
there, and `packages/office-online/browser/bridge.js` supplies it here. It carries
a `__contract` that lists only the calls that work. A call that is not listed is
refused in the window, before anything is sent, with one message that says the
feature works in the desktop program. The error's `code` is `desktop-only`. If
the window does not show the refusal itself, the page shows it as a line at the
top.

Some calls never leave the browser: the clipboard, full screen, the window's
title, message boxes, opening a link, and choosing a file from this computer.

### The server's side

`packages/office-online/src/policy.js` is one table. Each call that the server
answers has a row that says which fields may be sent, which of them name a file,
and which limits apply. A call without a row does not exist: the server answers
404 without looking at the body. A field that is not in the row is dropped.

### The engine

Each person has one engine process, started when it is first needed and stopped
when their last window has gone. It runs the code the desktop runs on its document
thread, under Node's permission model:

- it can read the program's own code, its templates and the system's fonts;
- it can read and write one scratch folder, that person's;
- it cannot start a process or load a native add-on.

The permission model does not close the network. The engine makes no connection of
its own, but a host that wants that enforced must do it around the server.

It is started as the person's first window opens, because it takes a few seconds to
load.

It has no storage credentials and never sees another person's bytes. If a file
makes it run too long, use too much memory or fall over, that process is stopped,
the person's windows are told, and everyone else carries on.

## Files and names

**A window never names a path on the server.** A file is known by a token:

| Token | Means |
| --- | --- |
| `/f/<id>/<name>` | A stored file. Only `<id>` counts. The name is there so that a title bar can show it |
| `/new/<name>` | A file to be made in storage by this save |
| `/v/<id>/<version>/<name>` | An earlier version of a stored file. It opens as a copy that cannot be saved over the file |
| `/r/<id>/<name>` | A recovery copy of this person's |
| `/t/<id>/<name>` | A file made by the server for this window: an export, or a part taken out of a document |
| `/local/<n>/<name>` | A file picked from this computer. It lives in the browser and is uploaded when a call needs it |

An `<id>` is 1 to 200 characters of `A-Z a-z 0-9 _ -`. The server hands it to the
storage together with the person, and the storage decides whether that person may
have it. Everything else that looks like a path is refused before the engine is
asked. Paths in the engine's answers are turned back into tokens, and an answer
that would still show the scratch folder is not sent.

## The life of a window

1. The page asks for a window with `POST api/window`. The server asks who the
   person is and whether they may use the app, and answers with a window id (128
   random bits), the contract and what the page needs to start.
2. Every call carries that id in the `X-Office-Window` header. The server checks
   on every request that the window belongs to the person making it.
3. The page holds one event stream open, `GET api/events`. A page out of sight
   lets it go and asks instead, `GET api/events?once=1`, every 20 seconds; it
   counts as gone 75 seconds after it last asked. Its first asking goes out while
   the stream is still open, and the server ends the stream on hearing it, so
   there is no moment in which the page seems to have gone.
4. When the stream drops, the window is kept for two minutes. A page that comes
   back in that time carries on where it was.
5. After that the window's unsaved documents are written as recovery copies, its
   leases are given back and it is forgotten.

A tab that is closed or left says so on its way out (`POST api/window/leave`). Its
unsaved documents are written as recovery copies and its leases are given back at
once.

A browser keeps at most six connections to one HTTP/1.1 server, for all its tabs
together, and an event stream holds one of them. The server therefore keeps three
streams a person (`limits.lines`). When a fourth page asks for one, the page heard
from longest ago is sent `online:ask`. It then asks every 5 seconds, until it is
used again and takes a stream back.

Each call that a window makes carries its place in the row, `X-Office-Turn`, so
that a call sent again after a dropped connection is not done twice and two calls
are never done in the wrong order. A call that overtakes another is answered 425
(`early`) and the page sends it again.

### Recovery

Every 30 seconds, and when a window's stream drops, each changed document is
written to the person's recovery folder. The start page lists those copies until
they are opened and saved, or discarded. They survive a restart of the server if
the data folder does. The engine cannot force them to the disk under the
permission model, so a loss of power may cost the newest one. After a restart the page is told that its window has gone;
it says so, and offers the recovery copy.

A recovery copy is never written over the stored file. The person opens it and
saves it.

## HTTP

All addresses are below the place the host mounts the program.

| Request | What it is |
| --- | --- |
| `GET /` | The start page |
| `GET /edit?app=word&file=<token>` | A window. For an app that is not offered the page says so |
| `GET /app.js`, `/chunks/...`, `/online/...` and the rest | The built program. The same for everybody |
| `GET /api/start` | What the start page needs: the person's name, the apps, the largest file |
| `POST /api/window` | A new window |
| `POST /api/window/leave`, `/api/window/close` | The page has gone; the window is closed |
| `POST /api/call/<group>/<name>` | One call of the contract |
| `GET /api/events` | The window's events, one JSON object a line. With `?once=1`, those waiting |
| `GET /api/files?q=&after=` | The person's files, for the start page |
| `GET /api/versions?file=<token>` | A file's versions |
| `POST /api/upload` | A file from this computer, its name in `X-Office-Name`. With `?lent=1` it is for one call and not kept |
| `POST /api/discard` | A recovery copy is thrown away |
| `GET /api/download?file=<token>` | A stored file, a version or an export, always as an attachment |
| `GET /blob/<id>` | A picture or a font in an open document |
| `GET /print/<id>` | A workbook laid out for the browser to print |
| `GET /source` | Where to get the source of the version being served |

A call's body and its answer are a *parcel* (`src/wire.js`): a length, a JSON tree
and the bytes it refers to, so that a picture is not turned into text on the way.
Errors are JSON: `{ "error": { "code", "message" } }`.

## Safety

- **Cross-site requests.** A request that changes anything must carry the
  `X-Office-Window` or `X-Office-Request` header, which a form on another site
  cannot send. Where the browser names the site a request came from, in
  `Origin` or `Sec-Fetch-Site`, it must be the server's own. No CORS header is
  ever sent.
- **Host name.** The development server answers only to `127.0.0.1` and
  `localhost`, so another name pointed at this computer gets nothing.
- **Content security policy.** Scripts come from the program alone, never inline.
  The page cannot be framed by another site. The script editor's worker and the
  PDF worker keep the narrower policies they have on the desktop.
- **What people wrote.** Nothing from a document is served as a page in the
  program's origin. Pictures are sent with their exact type and `nosniff`, and
  anything that is not a picture or a font is an attachment. A workbook laid out
  for printing is served in a sandbox: it has an origin of its own, which can read
  nothing, and only the one line that opens the print dialog can run.
- **Ids.** Windows, pictures, exports and recovery copies have random ids, and are
  also bound to the person. Knowing an id is not enough.
- **Answers.** A thing that is somebody else's and a thing that does not exist get
  the same answer.

### Limits

These are the defaults. A host can change them.

| Limit | Default |
| --- | --- |
| One file sent up, stored or opened | 100 MB |
| A call without a file in it | 16 MB |
| What a file may unpack to | 512 MB in all, 256 MB for one part |
| Parts in a file | 20,000 |
| One call | 30 seconds; 120 for opening, saving and exporting |
| Calls waiting, one person | 64 |
| Files on their way out of storage, one person | 6 |
| Windows, one person | 20 |
| Event streams, one person | 3 |
| Open documents, one person | 30 |
| Pictures held, one person | 256 MB |
| One engine's memory | 1.5 GB |
| Engines at once | 50 |

A call past its time stops that person's engine, because a program that is busy
inside one file cannot be asked to put it down. Their other documents come back
from the copies made as the call began, or from the last 30-second copy.

The page is told the largest file and refuses a larger one before sending it.

The memory limit is set for JavaScript objects on every system. On Linux the
server also watches the whole process. Elsewhere, put a limit around the server.

## What the host supplies

```js
import http from 'node:http';
import { createOnlineOffice } from '@rutba/office-online';

const office = await createOnlineOffice({
  data: '/var/lib/office',       // scratch and recovery. Private to this server
  mount: '/office',              // '' when it has the whole site
  origin: 'https://example.org', // the only origin requests may come from
  identity, access, storage, leases, settings,
  program: 'apps/desktop/build/out', // the built windows
  browser: 'apps/online/build/out',  // the built browser side
  source: 'https://example.org/office-source', // see The licence
  limits: { engines: 100 },
  log: console.error,
});

http.createServer(office.handle).listen(8080);
```

`office.handle(req, res)` answers everything below `mount` and nothing else. It
does not read the body before it has decided that it will answer. `await
office.close()` writes the recovery copies and stops the engines; call it before
the server goes down.

Every part is an object of async functions. Each takes one object. `person` is
always what `identity.who` answered.

An error a part throws is shown to the person only if it has one of the codes
below, as its `code`; then its `message` is shown, so write it for them. Any other error is
logged, and the person is told that the storage did not answer.

| Code | Means | HTTP |
| --- | --- | --- |
| `not-found` | No such file, or not this person's. Say the same for both | 404 |
| `forbidden` | They can see it and may not do this | 403 |
| `conflict` | The file is not at the version this save started from | 409 |
| `lease-lost` | Somebody else has the file now | 409 |
| `too-large` | Larger than the storage takes | 413 |
| `full` | No room left for this person | 507 |
| `unavailable` | Try again later | 503 |

### `identity`

```
who({ req })      -> { id, name } | null
signIn({ req })   -> an address to send them to, or null      optional
```

Called on **every** request, so make it quick and keep nothing here that must be
fresh. `id` is a string that never changes and is never reused for somebody else;
it is hashed before it is used in a folder name. `name` is what others see when
this person has a file open. Nobody signed in is `null`: a page is sent to
`signIn`, and a call is answered 401.

If the sign-in is a cookie, give it `HttpOnly`, `Secure` and `SameSite=Lax`.

### `access`

```
may({ person, app })   -> true | { ok: false, message }
```

`app` is `word` or `sheets`. Asked when the start page is drawn, when a window is
made, when a document of that app is made or opened, and every five minutes for
each open window. When the answer turns to no, an
open window can still save what it has, and can open nothing else.

### `storage`

```
list({ person, query, cursor, limit })             -> { files: [file], next }
stat({ person, id })                               -> file
open({ person, id, version })                      -> { file, bytes }
create({ person, name, bytes })                    -> file
save({ person, id, bytes, base, lease })           -> file
versions({ person, id })                           -> [{ version, at, by, size }]

file = { id, name, size, modified, version, readOnly }
```

- `bytes` is a `Uint8Array`, the whole file. Nothing is sent in pieces.
- `id` is 1 to 200 characters of `A-Z a-z 0-9 _ -`. If your ids are anything else,
  map them. `id` comes from the browser, so **check that the person may have it on
  every call**. That check is yours alone; the server has no other.
- `modified` is milliseconds since 1970. `version` is a string that changes with
  every save.
- `stat` is called for each row of the recent list as well, up to 40 at a time, so
  make it quick.
- `list` is newest first. `limit` is at most 200. `next` is a cursor or null.
- `open` with a `version` answers that version. Without one, the newest.
- `create` makes a new file even when the name is taken; change the name and
  answer the one you gave. The name may not hold `/`, `\` or control characters
  and is at most 200 characters.
- `save` must be all or nothing, and must refuse with `conflict` when `base` is
  not the newest version and with `lease-lost` when `lease` is no longer the file's
  lease. Compare and write in one step. The server checks first, but only the
  storage can be sure. Keep the version that was replaced.
- When `save` has answered, the person is told that the file is saved. Answer
  after it is safe.

### `leases`

One editor at a time has a document. The lease says who.

```
take({ person, id })             -> { lease, until } | { heldBy: { id, name } }
renew({ person, id, lease })     -> { until } | null
release({ person, id, lease })   -> nothing
```

- `lease` is a string of your making. `until` is milliseconds since 1970. Two
  minutes or more is comfortable: the server renews at a third of the time left.
- `take` for somebody who already holds it, from another window, answers `heldBy`
  with their own id. The server closes a window of theirs that has lost its page,
  and otherwise says that the document is open in another tab. A tab closed a
  moment ago is given up to a second and a half to be missed.
- If several servers share one storage, the leases must be shared too. They are
  what keeps two servers from writing one file.
- `release` of a lease that has gone is not an error.

**When a lease is lost** (`renew` answers null, or a save is refused with
`lease-lost`) nothing is thrown away. The window says who has the document, Save
is refused, and Save As makes a new file with the work in it. A renewal that
*fails* is not a loss: the server tries again until `until` has passed.

### `settings`

```
get({ person })            -> an object, {} for a new person
set({ person, settings })  -> nothing
```

What the windows remember: the theme, recent files, the author's name. Up to 256
KB as JSON. Leave the part out and it is kept in the data folder.

### Listening elsewhere

The program in `apps/online` uses the development parts, which know one person
and ask nothing. It listens on 127.0.0.1. Asked for any other address it stops
with a message, unless it is given a file with the host's own parts:

```bash
npm run online -- --host 0.0.0.0 --origin https://example.org --parts ./my-parts.js
```

`my-parts.js` exports `identity`, `access`, `storage` and `leases`, and may export
`settings`. The library
makes the same refusal: `office.listen` will not open another address while
`identity` is the development one.

### More than one server

A window lives on the server that made it. Send a person to the same server each
time. When a server goes, its windows go, and their recovery copies are in its
data folder; put that folder where the next server for that person can read it.

## What is different online

- One person at a time can edit a document.
- A document's PDF is made by the engine, as on the desktop, and goes to the
  person's files. A workbook's needs the browser: it is laid out by the engine and
  handed to the browser's own print dialog, which can save it as a PDF.
- The browser asks before a page may read the clipboard. When it is not allowed,
  paste with the keyboard works.
- A mail merge has no list of people to work from: a list in a file, a typed list
  and the address book all need the desktop program. So do data brought into a
  workbook from a file, taking a dictionary in or out, and changing a file's name
  from the recent list.
- Each document has a tab of the browser's. Arrange All, Switch Windows and Unhide
  need the desktop program.
- Text recognition, dictation, mail merge to e-mail, printers, add-ins that run on
  the computer, and opening a file in another program need the desktop program.

## Adding an app

1. Add its rows to `src/policy.js`, one for each call it makes, and its id to
   `APPS`.
2. If its calls are not answered by `documents.js`, give the engine the module
   that answers them. It must not import Electron, and may use only the folder it
   is given.
3. Run its window. A call that is not in the table shows the desktop-only message,
   which is the list of what is left.
4. `tests/online-contract.test.js` holds the table to the contract.

## The licence

Rutba Office is under the AGPL, which asks that people who use a changed version
over a network can get its source. The start page and `GET /source` give the link.
A host that serves a changed version passes `source` with the address of its own.
