# Rutba Office in a browser

Rutba Office can be served to an ordinary browser tab. The windows are the same
ones the desktop program draws, and the documents are read, edited and written by
the same engine. What changes is what stands between them: on the desktop it is
Electron, and here it is HTTP.

Documents, Worksheets, Presentations, Image and Video work this way. The other apps are not
offered yet, and the start page does not show them.

This page has two readers. The first half is the design, for people who work on
it. From [What the host supplies](#what-the-host-supplies) on, it is the written
interface for somebody who wants to run it over their own storage and their own
sign-in. To run it as it is on a server of your own, for people who sign in, read
[ONLINE-SERVER.md](ONLINE-SERVER.md).

## Try it

```bash
npm run online
```

The command builds the windows and serves them at `http://127.0.0.1:8790`. The
drive is kept in `~/Rutba Office Online` and the server's own data in
`~/.rutba-office-online`. The drive is empty at first: add files from the computer
on the start page. Started like this it has no sign-in, so it answers this
computer only. With a configuration file it has: see
[ONLINE-SERVER.md](ONLINE-SERVER.md).

| Option | What it sets |
| --- | --- |
| `--config <file>` | The configuration of a server with sign-in. The options below do not go with it |
| `--files <folder>` | Where [the drive](#the-drive-that-comes-with-it) is kept |
| `--data <folder>` | Scratch, recovery copies and settings. One running server to a folder |
| `--port <number>` | The port, 8790 if left out |
| `--host <address>`, `--origin <address>`, `--parts <file>` | See [Listening elsewhere](#listening-elsewhere) |
| `--source <address>` | Where the source of the version being served is |

`npm run verify:online` opens the program in a hidden Chrome or Edge, edits real
files in it and compares what was saved. It also signs two people in at a small
provider written for the checks, and follows them as one shares a letter with the
other. `node apps/online/verify/run.js people` runs one file of the checks by the
start of its name. Everything they said is kept in `apps/online/build/out/verify`, for
the last ten runs, and it ends with 1 when any check or any clearing up failed.

## The parts

| Where | What |
| --- | --- |
| `packages/office-online` | The server as a library: HTTP, windows, the list of calls offered, limits, sign-in, a drive on a local disk, and the browser's side |
| `apps/online` | The program: the library with the suite's engine, its built windows, the drive on a local disk and, from a configuration file, sign-in |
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

### The data the server keeps

Office keeps its own data. No other program has a copy of it or writes to it.

| Where | What |
| --- | --- |
| `drive.db` | The drive: folders, files, versions, trash, who has a share, and invitation links |
| `bytes/` beside it | What the files hold, each under its hash |
| `people.db` | Who has signed in, who may come in, and sessions |
| `scratch/`, `settings/` in the data folder | Work in progress, recovery copies, and each person's settings |
| `requests/` in the data folder | Commands left for the running server, such as `--copy`, and its answers |

Both databases are Node's own SQLite. `src/store.js` opens them. Each has a schema
number, and a list of steps that go forward from one number to the next. At the
start the steps that are missing are done, each one whole or not at all, after a
copy of the database as it was has been put beside it. A database with a higher
number than the program knows is refused, so an older program never writes in it.

## Files and names

**A window never names a path on the server.** A file is known by a token:

| Token | Means |
| --- | --- |
| `/f/<id>/<name>` | A stored file. Only `<id>` counts. The name is there so that a title bar can show it |
| `/new/<folder>/<name>` | A file to be made by this save, in the folder with that id. With no folder, `/new/<name>`, it goes in the person's own top folder |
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
(`early`) after 2 seconds and the page sends it again. After a dropped connection the
page sends its calls again in their order, and new ones wait behind them. While the
line is down, one call at a time tries it. The others follow as soon as the server
answers, or after a second when the one that tries it is a long one.

A call can be refused before it reaches the server, for example with 413 by a proxy
that takes less than the server does. That call fails with a message and is not sent
again. The calls after it name it (`X-Office-Turn: 12 heard 9 without 11`), so the
server does not wait for it. If it arrives after all, it is not done.

Answers can overtake each other as well. An answer that changes a document carries
the document as it was then, so an older one shown after a newer one would hide the
letters typed last. Each answer therefore names the calls the server finished before
it (`X-Office-After`), and the page hands answers on in that order.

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
| `GET /open/<id>?back=<address>` | On to the window of a stored file, whichever app it is for. Also at `/docs/<id>` and `/sheets/<id>`. See [Called from another program](#called-from-another-program) |
| `GET /app.js`, `/chunks/...`, `/online/...` and the rest | The built program. The same for everybody |
| `GET /api/start` | What the start page needs: the person's name, the apps, the largest file, the top folder, which of the storage's optional calls there are, and where to sign out |
| `POST /api/window` | A new window |
| `POST /api/window/leave`, `/api/window/close` | The page has gone; the window is closed |
| `POST /api/call/<group>/<name>` | One call of the contract |
| `GET /api/events` | The window's events, one JSON object a line. With `?once=1`, those waiting |
| `GET /api/files?folder=&after=` | What is in a folder, a page at a time. With no folder, the top one |
| `GET /api/files?beside=<token>` | What is in the folder a file is in, where Save As starts |
| `GET /api/files?in=recent` | Files opened lately. Also `in=shared` and `in=trash` |
| `GET /api/files?q=&after=` | Files and folders found by name |
| `GET /api/stat?file=<token>` | Whether a file is still there, its name and how large it is |
| `GET /api/named?folder=&name=` | What has this name in this folder, before a save there |
| `GET /api/space` | How much of the person's storage is used |
| `GET /api/versions?file=<token>` | A file's versions |
| `POST /api/folder`, `/api/rename`, `/api/move` | A new folder; a new name; another folder |
| `POST /api/trash`, `/api/restore`, `/api/purge` | Into the trash, out of it, gone for good |
| `POST /api/version` | An earlier version is made the newest one |
| `POST /api/upload?folder=` | A file from this computer, its name in `X-Office-Name`. With `?lent=1` it is for one call and not kept |
| `POST /api/blank` | A new document or workbook with nothing in it. See [Called from another program](#called-from-another-program) |
| `POST /api/pdf` | A PDF of a stored document, filed beside it. The same section |
| `POST /api/discard` | A recovery copy is thrown away |
| `GET /api/sharing?id=` | Who has a file or folder of this person's, and its links that are open |
| `POST /api/share`, `/api/unshare`, `/api/leave` | What somebody who has it may do; it ends for them; this person gives it up |
| `POST /api/invite`, `/api/withdraw` | A new invitation link; it no longer works |
| `GET /join/<secret>` | The start page, with an invitation on it |
| `POST /api/invitation`, `/api/accept` | What a link is for; yes to it |
| `GET /api/download?file=<token>` | A stored file, a version or an export, always as an attachment. The page also reads a file in My files whole this way, as for an object put into a document or a slide, so the person's access is checked each time |
| `GET /blob/<id>` | A picture or a font in an open document |
| `GET /print/<id>` | A workbook laid out for the browser to print |
| `GET /source` | Where to get the source of the version being served |

The sign-in that comes with it has addresses of its own, from the top of the site
and not below the mount:

| Request | What it is |
| --- | --- |
| `GET /auth/sign-in?back=&with=` | To the provider. With several and none chosen, the page that offers them |
| `GET /auth/callback` | Back from the provider |
| `POST /auth/sign-out` | The session ends. The answer, `{ go }`, is where the page goes next: the provider's own sign-out where it has one |
| `GET /auth/signed-out` | Says so, and offers the sign-in |
| `GET /auth/logout-frame?iss=&sid=` | The provider says that a person signed out there |
| `GET /auth/invite/<secret>` | An invitation to the server itself, where only invited people may come in |

A call's body and its answer are a *parcel* (`src/wire.js`): a length, a JSON tree
and the bytes it refers to, so that a picture is not turned into text on the way.
Errors are JSON: `{ "error": { "code", "message" } }`.

### Called from another program

A program of the host's own can make a document, send a person to it and have a PDF of
it, by the id the file has in the storage. All three work as the person who is signed
in, and ask the storage each time what that person may do.

**Which programs.** `callers` lists their origins, such as `https://desk.example.org`:
exact ones, with `https://` unless it is this computer, and no pattern. The list is
empty when it is left out. It decides two things and gives nobody any right to a file:
where a way back may lead, and from which other origins a browser may call the two
requests below.

**Opening a file.** Send the person to

```
<mount>/open/<id>?back=<address>
```

The app follows from the file: `word` for a document, `sheets` for a workbook, `slides`
for a presentation, `image` for a picture. The answer is 303 to
`<mount>/edit?app=word&file=/f/<id>/<name>&back=<address>`. The older
addresses `<mount>/docs/<id>` and `<mount>/sheets/<id>` do the same, and neither says
which app it is: the file does. Where those were at the top of a site and Office is
below a mount, the host's proxy sends them on.

- `back` is a whole address, percent-encoded, of 1000 characters at most, at an origin
  in `callers`. The window then has a bar with Back, which asks about unsaved work
  first, and closing the window goes there too. A tab that a page opened is closed
  instead, which leaves the person at that page. Any other `back` is left out, without
  an error, and the window goes to the person's files as it always did.
- Somebody who is not signed in goes to the sign-in, and from it to the same file with
  the same way back. So does somebody whose session ended before the window opened.
- A file that is not there and one that is not this person's get the same page, 404.

**A new document.** `POST <mount>/api/blank` with JSON:

| Field | What it is |
| --- | --- |
| `app` | `word`, `sheets`, `slides` or `image` |
| `name` | Its name, without a folder. The ending is put on when it is missing: `.docx` or `.xlsx` |
| `folder` | The id of the folder it goes in. Without one, the person's own top folder |

The answer is `{ id, name, app, path, open }`. `id` is the file's id. `name` is the name
it got: when the folder has that one already, a number is added. `open` is its address
on this server, to which `?back=` can be added.

**A PDF.** `POST <mount>/api/pdf` with `{ id }`. The PDF is made of what is saved, and
filed beside the document as a new file each time. Where the person may not add to
that folder, it goes in their own top folder. The answer is
`{ id, name, pages, unsaved }`: the PDF's id and name, how many pages it has, and
whether there were changes that are not in it. `unsaved` is true when somebody has the
document open on this server with changes not saved, or when this person has a
recovery copy of it. It cannot know of another server's windows, and it does not tell
one person of another's recovery copy. A workbook gets 400: its PDF needs the
browser's print. So does a document with a password.

**How to call them.** Both take `Content-Type: application/json` and the header
`X-Office-Request: 1`, and need the person's sign-in. An error is
`{ error: { code, message } }`, with a message written for the person.

- From a page at an origin in `callers`: `fetch` with `credentials: 'include'`. The
  browser asks first with `OPTIONS`, and gets its answer. The cookie of the sign-in
  that comes with it is `SameSite=Lax`, so this works between addresses of one site,
  such as `desk.example.org` and `office.example.org`, and not from another site.
- From a server: with the person's own credential, whatever `identity.who` reads, and
  no `Origin` header. This needs no entry in `callers`.

## Safety

- **Cross-site requests.** A request that changes anything must carry the
  `X-Office-Window` or `X-Office-Request` header, which a form on another site
  cannot send. Where the browser names the site a request came from, in
  `Origin` or `Sec-Fetch-Site`, it must be the server's own. The exception is
  `POST /api/blank` and `/api/pdf`, which also take the origins in `callers`: only
  those two send a CORS header, and only to an origin in the list.
- **The way back.** An address to go back to is followed only when its origin is in
  `callers`, compared whole. It is checked by the server, not by the page.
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
- **PDFs.** A PDF is often somebody else's file. No script in it runs, as it opens, as a
  page shows or in a field; no program or file it names is started; and no address in it
  is fetched. A web or mail address in it opens only when it is clicked, in a tab of its
  own. The page draws it with pdf.js, with no script runner and with `eval` off,
  and everything else is done in the person's shut-in engine.
- **A password typed for a PDF** goes to the server over the same connection as the file,
  and stays in the memory of the window and of that person's engine while the PDF is open.
  It is in no log, no recovery copy, no address and no storage of the browser.
- **Ids.** Windows, pictures, exports and recovery copies have random ids, and are
  also bound to the person. Knowing an id is not enough.
- **Answers.** A thing that is somebody else's and a thing that does not exist get
  the same answer.
- **Sign-in.** A sign-in can be finished only once, only in the browser that began
  it, and within ten minutes. The ID token is checked whole: its signature with a
  key the provider publishes now, `iss`, `aud` and `azp`, `exp`, `iat` and
  `nonce`. An algorithm that needs no key, or a shared one, is refused.
- **Sessions.** A session gets a new random value when a sign-in is done, never one
  that was there before. The browser has that value in a cookie, and the server
  only its hash. The provider's tokens never go to the browser, and are kept
  encrypted with a key made from the cookie's value: somebody with a copy of the
  database has neither.
- **Where a sign-in ends.** Only at an address of this server.
- **The provider's addresses** are fetched over HTTPS, from the issuer's own host
  and those the configuration names, with a time and a size limit. Another
  address in the provider's answers is refused, and so is a redirect to one.
- **Links.** An invitation link has 256 random bits. The server keeps its hash. It
  works for one person, once, until its end date or until it is withdrawn, and a
  link that does not work gets the same answer whatever the reason.
- **Guessing.** Sign-ins and invitations are counted for each address they come
  from, and wrong links for each person. Past the limit the answer is 429.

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
| PDFs held to work on, one person | 512 MB |
| Recovery copies of pictures, video projects and PDFs being edited, one person | 512 MB |
| One engine's memory | 1.5 GB |
| Engines at once | 50 |
| Wrong invitation links, one person | 20 in ten minutes |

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
  callers: ['https://desk.example.org'], // see Called from another program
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
| `exists` | The folder has something with this name already | 409 |
| `lease-lost` | Somebody else has the file now | 409 |
| `too-large` | Larger than the storage takes | 413 |
| `full` | No room left for this person | 507 |
| `unavailable` | Try again later | 503 |

### `identity`

```
who({ req, res })   -> { issuer, subject, name, until } | null
signIn({ req })     -> an address to send them to, or null      optional
signOut({ req })    -> the address the start page posts to, or null      optional
```

A person is an `issuer` and a `subject`: who vouches for them, and what that
issuer calls them. Both are strings, up to 500 characters. Together they must
never change and never be given to somebody else. **Never use an e-mail address
or a login name for either**: people change them, and an address given up may be
given to another person. `name` is what others see when this person has a file
open, and is used for nothing else.

The server makes one `id` of the two, a SHA-256 of both as 64 hexadecimal digits.
The other parts are given `person = { id, issuer, subject, name }` and may key
what they keep by `id`, or look the person up by `issuer` and `subject`.

`who` is called on **every** request, so make it quick and keep nothing here that
must be fresh.

**A session starts** at the address `signIn` answers. A page asked for by nobody
is sent there; put the address asked for in it, so that the person comes back to
it. A call by nobody is answered 401.

**It is renewed** by the part itself. `who` is given `res` too and may set a
header on it, such as a cookie with a later end. `until`, milliseconds since
1970, is optional and says when the session ends unless it is renewed.

With `signOut`, the start page shows the person's name and offers to sign out. It
posts to that address with the header `X-Office-Request`, and goes to the address
in the answer, `{ go }`.

**It ends** when `who` answers null, or at `until`, or when the host calls `await
office.end({ issuer, subject })`, which it should on a sign-out. Then:

- calls are answered 401 and the window's event stream is ended, at `until` or
  with the first call that is refused;
- the window says that the person is signed out and offers the sign-in in a new
  tab. What is typed until then is kept in the page and sent afterwards;
- a person who is back within the grace time (`limits.graceMs`, two minutes)
  carries on where they were;
- after that each changed document is written as a recovery copy, its lease is
  given back and the window is forgotten. The start page offers the copy at the
  next sign-in. Nothing is saved over a stored file on the person's behalf;
- `office.end` does not wait: it does the last step at once. A page that still has
  a good session after it starts afresh, so end the session first.

Another person signed in, in the same browser, gets none of it: a window belongs
to the person it was made for.

#### The sign-in that comes with it

`src/signin.js` is this part for OpenID Connect: the authorisation code flow with
PKCE. `issuer` is the `iss` of the checked ID token and `subject` its `sub`. The
browser gets a session cookie only, with `HttpOnly`, `Secure`, `SameSite=Lax` and
a random value.

```js
import { openIdSignIn } from '@rutba/office-online/signin';

const signIn = await openIdSignIn({
  origin: 'https://example.org',
  data: '/var/lib/office',        // people.db is kept here
  home: '/office',                // where a person goes after the sign-in
  providers: [{ name: 'Rutba account', issuer: 'https://auth.rutba.io', client: '...' }],
  people: { who: 'invited' },     // or 'anybody', or 'claim' with claim and value
});
const office = await createOnlineOffice({ identity: signIn.identity, /* ... */ });
signIn.onEnd((person) => office.end(person));

http.createServer(async (req, res) => {
  if (!(await signIn.handle(req, res))) await office.handle(req, res);
}).listen(8080);
```

- **Providers.** With one, a page asked for by nobody goes straight to it. With
  several, the person chooses by name. The issuer's address is the whole of what
  is configured about a provider's addresses; the rest is read from its
  `/.well-known/openid-configuration`.
- **The client** may be a public one. A secret is used where there is one.
- **The keys** are fetched again when a token names one that is not known, at most
  once a minute, and after an hour in any case.
- **Who may come in** is asked before there is a session. A person who is signed in
  at the provider and may not come in is told so, with the name they signed in
  under, and can sign in as somebody else.
- **A session** ends twelve hours after it was last used and seven days after the
  sign-in, unless configured otherwise. Where the provider gives a refresh token,
  the server renews with it every quarter of an hour of use. A provider that says no
  ends the session. One that does not answer, or answers with an error, does not: it
  is asked again after a minute. Where people come in by a claim, that goes on for
  four hours at most. A session whose claim could not be confirmed for so long ends,
  so that nobody who lost the claim stays in behind errors.
- **Signing out** ends the session here, then `onEnd` is called if it was the
  person's last, then the browser is sent to the provider's own sign-out. A
  provider that calls `/auth/logout-frame` when a person signs out there ends the
  session here too. That is front-channel sign-out. Back-channel sign-out, from server
  to server, is not there.

### `access`

```
may({ person, app })   -> true | { ok: false, message }
```

`app` is `word`, `sheets`, `slides` or `image`. Asked when the start page is drawn, when a window is
made, when a document of that app is made or opened, and every five minutes for
each open window. When the answer turns to no, an
open window can still save what it has, and can open nothing else.

### `storage`

A person's files as a drive: folders, files, and earlier versions of files.

```
root({ person })                                  -> node
list({ person, folder, cursor, limit })           -> { nodes: [node], next, path: [{ id, name }] }
named({ person, folder, name })                   -> node | null
stat({ person, id })                              -> node
open({ person, id, version })                     -> { file: node, bytes }
create({ person, folder, name, bytes })           -> node
save({ person, id, bytes, base, lease })          -> node
versions({ person, id })                          -> [{ version, at, by, size }]

node = { id, kind, name, folder, size, modified, version, may, owner, shared }
```

| In a node | Is |
| --- | --- |
| `id` | 1 to 200 characters of `A-Z a-z 0-9 _ -`. If your ids are anything else, map them |
| `kind` | `folder` or `file` |
| `folder` | The id of the folder it is in, or null when that is not this person's to see |
| `size`, `version` | Of a file. `version` is a string that changes with every save |
| `modified` | Milliseconds since 1970 |
| `may` | What this person may do with it: `view`, `edit` or `own` |
| `owner` | The name of the person it belongs to, when that is somebody else |
| `shared` | True when others can see it |

- `id` comes from the browser, so **check that the person may have it on every
  call**. That check is yours alone; the server has no other. Say `not-found` for
  what is not there and for what is not theirs, in the same words.
- `root` is the top folder. Make it when the person has none.
- `list` gives the folders first and then the files, each by name. `limit` is at
  most 200. `next` is a cursor or null. `path` is the way down from the top folder
  to this one, both of them in it; for something shared it starts at what was
  shared.
- `named` is asked before a save under a name. Compare names without regard to
  capitals.
- `stat` is called for each row of the recent list, up to 40 at a time, so make it
  quick.
- `open` with a `version` answers that version. Without one, the newest.
- `bytes` is a `Uint8Array`, the whole file, up to `limits.file` (100 MB). If your
  storage wants it in pieces, cut it up in your part.
- `create` makes a new file even when the name is taken: change the name and
  answer the one you gave. A name holds no `/`, `\` or control characters and is at
  most 200 characters. Refuse with `full` when there is no room and with
  `forbidden` when the person may only view the folder.
- `save` must be all or nothing, and must refuse with `conflict` when `base` is
  not the newest version and with `lease-lost` when `lease` is no longer the file's
  lease. Compare and write in one step. The server checks first, but only the
  storage can be sure. Keep the version that was replaced.
- A file in the trash is `not-found` to all of these. A window that has it open
  keeps the work, and Save As makes a new file of it.
- When `save` has answered, the person is told that the file is saved. Answer
  after it is safe.

The rest is optional. What a storage does not have is not on the screen.
Sharing is described [below](#sharing).

```
find({ person, query, cursor, limit })            -> { nodes, next }
shared({ person, cursor, limit })                 -> { nodes, next }
makeFolder({ person, folder, name })              -> node
rename({ person, id, name })                      -> node
move({ person, id, folder })                      -> node
trash({ person, id })                             -> nothing
trashed({ person, cursor, limit })                -> { nodes, next }
restore({ person, id })                           -> node
purge({ person, id })                             -> nothing
quota({ person })                                 -> { used, total }
```

- `find` looks for `query` in the names of all the person can see, newest first.
- `shared` is what others have shared with this person, each at the place it was
  shared and not what is inside.
- `makeFolder`, `rename` and `move` refuse with `exists` when the name is taken. A
  folder cannot be moved into itself.
- `trash` takes a folder with all that is in it. `trash`, `trashed`, `restore` and
  `purge` come together or not at all. `trashed` lists what was put there and not
  what is inside. `restore` puts it back where it was, or in the top folder when
  that has gone, and under a free name. `purge` is for good, versions and all.
- `quota` is in bytes. `total` is null where there is no limit.

The server does the rest itself. The recent list is kept in the person's settings
and each row is asked for with `stat`. An earlier version is made the newest by
taking the lease, opening the version and saving it, so there is a version more
and none less. A recovery copy is the server's own and never a version. A file
that a window of this person has open is not put in the trash.

#### Sharing

```
sharing({ person, id })                           -> { people: [{ id, name, may, at, from }], links: [{ id, may, made, until }] }
share({ person, id, with, may })                  -> nothing
unshare({ person, id, with })                     -> nothing
leave({ person, id })                             -> nothing
invite({ person, id, may, until })                -> { id, may, made, until, secret }
withdraw({ person, id, link })                    -> nothing
invitation({ person, secret })                    -> { name, kind, may, until, owner, id }
accept({ person, secret })                        -> node
```

These are optional. The sharing screen is there when a storage has all eight, and
not when one is missing: a host may have a `share` of its own that is something
else. With them, the owner of a file or folder makes an invitation link
and sends it as they like. Whoever opens it signs in, sees what it is and who it
is from, and says yes or no. After a yes the owner sees their name. Nobody is
looked up by name or by e-mail address, and the server sends no e-mail.

- Only the owner may use `sharing`, `share`, `unshare`, `invite` and `withdraw`.
  To somebody who can see the file say `forbidden`, and to others `not-found`.
- `may` is `view` or `edit`. A person who has a thing twice, by itself and in a
  folder, has the larger of the two.
- `people` holds those who have it by itself, and those who have it through a
  folder it is in: then `from` is `{ id, name }` of that folder, and otherwise null.
  `at` is when, in milliseconds since 1970.
- `share` changes what somebody may do who has it by itself. The server asks it
  only for a person in `people`.
- `invite` answers the `secret` once and never again; keep its hash. The secret is
  43 characters of `A-Z a-z 0-9 _ -`. `until` is at most 90 days ahead. The
  server makes the link of it, `<origin><mount>/join/<secret>`.
- A link is for one person. After `accept` it is used up and is no longer in
  `links`.
- `invitation` changes nothing. `owner` is a name. `id` is null, or the file's id
  when this person has it already. A link that was used by somebody else, withdrawn
  or past its end, or whose file is in the trash, is `not-found`.
- `leave` is for the person it was shared with, at the place it was shared.
- The page asks for a number of days, from 1 to 90, and the server makes `until` of
  it.
- When somebody may no longer edit, end their lease too. The window learns of it at
  its next renewal or save, whichever is first: it says that the person may no
  longer change the document, and keeps the work in it for a Save As.

#### The drive that comes with it

`driveStorage({ folder, leases, total })` in `src/drive.js` is a drive on a
local disk, and what `npm run online` uses. It has every call above. What there
is, who owns it and who may see it are in a database in that folder, `drive.db`
(Node's own SQLite); the bytes are beside it, each under the hash of what it
holds, so no name that a person types is ever a name on the disk. It keeps the 50
newest versions of a file.

`total` is how much each owner may keep, in bytes. Versions and the trash count,
and so does what others put in a shared folder: it counts for the folder's owner.
When there is no room, a new file and a save are refused with `full`, and nothing
that is there is touched. The window keeps the work. Room is made by emptying the
trash, or by whoever runs the server.

What a file holds is compared with its hash each time it is opened. A file that was
damaged on the disk is refused, and not handed out as if it were whole.

Two calls are for whoever runs the server:

- `copy({ to, before })` makes a whole copy of the drive in a new folder while people work
  in it. What is copied is the drive at one moment. Each file is compared with
  its hash on the way. Files that the copy in the folder `before` has are linked
  to, where the disk can do that, and not written again.
- `check()` looks for damage: in the database, in the files, files that are missing
  and files that nothing refers to. It changes nothing and answers a list.

One server process has a drive at a time; a second one on the same folder is
refused at the start. Call its `close()` after `office.close()`.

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
  with their own `person.id`. The server closes a window of theirs that has lost its page,
  and otherwise says that the document is open in another tab. A tab closed a
  moment ago is given up to a second and a half to be missed.
- If several servers share one storage, the leases must be shared too. They are
  what keeps two servers from writing one file.
- `release` of a lease that has gone is not an error.

**When a lease is lost** (`renew` answers null, or a save is refused with
`lease-lost`) nothing is thrown away. The window says who has the document, or
that the person may no longer change it (the server asks `storage.stat` first). Save is
refused, and Save As makes a new file with the work in it. A renewal that *fails* is
not a loss: the server tries again until `until` has passed.

### `settings`

```
get({ person })            -> an object, {} for a new person
set({ person, settings })  -> nothing
```

What the windows remember: the theme, recent files, the author's name. Up to 256
KB as JSON. Leave the part out and it is kept in the data folder.

### Listening elsewhere

Without a configuration file, the program in `apps/online` uses the development
parts, which know one person and ask nothing. It listens on 127.0.0.1. Asked for
any other address it stops with a message. To serve others, give it a
configuration file ([ONLINE-SERVER.md](ONLINE-SERVER.md)), or a file with the host's
own parts:

```bash
npm run online -- --host 0.0.0.0 --origin https://example.org --parts ./my-parts.js
```

`my-parts.js` exports `identity`, `access`, `storage` and `leases`, and may export
`settings` and `callers`. The library
makes the same refusal: `office.listen` will not open another address while
`identity` is the development one.

`office.listen({ port, host, before })` asks `before(req, res)` first, and stops there
when it answers true. That is where `signIn.handle` goes.

### More than one server

A window lives on the server that made it. Send a person to the same server each
time. When a server goes, its windows go, and their recovery copies are in its
data folder; put that folder where the next server for that person can read it.

## What is different online

- One person at a time can edit a document.
- A document's PDF is made by the engine, as on the desktop, and goes to the
  person's files. A workbook's or a presentation's needs the browser: it is laid out
  by the engine and handed to the browser's own print dialog, which can save it as a PDF.
- The browser asks before a page may read the clipboard. When it is not allowed,
  paste with the keyboard works.
- A mail merge has no list of people to work from: a list in a file, a typed list
  and the address book all need the desktop program. So do data brought into a
  workbook from a file, taking a dictionary in or out, and changing a file's name
  from the recent list.
- Each document has a tab of the browser's. Arrange All, Switch Windows and Unhide
  need the desktop program.
- A slide show runs in the document's own tab, full screen. Presenter View needs the
  desktop program: it is one presentation in two windows, and here a document belongs
  to one. So do a photo album, a video made from the slides and a screen recording.
- Image does its work in the page: it reads the file, decodes it, and sends back a whole
  project or an export. A save says which version it follows, and one that somebody else
  changed meanwhile is refused as a conflict. It prints through the browser's print
  window. A picture opened from the computer is put in My files first.
- Video does its work in the page too, and so its export needs the tab in front: a browser
  gives a hidden tab almost no time. The export dialog and the progress window say so. When
  the tab is hidden the export waits, and it goes on from where it was when the tab is back.
  If the browser took the encoder away meanwhile, that part is made again. A browser that
  cannot encode can only record the film as it plays, and such a recording cannot wait: it
  stops, says why, keeps nothing, and leaves the project as it was.
- A film, or another file Video makes, that is larger than one file may be (100 MB, see
  `limits.file`) goes to the person's own computer, as a download, and a bar says so. The
  export dialog says beforehand about how many minutes fit. Nothing is cut short to fit.
  Sending a large file up in pieces is a later step.
- A film or a sound chosen from the computer is read from there while the tab is open. When
  the project is saved, what fits is put in My files beside it, and the person is told what
  was too large. Such a file is not found again after the tab is closed, nor in a recovered
  copy: Video asks for it as for any file that is missing.
- Video online does not record the screen, the camera or the microphone, and every page
  tells the browser to refuse all three. It has no preview on a second screen, no spoken
  words and no sounds or pictures from web addresses, and it does not look for a captions
  file beside a film.
- PDF draws and finds in the page, and the engine does the work on the file: moving,
  turning, taking out and adding pages, comments, forms, redaction, Reduce File Size and
  saving. What works and what does not is listed under [PDF online](#pdf-online).
- A picture in a document cannot be sent to Image and back. Reading the text in a
  picture needs the desktop program too.
- Several files can be put in the drive at once. A folder cannot be downloaded as one
  file.
- Text recognition, dictation, mail merge to e-mail, printers, add-ins that run on
  the computer, and opening a file in another program need the desktop program.

### PDF online

| What the desktop PDF app does | Online |
| --- | --- |
| Open a PDF | Yes: from My files, from the computer, or with a file token. One from the computer is put in My files once it has opened, and the one on the computer is left as it is. |
| Read: pages, thumbnails, zoom, bookmarks, links, Find, Read Aloud | Yes. Read Aloud where the browser has a voice. |
| Turn, move, delete, insert and merge pages, with undo | Yes. Files to insert or merge may come from My files or the computer. |
| Extract, Split, Export as Pictures | Yes. The new files go to a folder of My files, because a page cannot write to a folder of the computer. |
| Save, Save As, recovery copies | Yes. A file that somebody else changed meanwhile is not written over. A result over 100 MB, or one that My files has no room for, goes to the computer as a download, and stays unsaved in the window. |
| Print | Yes, in the browser's own print window. |
| Comments, forms, redaction, Reduce File Size | Yes. |
| A PDF with a password, or with limits set by its owner | Yes. The password is asked for again when the PDF is next opened. |
| Fill & Sign | Yes. The signature or initials are a picture placed on the page, as on the desktop. They are kept while the tab is open and are not remembered in the browser, which may be shared. |
| Sign with a certificate | The app does not do this on the desktop either. |
| Recognise Text, Find Fields | No. The reader of scans runs in the desktop program, so these commands are not shown. |
| Show in folder, Locker | No. Both belong to the computer. |

## Adding an app

1. Add its rows to `src/policy.js`, one for each call it makes, and its id to
   `APPS`.
2. If its calls are not answered by `documents.js`, give the engine the module
   that answers them. It must not import Electron, and may use only the folder it
   is given.
3. Run its window. A call that is not in the table shows the desktop-only message,
   which is the list of what is left.
   A row with `only` is offered to that app and to no other: `fs.write` is for
   Image, Video and PDF alone.
   A row with `big` may carry a whole file, up to the size a file may have.
4. `tests/online-contract.test.js` holds the table to the contract.

## The licence

Rutba Office is under the AGPL, which asks that people who use a changed version
over a network can get its source. The start page and `GET /source` give the link.
A host that serves a changed version passes `source` with the address of its own.
