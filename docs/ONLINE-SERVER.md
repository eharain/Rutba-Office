# Running Rutba Office on your own server

This is for the person who runs the server. People open Documents, Worksheets
and Presentations in a browser, sign in with an account they have, and keep and share files in a
drive on your disk. How it works inside is in [ONLINE.md](ONLINE.md).

- [What you need](#what-you-need)
- [Start it](#start-it)
- [With a Rutba account](#with-a-rutba-account)
- [With another provider](#with-another-provider)
- [The reverse proxy](#the-reverse-proxy)
- [Who may come in](#who-may-come-in)
- [Every setting](#every-setting)
- [Copies, and putting one back](#copies-and-putting-one-back)
- [Looking for damage](#looking-for-damage)
- [A new version](#a-new-version)
- [When something is wrong](#when-something-is-wrong)

## What you need

- Node.js 22, and this repository with its packages installed (`npm ci`).
- An address of its own with HTTPS, such as `https://office.example.org`, and a
  reverse proxy that does the HTTPS (nginx, Caddy, or another).
- An account provider that speaks OpenID Connect, and a client registered there.
  Rutba Office has no passwords of its own.
- Room on a disk of the server itself. The drive uses SQLite, which is not safe on a
  network folder.
- About 1.5 GB of memory at most for each person with documents open; a small
  document needs far less.

## Start it

Write a configuration file, such as `/etc/rutba-office/office.json`. Two worked
examples follow. Then:

```bash
npm run online -- --config /etc/rutba-office/office.json
```

This builds the windows and starts the server. Once they are built, a service can
start it without building:

```bash
node apps/online/index.js --config /etc/rutba-office/office.json
```

The server checks the file first. When something in it is missing, unknown or not
safe it does not start: it names everything that is wrong, and ends with 1.

Run it as a user of its own that can write to the folders in the file and to nothing
else. Stop it with SIGTERM or Ctrl+C: work that is open is kept, and is
offered to its person when they come back.

## With a Rutba account

```json
{
  "address": "https://office.example.org",
  "proxy": ["127.0.0.1"],
  "files": "/srv/rutba-office/files",
  "data": "/srv/rutba-office/data",
  "people": { "who": "invited", "byLink": true },
  "signIn": [
    {
      "name": "Rutba account",
      "issuer": "https://auth.rutba.io",
      "client": "your-client-id"
    }
  ],
  "drive": { "perPerson": "10 GB" },
  "copies": { "folder": "/srv/rutba-office-copies", "everyHours": 24, "keep": 14 }
}
```

The client has to be known to the provider before anybody can sign in. It is a public
client: there is no secret, and the sign-in is protected with PKCE. What to register
is the same for every provider and is in the table below.

## With another provider

Any provider with OpenID Connect discovery will do. Register a client there with:

| What the provider asks for | What to give |
| --- | --- |
| Type | Web application, authorisation code flow, PKCE with S256 |
| Redirect address | `https://office.example.org/auth/callback` |
| Address after sign-out | `https://office.example.org/` |
| Front-channel sign-out address, if it has one | `https://office.example.org/auth/logout-frame`, with the session (`sid`) sent |
| Scopes | `openid profile` |
| Secret | None for a public client. If the provider insists on one, see below |

```json
{
  "address": "https://office.example.org",
  "proxy": ["127.0.0.1"],
  "files": "/srv/rutba-office/files",
  "data": "/srv/rutba-office/data",
  "people": { "who": "claim", "claim": "groups", "value": "office" },
  "signIn": [
    {
      "name": "Example Ltd",
      "issuer": "https://id.example.org/realms/main",
      "client": "rutba-office",
      "secretFile": "/etc/rutba-office/client-secret",
      "scope": "openid profile groups"
    }
  ]
}
```

- `issuer` is the address the provider calls itself by. Its settings are read from
  `/.well-known/openid-configuration` below that address.
- The name a person is shown by comes from the `name` claim, or from the next best that
  the provider sends. An e-mail address is never used to tell who somebody is.
- When the provider's token or key address is on another host than the issuer, name
  that host in `hosts`: `"hosts": ["keys.example.net"]`. Any other host is refused.
- Two or more providers can be in the list. The sign-in page then offers them by name.
  The same person at two providers is two people here.

## The reverse proxy

The program has no HTTPS of its own. It listens on 127.0.0.1, port 8790, and the proxy
sends it the requests. Name the address the proxy calls from in `proxy`. Requests from
anywhere else, except this computer, are turned away, and only the proxy is believed
about who is asking (`X-Forwarded-For`).

The proxy must let through a body as large as the largest file (100 MB unless you
change it), must not hold answers back, and must leave a quiet connection open
for a minute or more. The page keeps one open to hear from the server.

nginx:

```nginx
server {
  listen 443 ssl;
  http2 on;
  server_name office.example.org;
  # ssl_certificate and ssl_certificate_key here

  client_max_body_size 110m;
  location / {
    proxy_pass http://127.0.0.1:8790;
    proxy_http_version 1.1;
    proxy_set_header Host $host;
    proxy_set_header X-Forwarded-For $proxy_add_x_forwarded_for;
    proxy_buffering off;
    proxy_request_buffering off;
    proxy_read_timeout 300s;
  }
}
```

Caddy:

```caddyfile
office.example.org {
  reverse_proxy 127.0.0.1:8790 {
    flush_interval -1
  }
}
```

A proxy's own log has the addresses that were asked for, and an invitation link is one
of them. Leave `/join/` and `/auth/` out of that log. The program's own log leaves out
the secret part.

When the proxy is on another computer or in a container of its own, set `listen.host` to
the address this server has on their shared network. Nothing between the two is
encrypted, so that network must be private.

## Who may come in

Signing in at the provider is not enough by itself. `people.who` says who may come in:

| `who` | Who |
| --- | --- |
| `"invited"` | Only people you invited. This is what you get when you say nothing |
| `"claim"` | Those who have the claim `claim` with the value `value`, in the ID token or in what the provider says at its userinfo address. A list in either will do when one matches. While somebody works, the provider is asked again every 15 minutes, and once the claim is gone they are signed out. When the provider cannot confirm it, because it is down or answers with an error, they stay in and it is asked again every minute, for four hours at most. An outage longer than that signs out everybody let in by a claim who is using Office |
| `"anybody"` | Everybody the provider signs in. With a public provider that is anybody at all |

Somebody who signs in and may not come in is told so, with the name they signed in
under.

**Inviting.** Make a link and send it yourself. It lets one person in, once, within
seven days, or as many as `--days` says (1 to 90):

```bash
node apps/online/index.js --config office.json --invite "Anna" --days 14
```

With `"byLink": true`, somebody who opens an invitation to a *file* may come in too. That
lets everybody who can share a file bring people in, so it is off unless you set it.

**Who there is.** `--people` lists everybody who has signed in and the invitations that are
open, each with an id.

**Taking somebody off.** `--remove <id>` signs them out now and keeps them out, whatever
`who` says. Their files are kept, and so is what they shared. The same command withdraws
an open invitation. `--let-in <id>` lets them in again.

All of these work while the server runs. When you change `people` in the file and start
the server again, everybody is asked to sign in again.

## Every setting

A folder that is not a full path starts from the folder the file is in. A name that is
not in this table is refused.

| Name | What it sets | If left out |
| --- | --- | --- |
| `address` | Where people reach it: `https://` and a host, nothing after. `http://localhost:8790` will do to try it on one computer | Needed |
| `listen.host`, `listen.port` | Where the program listens | `127.0.0.1`, 8790 |
| `proxy` | The addresses the proxy calls from, such as `"127.0.0.1"` or `"10.1.0.0/16"` | Needed with `https://` |
| `files` | The drive's folder | Needed |
| `data` | The server's own folder: the list of people, recovery copies, settings, scratch | Needed |
| `people.who`, `.claim`, `.value`, `.byLink` | [Who may come in](#who-may-come-in) | `"invited"` |
| `signIn[].issuer`, `.client` | The provider, and the client registered there | Needed |
| `signIn[].name` | What the provider is called on the page | Its host |
| `signIn[].secretFile`, `.secretEnv` | A file with the client's secret, or the environment variable that has it. A secret in the configuration itself is refused | No secret |
| `signIn[].scope` | What is asked for | `openid profile` |
| `signIn[].hosts` | Other hosts the provider's addresses may be on | None |
| `session.idleHours` | A session ends this long after it was last used | 12 |
| `session.days` | A session ends this long after the sign-in | 7 |
| `drive.perPerson` | What each person may keep, such as `"10 GB"`, or `"no limit"`. Earlier versions and the trash count | `"10 GB"` |
| `drive.versions` | How many versions of a file are kept | 50 |
| `copies.folder`, `.everyHours`, `.keep` | [Copies](#copies-and-putting-one-back): where, how often (0 for never by itself), how many | None are made |
| `limits.file` | The largest file, 2 GB at most | `"100 MB"` |
| `limits.engines` | How many people can have documents open at once | 50 |
| `limits.engineMemory` | Memory for one person's documents | `"1.5 GB"` |
| `limits.signIns` | Sign-ins begun from one address in five minutes | 60 |
| `limits.wrongLinks` | Links that do not work, from one address in ten minutes | 20 |
| `callers` | Other programs of yours that may send people here and take them back, such as `["https://desk.example.org"]`: `https://` and a host, nothing after. A way back to anywhere else is left out. See [Called from another program](ONLINE.md#called-from-another-program) | None |
| `source` | Where the source of this version is. Set it when you run a changed one: the licence asks for it | This repository |

A person whose drive is full can still open, download and delete. A save is refused with
the reason, and the window keeps the work until there is room. Emptying the trash makes
room, and so does a larger `perPerson` and a new start.

**The server at office.rutba.io.** It is not open yet. Its `callers` are to be Rutba Sign
and Rutba's meetings and chat:

```json
"callers": ["https://app.sign.rutba.io", "https://comms.rutba.io"]
```

They are values for that server and nothing more: the program names no caller of its
own, and on your server the list has your own programs or is left out.

## Copies, and putting one back

With `copies` in the file the server makes a whole copy of the drive, the list of people
and their settings, while people work. Make one by hand at any time:

```bash
node apps/online/index.js --config office.json --copy
```

Each copy is a folder named for its moment. `copy.json` in it is written last: a folder
without one was not finished. A file that is in the copy before is linked and not
written again, so a copy takes little room. It also means that the copies share those
bytes: damage to one is damage to all. **Keep another copy on another computer**, made
from the newest finished folder.

Do not copy `files` and `data` directly while the server runs. The databases in them
would not be whole.

To put a copy back:

1. Stop the server.
2. Move the folders `files` and `data` away. Do not delete them yet.
3. Copy the copy's `drive.db` and `bytes` into a new `files` folder.
4. Copy its `people.db` and `settings` into a new `data` folder.
5. Run `--check`, then start the server.

Everybody signs in again. Open invitations to come in are not in a copy.

## Looking for damage

```bash
node apps/online/index.js --config office.json --check
```

It reads every file and compares it with what was stored, looks for files that are
missing, and looks at the database. It changes nothing, and works while the server runs. It
ends with 0 when the drive is whole and with 1 when it is not. Bytes that nothing refers
to are listed and are no damage.

## A new version

Make a copy, stop the server, take the new version, and start it. When the new version
keeps its data in another way, it changes the databases at the start, step by step, each
whole or not at all, and first puts a copy beside each: `drive.db.before-3`, for example.
An older version refuses a database that a newer one has changed. To go back, put back
the copy you made.

## When something is wrong

| What it says | What to do |
| --- | --- |
| `Nobody can sign in yet.` and the issuer | The provider could not be reached or its answer was refused. The server runs, and tries again at the next sign-in |
| The provider says that the redirect address is wrong | The one registered must be exactly `address` and `/auth/callback` |
| `Another server is using the drive` | One server at a time has a drive. An earlier one is still running |
| `This address is for the server's proxy only` | The request did not come from an address in `proxy` |
| `was last used by a later version` | See [A new version](#a-new-version) |
| Everybody is stopped at sign-in with "too many" | The proxy does not send `X-Forwarded-For`, or its address is not in `proxy`, so everybody seems to be one |
