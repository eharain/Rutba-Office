# Rutba Office

A free, open-source desktop office suite. Fifteen apps, working with the
network switched off. The installer asks which apps to install, and only those
are put on the computer; Add or remove apps on the launcher adds the others, or
takes one away, whenever you want. Each app is a pack signed for its release.

**[rutba.tech](https://rutba.tech)** ·
[Download](https://github.com/eharain/Rutba-Office/releases) ·
[Contact us](https://rutba.tech/contact/)

| | | |
|---|---|---|
| **Mail** | Every account, every archive, one inbox | An address and a password (the servers are found from the domain's own records), with sign-in to Gmail, Outlook.com and Microsoft 365, or a file of accounts set up at once; plus the archives other clients leave behind: Outlook `.pst` and `.ost`, `.olm`, mbox, `.eml`, `.msg`. Names the trackers in a message, and offers the way off the list. Read Aloud reads the open message, or the list's messages or its unread ones, marking read only what it read to the end |
| **Calendar** | Meetings, kept on your own machine | Month, week, day and agenda; `.ics` in and out, repeats and time zones included; an invitation in a message answered from Mail, with a reply the organizer's calendar understands |
| **Contacts** | The address book Mail completes from | `.vcf` and CSV in, vCards out; a sender kept from the reading pane in one click |
| **Documents** | Documents that open the same everywhere, laid out on pages | `.docx` on an engine we own, opening and saving `.odt`, `.rtf` and web pages whole, reading `.doc` and text, and a GitHub-flavoured Markdown editor that gives a README back unchanged |
| **Worksheets** | Real formulas, real recalculation | `.xlsx` with a full calculation engine, reading `.xls` of every age, `.ods` and `.csv`, and old files to save as `.xlsx`: Lotus 1-2-3, dBASE and FoxPro tables, Access databases (read only), SYLK and DIF |
| **Presentations** | Slides that survive the round trip, shapes you move and recolour by hand | `.pptx` read, edited, rendered and presented, with pictures and shapes on a slide, speaker notes, and a presenter view for the other screen; `.odp` read and written, `.ppt` read |
| **PDF** | Pages put in order, without redrawing them | Read, find and copy; reorder, rotate, delete, extract, insert, split and merge, each page copied into the new file exactly as it was; Recognise Text makes scanned pages searchable with an invisible text layer; pages drawn by pdf.js, offline |
| **Pictures** | A viewer that opens before you blink, and stays quick on a folder of thousands | Every common format, EXIF, orientation, PDFs, clips and sound in the same folder; thumbnails made once by the platform and kept; only what is in view is drawn; star ratings and tags kept on this computer, a search through the folders inside, and a whole folder resized, converted and renamed in one go; Copy Text from Picture reads the words in a photo or scan |
| **Image** | Crop, correct, select, paint, layer, export | Levels, curves, white balance, straighten; selections, brushes, clone and heal, masks and perspective; layers with blend modes and adjustments, saved as a project; Edit in Image from the other apps; non-destructive, so your original is never touched |
| **Video** | A player first, then an editor on a timeline, a screen recorder and introduction videos, without a render farm | A video or sound file opens in a player (speed, repeat, captions, picture in picture, full screen) until Edit Video; clips, stills and sound on lanes, split and trim, transitions, titles and captions, their lines read aloud onto the timeline with a voice you added and typed in as it speaks, a library of titles, word art, shapes, icons and sound effects, starters to begin from, speed with the pitch kept, Freeze Frame and Reverse, a preview on a second screen, the screen recorded with the camera beside it, introductions made scene by scene with a teleprompter, and export with sound to MP4 or WebM for where it is going; no ffmpeg, no native binaries, nothing to install |
| **Recorder** | The screen, windows, cameras and the voice made into one video as you record | Two panels, Arrange and Record: sources, frame and properties with snapping and typed sizes, then the picture with Microphone, Computer sound and Camera under it, the scenes as live tiles, and the rest behind More; a new session each time, kept as a named setup when you save it and passed on as a `.rstudio` file with its pictures and music; a camera on the network by its RTSP address, or found on the local network by ONVIF, and up to three Talk contacts asked in as guests, each a source like any other; every source shown, clipped, shaped, placed, mirrored, started and stopped the same way; Take Picture, a title and a logo, the title's lines read aloud into the recording with a voice you added, typed words that type in on the picture as they are said, Back soon and Sound only, music, the microphone and the computer's sound with their levels, pause and a key that stops it from anywhere; one finished WebM to play or edit in Video, or each source as its own file. Video and Presentations record through this same window |
| **Live Broadcast** | Go live with your cameras, your screen and your sound | The Recorder's Arrange, then a Live panel with an icon for each stream to turn it on or off at any moment and one Go live button; YouTube, Facebook, Twitch, TikTok, Instagram, LinkedIn, X, Kick, Rumble or any RTMP address (tested against a local RTMP server, not yet on each service); wide and tall at once from separate encoders, with the keys kept encrypted on this computer and a copy recorded meanwhile if you like; a web page as a source, flipped from a strip or a clicker; a title's lines read aloud into the stream with a voice you added, and typed words that type in on the picture as they are said; Try it first, which sends to this computer only; shots for each camera, Next with Take, Follow the speaker and a timed rotation |
| **Talk** | Messages, calls and small meetings with your contacts | Someone becomes a contact once both of you have said so; a call goes straight between the two computers where it can, encrypted end to end, with a safety code to read out, and through a relay of your choice, or your own, where the two cannot reach each other; group conversations of three or more people, each put there by one of their own contacts; a meeting of up to four people, from a person, a group or a Calendar event, its sound and picture going between the computers themselves; messages pass through a small Rutba service, which introduces you and holds each message until the other person's app has it, for 30 days at most; signed in with your Rutba account in the browser |
| **Data Files** | Tables of records, related to each other, in one file | A table and its design (text, numbers, currency, dates, yes/no; required, unique, a default), records a page at a time, relationships the file keeps, queries designed with criteria and totals or written in SQL, forms made by a wizard, reports grouped with totals to print or save as PDF, ready-made databases to start from, a recipient list for Documents' mail merge, and imports from CSV and the old files Worksheets reads; one `.rbase` SQLite file, and any SQLite database opens too |
| **Locker** | Folders only you can open, encrypted where they are | Files locked one by one in place with AES-256-GCM; most locked files open in memory with no plain copy, and a lock seals what is open; a safety copy of a folder kept until you say all is good; open with a password, a recovery key or Windows Hello; lock and unlock by hand; send one file with a password of its own. First version: no outside security review yet |

Office keeps an icon beside the clock while something can arrive: a call or
a message in Talk, new mail, an event's reminder. Each kind of notification
is on or off in File, Notifications.

Dual-licensed: **GNU AGPL v3.0**, or a commercial licence. See
[COMMERCIAL-LICENSE.md](COMMERCIAL-LICENSE.md).

## Video

[![Rutba Office: free office apps for Windows, no account needed](https://raw.githubusercontent.com/eharain/Rutba-Office/main/docs/media/video-thumbnail.jpg)](https://www.youtube.com/watch?v=vPo8xXONjjk)

A 1:40 introduction on YouTube, with English captions. It was made when the suite had ten apps; there are fifteen now.

---

## Why this exists

Most free office software asks you to give something up: your file format, your
privacy, your old mail, or your patience. This asks for none of those.

- **It opens what you already have.** Microsoft formats are the point, not an
  afterthought. So are the mail archives you have been carrying between
  computers for fifteen years.
- **It works offline.** No account, nothing to sign up for. Every request it
  makes of its own is listed under [Privacy](#privacy); the update check and
  the announcement check (about once a day) are on by default and each has a
  switch. Unplug the machine and everything in the list above still works.
- **It does not damage your files.** The engine rewrites only the parts of a
  document it deliberately edited; everything else (charts, pivot caches,
  macros, signatures, embedded media) is returned byte-for-byte as it arrived.
- **The source is published.** Under the AGPL, which means you can read it,
  change it and share it.

## Install

Rutba Office opens and edits real files today. It also still meets documents
it draws wrongly and places where the way to do something is not yet obvious.
The issue tracker is where those go, and the release notes say what each
release fixed.

Downloads are built for Windows. The build configuration has macOS and Linux targets, but
no release has carried them yet; build them from source with `npm run dist:mac` or
`npm run dist:linux`, and they are named as below:


| Platform | File |
|---|---|
| Windows | `Rutba-Office-<version>-win-x64.exe` (installer) or `-portable.exe` |
| macOS | `Rutba-Office-<version>-mac-<arch>.dmg` |
| Linux | `Rutba-Office-<version>-linux-x86_64.AppImage`, or the `.deb` |

### Code signing

The Windows builds are not code-signed, so SmartScreen warns on first run.
That warning is telling you the truth: Windows cannot name a publisher for an
unsigned file. This note will change when a signed release ships.

Privacy policy: Rutba Office does not track what you do. See [Privacy](#privacy)
below.

The Windows installer keeps **one copy** of Rutba Office on a machine: it
removes whatever version is already installed, for this user or for all
users, in whichever directory, before it installs, and it does the same when
an installed copy updates itself. Your documents and settings stay where they
are. The portable build installs nothing and is not counted.

Once Rutba Office is the default, each kind of file wears the icon of the
app that opens it (a document, a workbook, a deck, a picture, a video, a
message and a PDF each look like what they are in Explorer), and on
Windows each app's windows carry that app's tile and sit under their own
taskbar icon, so Documents and Worksheets can be pinned and opened on their own.


### What the website links to

[rutba.tech](https://rutba.tech/download/) is the download page, and
[office.rutba.io](https://office.rutba.io/download) has one too. These are
the addresses they can rely on. Names are produced by `electron-builder` from
`artifactName`, so they are stable across releases:

```
https://github.com/eharain/Rutba-Office/releases/latest
https://github.com/eharain/Rutba-Office/releases/download/v<version>/Rutba-Office-<version>-win-x64.exe
https://github.com/eharain/Rutba-Office/releases/download/v<version>/Rutba-Office-<version>-portable.exe
```

Each release also carries `latest.yml`, the feed the installed application reads
to find a newer version. It is generated by the build; a release published
without it leaves existing installations on the version they have.

## Build it yourself

```bash
git clone --recurse-submodules https://github.com/eharain/Rutba-Office.git office
cd office
npm install
npm test          # 7,690 tests, no network needed
npm run build     # bundle the renderer
npm start         # run the app
npm run dev       # run the app, rebuilding the window's code on every save
npm run dist      # installers for this platform, into apps/desktop/release
npm run online    # Documents and Worksheets in a browser, for this computer only (docs/ONLINE.md);
                  # for other people, with sign-in, from a configuration file (docs/ONLINE-SERVER.md)
```

Node 22.15 or later. Nothing else: no Python, no C++ toolchain, no native modules.

## What is in the repository

```
packages/
  ooxml            the preserving .xlsx/.docx package layer, the engine core
  formula          spreadsheet calculation: parser, evaluator, dependency order
  sheet-view       the renderable model of a sheet: formats, geometry, selection
  doc-view         the editable model of a document: runs, positions, formatting
  presentation     the .pptx engine: package, scene, layout inheritance, SVG
  drawing          format-neutral scene graph, SVG renderer, chart layout
  editing          the undo history, and the rules that make it feel right
  pdf              a PDF writer, and a reader for page work, with no dependencies
  office-formats   what a file is: sniffing, ODF, RTF, compound file, text
  mailbox          MIME, mbox, .msg, .olm, .pst/.ost, and the local mail store
  imaging          image probing, EXIF, and the non-destructive edit pipeline
  media            container probing
  studio           the layer renderer the Video and Image editors are built on
  templates        the templates gallery, made by the engines and kept as files
  barcode          QR codes encoded and read, with no dependencies
  ocr              text recognition on worker threads: Tesseract 5 in WebAssembly, our own page analysis, layout and tables
  proofing         spelling, the thesaurus and the accessibility check
  calendar         iCalendar read and written, recurrence, time zones
  contacts         vCard and CSV address books, read and written
  office-shell     the platform contract, and its Electron backend
  office-online    the same contract over HTTP, for a browser: server, limits, browser side
  office-ui        the design system every app renders with

apps/desktop       the application: main process, renderer, fifteen apps
apps/online        the server for a browser: Documents and Worksheets
tools/             probes for looking inside real files during development
tests/             the engine suite
```

### The engines have a second consumer

The Rutba consumer line (the `rutba-suite` repo, `consumer/` beside this one
in the estate) runs on these packages too: Workspace's editors, Sign's drafting
surface and PDF writer, the assistant's report writers, comms' whiteboard and
Studio's undo all resolve `@rutba/ooxml`, `formula`, `sheet-view`, `doc-view`,
`drawing`, `editing` and `pdf` from *this* repository, linked in by `file:`
path from `consumer/package.json` since 2026-09-09. There is one engine, not
two. Two things follow:

- **The export maps are a contract.** `tests/engine-seam.test.js` pins every
  subpath the consumer line imports; renaming one is a build broken in another
  repository, so the test says so here.
- **The seam holds on both sides.** `drawing`, `editing` and `doc-view` import
  no format layer outside a backend (same test); the consumer line's
  `workspace/tests/shared-seam.test.js` checks the same through its links, and
  its own suite runs against these files on every change there.

### The two decisions that shape everything else

**Documents live in the backend.** The OOXML engine inflates with zlib and works
in Buffers. It is a Node engine, not a browser one. So a document opens, edits
and saves in Node, on a thread of the main process's own (since 1.37.0, so the
other windows answer while one document is busy), and the window draws the view
model it is sent.
A spreadsheet asks for the viewport it is about to paint and nothing else, which
is why the size of a workbook has no bearing on the size of a window's heap.

**We only rewrite what we edit.** An `.xlsx` is a zip of XML parts, and almost
everything we will not implement for years lives in a part that can be carried
through untouched. Fidelity is therefore high on day one and degrades only in
the specific places we choose to touch, which are also the places we test.

## Formats

**Read and write:** `.docx` `.xlsx` `.pptx` `.odt` `.ods` `.odp` `.rtf` `.csv`
`.tsv` `.txt` `.md` `.html` `.pdf` (export) `.png` `.jpg` `.webp` `.webm` `.eml`
`.mbox`

**Read:** `.doc` `.xls` `.ppt` `.pst` `.ost` `.olm` `.msg` `.emlx` and every
image and video format the browser engine decodes.

**Data Files:** `.rbase`, one SQLite file in an open format that anyone may implement, specified in [docs/DATA-FILES-FORMAT.md](docs/DATA-FILES-FORMAT.md).

**Strict Open XML:** `.docx`, `.xlsx` and `.pptx` in the ISO/IEC 29500 Strict form open as the usual form does and stay Strict when saved; Save as Strict Open XML in each app writes one. What real files do that the standard does not describe is in [docs/OOXML-NOTES.md](docs/OOXML-NOTES.md).

A format we can read but not write is opened by converting it into one we can
(a `.doc` becomes a document, an `.xls` a workbook), and the title bar says so,
so Save As is never a surprise.

### Outlook data files

`.pst` and `.ost` are read in full: the node and block B-trees, the heap,
property and table contexts, folders, messages, recipients and attachments.
Verified against a real 906 MB `.ost` (467 folders, 12,172 messages indexed in
under a second), which is how three things were found that no amount of reading
the specification would have given:

- Outlook 2013 and later compress the larger data blocks of an `.ost` with
  zlib. It is not in the published structure, and a reader that does not notice
  sees every message in the file as empty.
- In an `.ost` the hierarchy and contents tables are mostly not materialised
  (449 folders with five hierarchy tables between them), so the folder tree has
  to come from the node B-tree's parent pointers, which are always complete.
- A view table that does exist may still carry no subject column.

The substitution tables for Outlook's block encoding are transcribed from
Microsoft's published [MS-PST] open specification, and checked three ways when
they load: each is a permutation of 0 to 255, and the encode and decode tables are
exact inverses in both directions. A damaged table decodes nothing rather than
decoding wrongly.

## Updates

Installed copies check [github.com/eharain/Rutba-Office/releases](https://github.com/eharain/Rutba-Office/releases)
for a newer version, twenty-five seconds after launch, then every six hours.
A new release downloads in the background and installs the next time you quit;
nothing is ever installed while you are working. You are told at every step:
a card in every window when a release is found, with the download's progress
and then **Restart and update**; a chip in every status bar meanwhile; and,
the first time the new version opens, a card that says which version it is
now and which it was, with **What's new** opening the release's own notes
(they ship with the build, so they read with the network off).

That is GitHub's release feed (latest.yml, then release details), and GitHub's
API and a small file, templates-set.json, to see whether a newer signed set of
templates has been published. When there is an update, the installer, its
block map and its signature follow. None of these carries an identifier or
anything about you, your machine or your files. **About → Check for updates
automatically** turns it off, and when it is off no request is made at all.

Running from source never checks: updates apply to an installed copy.

## Privacy

These are all the requests Office makes of its own. If a network monitor ever
shows another, that is a bug and we want to hear about it. (Mail, calendars,
contacts and Data Files talk to the servers you add, which is what they are
for. Talk uses wss://introducer.rutba.io/ws to find your contacts, from the
start of Office once you are signed in to Talk unless its settings turn that
off, auth.rutba.io when you sign in with a Rutba account, and the STUN and
relay servers on its list to connect a call or a meeting. Live Broadcast
sends to the stream servers you choose. The Recorder and Live Broadcast read
a camera on the network at the address you give, and ask the local network
for cameras only when you press Cameras on the network. Video's audio library
fetches a file from an https address only when you give it one. An
unsubscribe you press in Mail may be sent as a one-click web request when the
message offers one.)

| What | When | What it carries | Off |
|---|---|---|---|
| Update check, and a look for a newer signed template set | 25 seconds after launch, then every 6 hours | Nothing about you | About → Check for updates automatically |
| Spelling dictionary for plain text boxes | Once per language, and only when Windows has no spelling for that language. The spelling pass in documents uses dictionaries on your computer | The language's name, to Google's download server, where the browser engine gets these files | No switch yet |
| Voices and languages: their list | When you open the Voices and languages page, with the update check once one is added on this computer or while Office shows Urdu, Arabic or Hindi, once at the first start of this version unless the installer's Languages page was answered, then for the ones ticked there, and at a start where an added voice or language still lacks something it needs: the signed list for this version and, when an update is found, for that version, from the rutba-office-packages releases on GitHub | Nothing about you | About → Check for updates automatically |
| Voices and languages: adding one | Only when you press Add on the Voices and languages page, at the first start for those ticked on the installer's Languages page, or as one you added takes a newer revision with updates on | The files of that voice or language from the rutba-office-packages releases on GitHub, each checked against the signed list before it is used | Add them from a file instead |
| Adding an app | Only when you press Add in Add or remove apps | One download of that app's signed file from this version's GitHub release, its signature checked before it is put in place | Add the app from a folder of app files instead |
| [Announcement](docs/ANNOUNCEMENT.md) | About once a day, from the launcher | The version and the operating system. **No identifier of any kind** | About → Show announcements |
| Mail server lookup | Only when you press Add (or Add for several accounts), for an address whose provider is not in the built-in list | The address's domain, asked of that domain's own DNS records (SRV, MX) and its own autoconfig and autodiscover addresses (autoconfig.domain, domain/.well-known, autodiscover.domain), which are also given the whole address so that they can answer for it, then a knock on the servers they name, over https only (a redirect to plain http is refused). No lookup service of anyone else's. A server they name outside the address's own domain, and not in the built-in list, is shown by name and gets the password only if you agree; no server is ever sent it unencrypted | Fill the servers in yourself under Add account → Advanced |

The announcement is also how we know anyone is using this. The server counts
requests, and a request carries nothing that identifies the copy making it, so
what is counted is *"a copy of Rutba Office opened somewhere today"*, never you.
Turning it off turns off the notice board too: there is deliberately no setting
that reports without showing you something back.

Everything else:

- No account and no crash reports. The announcement above is the only thing
  we count, and it carries no identifier. Your documents, your mail, and
  what you do with them never leave this computer.
- Saved passwords, sign-in tokens and keys (mail, calendar and contacts
  servers, Talk, Data Files' databases, stream keys, cameras on the network,
  certificates' keys, the
  AI tools' network key) are kept in each profile's own keystore, never in
  clear text. Its key is random, linked to the profile's own long id and
  wrapped by the operating system's protection (DPAPI on Windows, the
  Keychain on macOS, the secret service on Linux); a profile with a password
  seals it with that password as well. Copied to another computer, another
  Windows account or another profile, the keystore will not open: Office puts
  it aside, says so once, and asks for each password again when it is next
  needed. Where the system offers no real protection (Linux with no keyring),
  passwords are kept only in a profile with a password, and Office says so
  where you would save one.
- Message bodies render in a sandboxed frame with no scripts, no same-origin
  access, and a policy that blocks every remote fetch. Remote images stay
  blocked until you press "show" or the message counts as safe: you marked it
  safe, or its sender is on your Safe Senders and your mail server's own
  checks vouch for the address. In a safe message, pictures whose own code
  says they are hidden, as a tracking pixel's usually does, stay blocked until
  you press "show". Nothing loads by itself in Junk.
- Deleting a file moves it to the operating system's trash. An office suite
  should never be the reason something is unrecoverable.
- Mail goes further than blocking trackers: it **names** them. See
  [what a message is doing to you](apps/desktop/main/mail-insight.js).

## What is missing

[GAPS.md](docs/GAPS.md) lists, area by area, what the suite does not do yet,
written from the code. A gap nobody has written down is a gap nobody fixes.
[ACCESSIBILITY.md](docs/ACCESSIBILITY.md) says how the suite is checked against
WCAG 2.2 A and AA for screen readers, the keyboard and High Contrast, and what
it is known not to meet.

Other things worth reading:

- [AI-TOOLS.md](docs/AI-TOOLS.md): letting an AI app make and read documents
  with the suite and change copies of them, off unless you turn it on, with
  nothing listening on the network unless you allow that too.
- [OAUTH.md](docs/OAUTH.md): signing in to Gmail and Outlook.com, and why a
  client id is not a secret
- [ANNOUNCEMENT.md](docs/ANNOUNCEMENT.md): the announcement contract, in full

## Testing

```bash
npm run gate            # all four passes, in the order that finds problems soonest
npm test                # the engine suite: 7,690 checks, no windows
npm run verify:edit     # do keystrokes reach the document?
npm run verify:apps     # does each app open, change and save a real file?
npm run verify:online   # Documents and Worksheets in a hidden browser: open, edit, save, compare
npm run smoke           # boot the real app, photograph every window, report
npm run smoke -- word   # just one
RUTBA_CORPUS_DIRS="D:\docs" npm run verify:corpus   # open every file in a folder in the real app, one window at a time
node tools/fuzz-open.js 500                         # damage good files at random; every one must draw or refuse in a sentence
```

`npm run gate` is what runs before a release: 7,699 engine tests, 12 editing checks,
3,155 application checks (most of them pressing the real ribbon buttons and reading what the page paints, a block of them driving the actual mouse and keyboard) and 16 window captures. The windows sit off the desktop, so a run never gets in your way and you cannot close it by mistake; it takes about twenty minutes.

The engine suite includes `tests/rich-fixtures.test.js`, which opens a workbook, a document and a deck that Excel, Word and PowerPoint themselves wrote (charts, shapes, pictures, cross-sheet formulas, names, number formats, notes, footnotes, tracked changes, fields, a watermark) and holds the engine to Excel's own results. `tools/make-rich-fixtures.ps1` regenerates them on a machine with Office; docs/TESTING.md says what they hold and what they found.

The window runs are the ones that find what a build cannot. They launch the
actual application (same main process, same preload, same bundle) in a profile
of their own against generated fixtures, so they pass or fail on the code rather
than on whatever happens to be on the machine. Several defects in this
repository's history were caught by them and by nothing else, including a video
timeline that was never built when the file loaded faster than the window did.

## Licence

Copyright © 2026 Tech Style Ltd (Company No. 11101491), registered in England &
Wales, [tech-style.co](https://tech-style.co). The product lives at
[rutba.tech](https://rutba.tech), and questions go to
[rutba.tech/contact](https://rutba.tech/contact/).

Dual-licensed under the GNU Affero General Public License v3.0 (see
[LICENSE](LICENSE)) and a separate commercial licence for use without the
AGPL's obligations: [COMMERCIAL-LICENSE.md](COMMERCIAL-LICENSE.md).

Notice: the spelling dictionaries are third-party work under their own
permissive terms: nspell (MIT, © Titus Wormer) and the English Hunspell
dictionaries made from SCOWL (© 2000-2018 Kevin Atkinson and the other
authors named in their licence files; MIT and BSD-style terms), shipped as
the npm packages dictionary-en and dictionary-en-gb with their licence files.
[packages/proofing/README.md](packages/proofing/README.md) reproduces the
notice.

Notice: the PDF app draws pages with pdf.js (Apache-2.0, © Mozilla
Foundation), vendored with its licence in apps/desktop/vendor/pdfjs, together
with the standard fonts for a PDF that names a font without embedding it
(PDFium's, BSD-style; Liberation Sans 2.1.5, SIL Open Font License 1.1, in
place of the older ones pdf.js carries) and its WebAssembly decoders
(OpenJPEG, BSD; PDFium's JBIG2, BSD-style; qcms, MIT), each with its own
licence file there.

Notice: the accessibility checks (apps/desktop/main/verify-a11y-audit.js) run
axe-core (MPL-2.0, © Deque Systems, Inc.) over the windows, as a development
dependency the checks alone load; nothing of it is in the installers. Its
licence is in node_modules/axe-core/LICENSE once the dependencies are installed.

Notice: text recognition reads with Tesseract 5 compiled to WebAssembly, as
tesseract.js 7 ships it (tesseract.js-core, Apache-2.0, © the tesseract.js
authors; Tesseract, Apache-2.0, © Google and the Tesseract contributors), and
the fast models of tessdata_fast (Apache-2.0, © Google and the Tesseract
contributors), vendored with their licences in packages/ocr/vendor.

Notice: Talk's part for a meeting held on a Talk Server is built on
LiveKit's client (livekit-client, Apache-2.0, © LiveKit, Inc.), which ships
inside Talk's window code with the packages it is built from, each under
its own terms (Apache-2.0, MIT, BSD-3-Clause, 0BSD) as the software bill of
materials lists them. Its licence is in node_modules/livekit-client/LICENSE
once the dependencies are installed.

Notice: an installed copy carries the licence texts of the packages built
into its window code (React, LiveKit's client and the packages they are
built from) in THIRD-PARTY-NOTICES.txt beside the program. The build writes
the file from what it reads (apps/desktop/build/notices.js).
