// The platform contract.
//
// Every operating-system capability Rutba Office needs is named here once, as
// data. A backend (Electron today, Tauri tomorrow) implements this list; the
// preload bridge and the renderer client are both generated from it, so a
// capability cannot exist on one side and be missing on the other.
//
// The list is divided by owner: the core's namespaces, and each app pack's
// (NAMESPACE_PACK below). One run offers the core's and those of the packs it
// loaded, no others: the main process registers only those channels, and the
// preload asks for that list once, as a window starts, rather than being
// built with the whole of it.
//
// Rules that keep the seam honest:
//   - Arguments and results cross as structured-clone-safe values only.
//   - No method takes a callback; events travel on the separate event list.
//   - A method that touches the file system takes an absolute path, never a
//     path relative to some ambient working directory the renderer cannot see.
//   - A window is given only what a window uses. Stored passwords and sign-in
//     tokens stay in the main process: no window ever asked for them, and a
//     page that read a hostile document would otherwise be one call away from
//     every account's credentials. The same went for renaming and copying
//     files, which nothing in a window did.

/** Namespaced methods: renderer calls, backend answers. */
export const METHODS = {
  app: [
    'version',      // () -> { name, version, electron, chrome, node, platform, arch, locale, region }   and `check: true` in a check run alone
    'paths',        // () -> { home, documents, pictures, videos, downloads, userData, temp }
    'recent',       // () -> [{ path, name, app, at }]
    'addRecent',    // ({ path, app }) -> [recent]
    'removeRecent', // ({ path }) -> [recent]
    'renameRecent', // ({ path, name }) -> [recent]   renames the file on disk too
    'clearRecent',  // () -> []
    'quit',         // () -> void
    'relaunch',     // () -> void
  ],
  win: [
    'create',       // ({ app, file, query, reuse?, beside? }) -> { id }   reuse: the app's window already open is brought forward and told the query ('app:link'), as a link does; beside: a step off the window that asks, never maximised, and its place not remembered
    'close',        // ({ force }) -> void   force answers the save prompt
    'minimize',     // () -> void
    'toggleMaximize',// () -> { maximized }
    'isMaximized',  // () -> boolean
    'setTitle',     // ({ title }) -> void
    'setDocumentEdited', // ({ edited }) -> void
    'setDirty',     // ({ dirty, name, asksItself }) -> void   guards the close; asksItself: the window asks its own question
    'setFile',      // ({ file, check }) -> void   the file this window holds now, so that opening it again finds the window; check: changes nothing, and refuses a file another window of the app holds
    'fullscreen',   // ({ on, display, presenter }) -> { fullscreen, display }   display: 'automatic' | 'primary' | a display's id
    'displays',     // () -> [{ id, name, primary, current, width, height }]   for Slide Show → Monitor
    'zoom',         // ({ delta, reset }) -> { factor }
    'frameAction',  // ({ action: 'copy', text }) -> { done }   in a frame with no scripts of its own (Mail's message): the words chosen there (text, as the menu had them), to the clipboard; done only when it has them. ({ action: 'paste' }) -> { done }   the browser's own paste at the caret, formatting and all; not done where the window's clipboard is not the computer's
    'state',        // () -> { maximized, fullscreen, focused, platform }
    'devtools',     // () -> void
    'arrange',      // ({ mode }) -> { count }   this app's windows: stack, columns, tile, cascade, sideBySide
    'list',         // () -> [{ id, name, current, hidden }]   this app's windows, for Switch Windows
    'focus',        // ({ id }) -> boolean
    'hide',         // () -> { hidden, reason }   refused for the last window on screen
    'unhide',       // ({ id }) -> boolean
    'handBack',     // ({ token, bytes, contentType, width, height }) -> { delivered }   Edit in Image: the edited picture to the window that opened this one
  ],
  fs: [
    'read',         // ({ path }) -> { bytes: Uint8Array, stat }
    'readHead',     // ({ path, bytes }) -> { bytes: Uint8Array, stat } — the first N bytes only, for a header

    'readText',     // ({ path, encoding }) -> { text, stat }
    'write',        // ({ path, bytes }) -> { stat }
    'writeText',    // ({ path, text }) -> { stat }
    'stat',         // ({ path }) -> stat | null
    'list',         // ({ path, filter }) -> [{ name, path, dir, size, mtime, ext }]
    'mkdirp',       // ({ path }) -> void
    'remove',       // ({ path }) -> void        (to the OS trash, never unlink)
    'temp',         // ({ ext, bytes }) -> { path }
    'append',       // ({ path, bytes }) -> { size }: only to a file `temp` or capture.take made, in this run
    'patch',        // ({ path, offset, bytes }) -> { size }: bytes written over what is at offset, in a file `temp` made in this run (an MP4's mdat size, once its samples are in)
    'keepTemp',     // ({ path, to }) -> { stat }: a finished file `temp` made, moved to where it was asked to go (replacing what is there), its scratch folder gone
    'dropTemp',     // ({ path }) -> void — a file `temp` made, and its folder, gone
    'cut',          // ({ path, size }) -> { size }: a file `temp` made in this run cut back to its first `size` bytes (an export going on from its last finished part), never made longer
    'exists',       // ({ path }) -> boolean
  ],
  // Thumbnails are served over rutba://thumb; a window that drew one itself
  // (a frame of a clip the system had no thumbnail for) hands it in here.
  thumbs: [
    'put',          // ({ path, bytes }) -> { stored }
  ],
  dialog: [
    'open',         // ({ title, filters, multiple, directory, defaultPath }) -> [paths]
    'save',         // ({ title, filters, defaultPath }) -> path | null
    'message',      // ({ type, message, detail, buttons, defaultId, cancelId }) -> { response, checked }
    'error',        // ({ title, content }) -> void
  ],
  shell: [
    'openExternal', // ({ url }) -> void   (http/https/mailto only)
    'showInFolder', // ({ path }) -> void
    'openPath',     // ({ path }) -> void
    'beep',         // () -> void
  ],
  store: [
    'get',          // ({ key, fallback }) -> value
    'set',          // ({ key, value }) -> void
    'delete',       // ({ key }) -> void
    'all',          // () -> object
  ],
  // Documents live in the backend, not in the renderer.
  //
  // The OOXML engine is a Node engine — it inflates with zlib and works in
  // Buffers — so a session opens, edits and saves in the main process and the
  // renderer draws whatever view model comes back. That also keeps a 200 MB
  // workbook out of the window's heap: the grid asks for the viewport it is
  // about to paint, and nothing else crosses.
  doc: [
    'new',          // ({ kind, template, design }) -> { id, kind, model, meta } — design: Set as Default's theme and styles, for a blank document
    'gallery',      // ({ app }) -> { categories, templates: [{ id, app, name, description, categories, thumbnail }] }: File > New's templates; doc.new({ template: id }) makes an untitled copy of one
    'design',       // ({ id }) -> { theme, styles, name } — a document's theme and styles, for Design → Set as Default
    'open',         // ({ path, kind, password }) -> { id, kind, model, meta } | { locked, name, wrong } — a protected file asks for its password
    'setPassword',  // ({ id, password }) -> meta — File → Info → Encrypt with Password; '' goes back to a plain save
    'close',        // ({ id }) -> void
    'meta',         // ({ id }) -> meta
    'thumbnails',   // ({ id, indexes }) -> { [index]: svg | null } — a deck's slide thumbnails the open model left out

    'model',        // ({ id, part }) -> model
    'apply',        // ({ id, ops }) -> { version, model?, patch? }
    'viewport',     // ({ id, sheet, top, left, rows, cols }) -> { cells, geometry }
    'undo',         // ({ id }) -> { version, model }
    'redo',         // ({ id }) -> { version, model }
    'save',         // ({ id, path, conformance? }) -> { path, stat, conformance }: 'strict' or 'transitional' chooses the form, the file's own when left out
    'saveLosses',   // ({ id, path }) -> { lost: [code] }  what that format has no place for
    'export',       // ({ id, format, path, options }) -> { path }
    'search',       // ({ id, query, options }) -> [hit]
    'asset',        // ({ id, ref }) -> { url, type, name }
    'takeCopy',     // ({ id, token, version, anchor, focus }) -> whether what is selected is held for a paste in Documents
    'pageSetup',    // ({ id, sheet }) -> the page setup the workbook carries
    'shapeClip',    // ({ id, slide, shape }) -> { xml, tag, rels } — a slide's shape as something to paste
    'deckFind',     // ({ id, query, options }) -> [hit] — every occurrence across a deck, for the find pane
    'deckEquation', // ({ id, slide, shape, linear, display }) -> { model, opResult } — Insert → Equation on a slide, or one edited again
    'deckDesign',   // ({ id, slide, kind }) -> { info, items } — Design's gallery: themes, variants, colours, fonts or effects, with live previews
    'designIdeas',  // ({ id, slide, width }) -> [{ id, name, svg }] — Design Ideas: the layouts the slide suits, each drawn
    'trace',        // ({ id, kind, row, col }) -> { kind, at, arrows, elsewhere } — a cell's precedents or dependents
    'evaluateFormula', // ({ id, row, col, actions }) -> { levels, canEvaluate, canStepIn, canStepOut, done, message } — Evaluate Formula after the presses
    'sessions',     // () -> [{ id, kind, path, dirty }]
    'recoverable',  // () -> [{ file, kind, name, path, at, size }] — what a crash left behind
    'recover',      // ({ file, password }) -> { id, kind, model, meta, recoveredFrom } | { locked, name, wrong }
    'discardRecovery', // ({ file }) -> { discarded }
    'keepCopy',     // ({ key, kind, name, path, bytes }) -> entry: a window that holds its own document (Video's project) leaves a recovery copy
    'dropCopy',     // ({ key }) -> { dropped }: that copy, saved or let go of
    'readCopy',     // ({ file }) -> { bytes, name, path, at, kind }: a recovered copy, for the window that opens it
    'adopt',        // ({ id }) -> { id, kind, model, meta } — a window takes over a session made for it (a merge's Letters1)
    'photoAlbum',   // ({ files, perSlide, captions, title, subtitle }) -> { id, name, slides } — Insert → Photo Album, a new deck for a window to adopt
    'compare',      // ({ original, revised, author }) -> { id, name, changes } — Review → Compare, a new document with the changes marked, for a window to adopt
    'objectFile',   // ({ id, part }) -> { path } — Insert → Object, double-clicked: the embedded document written to a file for its app to open
    'redact',       // ({ id, action: 'scan' | 'apply', marks, pictures, path }) -> { total, parts, words } | { path, total, parts, checked }, Redact: what the marks find, or the redacted copy saved and read back
    'inspect',      // ({ id, action: 'check' | 'remove', ids }) -> { kind, items, removed? }, File → Info → Check for Issues → Inspect
    'deckReview',   // ({ id, action: 'compare' | 'accept' | 'reject' | 'end', path, ids }) -> { reviewer, name, changes } | null, Presentations: Review → Compare and its changes
    'mailMerge',    // ({ id, action, ... }) -> Mailings: records, attach, sheets, attachContacts, createList, errors, finish, messages
    'proof',        // ({ id, action, ... }) -> Review: accessibility, spellStart, spellNext, spellCheckWord, ignoreAll, addWord, dictionary, options
  ],
  mail: [
    'accounts',     // () -> [account]
    'addAccount',   // ({ account, password }) -> account
    'updateAccount',// ({ id, patch }) -> account
    'removeAccount',// ({ id }) -> void
    'testAccount',  // ({ account, password }) -> { imap, smtp, error }
    'autodiscover', // ({ email }) -> { imap, smtp, source }
    'providers',    // () -> the providers worth a tile in Add account, as plain data
    'provider',     // ({ id }) -> one provider's full table entry, or null
    'importAccounts', // ({ path, only, test }) -> { added, skipped, failed, total } — a file of accounts, set up at once
    'setupAccount', // ({ email, password, name, confirmed }) -> { outcome, account, provider, server, foreign, tried } the servers found and tried until one signs in; 'confirm' names servers outside the domain to agree to first; nothing is kept
    'addAccounts',  // ({ text, job }) -> { job, results: [{ line, email, outcome, provider, server, id, foreign }] } rows of addresses and passwords set up at once; progress as mail:accountsProgress
    'confirmAccounts', // ({ job, index, hosts }) -> result: a row whose domain named servers elsewhere, set up once the person agreed to those hosts
    'forgetAccountsJob', // ({ job }) -> { forgotten } rows still waiting for agreement forgotten, passwords and all
    'discoveryForTest', // ({ domain, found }) -> { staged } a domain whose records name servers elsewhere, for a check run; refused otherwise
    'attachmentText', // ({ accountId, folder, id, index }) -> { name, type, text }
    'source',       // ({ accountId, folder, id }) -> { text, bytes, from: 'server' | 'rebuilt', reason? }   the message as it came, fetched from its server when shown; rebuilt from what is kept when there is no server
    'fetchPicture', // ({ url }) -> { bytes, type, name }   a picture a message shows from the web, fetched when it is saved (http and https only)
    'attachmentReading', // ({ accountId, folder, id, index }) -> reading | null: what was read from an attachment (an invoice's details) when its message was opened
    'keepReading', // ({ accountId, folder, id, index, reading }) -> { kept: 'message' | 'run' }: kept with the message, so it is not read again
    'folders',      // ({ accountId }) -> [folder]
    'sync',         // ({ accountId, folder, limit }) -> { added, total }   the changes made here sent, then what is new fetched by UID, with marks and deletions made at the server elsewhere
    'messages',     // ({ accountId, folder, offset, limit, query }) -> { rows, total }
    'message',      // ({ accountId, uid, folder }) -> message
    'flag',         // ({ accountId, folder, ids, patch }) -> counts   read, unread, flagged here and at the server; a pin here only
    'move',         // ({ accountId, folder, ids, to, archive }) -> { moved }   here and at the server; with `archive` and no `to`, into the folder the account archives in (Gmail's All Mail, never a new "Archive" label there)
    'paste',        // ({ accountId, folder, ids, to: { accountId, folder }, cut }) -> { copied, moved }   Copy or Cut, then Paste: the server's COPY or MOVE within an account, APPEND into another (a cut then removes the source)
    'importEml',    // ({ accountId, folder, paths, files: [{ name, bytes }] }) -> { added, skipped, folder }   .eml files brought in with their date and read state, APPENDed at a live account's server
    'saveEml',      // ({ accountId, folder, ids, path }) -> { written, path }   one message to the .eml file `path`, or several into the folder `path`
    'openEml',      // ({ path }) -> { accountId, folder, id, name, path }   a .eml opened from Explorer, kept apart and read only, for its window to show
    'delete',       // ({ accountId, folder, ids, toTrash }) -> { deleted, trash? }   for good (EXPUNGE at the server), or to the Trash with toTrash
    'flushChanges', // ({ accountId }) -> { left, error? }   the changes made here sent to the server now
    'syncState',    // ({ accountId }) -> { waiting, offline, error, at }   where the account stands with its server
    'fetchSettings',    // () -> { every, push }   how Mail fetches by itself: every so many minutes (0 only with Get mail), and as the server says mail came
    'setFetchSettings', // ({ every, push }) -> the same, changed
    'fetchNow',     // () -> { accounts }   every account fetched now, quietly, as the Mail window opens
    'serverAutoReply', // ({ accountId, action: 'state' | 'on' | 'off', settings }) -> { supported, on, settings?, reason? }   the mail server's own out of office, over ManageSieve
    'send',         // ({ accountId, draft }) -> { messageId }
    'defaultAccount',    // () -> { id, address, name } | null   the account new mail goes from: the one chosen in Accounts, else the first that can send
    'setDefaultAccount', // ({ id }) -> { id, address, name }   "Send new mail from"; an imported mailbox is refused
    'sendFrom',     // ({ account?, to, cc, bcc, subject, text, html, attachments: [{ filename, content, contentType }], headers }) -> { messageId, refused, accountId, from }   sent now from the default account (or the one named) and kept in Sent; a 'text/calendar; method=REQUEST' attachment goes as the invitation
    'saveDraft',    // ({ accountId, draft, replaces }) -> { id, folder }   kept here and in the Drafts folder of the account's server, where one copy stays however often it is saved. One to be encrypted is kept here only: any copy of it at the server is removed, and the answer says hereOnly
    'composing',    // ({ draft: { accountId, folder, id, draftId } | null }) -> { open }   the draft this window has open in Compose, which the tools for assistants leave alone
    'archiveLabelOffer',  // ({ accountId }) -> { accountId, address, label, allMail, count } | null   on Gmail, the "Archive" label 2.27 made and how many messages are under it, to offer once to move them to All Mail
    'archiveLabelAnswer', // ({ accountId, answer: 'move' | 'later' | 'never', deleteLabel }) -> { answer, count?, deleteLabel? }   the person's answer: move what was counted (and delete the label if then empty and agreed), ask at the next start, or never ask again
    'import',       // ({ path, accountId }) -> { folders, messages }
    'importScan',   // ({ path }) -> { kind, folders, messages }
    'export',       // ({ accountId, folder, path, format }) -> { messages }
    'attachment',   // ({ accountId, folder, id, index }) -> { url, name, type, size }
    'search',       // ({ accountId, query, limit }) -> [header]
    'unified',      // ({ role, query }) -> one list across every account
    'insight',      // ({ accountId, folder, id }) -> { trackers, unsubscribe, auth, bulk, safety: { off, why, held, sender, entry } }  safety: whether it opens with Safety off (the message or its sender marked safe), and why a safe sender's does not; junk: whether its folder is Junk
    'frame',        // ({ html }) -> { url }  a message's page at an address of its own, for its frame to load with its pictures from the web
    'unsubscribe',  // ({ accountId, folder, id }) -> { done, status?, reason? }  the one RFC 8058 one-click POST
    'files',        // ({ accountId, query }) -> every attachment in the mailbox
    'people',       // ({ accountId }) -> the addresses seen, ranked
    'markAllRead',  // ({ accountId, folder }) -> { changed }
    'emptyFolder',  // ({ accountId, folder }) -> { removed }
    'createFolder', // ({ accountId, parent, name }) -> { path }  made at the server too
    'renameFolder', // ({ accountId, folder, name }) -> { path }  with the folders inside it
    'deleteFolder', // ({ accountId, folder }) -> { folders, removed }  with what is inside it
    'queue',        // ({ accountId, draft, at, holdSeconds }) -> outbox item
    'outbox',       // () -> items still waiting to go
    'unsend',       // ({ id, toDrafts?, hold? }) -> the item, taken back; { held } when only stopped from going
    'sendNow',      // ({ id }) -> { sent, error }  the same queue, at its front
    'rules',        // () -> [rule]
    'saveRule',     // ({ rule }) -> rule
    'deleteRule',   // ({ id }) -> { removed }
    'testRules',    // ({ accountId, folder }) -> { matched, of, sample }  changes nothing
    'runRules',     // ({ accountId, folder }) -> { matched, moved, starred, read, deleted }
    'deliverTest',  // ({ accountId, folder, raw }) -> { added, autoReplied, junked } — a fake message arriving; refused outside a check run
    'junk',         // ({ accountId? }) -> { level, safe, blocked, trustContacts, safeRecipients, blockedTlds, blockedEncodings, encodings, learned, ready, minimum, accountId, own }
    'setJunk',      // ({ accountId?, patch }) -> the same, changed — the account's own from then on
    'listSender',   // ({ accountId?, address, list: 'safe'|'blocked' }) -> the same
    'senders',      // ({ messages: [{ accountId, folder, id }] }) -> [{ name, address } | null]  who each message itself says it is from
    'listRecipient', // ({ accountId, folder, ids } | { accountId, address }) -> the same, with { added }  Never block this group or mailing list
    'notJunk',      // ({ accountId, folder, ids, mark?, sender? }) -> { moved, added, held }  back to the Inbox, learned as good, the message and its sender safe
    'markSafe',     // ({ accountId, folder, ids, sender?, unblock? }) -> { added, held }  the messages marked safe, and each sender the mail server vouched for put on Safe Senders
    'unmarkSafe',   // ({ accountId, folder, ids }) -> { entry }  forgotten; the Safe Senders entry that still covers their sender, or null
    'unlistSender', // ({ accountId?, entry }) -> as junk  taken off Safe Senders
    'learnJunk',    // ({ accountId }) -> the same, with what was learned now
    'archives',     // () -> [{ id, path, name, kind, label, bytes, folders, messages, missing, index: { state, done, total } }] archives opened in place
    'openArchive',  // ({ path }) -> that archive: a .pst, .ost, .olm or mbox read where it lies, never written to; its id begins archive:
    'closeArchive', // ({ id }) -> { closed }  forgotten and its part of the index dropped; the file is untouched
    'stopIndexing', // ({ id }) -> { state, done, total }  an archive's indexing paused; what is indexed stays searchable
    'resumeIndexing', // ({ id }) -> { state, done, total }  carried on where it was paused
    'searchAll',    // ({ query, limit, offset, sources }) -> { rows, total, exact, indexing: [{ id, name, state, done, total }] } one search over every account and archive, from what is indexed so far
    'exportHold',   // ({ job, query, sources, folders, items, dir, mbox, pdf, attachments, labels, selection }) -> { dir, exported, requested, cancelled, sources, attachments, pdfs, files }
    'cancelExport', // ({ job }) -> { cancelled }
    'smimeIdentities',  // () -> [{ name, email, emails, issuer, validFrom, validTo, thumbprint, signs, encrypts }] one's own certificates (their keys kept in the system's secret store)
    'importIdentity',   // ({ path, password }) -> that identity: a .p12/.pfx opened with its password
    'removeIdentity',   // ({ thumbprint }) -> { removed }
    'importCertificate', // ({ path }) -> [certificate] someone else's, from a .cer/.crt/.pem
    'smimeCertificates', // () -> { [email]: [certificate] } other people's, kept from their signed mail or imported
    'forgetCertificates', // ({ emails }) -> { forgotten }
    'pendingCertificates', // () -> { [email]: certificate } a different certificate arrived for an address that has one, held aside
    'acceptCertificate', // ({ email }) -> { accepted } use the one held aside instead
    'dismissCertificate', // ({ email }) -> { dismissed } keep the one kept, forget the one held aside
    'canEncryptFor',    // ({ addresses }) -> { ok, missing } is there a certificate for each
    'trustForTest',     // ({ pem }) -> { anchors } a test authority trusted for a check run; refused otherwise
  ],
  calendar: [
    'calendars',      // () -> [{ id, name, colour, visible, count }]
    'saveCalendar',   // ({ calendar }) -> [calendar]
    'removeCalendar', // ({ id }) -> { removed }
    'events',         // ({ from, to, all }) -> [occurrence]
    'get',            // ({ id }) -> event
    'save',           // ({ calendarId, event, scope, original }) -> event
    'remove',         // ({ id, scope, original }) -> { removed }
    'openFile',       // ({ path, from, to }) -> { name, method, count, events, invitation }
    'importFile',     // ({ path, calendarId }) -> { added, updated }
    'exportFile',     // ({ path, calendarId }) -> { path, count }
    'respond',        // ({ path | id, partstat }) -> { kept, organizer, subject, replyPath }
    'invitationFile', // ({ id }) -> { path, to, subject }
    'sendingAccount', // () -> { id, address, name } | null   the account an invitation goes from (Mail's default for new mail)
    'sendInvitation', // ({ id, words }) -> { to, from, update, significant, removed, refused }   REQUEST mailed, or the update with its SEQUENCE; CANCEL to those taken off
    'sendCancel',     // ({ id, scope, original, words }) -> { sent, to }   CANCEL mailed before an organizer deletes a meeting, or one occurrence
    'answer',         // ({ path | text | id, partstat, comment, words }) -> respond's answer, with { sent, from, subject }   the REPLY mailed from the address invited
    'takeMail',       // ({ text, from }) -> { kind, eventId, summary, answers } | null   a REPLY, CANCEL or changed REQUEST taken into the calendar
    'checkMail',      // () -> [{ kind, eventId, summary, accountId, messageId }]   the Inboxes read now for answers, changes and cancellations
    'followMail',     // ({ on? }) -> { following }   Mail's arrivals taken as they come (false: this Mail cannot tell, and the Inboxes are read on a timer)
    'rooms',          // ({ start, end, uid, people }) -> [{ id, kind, name, email, capacity, where, equipment, free, busy, sources }]   free first, then those that seat the people
    'roomMailboxes',  // () -> [{ id, email, name, room, since, bookings }]   Mail's accounts, and which this copy of Office answers for as a room
    'setRoomMailbox', // ({ accountId, room, words }) -> { id, email, room, since }   while Office is open it books, declines a clash, and answers enquiries
    'availability',   // ({ emails, start, end, ask }) -> { rows: [{ email, free, busy, source, asked }], from }   known, else the server's free/busy, else asked by mail
  ],
  contacts: [
    'list',       // ({ query, kind }) -> [contact]   kind: 'room', 'resource', 'bookable' for both
    'get',        // ({ id }) -> contact
    'save',       // ({ contact }) -> contact
    'remove',     // ({ id | ids }) -> { removed }
    'suggest',    // ({ query, limit }) -> [{ name, email, source }]
    'peek',       // ({ path }) -> { name, contacts }
    'peekCsv',    // ({ path, columns }) -> { name, count, columns, skipped, unread, sample }  a CSV checked before it comes in
    'importFile', // ({ path, columns }) -> { added, updated, same, total, skipped, unread }
    'importText', // ({ text }) -> { added, updated, same, total }
    'exportFile', // ({ path, ids }) -> { path, count }
    'fromMail',   // ({ name, email }) -> contact
    'count',      // () -> number
    'bookable',   // () -> [{ id, kind, name, email, capacity, where, equipment }]   the rooms and resources, each booked by inviting its mailbox
  ],
  // Calendar and contacts accounts: CalDAV and CardDAV servers kept in step.
  dav: [
    'accounts',       // () -> [{ id, url, user, name, lastSync, lastError, calendars, books, needsPassword }]
    'add',            // ({ url, user, password, name }) -> account, its calendars and cards brought in; named after its server when no name is given
    'rename',         // ({ id, name }) -> account
    'remove',         // ({ id }) -> { removed }   its calendars and cards with it
    'sync',           // ({ id }) -> [{ id, sent, received, removed, conflicts } | { id, error }]
    'books',          // () -> { books, defaultBook }
    'setDefaultBook', // ({ id }) -> id   where a new card goes; null for this computer only (until chosen, the first book of an account added from 2.19 on; a store from before keeps this computer)
    'setPassword',    // ({ id, password }) -> account   its password typed again (not saved on this computer any more), and a sync
  ],
  update: [
    'state',        // () -> { state, version, available, percent, automatic }
    'check',        // ({ manual }) -> state
    'install',      // () -> { installed }   quits, installs, returns
    'setAutomatic', // ({ on }) -> state
    'snooze',       // ({ version }) -> state   "not now": that version, for a day
    'seen',         // () -> state   the arrival of this version has been seen
    'anyway',       // ({ version }) -> state   "Update anyway": that version, though some voices and languages are not ready for it
  ],
  // Speech from an added voice (C6): served by the speech engine add-on, absent from the bridge without one.
  // The calls are the add-ons contract's speech.calls (addons-contract.json); the first version has no events.
  speech: [
    'voices',       // () -> [{ id, name, language, also, gender, grade, note }]   the added voices that can speak
    'say',          // ({ text, voice, speed }) -> { samples: Float32Array, rate }   one sentence
    'cancel',       // () -> {}
    'status',       // () -> { running, loaded, preparing, model }
  ],
  // Voices and languages (add-ons from the packages repository): what is here, what the feed offers, and changes for the next start.
  addons: [
    'list',         // () -> { office, scope, writable, restart, skipped, said, automatic, feed, installed: [{ id, kind, name, version, revision, state, reason, code }], offered: [{ id, kind, name, nativeName, size, licence, requires, provides, withdrawn, status }], jobs }
    'feed',         // ({ refresh }) -> list   this version's feed read again
    'add',          // ({ id }) -> list & { adding: [id] }   it and what it needs, fetched, checked and staged for the next start
    'addFromFile',  // ({ file }) -> list & { added: id }   a .zip of <id>.pack.json and <id>/, checked with this Office's rules and staged (L5)
    'offer',        // () -> { offer: [id], waiting: [id], online, moved: { tag, added } | null }   the languages Home offers at a first start, those waiting for a network (L5), and the window's language when it has left the core (L7)
    'takeOffer',    // ({ ids }) -> { added, offer, waiting, online }   the offer taken: added now, or when the computer is online
    'dismissOffer', // ({ moved }) -> { offer, waiting, online, moved }   Not now; with moved, the line on a language that left the core (L7)
    'pause',        // ({ id }) -> list   a download stopped, to be resumed by add
    'cancel',       // ({ id }) -> list   a download stopped and its files gone, or a removal taken back
    'remove',       // ({ id }) -> list & { dependents: [id] }   gone at the next start
    'check',        // ({ manual }) -> { updated, rolledBack, turnedOff, waiting }   new revisions taken, withdrawn ones rolled back
    'restart',      // () -> { restarting }   started again to finish
    'tryAgain',     // () -> { restarting }   after a start that skipped them: started again with them
  ],
  // Making this the application a file opens with. What is possible
  // differs by platform, and the service says which.
  defaults: [
    'status',       // () -> { platform, canSet, ours, total, formats, instructions }
    'set',          // ({ exts }) -> { changed, opened, message }
    'follow',       // ({ apps }) -> { skipped, withdrawn, restored }   Windows told only about the chosen apps' types (an installed copy)
    'mailApp',      // ({ open }) -> { ours, handler, opened, page, message }   what opens mailto: links, and Settings opened at Rutba Office to choose it (Mail 2.25)
  ],
  // What other mail clients have left on this computer.
  // Where a slide show is up to, shared between the audience window and the
  // presenter window because two renderers cannot tell each other anything.
  present: [
    'state',        // () -> { id, index, running, startedAt, blank }
    'set',          // ({ index, running, blank, restart }) -> state
  ],
  // Signing in to Gmail and Outlook.com, which no longer accept a password.
  oauth: [
    'browsers',     // () -> [{ id, name, isDefault }] the browsers on this computer a sign-in can open in
    'provider',     // ({ email }) -> { id, label, configured, imap, smtp } | null
    'signIn',       // ({ email, provider }) -> { email, provider, imap, smtp }
    'signOut',      // ({ email, provider }) -> { removed, note }
    'setClientId',  // ({ provider, clientId }) -> { configured }
    'clientIds',    // () -> { google, microsoft }
  ],
  // The one request this application makes of the outside world.
  announce: [
    'check',        // ({ force }) -> { announcement, enabled, checkedAt }
    'dismiss',      // ({ id }) -> { seen }
    'status',       // () -> { enabled, endpoint, sends, sendsNot }
    'setEnabled',   // ({ on }) -> { enabled }
  ],
  discover: [
    'scan',         // () -> { accounts, files, scanned }
  ],
  print: [
    'summary',      // ({ id, options }) -> { kind, pages, setup, sheets? } — before anything is drawn
    'printers',     // ({ states?, settle? }) -> [{ name, description, default, state }], the default first; state '' | 'offline' | 'paused' | 'paper' | 'trouble', read from the system only with `states` (it takes a second or two); without `settle` the default is named only if the system names it at once
    'preview',      // ({ id, options }) -> { first }: page one of that print as a PDF, for the dialog's small picture
    'pdf',          // ({ id, path, options, pages? }) -> { path }: a workbook or deck laid out on pages; `pages` (or options.pages) the page numbers to keep, counted from 1, none for all
    'document',     // ({ id, options, printer, copies, silent, pages? }) -> { ok, reason, said? }; `silent` with a printer named sends it straight there, else the system's dialog is shown; reason null | 'cancelled' | 'settings' | 'failed'; options.orientation 'auto' lets the workbook's or the slides' shape say which way; `pages` as for pdf
    'pageSummary',  // ({ html | pdf, name, preview?, locked? }) -> { kind: 'page', pages, first? }: a page an app laid out itself (a message, a calendar, cards, pictures), counted by laying it out, or a PDF a window has (the PDF app's pages, a Data Files template), counted as it is; `first` is page one as a PDF, with `preview`
    'pagePdf',      // ({ html | pdf, name, path, pages?, locked? }) -> { path, pages }: that page written as a PDF, all of it or the pages named
    'page',         // ({ html | pdf, name, options, printer, copies, silent, pages? }) -> { ok, reason, said? }: that page sent to a printer as `document` sends one, all of it or the pages named
    'picture',      // ({ bytes, type, name }) -> { url, size }: a picture a window made, held for the page that prints it
    'webPictures',  // ({ urls }) -> { held: { url: heldUrl } }: a message's pictures from the web, fetched once for its print (only when shown)
    'toPDF',        // ({ landscape, margins, pageSize }) -> { bytes }
    'print',        // ({ silent }) -> void
  ],
  // The PDF app: the files a window has open, read once, and new PDFs made
  // from their pages without drawing anything (apps/desktop/main/pdf.js).
  pdf: [
    'open',         // ({ path } | { bytes, name }) -> { id, name, path, size, version, encrypted, locked, access, permissions, problem, repaired, title, pages: [{ width, height, rotate }] }
    'unlock',       // ({ id, password }) -> open's answer, or with { wrong: true }: a protected file read with its password (the user's or the owner's), held in memory with it
    'close',        // ({ id }) -> { closed }
    'assemble',     // ({ pages: [{ source, page, rotate }], path, title }) -> { path, size } | { bytes, size }: written whole, or handed back
    'printPages',   // ({ pages, title }) -> { bytes, locked }: the pages as one PDF for the print dialog; `locked` when one may not be written out
    'text',         // ({ id, page }) -> string: the words a page's content draws
    'addText',      // ({ id, pages: [{ page, lines: [{ words: [{ text, x, y, width, size, angle }] }] }] }) -> { id, ...open's answer, written, bytes }: an invisible text layer as an incremental update, a new source
    'inspect',      // ({ path, password }) -> { pages: [{ width, height, rotate, text }], encrypted, locked, access, title }: a file read and let go, for the checks
    'annotations',  // ({ id }) -> [{ id, page, type, rect, contents, author, modified, color, quads, ink, line, arrow, replyTo, status, ... }]: the comments on every page
    'annotate',     // ({ id, changes: { add, reply, resolve, edit, remove }, author }) -> { id, ...open's answer, added, annotations, fields, bytes }: comments changed as an incremental update, a new source; online `tail` stands for `bytes`, what was put after the file as it was
    'fields',       // ({ id }) -> [{ id, name, type, value, options, multiline, readOnly, widgets: [{ id, page, rect, onState, state }], ... }]: the form's fields
    'fill',         // ({ id, values: { [fieldId]: value } }) -> { id, ...open's answer, changed, annotations, fields, bytes }: form values with appearances, as an incremental update, a new source; online `tail` as for annotate
    'addCheckboxes', // ({ id, boxes: [{ page, rect, name, checked }] }) -> { id, ...open's answer, added, annotations, fields, bytes }: check box fields where a scanned form's tick boxes are, as an incremental update, a new source
    'navigation',   // ({ id }) -> { outline: [{ title, page, url, bold, italic, open, kids }], labels: [string] | null, links: [{ page, rect, target, url }] }
    'compressPlan', // ({ pages, dpi }) -> { token, size, plan: [{ ref, width, height, toWidth, toHeight, filter, comps, data }] }: pictures shown at more than dpi
    'compress',     // ({ token, dpi, images: { [ref]: { data, width, height, filter, comps } }, path }) -> { path, before, after, replaced }: written whole as a new file; without a path the answer has its `bytes`
    'matchQuads',   // ({ source, page, query }) -> { count, unsure, quads }: a search's matches on a page, measured on its own glyphs
    'redactPlan',   // ({ sources }) -> [{ source, page, key, width, height, filter, rects, data }]: pictures under redaction marks only the window can decode
    'redact',       // ({ pages: [{ source, page, rotate }], path, images, title }) -> { path, size, removed: { glyphs, pictures, images, annotations, pages }, elsewhere: { [kind]: count }, words, unpainted: [{ page, count }] }: the marks applied, the marked words taken out of everything else, written whole as a new file; without a path the answer has its `bytes`
    'redactPreview', // ({ pages, images, title }) -> { removed, elsewhere, words, unpainted, size }: what applying would do, nothing written
  ],
  // Pictures' and Image's work for the AI tools (apps/desktop/main/pictures.js,
  // image.js): a picture's facts, a resized copy, a sheet of small copies, a
  // changed copy as a new file. Asked by the AI tools in the main process
  // only: a window is given none of it, so no method is named here.
  pictures: [],
  image: [],
  // Video's work for the AI tools (apps/desktop/main/video.js): a new video
  // made from clips in order, by a hidden run of its own. Asked by the AI
  // tools in the main process only, so no method is named here either.
  video: [],
  // Text recognition (apps/desktop/main/ocr.js, @rutba/ocr): read on a pool of
  // threads, never this process's or the window's; nothing leaves the computer.
  ocr: [
    'recognize',    // ({ image: { width, height, data } | pngBytes, languages, dpi, mode, table, document, job }) -> { text, lines, words: [{ text, box, confidence, line }], width, height, languages, angle, ms, table?: { rows, columns, cells, confidence, ruled }, document?: { kind, fields, items, checks, currency, checkboxes, words } }
    'cancel',       // ({ job }) -> { cancelled }   a job this window named, waiting or reading
    'languages',    // () -> [{ code, name, script, direction }]
    'stats',        // () -> { threads, busy, queued, limit, done, failed, cancelled }   for the checks
  ],
  // Recorder → Go Live: the destinations a person streams to (their keys kept in the
  // keystore and never handed back), and the program's pieces sent to every one.
  // Databases: a database is one SQLite file, held here while a window has it open (apps/desktop/main/base.js).
  base: [
    'create',       // ({ file }) -> summary   a new database at file
    'createFromTemplate', // ({ file, template }) -> summary   a new database from a ready-made one
    'readyMade',    // () -> { set, office, templates: [{ id, needs }], samples: [{ id, needs }] }   which need a newer Office
    'createFromSample', // ({ file, sample, withData }) -> summary   a new database from a sample business's, with its invented records or empty
    'open',         // ({ file }) -> summary   a .rbase, or any SQLite database
    'close',        // ({ id }) -> { closed }
    'summary',      // ({ id }) -> { id, file, name, tables: [{ name, caption, count }], relationships, steps }
    'fields',       // ({ id, table }) -> [field]
    'rows',         // ({ id, table, offset?, limit?, order?, where?, search?, filters? }) -> { rows, count }   a page of records, searched and filtered (database/src/filter.js)
    'designUpdate', // ({ id }) -> { available, tables, fields, added, replaced, beside }   a newer design from the template set in use
    'applyDesignUpdate', // ({ id }) -> { done, ..., summary }   that design brought in, records kept, the person's changes kept
    'pin',          // ({ id, kind: 'table' | 'query' | 'form' | 'report' | 'document', name, pinned }) -> summary   pinned first in the side panel, kept in the file
    'fold',         // ({ id, section, folded }) -> summary   a side panel section folded away, kept in the file
    'signIn',       // ({ id, name, password }) -> summary   a protected database opened as that person's role allows (D-2026-10-22-11)
    'signOut',      // ({ id }) -> summary   locked again until someone signs in
    'protect',      // ({ id, name, password }) -> summary   protected from now on, that person its first Admin
    'unprotect',    // ({ id, password }) -> summary   the protection taken away by an Admin; the people go, the records stay
    'seeAs',        // ({ id, role | null }) -> summary   an Admin sees the database as a role would, reading only
    'roles',        // ({ id }) -> [{ name, rights, builtIn }]
    'saveRole',     // ({ id, name, rights }) -> { name }
    'removeRole',   // ({ id, name }) -> { removed }
    'people',       // ({ id }) -> [{ id, name, role, created }]
    'addPerson',    // ({ id, name, role, password }) -> { id }
    'changePerson', // ({ id, person, name?, role? }) -> { changed }
    'removePerson', // ({ id, person }) -> { removed }
    'setPassword',  // ({ id, person, password, current? }) -> { changed }   your own with the one before it; anyone's, for an Admin
    'trailOf',      // ({ id, table, rowid }) -> [{ at, person, action, fields }]   who added and changed a record
    'allFields',    // ({ id }) -> { [table]: [field name] }   every field, for the People and roles grid
    'engines',      // () -> [{ id, name, port, ready }]   the database engines a table can be linked to (D-2026-10-22-13)
    'engineTables', // ({ engine, settings, password }) -> { tables: [{ schema, name, kind }] }   an engine tried; nothing kept
    'saveLink',     // ({ id, link?, name, engine, settings, password? }) -> { link, summary }   its password in this computer's protected store
    'removeLink',   // ({ id, link }) -> summary
    'linkTables',   // ({ id, link, remotes: [{ schema, name, as? }] }) -> { tables, summary }   linked live, read at once
    'unlinkTable',  // ({ id, table }) -> summary   the engine keeps its records
    'refreshLinked',// ({ id, table?, now? }) -> summary   read again from the engine, a copy synced, a source read when due (or now)
    'setLinkMode',  // ({ id, table, mode: 'live' | 'copy' }) -> summary   read live or kept as a copy in the file, its records kept
    'setLinkStamp', // ({ id, table, field | null }) -> summary   a copy's updated-at field, to read only what changed
    'clashes',      // ({ id, table }) -> [{ id, key, at, action, mine, theirs, why }]   versions from here the engine's replaced
    'settleClash',  // ({ id, table, clash, keep: 'engine' | 'mine' }) -> summary
    'sourceItems',  // ({ where, person?, password? }) -> { protected, items: [{ kind, name }] }   another database's tables and queries
    'trySource',    // ({ kind, settings, password?, headers?, item? }) -> { fields, rows, count, sheets?, items? }   nothing kept
    'linkSource',   // ({ id, kind, name, settings, password?, headers?, item? }) -> { table, summary }   a file, another database or JSON, kept as a copy
    'setSourceEvery', // ({ id, table, every: 5 | 15 | 60 | 0 }) -> summary   how often a source is read again
    'sourceSignIn', // ({ id, table, person, password }) -> summary   who you are in a protected database a source reads
    'refreshDue',   // ({ id }) -> summary | null   sources due on their schedules read again
    'sourceKeys',   // ({ id, table, headers }) -> summary   a web address's keys or tokens typed again, kept for that address only
    'allowSources', // ({ id, addresses }) -> summary   the sources and engines asked about allowed for this database on this computer, then read
    'queryRows',    // ({ id, name? | design?, offset?, limit?, order?, search?, filters? }) -> { columns: [{ name, type }], rows, count }   a page of a query's results, as rows reads a table's
    'insert',       // ({ id, table, values }) -> { rowid }
    'update',       // ({ id, table, rowid, values }) -> { changed }
    'remove',       // ({ id, table, rowids }) -> { removed }
    'createTable',  // ({ id, name, fields }) -> summary
    'addField',     // ({ id, table, field }) -> summary
    'changeField',  // ({ id, table, name, change }) -> summary
    'removeField',  // ({ id, table, name }) -> summary
    'renameTable',  // ({ id, table, to }) -> summary
    'dropTable',    // ({ id, table }) -> summary
    'addRelationship',    // ({ id, from, to, cascadeDelete? }) -> summary
    'removeRelationship', // ({ id, relation }) -> summary
    'steps',        // ({ id }) -> [{ n, at, label }]   the design's history
    'query',        // ({ id, sql, limit? }) -> { columns, rows, count }   SELECT only, read-only
    'importFile',   // ({ id, file }) -> { tables, notes, summary }   CSV, TSV and the old files, a table each
    'queries',      // ({ id }) -> [{ name, design }]   the queries kept in the file
    'saveQuery',    // ({ id, name, design }) -> summary   a designed query kept (made or replaced)
    'removeQuery',  // ({ id, name }) -> summary
    'runQuery',     // ({ id, name?, design?, limit? }) -> { columns, rows, count, sql }
    'sqlOf',        // ({ id, design }) -> string   the SQL a design stands for, its values in place
    'forms',        // ({ id }) -> [{ name, layout }]
    'saveForm',     // ({ id, layout }) -> summary
    'removeForm',   // ({ id, name }) -> summary
    'makeForm',     // ({ id, table, name? }) -> { layout, summary }   the form wizard's form, kept
    'reports',      // ({ id }) -> [{ name, layout }]
    'saveReport',   // ({ id, layout }) -> summary
    'removeReport', // ({ id, name }) -> summary
    'makeReport',   // ({ id, table? | query?, name? }) -> { layout, summary }   the report wizard's report, kept
    'reportData',   // ({ id, name? | layout? }) -> { layout, groups, totals, count }   grouped, with totals
    'documents',    // ({ id }) -> [{ name, layout }]   the print templates
    'saveDocument', // ({ id, layout }) -> summary
    'removeDocument', // ({ id, name }) -> summary
    'makeDocument', // ({ id, table, name? }) -> { layout, summary }   the wizard's print template, kept
    'documentData', // ({ id, name? | layout?, keys?, limit? }) -> { layout, letterhead, documents }   one a record
    'lookup',       // ({ id, table, field, show }) -> [{ value, text }]   a lookup list's choices
    'lookupPage',   // ({ id, table, field, search?, values?, limit? }) -> { items: [{ value, text }], more }   a long list a page at a time, searched, or given records' words
    'saveAs',       // ({ id, file }) -> summary   a copy at file, then the one open; another program's database made a Data Files copy (summary.copied)
    'allowChanges', // ({ id }) -> summary   another program's database opened so its records can be changed in place (A2.20)
  ],
  // Talk: the one connection to the introducer, the messages kept here, the relays (apps/desktop/main/talk.js).
  talk: [
    'state',        // () -> { phase, me, contacts, requests, blocked, blockedPeople: [{ id, name, email }], relays, server, relay, presence, startWithOffice, ring, error, groups, unread: { [conversation]: n }, unreadTotal, missed, meetings: [{ meeting, by, at }], meeting }   meetings: on now and asked into; meeting: the code of the one this copy is in
    'signIn',       // ({ token, server? }) -> state   a token and a server given outright: the window checks and the screens build only, refused by a copy in use
    'signInBrowser',// () -> state   Rutba sign-in in the system browser, then Rutba's introducer
    'signInCancel', // () -> state   the wait for the browser given up
    'signInReopen', // () -> { opened }   the browser opened again on the sign-in that is waiting
    'signOut',      // () -> state
    'resume',       // () -> state   connects again with the sign-in kept
    'setOptions',   // ({ startWithOffice?: boolean, ring?: boolean, startTold?: true }) -> state   whether Talk connects when Office starts, whether a call makes a sound, and that the person was told the first once
    'ringing',      // () -> [{ type: 'call.incoming', callId, from, video, sdp }]   the calls ringing here now, as the introducer said them, for a window opened while one rings
    'send',         // (msg) -> { sent }   a contact request, presence, a call's set-up, to the introducer
    'message',      // ({ to | group, text }) -> { id, from, to | group, text, at, mine, state }   kept here and sent; state: 'sending', then 'sent', then 'arrived'
    'messageAgain', // ({ conversation, id }) -> { again } | { error }   a message of mine that was not sent, sent again under its own id
    'messageForget',// ({ conversation, id }) -> { forgotten } | { error }   a message of mine that was not sent, taken out of the conversation here
    'draftClear',   // ({ conversation, id }) -> { cleared } | { error }   a draft an AI app left for the message box, taken into it or put away (state().drafts)
    'history',      // ({ contactId | groupId, limit? }) -> [message | { kind: 'missed-call' | 'group-event' | 'meeting', ... }]
    'read',         // ({ conversation }) -> { read }   a conversation looked at (a person's id, or group:<id>): its unread count cleared
    'calls',        // ({ seen? }) -> [{ id, with, name, video, why, at, seen }]   the missed calls, newest first; seen: all marked as looked at
    'groupCreate',  // ({ name, members: [id] }) -> { group } | { error }   a group conversation of three or more, each one a contact
    'groupAdd',     // ({ groupId, members: [id] }) -> { group } | { error }
    'groupRename',  // ({ groupId, name }) -> { group } | { error }
    'groupLeave',   // ({ groupId }) -> { left } | { error }
    'groupRemove',  // ({ groupId, member }) -> { group } | { error }   by the person who started the group
    'report',       // ({ about, reason: 'spam' | 'harassment' | 'impersonation' | 'other', note?, groupId?, withMessages? }) -> { reported, messages } | { error }   someone reported to Rutba; does not block
    'meetCreate',   // ({ name, at?, live?, recorded?, groupId?, invite?: [id], now? }) -> { meeting } | { error }   a small meeting set up; live: it will be streamed live, recorded: it will be recorded, both chosen here and never after; now: it starts now and those asked are told
    'meetInvite',   // ({ id, invite: [id] }) -> { told } | { error }   by the person who set it up: more of their contacts asked into a meeting that is on
    'meetPeek',     // ({ link }) -> { meeting } | { error, starter?, id? }   a meeting looked at before joining, by its link or code; meeting: { id, name, starter, at, live, locked, groupId, link, most, people }
    'meetJoin',     // ({ id }) -> { meeting } | { error, most?, starter? }   people: those already in it
    'meetLeave',    // ({ id }) -> { left } | { error }
    'meetLock',     // ({ id, locked }) -> { meeting } | { error }   by the person who set it up: nobody new comes in
    'meetRemove',   // ({ id, who }) -> { meeting } | { error }   by the person who set it up: taken out, and not let back in
    'meetEnd',      // ({ id }) -> { ended } | { error }   by the person who set it up: ended for everyone, its link with it
    'meetDismiss',  // ({ id }) -> { dismissed }   a meeting one was asked into, no longer offered
    // A meeting held on a Talk Server (apps/desktop/main/talk-servers.js). A window names a meeting, never a server: no door, pin, pass or control token is given to it.
    'serverMine',   // () -> { plan: { id, maxPeople, maxServers, rutbaServers, recording }, servers: [{ id, name, state, answering, canCarry, why, who, named }], carry: { can, on: 'own' | 'other' | null, maxPeople }, knows } | { error }   the person's own Talk Servers, and whether a server (theirs or not) would hold a meeting of theirs now; knows: the introducer says it knows a meeting held on a server, without which carry.can is false; error 'no-service': the introducer has none to offer
    'serverShare',  // ({ id, who?: 'me' | 'contacts' | 'named' | 'org', named?: [id] }) -> { server } | { error }   who may hold meetings on a server of one's own
    'serverCarry',  // ({ id, live? }) -> { meeting: { id, live, e2ee, maxPeople, state } } | { error, own?: [{ id, name, why }] }   a server asked for, for a meeting this person starts; asked again it may move the meeting, whose id then changes
    'serverAdmit',  // ({ id, person, role?: 'host' | 'member' | 'listener' }) -> { person, role } | { error }   somebody let in, by the starter or a host
    'serverRemove', // ({ id, person }) -> { removed } | { error }   taken out: no more passes, and the server closes their connection
    'serverEnd',    // ({ id }) -> { ended } | { error }   the meeting ended on its server, for everyone
    'serverInfo',   // ({ id }) -> { meeting } | { error }   whether a meeting one is let into is still on
    'serverEnter',  // ({ id }) -> { session, url, token, room, identity, role, host, e2ee, live, meeting } | { error, state? }   this person's own pass, exchanged at the server's door; url names the way in, not the server
    'serverLeave',  // ({ session }) -> { left }   a way in closed, with its connections
    'serverControl',// ({ session, do: 'roster' | 'mute' | 'mute-all', person? }) -> { people: [{ id, name, muted }] } | { done } | { error }   what a host asks the server
    'doorOpen',     // ({ session, target, protocols? }) -> { socket } | { error }   the meeting's signalling, through the door of a way in this window holds; told as talk:door
    'doorSend',     // ({ socket, data, binary? }) -> { sent }
    'doorClose',    // ({ socket, code?, reason? }) -> { closed }
    'relays',       // () -> { choice, relays, own, ice }
    'setRelay',     // ({ choice: 'auto' | id | 'own', own?: { urls, username, credential } }) -> { choice, ice }
    'callSetup',    // () -> { iceServers, offerRelay }   what a call is made with
    'invite',       // ({ email, note, how: 'own' | 'rutba' | 'none', accountId?, letter? }) -> { request, told, allowance } | { contact } | { error }   asked, and told by email
    'allowance',    // () -> { day: { used, limit }, week: { used, limit } } | { error }   what Rutba will still email for this person
    'inviteLink',   // ({ note }) -> { invite: { code, url, note, created, expires, uses, maxUses } } | { error }
    'revokeInvite', // ({ code }) -> { revoked } | { error }
    'peekInvite',   // ({ link }) -> { code, from, note, kind } | { error }   who an invitation is from, by its link or code
    'acceptInvite', // ({ link }) -> { contact } | { error }
    'removeContact', // ({ contactId }) -> { removed } | { error }
    'block',        // ({ contactId }) -> { blocked } | { error }
    'unblock',      // ({ contactId }) -> { unblocked } | { error }   let back: they can ask again, and are not a contact until both say so
    'withdraw',     // ({ requestId }) -> { withdrawn } | { error }   an invitation asked, taken back
    'remind',       // ({ requestId, letter? }) -> { request, told } | { error, next }   sent again, the same way, once the introducer allows it
    'sender',       // () -> { account: { id, address, name } | null, allowance }   who an invitation by email goes from: Mail's sending account, else Rutba
    'inviteByEmail',// ({ people: [{ email, name? }], note, letter?: { subject, text }, via?: 'own' | 'rutba', accountId? }) -> { via, from, results: [{ email, request, told } | { email, contact } | { email, error }], allowance } | { error }
    'reach',        // ({ emails }) -> { [email]: 'contact' | 'asked-you' | 'asked' | 'uses-talk' | null }   from what this copy has seen; the introducer is not asked
    'connect',      // ({ email }) -> { contact } | { request, told } | { error }   someone who uses Talk asked at once, in Talk, with no email
    'connections',  // () -> [{ id, name, email, presence }]   the people one is in contact with, for Calendar's attendees and others
    'addresses',    // () -> { supported, list: [{ address, signIn, findable, shown }] }   my addresses in Talk; supported: the introducer keeps more than the sign-in address
    'addAddress',   // ({ address }) -> { sent, address, expires } | { error }   a code emailed to another address of mine
    'confirmAddress', // ({ address, code }) -> { addresses } | { error, left? }
    'setAddress',   // ({ address, shown?: true, findable?: boolean }) -> { addresses } | { error }
    'removeAddress',// ({ address }) -> { addresses } | { error }   not the sign-in address
  ],
  live: [
    'destinations',     // () -> [{ id, platform, name, url, on, hasKey, keyHint }]
    'platforms',        // () -> { youtube: { name, url, keyHelp }, ... }
    'saveDestination',  // ({ id?, platform, name?, url?, on?, shape?, key? }) -> destinations   a key given replaces the one kept; a new stream is off
    'removeDestination',// ({ id }) -> destinations
    'setOn',            // ({ ids }) -> destinations   which streams are on
    'start',            // ({ ids?, video: { width, height, fps, kbps }, tall?, audio: { kbps, sampleRate, channels }, trying? }) -> { started: [id], skipped: [{ id, name, reason }], rates }   a broadcast opened, staying open with nothing going; trying: to a receiver on this computer alone, with no stream and no key
    'startOne',         // ({ id, how? }) -> status   one stream joins the open broadcast; how: { why, asked, held, listed, keyless }, what asked for it, written down in the live log
    'stopOne',          // ({ id, how? }) -> status   one stream leaves it
    'send',             // ({ kind: 'video' | 'audio', shape?, timestamp, data, key, config }) -> { live }   one encoded piece, to every live stream of that shape; kind 'fault' with a message is an encoder's error, written down
    'status',           // () -> { live, destinations: [{ id, name, shape, state, detail, refused, bytes, dropped, since, reconnects }], kbps, target, rates, trying? }
    'stop',             // () -> status   after a trial, with tried: { seen: { pictures, keyPictures, soundPieces, bytes, first, last }, dropped }
    'watchAccount',     // () -> { offered, email, again }   the YouTube sign-in that reads viewers and comments; offered: this build has one; again: it no longer holds
    'watchSignIn',      // ({ browser? }) -> { offered, email, again }   in the person's own browser
    'watchSignOut',     // () -> { offered, email, again }   and withdrawn at Google
    'comments',         // () -> { comments: [{ id, stream, platform, name, text, at, who, paid }], state: 'off' | 'finding' | 'reading' | 'resting' | 'signin' }
  ],
  // Profiles (D-2026-10-26-02): which profile a window belongs to, the others, and managing them.
  // A password is set, changed and taken away from the profile's own windows only.
  profiles: [
    'current',      // () -> { id, name, colour, count, protected, isDefault }
    'list',         // () -> { current, openFirst, colours, profiles: [{ id, name, colour, protected, openFirst, current, running, isDefault, openApps }] }
    'open',         // ({ id, file, app }) -> { here } | { started, running }   that profile's Rutba Office, started or brought to the front; with `app`, that app in it, a window of it brought forward
    'make',         // ({ name, colour }) -> list + { made }
    'rename',       // ({ id, name }) -> list
    'setColour',    // ({ id, colour }) -> list
    'setOpenFirst', // ({ id }) -> list
    'removal',      // ({ id }) -> { refused, size }   asked before Remove: why not, or how much goes
    'remove',       // ({ id }) -> list   its folder to the Recycle Bin
    'setPassword',  // ({ password }) -> current
    'changePassword', // ({ old, password }) -> current
    'removePassword', // ({ old }) -> current
    'keystoreNotice', // () -> { at, why } | null   saved passwords that could not be opened on this computer, given to one window once
  ],
  ai: [
    'state',        // () -> { mode: 'off' | 'session' | 'always', folders, connect: { command, args, env }, log, connections: [{ client, clientVersion, where, since, last, lastTool, pid }], reach: 'local' | 'remote', remote: { port, key, addresses, listening, error } | null }
    'setMode',      // ({ mode }) -> state
    'addFolder',    // ({ path }) -> state
    'removeFolder', // ({ path }) -> state
    'setReach',     // ({ reach: 'local' | 'remote', port? }) -> state   this computer only, or other machines too, with a key
    'renewKey',     // () -> state   a new key; the old one stops working at once
    'connections',  // () -> { connections, log }   what changes by itself; waits while the system is asked which programs run, as `state` never does
    'disconnect',   // ({ id }) -> state   one entry of `connections`, by its `pid`: its session ended, or its tools' process stopped
    'clearConnections', // () -> state   every entry, as disconnect does one
    // What each mail account, archive, calendar, address book, database and folder allows (D-2026-10-26-06):
    // one setting, kept with the thing, shown in its own app's settings and in AI Tools.
    'things',       // () -> { addon, things: [{ kind, id, name, step, steps, server?, local?, role?, protected? }] }
    'setStep',      // ({ kind, id, step, role? }) -> { kind, id, step, steps, role }   'off' | 'read' | 'prepare' | 'act'
    'stepOf',       // ({ kind, id }) -> { addon, step, steps, role }
    'pending',      // () -> [{ id, at, kind, thing, fields, body, draft, change }]   what the tools asked to do, waiting for the person
    'answer',       // ({ id, choice: 'act' | 'draft' | 'cancel' }) -> { choice, outcome | error }
  ],
  // Add or remove apps (docs/APP-PACKS.md 5.4): the packs on this computer, and changes to them for the next start.
  packs: [
    'list',         // () -> { apps: [{ id, name, state, size, reason }], restart, perMachine, source }   state: installed, adding, removing, absent, refused
    'add',          // ({ id }) -> list   its pack fetched into a staging folder, checked there, and put in place for the next start
    'remove',       // ({ id }) -> list   gone at the next start; the person's files and settings stay
    'keep',         // ({ id }) -> list   an addition or a removal not yet started, taken back
    'restart',      // () -> { restarting }   started again to finish; a per-machine copy asks for the administrator's permission first
  ],
  // Keeping watch (D-2026-11-22-23): the icon by the clock and the Windows notifications (apps/desktop/main/watch.js).
  notify: [
    'state',        // () -> { settings: { kinds, sound, text, quiet: { on, from, to }, keepRunning, startup }, watched: [kind], waiting: { missed, chat, mail, total }, events, paused, pausedUntil, quiet, supported, block, systemPage, tray, startup: { can, on } }; `block` is why none is shown, when that is known: 'copy' (not the installed copy), 'policy', 'all' or 'app' (Windows' own switches), 'refused' (Windows said so of the last one), or null
    'set',          // ({ settings }) -> state   a change to the settings, each part checked
    'pause',        // ({ minutes? }) -> state   no notifications for a while (an hour); what comes in is still counted
    'resume',       // () -> state
    'test',         // () -> { shown, id }   a notification shown on purpose, from the settings
    'windowsSettings', // () -> true   Windows' own page for notifications, opened: where they are turned on for Windows and for each app
  ],
  clipboard: [
    'writeText',    // ({ text }) -> void   each write throws where the clipboard did not take it (electron/copy.js)
    'readText',     // () -> string
    'write',        // ({ text, html }) -> void   the words, and a table for a spreadsheet to read by cell
    'read',         // () -> { text, html }
    'writeImage',   // ({ bytes }) -> { width, height }   a picture (PNG or JPEG bytes) on the clipboard, as Image's Copy puts it
    'readImage',    // () -> { bytes, width, height } | null   the clipboard's picture as PNG, for Image's Paste
  ],
  // Insert → Screenshot: the windows and screens there are, and one of them as a picture.
  // The recorder (Video → Record, Presentations → Screen Recording) records one of them.
  capture: [
    'sources',      // () -> [{ id, name, kind, thumbnail, display?, capture? }]   every window but the asking one and those withheld, then each screen (display: its size in pixels; capture: what it is recorded from, a check run's stand-in screen)
    'grab',         // ({ id }) -> { bytes, width, height, name }   that window or screen as a PNG
    'choose',       // ({ id, audio }) -> { loopback }   what this window's next getDisplayMedia is given: that source, and the computer's own sound where the platform hears it
    'withhold',     // ({ on, protect }) -> { on, protected }   the asking window holds a call or a meeting: no source in any list, never chosen or grabbed; with protect its contents are kept out of a capture of the screen where the system can
    'withheld',     // () -> { count }   how many windows are kept out of `sources` that way, for a list to say so
    'controls',     // ({ on, paused, minimise, alert }) -> { stop, pause, tray }   while recording (alert: its taskbar button flashes until it is looked at): a global Stop and Pause key and a tray icon, sent back as capture:command; off releases them
    'awake',        // ({ kind: 'picture' | 'sound' | null }) -> { held, battery }   while this window is on air or recording: the computer is held awake, the screen too for a picture; null, a closed window or a crashed one lets go. battery: it runs on its battery, answered once a hold (later: capture:command 'battery')
    'pictureKey',   // ({ on }) -> { key }   while Recorder is open: a global key for Take Picture, sent back as capture:command 'picture'
    'space',        // ({ path }) -> { free, total }   bytes on the disk that holds path
    'take',         // ({ dir, name }) -> { path }   a new file in dir for a recording, written to by fs.append and let go of by fs.dropTemp
    'pointer',      // ({ on, id, fps, paused }) -> on: { tracking } | off: { samples, clicks, keys, hits }   the pointer over the source being recorded, a sample a frame, as fractions of it; keys [t, 'Ctrl+S'] the shortcuts pressed (never typing), hits [t, what] what a click hit
    'remoteListen', // ({ on }) -> void   the Recorder window takes the AI tools' requests (capture:command 'remote'), or no longer does
    'remoteReply',  // ({ reply, result, error }) -> { delivered }   its answer to one of them
    'webOpen',      // ({ id, url, width, height, sound, loop, pixels }) -> state   a web page opened out of sight, https only (or, the same page, asked to send its picture again); `pixels`: its picture always as web:frame, never shared from the graphics card
    'webClose',     // ({ id }) -> { closed }
    'webFlip',      // ({ id, verb: 'next' | 'previous' | 'first' | 'last' | 'go' | 'nextPicture' | 'previousPicture', index? }) -> { sent, via }
    'webSound',     // ({ id, on }) -> { on }   the page's own sound, off until turned on
    'webDrawn',     // ({ id }) -> void   the last web:frame of the page is drawn: the next may come
    'webPages',     // () -> [state]
    'cameraList',   // () -> [{ id, name, url, user, hasPassword, trusted?, certificate?, changed? }]   the network cameras added on this computer; never a password; `certificate` is one waiting for the person's yes
    'cameraSave',   // ({ id?, name?, url?, user?, password? }) -> { ok: true, camera, cameras } | { ok: false, reason: 'address' | 'no-keystore' }   the password goes to the keystore and is not handed back
    'cameraTrust',  // ({ id, fingerprint }) -> { ok: true, cameras } | { ok: false, reason: 'missing' | 'changed' }   the person said yes to the certificate the camera showed (rtsps): trusted for that camera and that certificate only
    'cameraRemove', // ({ id }) -> cameras   the camera forgotten, its password with it
    'cameraOpen',   // ({ id }) -> state   this window shows the camera, so it is read (RTSP, over the one connection out); frames come as camera:frame
    'cameraClose',  // ({ id }) -> { closed }   this window no longer shows it; with no window left the reading stops
    'cameraFind',   // () -> { cameras: [{ key, name, hardware, host, known, knownName }] }   the cameras that answer on the local network (ONVIF): one question sent, its answers read for a few seconds
    'cameraAdopt',  // ({ key, user?, password?, name? }) -> { ok: true, camera, cameras } | { ok: false, reason }   a found camera is asked for its stream address with that sign-in, and added
    'webMedia',     // ({ url, dir, id? }) -> { path, name, size, type }   the sound or video at an https address fetched into a file in dir, for Video's audio library; anything else refused
    'webMediaStop', // ({ id }) -> { stopped }   the fetch started under that id is stopped, and no half file stays
  ],
};

/** Backend-to-renderer events. */
export const EVENTS = [
  'win:state',        // { maximized, fullscreen, focused }
  'win:link',         // { url }             a link followed inside a frame (a message's body), for the window to open or warn about
  'talk:state',       // state                 Talk's connection, contacts and requests changed
  'talk:event',       // msg                   what the introducer said: messages, a call's set-up
  'talk:notify',      // { kind, id, ... }     what Talk says is worth a notification: a call, a missed call, a message, a meeting (apps/desktop/main/talk-notify.js)
  'talk:door',        // { socket, type: 'open' | 'message' | 'close', data?, binary?, code?, reason?, status?, why? }   a meeting's signalling through its Talk Server's door, to the window that opened it alone
  'win:frameMenu',    // { x, y, link, linkText, src, media, selection }   a right-click inside such a frame: what was under the pointer, for the window's own menu
  'live:status',      // { live, destinations }  Go Live's destinations as they connect, stream, drop and come back; viewers on one whose platform says how many
  'live:comments',    // { comments, state }     what is written under the broadcast, as live.comments answers it
  'app:open-file',    // { path }            OS asked us to open a document
  'recent:renamed',   // { from, to }        a file was renamed in Office, for a window that holds it by its path
  'app:command',      // { command, args }   menu / accelerator
  'app:link',         // { invite } | { meet } | { mailto }   a rutba-office:// link Office was opened with, or what another window asked for, for the window of its app already open
  'mail:progress',    // { accountId, folder, done, total, phase }
  'mail:archives',    // { id, closed } an archive opened in place or closed
  'mail:indexing',    // { id, state, done, total } how far an archive's indexing has got
  'mail:exportProgress', // { job, done, total, dir } an export for legal hold under way
  'mail:accountsProgress', // { job, index, line, email, state, outcome, provider, server } one row of addAccounts
  'mail:new',         // { accountId, folder, count }
  'present:state',    // { id, index, running, startedAt, blank }
  'mail:oauth',       // { phase, provider, email }
  'announce:new',     // { id, title, body, link, kind }
  'contacts:changed', // { count }           the address book was written
  'calendar:changed', // {}                  a calendar or an event was written
  'dav:changed',      // {}                  an account synced, was added or was removed
  'mail:outbox',      // {}                  a message was put to wait to go, or taken back
  'mail:sent',        // { id, to, refused }
  'mail:sendFailed',  // { id, message, attempts, gaveUp }         // { accountId, folder, count }
  'mail:syncProblem', // { accountId, kind, folder, to, count }   a change the mail server refused, put back as the server has it
  'mail:archiveLabelOffer', // { accountId, address, label, allMail, count }   on Gmail, the "Archive" label 2.27 made has mail under it: the main window offers once to move it to All Mail
  'mail:syncState',   // { accountId, offline, error, at }   an account's fetches and changes reaching its server, or not
  'mail:sealing',     // { done, total }   the mail store being sealed again with the profile's password (set, changed or taken away)
  'theme:changed',    // { dark }
  'profiles:changed', // { id, name, colour, count, protected }   a profile made, renamed, coloured or removed, here or in another running profile
  'ai:changed',       // { kind, id, step }    a thing's AI tools setting changed, in its own app or in AI Tools
  'ai:pending',       // [{ id, kind, thing, fields, body, draft }]   what the AI tools asked to do, waiting for the person's press
  'update:state',     // { state, version, available, percent, automatic, snoozed, snoozedVersion, arrived }
  'capture:command',  // { command: 'stop' | 'pause' | 'battery' }   a recording's global key or tray icon was used
  'web:frame',        // { id, x, y, w, h, width, height, bytes }   the part of a web page source that changed, where its picture cannot be shared from the graphics card; answered by webDrawn
  'web:state',        // { id, status, reported, index, count, title, loop, width, height, sound }   what a web page source is showing
  'camera:frame',     // { id, key, timestamp, bytes, codec?, width?, height? }   one H.264 frame of a network camera source (Annex B; a key frame names its codec)
  'camera:state',     // { id, status: 'connecting' | 'live' | 'waiting' | 'failed', code, width, height, sound }   what has become of a network camera source
  'picture:returned', // { token, bytes, contentType, width, height }   Edit in Image saved the picture back
  'packs:changed',    // { apps, restart }   Add or remove apps changed what the next start loads
  'addons:progress',  // { id, state, done, total, error }   an add-on being fetched
  'addons:changed',   // { restart }   what the next start loads of the voices and languages changed
  'notify:state',     // state                 what waits, the day's events or the notification settings changed
];

/**
 * The app packs (docs/APP-PACKS.md): one per app, by the key the registry and
 * the windows already use, and text recognition, which four apps' windows
 * offer. An app not installed is absent: its namespaces below are not
 * registered in the main process and not offered to a window.
 */
export const PACKS = [
  { id: 'word', name: 'Documents' },
  { id: 'sheets', name: 'Worksheets' },
  { id: 'slides', name: 'Presentations' },
  { id: 'pdf', name: 'PDF' },
  { id: 'pictures', name: 'Pictures' },
  { id: 'image', name: 'Image' },
  { id: 'video', name: 'Video' },
  { id: 'recorder', name: 'Recorder' },
  { id: 'broadcast', name: 'Live Broadcast' },
  { id: 'mail', name: 'Mail' },
  { id: 'calendar', name: 'Calendar' },
  { id: 'contacts', name: 'Contacts' },
  { id: 'base', name: 'Data Files' },
  { id: 'talk', name: 'Talk' },
  { id: 'ai', name: 'AI Tools' },
  { id: 'ocr', name: 'Text recognition' },
];

/**
 * Which pack each namespace is. A namespace not named here is the core's:
 * there whatever is installed (the document service the three document apps
 * share, printing, the CalDAV and CardDAV accounts both Calendar and
 * Contacts sync through, recording the screen for three apps).
 */
export const NAMESPACE_PACK = {
  mail: 'mail',
  discover: 'mail',
  calendar: 'calendar',
  contacts: 'contacts',
  pdf: 'pdf',
  ocr: 'ocr',
  pictures: 'pictures',
  image: 'image',
  video: 'video',
  base: 'base',
  talk: 'talk',
  live: 'broadcast',
  ai: 'ai',
  present: 'slides',
};

/**
 * Which add-on serves each namespace that is no app's: the speech engine
 * (C6), loaded from the add-ons folder (addons.js) and never an app. Absent
 * from the bridge, as an app pack's namespace is, when it is not added.
 */
export const NAMESPACE_ADDON = {
  speech: 'speech-engine',
};

/**
 * The events a pack's own service sends. The rest are the core's: Mail's
 * sign-in progress (`mail:oauth`) among them, since signing in is the core's
 * oauth service.
 */
export const EVENT_PACK = {
  'talk:state': 'talk',
  'talk:event': 'talk',
  'talk:notify': 'talk',
  'talk:door': 'talk',
  'live:status': 'broadcast',
  'live:comments': 'broadcast',
  'mail:progress': 'mail',
  'mail:archives': 'mail',
  'mail:indexing': 'mail',
  'mail:exportProgress': 'mail',
  'mail:accountsProgress': 'mail',
  'mail:new': 'mail',
  'mail:outbox': 'mail',
  'mail:sent': 'mail',
  'mail:sendFailed': 'mail',
  'mail:syncProblem': 'mail',
  'mail:archiveLabelOffer': 'mail',
  'mail:syncState': 'mail',
  'mail:sealing': 'mail',
  'ai:changed': 'ai',
  'ai:pending': 'ai',
  'present:state': 'slides',
  'contacts:changed': 'contacts',
  'calendar:changed': 'calendar',
};

/** A pack's own namespaces and their methods, as its manifest carries them (`ipc`). */
export function packIpc(id) {
  const out = {};
  for (const [ns, owner] of Object.entries(NAMESPACE_PACK)) if (owner === id && METHODS[ns]) out[ns] = [...METHODS[ns]];
  return out;
}

/** A pack's own events, as its manifest carries them. */
export function packEvents(id) {
  return EVENTS.filter((e) => EVENT_PACK[e] === id);
}

/** The core's methods: every namespace no pack and no add-on owns. */
export function coreMethods() {
  const out = {};
  for (const [ns, names] of Object.entries(METHODS)) if (!NAMESPACE_PACK[ns] && !NAMESPACE_ADDON[ns]) out[ns] = [...names];
  return out;
}

/** The core's events. */
export function coreEvents() {
  return EVENTS.filter((e) => !EVENT_PACK[e]);
}

/**
 * The methods one run offers: the core's and those of the packs named, as
 * the contract lists them. A run that loads packs from their files builds
 * the same thing from each pack's manifest (main.js); this is the list for
 * packs built in.
 */
export function methodsFor(packIds = []) {
  const out = coreMethods();
  for (const id of packIds) Object.assign(out, packIpc(id));
  return out;
}

/** The events one run offers: the core's and those of the packs named. */
export function eventsFor(packIds = []) {
  const want = new Set(packIds);
  return EVENTS.filter((e) => !EVENT_PACK[e] || want.has(EVENT_PACK[e]));
}

/** Every method as a flat channel list, e.g. 'fs:read': of the whole contract, or of the methods given. */
export function channels(methods = METHODS) {
  const out = [];
  for (const [ns, names] of Object.entries(methods)) for (const n of names) out.push(`${ns}:${n}`);
  return out;
}

export const CHANNEL_PREFIX = 'rutba-office';

/** The one synchronous request a window's preload makes as it starts: the methods, events and packs of this run. */
export const CONTRACT_CHANNEL = `${CHANNEL_PREFIX}/contract`;

/** The window's words, asked once by language.js before any app loads (L1, electron/words.js). */
export const WORDS_CHANNEL = `${CHANNEL_PREFIX}/words`;
