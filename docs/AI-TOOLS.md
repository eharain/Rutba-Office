# AI Tools

Rutba Office can let an AI app on the same computer make and read documents,
workbooks, presentations and PDFs, and use the mail accounts, calendars,
address books and databases you allow, each to the step you choose. It does this through the Model Context
Protocol (MCP), which many AI apps support. The tools are off until you turn
them on.

## Off unless you turn them on

Open any Rutba Office app, open the app menu and choose **AI Tools**. There
are three settings:

| Setting | What it means |
| :-- | :-- |
| Off | The default. Every call is refused, with a sentence that says how to turn the tools on. |
| On for this session | The tools answer until the Rutba Office that turned them on closes. If Rutba Office stops unexpectedly, the session has ended, and the tools are off at the next start. |
| Always on | The tools answer until you turn them off. |

The setting is read again for every call, so turning the tools off stops the
next call, even in the middle of a conversation.

When the tools are first turned on, Rutba Office asks you to choose a folder
for them. If you cancel, they stay off. Rutba Office never makes a folder for
you. You can add more folders or remove any later.

## This computer only, or other machines too

AI Tools has a **Who can connect** setting:

| Setting | What it means |
| :-- | :-- |
| This computer only | The default. The AI app starts the tools itself, and talks to them through standard input and output. Nothing listens on the network, so no other machine can connect. |
| Other machines too | While the tools are on, Rutba Office also answers AI apps on other machines over the network, at the address and port AI Tools shows, to whoever has the key it shows. |

With other machines too:

- **The key.** AI Tools keeps the key hidden until you choose Show. Copy puts it
  on the clipboard. **New Key** makes a new one, and the old key, and every
  connection made with it, stops working at once.
- **What is refused.** A call with no key or the wrong key is refused, and an
  address that keeps trying is turned away for a minute. A call from a web
  page is refused, so a page open in your browser cannot reach the tools.
- **On and off.** Every call asks again whether the tools are on and the
  network is still chosen. Turning either off refuses the next call, and
  nothing listens any more.
- **Not encrypted.** The connection is plain HTTP. Use it on a network you
  trust, or reach it through a secure tunnel.
- **Seen.** Each AI app on the network is listed under Connected now with its
  address, and the log says where each call came from.

An AI app on another machine connects to an MCP server at an address. AI Tools
shows the lines to add, with the address and the key:

```json
{
  "mcpServers": {
    "rutba-office": {
      "type": "http",
      "url": "http://192.168.1.20:47613/mcp",
      "headers": { "Authorization": "Bearer <the key AI Tools shows>" }
    }
  }
}
```

An engine test fails if any file of the tools other than the network server
(`main/mcp/remote.js`) brings in a networking module or opens a port, or if
this computer only stops being the default.

## What they can do

- **List** the folders the tools may use, and the files in them.
- **Read** a Word document (headings, lists and tables), an Excel workbook (each
  sheet's values), a PowerPoint presentation (slide by slide), a PDF (page by
  page), or a text file.
- **Make a Word document** from a title, headings, paragraphs, bulleted and
  numbered lists and tables, in one of Rutba Office's themes.
- **Make an Excel workbook** from sheets of rows. A cell that starts with = is
  a formula.
- **Make a PowerPoint presentation** with a title slide, then a slide of points
  for each item.
- **Start from a template:** letters, a CV, a report, invoices, a budget, a
  timesheet, decks and more.
- **Make a PDF** of a Word document, laid out as Rutba Office prints it.
- **Make a new PDF from pages of others:** in any order, some pages left out,
  and pages turned.
- **Read the words in a PNG picture,** using Rutba Office's own text
  recognition on this computer.
- **Change a copy** of a Word document, a workbook or a presentation, as
  described below.
- **Find pictures,** copy a set of them smaller into a new folder, and lay a
  set out as a sheet of small copies in a PDF, as described below.
- **Save a changed copy of a picture:** resized, cropped, turned, or in
  another format.
- **Record** a window or a screen with the Recorder, when you allow it.
- **Read Talk** and leave a draft in it, or ask to send a message, when you
  allow it, as described below.

The tools work only in the folders you chose. A path outside them is refused,
and so is a path that leads out through a link. They never overwrite or delete
a file: a file they make must have a name of its own. That leaves nothing to
undo and nothing to confirm.

A Locker folder is not theirs to use. Nothing in one is listed, read, attached,
changed or made, whether it stands locked or open, also when it lies inside a
folder you chose, and also when a link leads into it.

### Changing a copy

The tools can change a Word document (`.docx`), a workbook (`.xlsx`) or a
presentation (`.pptx`) and save the result as a new file. The original is only
read. A file already at the new path is left as it is, also one that appears
while the copy is being made. All the changes of a call are made, or none: if
one cannot be made, no file is written and the answer says which and why. What
the changes do not name is kept as it was. The copy is made from the file as it
was last saved, so words typed in an open window and not yet saved are not in
it.

| Kind | What can be changed |
| :-- | :-- |
| Word document | Replace words, everywhere or in one place given by its number, also in tables, headers, footers, notes and text boxes. Fill content controls by title or tag. Add paragraphs after a named heading or at the end, add items to a list, add rows to a table. |
| Workbook | Set cells by sheet and address, to a value or a formula. Add rows under the last used row. Add a sheet. A cell keeps its number format and style, and formulas that depend on a changed cell are worked out again. |
| Presentation | Replace words in shapes, tables and speaker notes, on one slide or all. |

Words split over several runs are found, and the new words take the look of the
first. Where a document shows words from a field or from its own data, Word may
put the old words back when it updates them.

With tracked changes on in a Word document, replaced words and added paragraphs
are written as tracked changes by "AI app". Filling a content control and
adding table rows cannot be written so, and are refused, as is replacing words
that also stand in a header, a footer, a note or a paragraph Rutba Office does
not rewrite.

Nothing is guessed. A change with a field left out, such as the new words or a
cell's new value, is refused, and so is a field the change does not take, a
list entry that is nothing, and rows for a table not named where a document has
several. Empty words given on purpose remove what is found, and an empty value
or null empties a cell.

Words inside a content control locked against editing are never changed. The
answer says how many places were left. If every place is locked, nothing is
written. Places are numbered as they stand: the text of the body with its
tables, then the body's text boxes, then headers, footers, footnotes and
endnotes. A locked place keeps its number.

In a workbook, a value starting with an apostrophe is taken as it is when typed
into Sheets: the rest is words, so `'=x` puts the words `=x` in the cell.

A change is refused, with the reason:

- on a file with a password, a signed file, a file marked as final or locked
  for editing, a file with macros, or a file over 50 MB;
- in a workbook, on a protected sheet, inside merged cells anywhere but the
  first of them, in part of an array formula, on a column heading of a table,
  or in a workbook with a what-if data table;
- in a workbook where a formula would have to be worked out again and Rutba
  Office cannot do it, or where it cannot read a formula at all, and so cannot
  tell whether the change reaches it.

Words on a presentation's layouts and masters, and in charts and SmartArt, are
not changed.

### Pictures

With Pictures installed, the tools can find the pictures in the folders they
may read: by part of the file name, by the day a photo was taken (its own date
where it has one, else the file's), or by words that can be read in the
picture, which needs Text recognition too. They can copy a set, each picture
inside a size you give and standing upright, into a folder where they may make
files, and make a PDF that shows a set as small copies with their file names,
20 to a page.

With Image installed, they can save a changed copy of one picture as a new
file: resized, cropped, turned by a quarter, a half or three quarters, or in
another format. JPEG, PNG, TIFF and BMP pictures are read and written. There
are no layers and no text in this.

- **Your pictures are never changed.** Every result is a new file, in a folder
  set to Read and prepare, and never over a file that is there. Asking again
  for a set that was partly copied does the rest and leaves the copies already
  there alone.
- **Nothing in a Locker folder is found, counted or read,** whether it stands
  locked or open, and also when the Locker folder lies inside a folder the
  tools may read. No copy is made in one either.
- **A photo's details stay out of the copy.** A camera writes its make and
  model, the time, and often the place the photo was taken into the file.
  None of it is in a copy unless the AI app asks: for the camera's details
  without the place, or for all of it. The camera's details can hold a person's
  name: who took the photo, who owns the camera, or its copyright line. That
  name is kept with them, and the answer says when a copy holds one. The answer
  says what the original held and what the copy holds. The small picture inside the details is never
  carried, and a copy is saved upright, so it does not depend on a note in the
  details to be turned.
- **How much in one go.** A set is 500 pictures at most, and a sheet 120. Words
  are read in 40 pictures at most in one call. A long set is worked for a
  limited time, and the answer says how many are left. A picture of more than
  64 megapixels, or a damaged one, is refused by name and the rest of the set
  is still done.

The pictures are worked away from Rutba Office's windows, which stay free
while a set is done. No setting of its own governs this: the folder's step
does, as for every file.

### Video

With Video installed, the tools can make a new video from clips you already
have: the clips in the order given, each whole or from a start to an end in
seconds, with plain title cards between them where wanted, written as one
`.mp4` file. The picture is landscape, square or vertical, and a clip of
another shape either fills it or is shown whole with bars. The sound of the
clips is kept.

- **The export runs by itself, out of sight.** A second, hidden Rutba Office
  makes the video, with a profile of its own that is thrown away afterwards:
  no window opens, no sound plays, and your own profile and its settings are
  not opened by it. `make_video` answers as soon as the export has started,
  `video_export_state` says how far it is, and `video_export_cancel` stops it.
- **One at a time.** A second video is refused while one is being made,
  whichever AI app asked for the first.
- **Nothing is in the folder until the video is whole.** It is made in the
  temporary folder and put in place at the end, never over a file that is
  there. A stopped export, one that fails, an AI app that closes and Rutba
  Office closing all leave no half file and no program running.
- **Room on the disk is looked at first.** When there is plainly too little
  for the video, the answer says how much is needed and how much is free, and
  nothing is started.
- **A computer with no fast encoder** records the video as it plays, so the
  export takes about as long as the video lasts. The answer says so as soon as
  it is known, which is before any of the video is written.
- **Your clips are never changed,** and nothing in a Locker folder is used as
  a clip or made as a result, as for pictures.
- **How much in one go.** 200 clips and titles at most, and four hours of
  video. A title is 200 characters at most and is shown for 1 to 30 seconds.
  Characters that do not show are refused in a title.

Only clips and plain titles are put together here: no pictures, music,
captions or effects. A clip that cannot be read when the export reaches it is
left out, and the answer says how many were.

### Recorder

With the Recorder set to Record windows and screens, the tools can list the windows and
screens it can record, with their titles, record one into a folder they may
make files in, stop and keep the recording, and say what the Recorder is doing.
The computer's sound is recorded, the microphone and camera only when asked
for, and there is no countdown. Going live is not a tool: only you start a live
stream.

## What the tools may reach

Beyond the folders, the tools can work with mail, calendars, contacts, Data
Files databases, the Recorder, Live Broadcast and Talk. Each mail account,
archive, calendar, address book, database and folder has its own setting, as do
the Recorder, Live Broadcast and Talk, and everything but a folder you add is
**Off**
until you choose. The setting is kept with the thing itself and shown in two places:
in its own app's settings, and in AI Tools under **What the tools may reach**.
A change in either place shows in the other at once.

| Step | What it allows |
| :-- | :-- |
| Off | The tools cannot see it. |
| Read only | The tools may read it, and change nothing. |
| Read and prepare | The tools may also prepare new things that stay on this computer: drafts, events, contacts, files and records. Nothing is sent. |
| Read, prepare and act | The tools may also ask to do something that leaves this computer or tells another person: send a message, make a meeting link, send an invitation or answer one, add a contact to an address book kept on a server, or write to a table linked to a database engine. Each one is shown to you first, and done only when you press its button. |

Where each setting is:

| Thing | Its own settings | Steps it can have |
| :-- | :-- | :-- |
| Mail account | Mail, **Manage accounts**, beside the account | All four. A mailbox brought in from a file has no server to send through, so it stops at Read and prepare. |
| Archive opened in place | Mail, **Manage accounts**, under the accounts | Off or Read only. An archive is never written to. |
| Calendar | Calendar, **Accounts** | All four. |
| Address book | Contacts, **Accounts** | All four. |
| Data Files database | Data Files, **AI tools** in the side panel | All four, and for a protected database the role the tools work as. The setting is kept on this computer, not in the file. |
| Folder | AI Tools, under Folders | Off, Read only, or Read and prepare. Folders chosen before this version keep what they allowed: Read and prepare. |
| Recorder | AI Tools, under Recorder | Off, or Record windows and screens. |
| Live Broadcast | AI Tools, under Live Broadcast | Off, Read only, or Read and prepare. There is no step that goes live. |
| Talk | AI Tools, under Talk | All four. There is no step that joins or starts a call. |

Nothing the tools do deletes or moves anything, at any step. A refusal names
the thing and says where its setting is, for example: "The AI tools may not
do that with the mail account ana@example.com: it is set to Read only, and this
needs Read, prepare and act. Its setting is in Mail under Accounts, or in AI
Tools."

### The tools, and the step each needs

| Tool | Needs |
| :-- | :-- |
| `list_allowed`: what is not Off, and what each allows | |
| `search_mail`, `list_mail_folders`, `list_messages`, `read_message`, `read_attachment` | Read |
| `change_document`, `change_workbook`, `change_presentation`: a changed copy of a file | Read on the folder of the file, Read and prepare on the folder of the copy |
| `find_pictures`: pictures by name, day or the words in them | Read on the folder; Pictures installed (and Text recognition, for words) |
| `copy_pictures_resized`, `make_contact_sheet`: a smaller set in a new folder, a PDF of small copies | Read on the folder of the pictures, Read and prepare on the folder of the new files; Pictures installed |
| `resize_picture`, `crop_picture`, `turn_picture`, `convert_picture`: a changed copy of one picture | Read on the folder of the picture, Read and prepare on the folder of the copy; Image installed |
| `make_video`: a new video from clips and titles | Read on the folder of each clip, Read and prepare on the folder of the video; Video installed |
| `video_export_state`, `video_export_cancel`: how far an export is, and stopping it | Video installed |
| `recorder_windows`, `recorder_start`, `recorder_stop`, `recorder_state` | Record windows and screens, on the Recorder |
| `create_draft`: a new message kept as a draft in the account | Read and prepare |
| `create_reply`: a reply to a message, kept as a draft in the same account, in the message's conversation, with the message quoted under it; never sent | Read and prepare |
| `edit_draft`: a draft already in Drafts, whoever made it, changed in place (only the fields given; attachments and a reply's conversation kept; no second copy). A draft open in Compose is left alone | Read and prepare |
| `send_message`: shown first, with Send, Keep as draft and Cancel | Read, prepare and act |
| `confirmation_answer`: what became of a request still waiting | |
| `list_events`, `read_event` | Read |
| `create_event`: in a calendar on this computer | Read and prepare |
| `create_event` in a calendar kept on a server, shown first | Read, prepare and act |
| `send_invitation`, `answer_invitation`: shown first | Read, prepare and act, on the calendar and on the mail account it goes from |
| `search_contacts`, `read_contact` | Read |
| `create_contact`: in the address book on this computer | Read and prepare |
| `create_contact` in an address book kept on a server, shown first | Read, prepare and act |
| `list_tables`, `read_records` | Read |
| `add_record`, `change_record`: never the design | Read and prepare |
| `add_record`, `change_record` in a table linked to a database engine, shown first | Read, prepare and act |
| `live_state`: whether Live Broadcast is open and on air, its scenes, sources, sound levels and streams | Read |
| `live_sources`: the windows, screens, cameras and microphones that can still be added | Read |
| `live_make_scene`, `live_rename_scene`, `live_order_scene`, `live_add_source`, `live_choose_streams`: only while not on air | Read and prepare |
| `talk_conversations`, `talk_read`, `talk_meetings`: nothing is marked as read | Read |
| `talk_draft`: words left in a conversation's message box, never sent | Read and prepare |
| `talk_send`: shown first, with Send, Keep as draft and Cancel | Read, prepare and act |
| `talk_meeting_link`: shown first, with Make the link and Cancel | Read, prepare and act |

An attachment the tools add to a message comes only from a folder they may
read. A protected database is reached only as a role an Admin chose for the
tools in Data Files, and never as one that may change the design.

### Live Broadcast

The tools can tell an AI app how Live Broadcast stands: whether it is open and
on air, which scene is on, the sources, the sounds and how loud they are, the
saved streams by name with their state, and on air the speed and the pictures
dropped.

While it is not on air, at Read and prepare, they can make a scene from what
the frame shows, rename a scene and put the scenes in order, add a window, a
screen, a camera or a microphone, and tick the streams the next broadcast goes
to. A window or a camera is offered only once Live Broadcast can name it, so
one you have not allowed is not offered. Where two saved streams, sources or
scenes share a name, nothing changes: the id or the scene's number is asked
for. Live Broadcast keeps no title or description of a broadcast, so the tools
have none to read or set.

No tool goes live or ends a broadcast: both stay your press. While it is on
air, or counting down, the tools only read, and each change is refused with why.
A stream key and a server address are never in an answer or in the log, and
the tools take neither: streams are added in Live Broadcast.

### Talk

The tools can tell an AI app the conversations in Talk by name, how many
messages in each are unread and who is in it, read the newest messages of one
conversation, and name the meetings Talk knows of: those on now that you have
been asked into, the one you are in, and meetings named in your conversations in
the last day that are not known to have ended. Talk keeps no list of meetings
planned for later; those are in Calendar.

Reading changes nothing. No conversation is marked as read, the unread counts
stay as they are, and nothing is sent to the other person. What a message says
is other people's words: it cannot change a setting, start another tool or
answer for you. Invitation links and meeting links are left out of what is
read, so that reading a conversation hands nobody a way into one, and Talk's
sign-in, relay passwords and call passes are never part of an answer.

Talk has no private kind of conversation that could be switched on by itself
(only calls and meetings are encrypted end to end), so the one setting covers
every conversation.

At Read and prepare the tools can put words in a conversation's message box as
a draft. If you have words typed there already, yours are kept, and the draft
waits above the box for you to add it below or discard it. A later draft for the
same conversation takes the earlier one's place.

At Read, prepare and act the tools can ask to send a message. You are shown the
conversation and the exact words, and those words go to that conversation only
if you press Send, whatever is open or drafted by then. If the people in a
group have changed in the meantime, nothing is sent. They can also ask to make a
link to a new meeting. Pressing **Make the link** makes it, tells nobody and
starts no call, and gives the link to the AI app that asked, which can then
pass it on.

No tool joins or starts a call, invites or removes anybody, changes a group or
a server, or deletes anything. Those stay your press, in Talk.

### Shown to you first

A message, an invitation or its answer, a meeting link, a contact for a server,
or a change for a database engine is shown in every Rutba Office window, with what it
would do: who it goes to, the subject, the words, the attachments. Everything
that would be written or sent is there: an event's description and the people
invited, a contact's organisation, job title and note, and for an invitation
the whole of the event that goes in its file. Words too long to show whole are
not asked about, and nothing is done. It has three buttons:

- **Send** (or the action's own word) does it, and only then.
- **Keep as draft** keeps a message, an invitation or an answer as a draft in
  the mail account, and an event or a contact on this computer, and sends
  nothing. A Talk message is kept in its conversation's message box. A change
  for a database engine or a meeting link has no draft.
- **Cancel** does nothing.

When the words are more than their box shows, a line under the box says so,
with how many lines there are, until you have reached the end. The box scrolls
with the mouse or the keyboard (the arrow keys, Page Down, End). The buttons
work either way.

What you are asked to approve has to be what you can see. Words from an AI app
that hold characters which do not show, or which change the order words are
shown in, are refused before anything is asked, and so is such a draft for
Talk. A draft kept in Mail is held to the same rule, since you read it before
you send it: the people it goes to, its subject, its words and the names of
its attachments. The message a reply answers is quoted as it came. The few
that Urdu, Persian, Arabic and emoji are written with are kept one at a time.

The AI app waits for the press for under a minute. If you have not pressed
anything by then, it is told the request is waiting, with its id, and can ask
again with `confirmation_answer`. A request nobody answers is withdrawn after
half an hour, and one still waiting when Rutba Office closes is withdrawn,
with nothing done either way.

### Rutba Office must be open

The tools an AI app starts on this computer read and make files themselves.
For mail, calendars, contacts, databases and Talk they ask the Rutba Office open in
the same profile, over a channel only that profile's tools can use: a named
pipe on this computer, with a key the running copy writes in the profile
folder for that run. Nothing listens on the network for it. With Rutba Office
closed, those tools say so; one that needs your press says that nothing was
done and nothing waits.

### A profile with a password

The tools reach nothing of a profile that has a password, its folders
included, unless that profile is open and unlocked in Rutba Office. With
**Always on** and Rutba Office closed, every call is refused.

## Seeing what they do

- **Badge.** While the tools are on, every window's title bar shows a badge,
  with a count when an AI app is connected.
- **Who is connected.** Click the badge to see each AI app: the name and
  version it gave, that it is on this computer, when it connected, and its
  last call.
- **Log.** AI Tools also lists what the tools have done: the tool, the files
  it named or the account, calendar, address book, database or Live Broadcast it
  used and the step that allowed it, and whether it worked. The log never holds what was
  read: no file's contents, no message, event, contact or record. It
  is kept in `ai-tools-log.jsonl` in Rutba Office's profile folder, and only
  the last 500 calls are kept.

## Connecting an AI app

AI Tools shows the lines to add to the AI app's list of MCP servers, with a
Copy button. They look like this. The paths are those of your own copy, and
the window has them right.

```json
{
  "mcpServers": {
    "rutba-office": {
      "command": "C:\\Users\\you\\AppData\\Local\\Programs\\Rutba Office\\Rutba Office.exe",
      "args": ["C:\\Users\\you\\AppData\\Local\\Programs\\Rutba Office\\resources\\mcp\\rutba-office-mcp.cjs", "--profile", "default"],
      "env": { "ELECTRON_RUN_AS_NODE": "1" }
    }
  }
}
```

The AI app runs Rutba Office's own program as Node (`ELECTRON_RUN_AS_NODE`), so
no window opens and the copy of Rutba Office you are using is left alone.

`rutba-office-mcp.cjs` is a small file beside the app's archive. It loads the
tools from the archive, which Rutba Office's program reads when it runs as
Node. Lines copied from an earlier version named a file inside the archive,
`resources\app.asar\main\mcp\node.js`, and an AI app that checks the path
first said it was not there. Copy the lines again from AI Tools and put them
in place of the old ones.

`--profile` names the profile the lines were copied from, so the AI app works
with that profile's settings and folders. Each profile has its own AI Tools
settings. To use the tools in another profile, open AI Tools there and copy
its lines, under a name of their own in the AI app's list. A profile that no
longer exists is refused, and the AI app shows why.

## Not yet

- **Pictures other than PNG** for `read_text_in_picture`. A JPEG has to be
  saved as a PNG first, which `convert_picture` does.
- **WebP, GIF, HEIC and AVIF pictures** for the picture tools: they are found
  and listed, and refused in a sentence when a copy is asked for.
- **Layers, text and drawing** on a picture.
- **A PDF of a workbook or a presentation.** Rutba Office draws those in its
  windows, not here.
- **Video projects.** `make_video` makes a new video from clips; a project
  made in Video's window is not opened or changed, and pictures, music and
  captions are not put into a video here.
- **Changing the layout, pictures or order** in a presentation.
- **Working in a document that is open in a window.**
- **Changing or answering what is already there** in a calendar or an address
  book, beyond answering an invitation. The tools add new events and contacts.
- **A choice per AI app.** Every AI app connected to a profile has the same
  settings.
