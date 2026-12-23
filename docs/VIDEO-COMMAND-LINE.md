# Video from the command line

Rutba Video can make a film, stills, a cover picture and spoken lines from a
script, with no window on the screen and no sound from the speakers. It is
one command:

```
node tools/video-render.mjs <project.rvid> [what to make] [options]
```

Run it from the Office source tree (after `node build/bundle.js` in
`apps/desktop`), or point it at a built copy with `--office "<Rutba Office.exe>"`.
`node tools/video-render.mjs --help` prints the options.

## What it makes

| Option | What is written |
|---|---|
| `--export film.mp4` | The film, as Export makes it. Beside it: `film.figures.json` (below) and, when the project has markers, `film.chapters.txt`. |
| `--frames 0,12.5,60 --out-dir stills` | One still per time, in seconds: `stills/<project>-00012.500.png`. `--format jpg` for JPEG. |
| `--cover 4` | A cover picture from the film at 4 seconds, beside the film: `film.cover.jpg`. `--cover-to thumb.png` names it (and needs no `--export`). |
| `--speak lines.json --out-dir voice` | Each line spoken to a wav of its own. No project is needed. A plain-text script (`script.txt`) is taken too. See "Spoken lines". |

Several can go in one run: `--export film.mp4 --cover 4 --frames 10,20 --out-dir stills`.

### Several cuts in one Export

`--cuts` with `--export` writes several films from the project at once, as
Export's "Several cuts in one Export" does, from the same list:

- `--cuts project`: the cuts the project keeps (set in Export's Several
  cuts and saved with it), or the usual ones when it keeps none.
- `--cuts usual`: the usual cuts, whatever the project keeps: silent; with
  each voice (or with its sound, when it has no voice tracks); tall; and a
  short first minute, tall.
- `--cuts "Silent,Tall"`: some of those, by name, in that order. A name
  the list does not have is bad input (2), and the message gives the names
  it has.

Each cut is written beside the film named, as `film (Silent).mp4`,
`film (Tall).mp4`, with its own chapters and figures, and with `--cover`
its own cover (`film (Tall).cover.jpg`, at that time or at the cut's end
when it is shorter). Each cut has its own destination, sound and length,
so `--preset`, `--from` and `--to` are not given with `--cuts`. Before
each cut the run says `{"event":"cut","name":"Tall","at":3,"of":4,...}`,
and each `wrote` line names its `cut`. A cut that fails is said as
`{"event":"failed","cut":"Urdu","reason":"..."}` and the rest go on; the
run then ends as failed (1), its reason naming each cut that failed.

    node tools/video-render.mjs launch.rvid --export out\launch.mp4 --cuts project --cover 4

The tall 9:16 version of a wide project is `--preset vertical`: the project is laid out again for the tall frame, not letterboxed. Pictures that fill the frame are cropped round their focus point; boxes and titles grow and keep to their edges; titles and captions are wrapped into lines that fit, and a long caption becomes several short ones in a row of no more than seven words a line. With `--from` and `--to` it is a tall clip of that stretch: `node tools/video-render.mjs wide.rvid --export tall.mp4 --preset vertical --from 12 --to 40 --focus 0.7`.

Other options:

- `--preset project|youtube|compact|small|social-wide|social-square|vertical|email`: the destination, as on the Export box's cards. `project` (the default) is the project's own frame.
- `--focus <x[,y]>`: where a picture that fills the frame is cropped round when the preset's frame has another shape: across, then down (the middle when left out), each 0 to 1 or a percent, as `0.8` or `80%,30%`. A clip's own focus, set in Video's Properties, wins; so does one taken from a recording's clicks.
- `--quality high|medium|low`: for the project's own frame (default `high`).
- `--from <s> --to <s>`: only that stretch of the project.
- `--voice <id or name>`, `--speaker <Name=voice>`, `--pronunciations <file>`: for `--speak` (see "Spoken lines").
- `--quiet-limit <s>`: end the run as stalled when Office says nothing this long (default 360).
- `--verbose`: pass Office's own messages on, on the error stream.

Every path may be relative. It is taken from the folder the command is run
in, so `--export out\film.mp4` writes into `out` under the current folder,
which is made if it is not there.

## What it says

Standard output carries one JSON object per line, and nothing else:

```
{"event":"start","pid":4120,"job":"..."}
{"event":"step","step":"project"}
{"event":"project","file":"D:\\films\\intro.rvid","seconds":62,"clips":14}
{"event":"step","step":"sources","at":1,"of":3}
{"event":"step","step":"mix"}
{"event":"step","step":"encoder"}
{"event":"step","step":"frames"}
{"event":"progress","step":"frames","done":0.42}
{"event":"stall","step":"frames","seconds":4}
{"event":"step","step":"keep"}
{"event":"wrote","kind":"film","file":"D:\\films\\intro.mp4","bytes":18342211,"seconds":62,"made":21.4,"hardware":true}
{"event":"wrote","kind":"figures","file":"D:\\films\\intro.figures.json"}
{"event":"wrote","kind":"cover","file":"D:\\films\\intro.cover.jpg","at":4,"bytes":88120,"width":1920,"height":1080}
{"event":"end","code":"DONE","exit":0,"step":"keep","reason":null}
```

The steps, in order: `project` (reading it), `images`, `sources` (each video
read, `at` of `of`), `sound` (each sound read), `mix`, `encoder` (asking the
machine for an encoder), `sound-encode`, `file`, `frames` (the film itself,
with `progress`), `finish`, `keep` (moving the film into place), then
`still` for stills and the cover, and `speak` for spoken lines.

Other events: `format` (how the film will be written, said before any of it
is: its ending as `ext`, and `fast` false when this computer has no fast
encoder and the film is recorded as it plays, which takes as long as the
film lasts), `missing` (sources the project names that are not there),
`again` (the film is being made again: on the processor after the graphics
encoder stalled, `"on":"part"` with a new graphics encoder from the last
finished part, or lower to fit a size), `resume` (going on from a finished
part, `from` seconds into the film), and `box` (a message Office would have
shown in a box; none is shown).

A film is made in parts of ten seconds. When the graphics encoder stalls
after a part is finished, the run goes on from the end of that part with a
new encoder and does not start the film again; only when that stalls too is
the processor's encoder tried, which starts from the beginning, since it
writes another stream. The film's `wrote` line then gives `resumedFrom`.
Each run is a new Office, so a run that was stopped starts again: the parts
are kept only while that Office runs, as in the window.

Every step before the first frame has a deadline, so a run never waits for
ever at "Starting the encoder": a step past its deadline ends the run as
stalled, naming the step.

The last line is always `end`, and the command's exit code is its `exit`:

| Exit | Code | Meaning |
|---|---|---|
| 0 | `DONE` | Everything asked for was written. |
| 1 | `FAILED` | Something went wrong; `reason` says what. |
| 2 | `BAD_INPUT` | The command, the project or a path could not be used. Nothing was started. |
| 3 | `STALLED` | A step stopped answering; `step` names it and `reason` says for how long. |
| 4 | `NO_ENCODER` | This computer has no encoder Office can write a film with. |
| 5 | `NO_PICTURE` | The film came out with sound and no picture, twice. |
| 6 | `CANCELLED` | The run was stopped (Ctrl+C), or the program that started it has gone. |

## The figures file

`film.figures.json`, written beside every film Export makes (from the window too):

```json
{
  "film": "intro.mp4",
  "seconds": 62,
  "bytes": 18342211,
  "width": 1920,
  "height": 1080,
  "fps": 30,
  "video": "avc1.640028",
  "hardware": true,
  "audio": { "codec": "mp4a.40.2", "seconds": 62, "peakDb": -1.2, "rmsDb": -18.4 }
}
```

`peakDb` and `rmsDb` are the mixed sound's peak and average (root mean
square) level in decibels below full scale: 0 at the peak means the sound
clipped, and `null` means it is silent. `audio` is `null` for a film with no
sound. `hardware` is `null` for a film recorded in real time (a computer with
no encoder of Office's own).

## Spoken lines

`lines.json` is a list of lines, each with its text and, if it is not the
default, a voice:

```json
[
  { "text": "Welcome to Rutba Office.", "voice": "en-GB-female-1" },
  { "text": "Open the Video app.", "name": "step-02" },
  "A line can be just its words."
]
```

Or `{ "voice": "...", "lines": [ ... ] }` for one voice for all of them.
`--voice <id or name>` gives the voice for lines that name none; with
neither, the first voice added is used. A voice is named by its id or its
name, in any case; a name no voice has ends the run at once (exit 2) with
the voices there are. A line may give a `speed` from 0.75 to 2.

### A script with speakers

The lines may instead be a script in plain text, a line a line. A line that
starts with a name and a colon is that speaker's, and so are the lines after
it until another name comes:

```text
Narrator: Rutba Office opens on the till.
Amira: Welcome. Here is the till.
Ring up the first sale.
Bilal: Thanks, Amira.
```

Give each speaker a voice with `--speaker`, once for each:

```
node tools/video-render.mjs --speak script.txt --out-dir voice --speaker Amira=Zira --speaker Bilal=David --voice Hazel
```

A name is one to three words and is matched in any case; a line such as
"Step 2: open the menu" is words, not a speaker. A speaker given no voice,
and a line before any name, is read in the `--voice` voice. A JSON list may
name speakers too: a line's `speaker`, and `"speakers": { "Amira": "Zira" }`
beside `lines`, with `--speaker` winning over the file.

Each line is written to `<out-dir>/<name>.wav`, `name` being `line-001`,
`line-002` and so on unless the line gives one, and said as a
`{"event":"wrote","kind":"line","file":"...","voice":"...","seconds":2.4}` line,
with `"speaker":"..."` when a speaker says it.

The voices are the ones added in Voices and languages. A built copy finds
them where it always does; the source tree finds them in the folder named
by `RUTBA_ADDONS_DIR`.

The pronunciation list: the run's profile is new, so it has none of its
own. Export the list from Voices and languages (Pronunciation, Export) and
hand it in with `--pronunciations words.txt`. The voices then say each word
on it as Office does when it reads aloud. A JSON list of
`{ "word": "...", "say": "...", "matchCase": true }` is taken too.

## Two at once

Each run starts Office in a profile folder of its own, made for the run and
removed after it, so two runs (or ten) can go side by side, and beside the
Office someone is using. Office takes no other lock.

What can still hold one back is the graphics card: some cards encode only a
few films at once in hardware. A run that finds the hardware encoder busy or
stalled says so (`again`, `"on":"processor"`) and makes the film on the
processor instead, which is slower but finishes.
