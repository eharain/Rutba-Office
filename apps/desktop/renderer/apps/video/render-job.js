// A render run's job, done in Video's hidden window (S15, S27, S33, S39):
// the project read, then the film, the stills and the cover it asks for,
// each made as Export makes it, and the lines it asks to be spoken, each a
// wav as Video's Spoken lines make them. Nothing is shown and nothing is asked: the
// window says how it goes one JSON line at a time on its console, which the
// main process passes on to whoever started the run (main/render-run.js),
// and ends with a line { event: 'end', code, exit, step, reason }.
//
// The job is checked by the main process before the window opens, with
// every path whole (docs/VIDEO-COMMAND-LINE.md).

import { normaliseProject, projectMedia, projectDuration } from '@rutba/studio/project';
import { readRvid } from '@rutba/studio/rvid';
import { settleTakes } from '@rutba/studio/recorder';
import { isIntro, composeIntro } from '@rutba/studio/intro';
import { focusAll } from '@rutba/studio/reshape';
import { exportProject, exportFormat, renderStills, writeBesideFilm } from './export.js';
import { wavBytes } from '@rutba/studio/effects';
import { makeLine } from '../../spoken/voices.js';
import { needsRuntime } from '../../read-aloud/runtime-note.js';
import { exportEnding, runStep, EXPORT_CODES, stillFiles, coverFile, pickVoice } from './export-steps.js';
import { cutsForJob, exportCuts } from './cuts.js';

export const RENDER_MARK = 'rutba-render ';

/** A line for whoever started the run. */
export function sayLine(o, out = (s) => console.info(s)) {
  out(`${RENDER_MARK}${JSON.stringify(o)}`);
}

const stemOf = (p) => String(p).split(/[\\/]/).pop().replace(/\.[^.]+$/, '');

/** Read the project as the window opens one, its sources loaded. */
async function readProject(shell, media, file) {
  const raw = (await shell.fs.read({ path: file })).bytes;
  const read = await readRvid(raw, { projectPath: file, exists: async (p) => Boolean(await shell.fs.exists({ path: p }).catch(() => false)) });
  let doc = normaliseProject(read.doc);
  const failures = await media.loadProject(projectMedia(doc));
  const missing = [...new Set([...read.missing, ...failures.map((f) => f.url)])];
  if (doc.recording?.unfinished) {
    const lengths = {};
    for (const p of doc.patches) if (p.take && p.type === 'video' && media.videos.get(p.url)?.duration) lengths[p.url] = media.videos.get(p.url).duration;
    for (const p of doc.patches) if (p.take && p.type === 'sound' && !lengths[p.url] && media.sounds.get(p.url)?.duration) lengths[p.url] = media.sounds.get(p.url).duration;
    doc = settleTakes(doc, lengths);
  }
  return { doc, missing };
}

/**
 * Each line spoken with an added voice into a wav of its own (S33): the
 * voice the line names, or the first. The pronunciation list the run was
 * handed is applied where the words reach the voice (main/engine-host.js).
 */
async function speakLines(shell, { lines, dir }, { say, onStep }) {
  // Voices that are added and cannot speak for want of Microsoft's runtime end the job saying so, not as if there were none.
  const voices = shell.speech?.voices ? await shell.speech.voices().catch((err) => { if (needsRuntime(err)) throw err; return []; }) : [];
  // Every voice is checked before the first line is said: a name no voice has ends the run at once.
  const chosen = lines.map((line) => pickVoice(voices, line.voice));
  const sep = /\\/.test(dir) ? '\\' : '/';
  const folder = String(dir).replace(/[\\/]+$/, '');
  for (const [i, line] of lines.entries()) {
    const voice = chosen[i];
    const file = `${folder}${sep}${line.name}.wav`;
    const made = await runStep('speak', async () => {
      const sound = await makeLine(shell, { text: line.text, voice: voice.id, speed: Number(line.speed) > 0 ? Number(line.speed) : 1, language: voice.language || null });
      const bytes = wavBytes(sound.samples, sound.rate);
      await shell.fs.write({ path: file, bytes });
      return { seconds: sound.seconds, bytes: bytes.length, rate: sound.rate };
    }, { onStep, detail: { at: i + 1, of: lines.length } });
    say({ event: 'wrote', kind: 'line', file, voice: voice.id, ...(line.speaker ? { speaker: line.speaker } : {}), seconds: Math.round(made.seconds * 1000) / 1000, bytes: made.bytes, rate: made.rate });
  }
}

/** Do the job. `say` takes each line; answers the ending, also said last. */
export async function runRenderJob({ shell, media, job, say = (o) => sayLine(o) }) {
  let step = null;
  // The cuts that could not be written (S40): the run goes on past them and ends as failed.
  let cutsFailed = null;
  const onStep = (name, detail) => {
    step = name;
    say({ event: 'step', step: name, ...(detail ? { at: detail.at, of: detail.of } : {}) });
  };
  let ending;
  try {
    if (job.export || job.frames || job.cover) {
      onStep('project');
      const read = await readProject(shell, media, job.project);
      const { missing } = read;
      // Where a picture with no focus of its own is cropped round in a frame of another shape (S5).
      const doc = job.focus ? focusAll(read.doc, job.focus) : read.doc;
      if (missing.length) say({ event: 'missing', files: missing });
      const relayout = isIntro(doc) ? (d, aspect) => composeIntro(d, { aspect }) : null;
      const range = job.range ? { in: Number(job.range.from) || 0, out: Number.isFinite(Number(job.range.to)) ? Number(job.range.to) : projectDuration(doc) } : null;
      const preset = job.preset || 'project';
      const quality = job.quality || 'high';
      say({ event: 'project', file: job.project, seconds: projectDuration(doc), clips: doc.patches.length });

      // Several cuts in one Export (S40): each cut beside the film named, with its own size, sound and length.
      const cuts = job.export && job.cuts ? cutsForJob(doc, job.cuts) : null;
      if (job.export) {
        const format = await exportFormat();
        if (!format) throw Object.assign(new Error('This computer has no encoder to write a film with.'), { code: EXPORT_CODES.NO_ENCODER });
        // How the film will be written, before any of it is: a recording (fast: false) takes as long as the film lasts.
        say({ event: 'format', ext: format.ext, fast: Boolean(format.fast), hardware: Boolean(format.hardware) });
        let shown = 0;
        const watch = {
          onStep,
          onProgress: (p) => {
            const now = performance.now();
            if (p < 1 && now - shown < 1000) return;
            shown = now;
            say({ event: 'progress', step: 'frames', done: Math.round(p * 1000) / 1000 });
          },
          onStall: (seconds) => say({ event: 'stall', step, seconds }),
          onSoftware: ({ stalled, decoder, reason }) => say({ event: 'again', on: 'processor', stalled, decoder, reason }),
          // A graphics encoder that stalled after a finished part: a new one, from that part (S30).
          onFromPart: ({ at, reason }) => say({ event: 'again', on: 'part', from: at, reason }),
          onResume: (part) => say(part ? { event: 'resume', from: part.at, of: part.of } : { event: 'again', on: 'start', reason: 'this encoder cannot go on from the part made before' }),
          onAgain: ({ size, limit }) => say({ event: 'again', over: size, limit }),
          onNoPicture: () => say({ event: 'again', reason: 'no picture' }),
        };
        // One film, or each cut in turn; what each wrote is said with the cut it belongs to.
        const writeFilm = async (d, file, { range: r, preset: p, cut = null }) => {
          const out = await exportProject(d, media, shell, file, { format, quality, range: r, preset: p, relayout, ...watch });
          const beside = await writeBesideFilm(d, shell, file, out, { range: r });
          const of = cut ? { cut } : {};
          say({ event: 'wrote', kind: 'film', file, ...of, bytes: out.size, seconds: out.duration, made: Math.round(out.seconds * 10) / 10, hardware: Boolean(out.hardware), ...(out.resumedFrom != null ? { resumedFrom: out.resumedFrom } : {}) });
          if (beside.chapters) say({ event: 'wrote', kind: 'chapters', file: beside.chapters, ...of });
          if (beside.figures) say({ event: 'wrote', kind: 'figures', file: beside.figures, ...of });
          return out;
        };
        if (cuts) {
          const done = await exportCuts(doc, cuts, job.export.to, format.ext, {
            say,
            make: async ({ cut, doc: d, range: r, length, file }) => {
              const out = await writeFilm(d, file, { range: r, preset: cut.preset, cut: cut.name });
              if (job.cover) {
                const [m] = await renderStills(d, media, shell, { stills: [{ at: Math.min(Number(job.cover.at), length), file: coverFile({ cover: job.cover, film: file }), kind: 'jpg' }], quality, range: r, preset: cut.preset, relayout, onStep });
                say({ event: 'wrote', kind: 'cover', cut: cut.name, file: m.file, at: m.at, bytes: m.size, width: m.width, height: m.height });
              }
              return out;
            },
          });
          // A cut that failed is said and the rest go on; the run ends as failed when any did.
          if (done.failed.length) cutsFailed = done.failed;
        } else {
          await writeFilm(doc, job.export.to, { range, preset });
        }
      }

      const stills = [];
      if (job.frames) stills.push(...stillFiles({ times: job.frames.times, dir: job.frames.dir, name: job.frames.name || stemOf(job.project), kind: job.frames.kind }).map((s) => ({ ...s, what: 'frame' })));
      if (job.cover && !cuts) {
        const file = coverFile({ cover: job.cover, film: job.export?.to, project: job.project });
        stills.push({ at: Number(job.cover.at), file, kind: /\.png$/i.test(file) ? 'png' : 'jpg', what: 'cover' });
      }
      if (stills.length) {
        const made = await renderStills(doc, media, shell, { stills, quality, range, preset, relayout, onStep });
        for (const [i, m] of made.entries()) say({ event: 'wrote', kind: stills[i].what, file: m.file, at: m.at, bytes: m.size, width: m.width, height: m.height });
      }
    }
    if (job.speak) await speakLines(shell, job.speak, { say, onStep });
    if (cutsFailed) {
      const first = cutsFailed[0];
      throw Object.assign(first.error instanceof Error ? first.error : new Error(first.reason), {
        message: `${cutsFailed.length} of the cuts could not be written: ${cutsFailed.map((f) => `${f.cut} (${f.reason})`).join('; ')}`,
      });
    }
    ending = exportEnding(null, step);
  } catch (err) {
    ending = exportEnding(err, step);
  }
  say({ event: 'end', ...ending });
  return ending;
}
