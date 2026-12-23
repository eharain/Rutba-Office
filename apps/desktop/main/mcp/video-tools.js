// The video tools: make a new video from clips in order, each with a start
// and an end, and plain title cards between them; say how a long export is
// getting on; and stop it.
//
// No picture or sound is worked here. The tools ask Video's service, which
// the core hands over when Video is installed (make-tools.js): this file
// imports none of Video's code, and says plainly when the app is not there.
// What is done here is what is AI Tools' own to decide: which folders a clip
// may be read from, where the new video may be made, that nothing is written
// over, that nothing in a Locker folder is used (access.js), and that a
// title holds no character that does not show (unseen.js).

import path from 'node:path';
import { resolveIn } from './access.js';
import { refuseUnseen } from './unseen.js';

const text = (t) => ({ content: [{ type: 'text', text: String(t) }] });
const refusal = (t) => ({ content: [{ type: 'text', text: String(t) }], isError: true });

const NO_VIDEO = 'Video is not installed on this computer. Add it in Rutba Office with Add or remove apps.';
const SLOW = 'This computer has no fast encoder, so the video is recorded as it plays: the export takes about as long as the video lasts';

const megabytes = (n) => (n >= 1024 ** 3 ? `${(n / 1024 ** 3).toFixed(1)} GB` : n >= 1024 ** 2 ? `${(n / 1024 ** 2).toFixed(1)} MB` : `${Math.max(1, Math.round(n / 1024))} KB`);
function lengthWords(seconds) {
  const s = Math.max(0, Math.round(Number(seconds) || 0));
  if (s < 60) return `${s < 10 ? Math.round((Number(seconds) || 0) * 10) / 10 : s} s`;
  if (s < 3600) return `${Math.floor(s / 60)} min${s % 60 ? ` ${s % 60} s` : ''}`;
  return `${Math.floor(s / 3600)} h${Math.floor((s % 3600) / 60) ? ` ${Math.floor((s % 3600) / 60)} min` : ''}`;
}
const holds = (v) => `${v.clips} ${v.clips === 1 ? 'clip' : 'clips'}${v.titles ? ` and ${v.titles} ${v.titles === 1 ? 'title' : 'titles'}` : ''}`;
const STEPS = { starting: 'starting', project: 'reading the clips', frames: 'drawing the pictures', sound: 'mixing the sound', placing: 'putting the video in its folder' };

/** What an export has come to, in words. `asked`: what the caller wanted to know ('start', 'state' or 'cancel'). */
export function exportWords(v, asked = 'state') {
  if (!v || v.state === 'none') return 'No video is being exported, and none has been since Rutba Office (or this connection) started.';
  if (v.state === 'elsewhere') return `A video is being exported${v.name ? ` (${v.name})` : ''}, started from another connection to the AI tools. How far it is can be asked there, and it can be stopped there; it also stops when that app closes.`;
  const name = path.basename(v.to);
  if (v.state === 'running') {
    const slow = v.format && !v.format.fast;
    const other = v.format && path.basename(v.asked) !== name ? ` It will be written as ${name}, since this computer writes ${v.format.ext.toUpperCase()} here, not MP4.` : '';
    const pace = slow ? ` ${SLOW} (about ${lengthWords(v.seconds)}).` : v.format ? '' : ' Whether this computer has a fast encoder is not known yet: video_export_state says once it is.';
    const far = `${Math.round(v.done * 100)}% done, ${STEPS[v.step] || v.step}`;
    if (asked === 'start') return `Started the export of ${v.asked}: ${holds(v)}, ${lengthWords(v.seconds)} long.${pace}${other} Nothing is in the folder until the video is whole. Ask video_export_state how far it is; video_export_cancel stops it.`;
    return `Exporting ${v.to}: ${far}, ${lengthWords(v.took)} so far.${pace}${other} Nothing is in the folder until the video is whole.`;
  }
  if (v.state === 'done') {
    const gone = v.missing ? ` ${v.missing} of its clips could not be read and are left out.` : '';
    const named = v.to !== v.asked ? ` It was asked for as ${path.basename(v.asked)}; it has this name because ${path.extname(v.to) !== path.extname(v.asked) ? 'this computer writes that format here' : 'a file of that name appeared meanwhile, and the AI tools never overwrite a file'}.` : '';
    return `Made ${v.to}: ${holds(v)}, ${lengthWords(v.seconds)} long, ${megabytes(v.bytes || 0)}, in ${lengthWords(v.took)}.${named}${gone}`;
  }
  if (v.state === 'cancelled') return `The export of ${v.asked} was stopped${asked === 'cancel' ? '' : ` (${v.reason || 'cancelled'})`}. Nothing was put in the folder, and nothing is left running.`;
  return `The export of ${v.asked} failed: ${v.reason || 'the video could not be made.'} Nothing was put in the folder.`;
}

/**
 * The handlers, as tools.js calls them: `(args, folders, made)`, where
 * `folders` are the ones that may be read and `made(path, endings)` gives the
 * full path of a new file where the tools may write, refusing a file that is
 * already there.
 *
 * @param {{ video: () => Promise<object|null>, dataDir?: string|null }} deps
 */
export function videoHandlers({ video, dataDir = null }) {
  return {
    make_video: async (args, folders, made) => {
      const svc = await video();
      if (!svc) return refusal(NO_VIDEO);
      const list = Array.isArray(args?.items) ? args.items : [];
      if (!list.length) return refusal('Name at least one clip or title, in the order they are shown.');
      const items = list.map((item, i) => {
        if (item && typeof item.path === 'string' && item.path) {
          if (item.title !== undefined) throw new Error(`Item ${i + 1} is both a clip and a title: give a path or a title, not both.`);
          return { file: resolveIn(folders, item.path), from: item.from, to: item.to };
        }
        if (item && typeof item.title === 'string') {
          refuseUnseen(item.title);
          return { title: item.title, seconds: item.seconds };
        }
        throw new Error(`Item ${i + 1} is neither a clip (a "path") nor a title (a "title").`);
      });
      // What would be made, read and checked, before a place is asked for: a clip that is wrong is said first.
      const { known } = svc.plan({ items, shape: args.shape || 'landscape', quality: args.quality || 'high', fit: args.fit || 'fill' });
      const to = made(args.to, ['.mp4']);
      const v = await svc.start({ items, to, shape: args.shape || 'landscape', quality: args.quality || 'high', fit: args.fit || 'fill', dataDir, known });
      if (v.state === 'failed' || v.state === 'cancelled') return refusal(exportWords(v, 'start'));
      return text(exportWords(v, 'start'));
    },

    video_export_state: async () => {
      const svc = await video();
      if (!svc) return refusal(NO_VIDEO);
      const v = svc.state({ dataDir });
      return v.state === 'failed' ? refusal(exportWords(v)) : text(exportWords(v));
    },

    video_export_cancel: async () => {
      const svc = await video();
      if (!svc) return refusal(NO_VIDEO);
      const v = await svc.cancel({ dataDir });
      if (v.state === 'none') return text(v.last ? `No video is being exported now. The last one: ${exportWords(v.last)}` : 'No video is being exported, so there is nothing to stop.');
      if (v.state === 'elsewhere') return refusal(exportWords(v));
      return text(exportWords(v, 'cancel'));
    },
  };
}
