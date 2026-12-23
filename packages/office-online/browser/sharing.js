// Who has a file or folder, the links that invite somebody to it, and what an
// invited person sees. Nobody is looked up: a person is here once they have
// signed in and said yes to a link.

import { t } from '@rutba/office-ui/messages';
import { messageDialog } from './dialogs.js';
import { dialog, h, when } from './dom.js';
import { askJson } from './line.js';

const post = (at, json) => askJson(`api/${at}`, { json });
const mays = (may, onChange, label) => {
  const select = h('select', { 'aria-label': label, onChange },
    h('option', { value: 'view' }, t('common.can-view')), h('option', { value: 'edit' }, t('common.can-edit')));
  select.value = may;
  return select;
};

/** The sharing of one thing of this person's own. */
export async function sharing(f) {
  const people = h('div', { class: 'on-list on-who' });
  const links = h('div', { class: 'on-list on-links' });
  const said = h('p', { class: 'on-said', role: 'alert' });
  const link = h('input', { type: 'text', readOnly: true, 'aria-label': t('talk.invite.invitation-link'), onFocus: () => link.select() });
  const made = h('div', { class: 'on-link-made', hidden: true }, link, h('button', { type: 'button', class: 'on-button', onClick: async () => {
    link.select();
    let done = true;
    try { await navigator.clipboard.writeText(link.value); } catch { done = document.execCommand('copy'); }
    said.textContent = done ? t('mail.link-copied') : t('common.copy-did-not');
  } }, t('common.copy-the-link')));
  const how = mays('view', null, t('common.link-lets-somebody'));
  const days = h('select', { 'aria-label': t('common.how-long-link') },
    h('option', { value: '1' }, t('common.good-day')), h('option', { value: '7' }, t('common.good-week')), h('option', { value: '30' }, t('common.good-30-days')));
  days.value = '7';

  const act = async (at, json) => {
    said.textContent = '';
    try {
      const now = await post(at, { id: f.id, ...json });
      show(now);
      return now;
    } catch (err) {
      said.textContent = err.message;
      // What is shown is what the server has, also after a refusal.
      askJson(`api/sharing?id=${encodeURIComponent(f.id)}`).then(show, () => {});
      return null;
    }
  };
  const show = (now) => {
    people.replaceChildren(...now.people.map((p) => h('div', { class: 'on-row', 'data-person': p.id },
      h('span', { class: 'on-name' }, p.name || t('common.somebody')),
      p.from
        ? h('span', { class: 'on-dim' }, `${p.may === 'edit' ? t('common.can-edit') : t('common.can-view')}, ${t('common.folder-name', { name: p.from.name })}`)
        : [mays(p.may, (e) => act('share', { with: p.id, may: e.target.value }), t('common.name-may-do', { name: p.name })),
          h('button', { type: 'button', class: 'on-link', onClick: () => act('unshare', { with: p.id }) }, t('talk.stop-sharing'))])));
    if (!now.people.length) people.append(h('p', { class: 'on-dim' }, t('common.nobody-else')));
    links.replaceChildren(...now.links.map((l) => h('div', { class: 'on-row', 'data-link': l.id },
      h('span', { class: 'on-name' }, l.may === 'edit' ? t('common.link-to-edit') : t('common.link-to-view')),
      h('span', { class: 'on-dim' }, t('common.good-until-date', { date: when(l.until) })),
      h('button', { type: 'button', class: 'on-link', onClick: () => act('withdraw', { link: l.id }).then((ok) => { if (ok && made.dataset.id === l.id) made.hidden = true; }) }, t('talk.invite.withdraw')))));
    links.hidden = !now.links.length;
  };

  try { show(await askJson(`api/sharing?id=${encodeURIComponent(f.id)}`)); } catch (err) { return void await messageDialog({ message: err.message, buttons: [t('common.close')] }); }
  await dialog({
    title: t('common.share-name', { name: f.name }),
    className: 'open',
    body: (done) => [
      people,
      h('div', { class: 'on-invite' }, how, days, h('button', { type: 'button', class: 'on-button', onClick: async () => {
        const now = await act('invite', { may: how.value, days: Number(days.value) });
        if (!now) return;
        link.value = now.link;
        made.dataset.id = now.id;
        made.hidden = false;
        link.focus();
      } }, t('talk.invite.make-a-link'))),
      h('p', { class: 'on-dim' }, t('common.send-link-one')),
      made, links, said,
      h('div', { class: 'on-foot' }, h('span', { class: 'on-gap' }), h('button', { type: 'button', class: 'on-button primary', onClick: () => done(null) }, t('common.close'))),
    ],
  });
}

/** Something shared with this person, given up by them. Answers whether it was. */
export async function leaving(f) {
  const { response } = await messageDialog({ message: t('common.leave-name', { name: f.name }), detail: t('common.not-see-any'), buttons: [t('talk.meeting.leave'), t('common.cancel')], defaultId: 1, cancelId: 1 });
  if (response !== 0) return false;
  await post('leave', { id: f.id });
  return true;
}

/** An invitation somebody opened. Answers what they now have, or null. */
export async function invitation(secret) {
  let to;
  try {
    to = await post('invitation', { secret });
    // They have it already: there is nothing to say yes to.
    if (to.id) return to;
    const who = to.owner || t('common.somebody');
    const { response } = await messageDialog({
      message: to.may === 'edit' ? t('common.invites-edit-name', { who, name: to.name }) : t('common.invites-view-name', { who, name: to.name }),
      detail: t('common.accept-sees-name', { who }), buttons: [t('common.accept'), t('common.not-now')], defaultId: 0, cancelId: 1,
    });
    return response === 0 ? await post('accept', { secret }) : null;
  } catch (err) {
    await messageDialog({ message: err.message, buttons: [t('common.close')] });
    return null;
  }
}
