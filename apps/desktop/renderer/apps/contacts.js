// Rutba Contacts.
//
// An address book that lives on this computer: every card the person keeps,
// searchable as they type, editable in place, brought in from the .vcf and
// .csv files every other program exports and written back out the same way.
// Mail asks it to complete an address, and can hand it a sender to keep.
//
// A .vcf opened from disk is shown, not kept: its cards appear with an offer
// to add them, and nothing changes until the person says so.

import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  Ribbon, Group, Button, Separator, Icon, Spacer, Chip, Empty, Panel, Content, Search, Field, Input, Select, Dialog,
  useToast, useCommands, menuItems, useMenu, t, tn,
} from '@rutba/office-ui';
import { AppFrame, useAppMenu, pickOpen, pickSave, useFileDrop } from '../shell.js';
import { AccountsDialog } from '../dav-accounts.js';
import { canInviteToTalk, talkableCard, inviteCardToTalk } from './calendar-talk.js';
import { PrintDialog, pageWords } from '../print.js';
import { contactPrintHtml, contactListPrintHtml } from './contacts-print.js';

const EMPTY_CONTACT = () => ({
  id: null,
  name: { full: '', given: '', family: '', middle: '', prefix: '', suffix: '' },
  nickname: '', org: '', department: '', title: '', role: '',
  emails: [{ value: '', type: 'work', pref: true, label: null }],
  phones: [{ value: '', type: 'mobile', pref: true, label: null }],
  addresses: [],
  birthday: '', note: '', urls: [], categories: [], kind: 'individual', extra: [],
});

/** A room or a resource: booked by inviting its mailbox, with how many it seats, where it is and what it has. */
const EMPTY_ROOM = (kind = 'room') => ({
  ...EMPTY_CONTACT(),
  kind,
  emails: [{ value: '', type: 'work', pref: true, label: null }],
  phones: [],
  room: { capacity: null, where: '', equipment: [] },
});
const bookable = (c) => c?.kind === 'room' || c?.kind === 'resource';
const KIND_NAMES = { individual: t('common.person'), room: t('common.room'), resource: t('common.resource') };
/** A room's line under its name: "Room, 12 seats, Floor 2". */
const roomLine = (c) => [c.kind === 'room' ? t('common.room') : t('common.resource'), c.room?.capacity ? tn(c.room.capacity, 'common.count-seat') : null, c.room?.where || null].filter(Boolean).join(', ');

const TYPES = { email: ['work', 'home', 'other'], phone: ['mobile', 'work', 'home', 'fax', 'other'], address: ['work', 'home', 'other'] };
const TYPE_NAMES = { work: t('contacts.work'), home: t('contacts.home'), other: t('contacts.other'), mobile: t('contacts.mobile'), fax: t('contacts.fax') };

const initialsOf = (c) => {
  const n = c.name || {};
  const parts = [n.given, n.family].filter(Boolean);
  const source = parts.length ? parts : String(c.display || n.full || c.org || '').split(/\s+/);
  return source.slice(0, 2).map((s) => (s[0] || '').toUpperCase()).join('') || '?';
};

/** The letter a card sorts under. */
const letterOf = (c) => {
  const ch = String(c.display || '').trim()[0] || '#';
  return /[a-z]/i.test(ch) ? ch.toUpperCase() : '#';
};

export default function Contacts({ app, shell, boot }) {
  const toast = useToast();
  // Home → Sync: every account now, and what moved said.
  const [accountsOpen, setAccountsOpen] = useState(false);
  // File, Print: the chosen card or the shown list on paper (contacts-print.js).
  const [printing, setPrinting] = useState(false);
  const syncAll = useCallback(async () => {
    const results = (await shell.dav.sync({})) || [];
    if (!results.length) { setAccountsOpen(true); return; }
    const failed = results.find((r) => r.error);
    if (failed) toast(failed.error, { tone: 'warn', ms: 5500 });
    else toast(t('common.synced-received-sent', { received: results.reduce((n, r) => n + (r.received || 0), 0), sent: results.reduce((n, r) => n + (r.sent || 0), 0) }), { tone: 'good' });
    
  }, [shell, toast]);

  const menu = useMenu();
  const [contacts, setContacts] = useState([]);
  const [query, setQuery] = useState('');
  const [selectedId, setSelectedId] = useState(null);
  const [draft, setDraft] = useState(null);
  const [peek, setPeek] = useState(null);
  const [tab, setTab] = useState('home');
  const [busy, setBusy] = useState(false);
  // A CSV being brought in: checked in a preview first (CsvImport).
  const [csv, setCsv] = useState(null);
  const searchRef = useRef(null);

  const refresh = useCallback(async () => {
    try {
      setContacts(await shell.contacts.list({ query }));
    } catch (err) {
      toast(err.message, { tone: 'bad' });
    }
  }, [shell, query, toast]);

  useEffect(() => {
    refresh();
  }, [refresh]);
  useEffect(() => shell.on('contacts:changed', refresh), [shell, refresh]);

  // A file opened with the window, or dropped on it: shown, and offered.
  const showFile = useCallback(
    async (file) => {
      try {
        const seen = await shell.contacts.peek({ path: file });
        setPeek(seen);
        setSelectedId(seen.contacts[0]?.id || null);
        setDraft(null);
      } catch (err) {
        toast(err.message, { tone: 'bad', ms: 8000 });
      }
    },
    [shell, toast]
  );
  useEffect(() => {
    if (boot.file) showFile(boot.file);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);
  useFileDrop(useCallback((files) => files.forEach((f) => (/\.(vcf|csv|vcard)$/i.test(f) ? showFile(f) : null)), [showFile]));

  const list = peek ? peek.contacts : contacts;
  const selected = useMemo(() => list.find((c) => c.id === selectedId) || null, [list, selectedId]);

  const groups = useMemo(() => {
    const out = [];
    let last = null;
    for (const c of list) {
      const letter = letterOf(c);
      if (letter !== last) {
        out.push({ letter, items: [] });
        last = letter;
      }
      out[out.length - 1].items.push(c);
    }
    return out;
  }, [list]);

  /* ── actions ──────────────────────────────────────────────────────────── */

  const startNew = useCallback(() => {
    setPeek(null);
    setSelectedId(null);
    setDraft(EMPTY_CONTACT());
  }, []);
  const startRoom = useCallback(() => {
    setPeek(null);
    setSelectedId(null);
    setDraft(EMPTY_ROOM('room'));
  }, []);

  const edit = useCallback(() => {
    if (!selected) return;
    setDraft({
      ...selected,
      name: { ...selected.name },
      emails: selected.emails?.length ? selected.emails.map((e) => ({ ...e })) : [{ value: '', type: 'work', pref: true, label: null }],
      phones: selected.phones?.length ? selected.phones.map((p) => ({ ...p })) : [{ value: '', type: 'mobile', pref: true, label: null }],
      addresses: (selected.addresses || []).map((a) => ({ ...a })),
      birthday: selected.birthday || '',
      note: selected.note || '',
      org: selected.org || '',
      title: selected.title || '',
      kind: selected.kind || 'individual',
      room: bookable(selected) ? { capacity: selected.room?.capacity ?? null, where: selected.room?.where || '', equipment: [...(selected.room?.equipment || [])] } : null,
    });
  }, [selected]);

  const saveDraft = useCallback(async () => {
    if (!draft) return;
    const full = draft.name.full.trim() || [draft.name.given, draft.name.family].filter(Boolean).join(' ').trim();
    const emails = draft.emails.filter((e) => e.value.trim());
    if (!full && !emails.length && !draft.org) {
      toast(t('contacts.card-needs-name'), { tone: 'bad' });
      return;
    }
    if (bookable(draft) && !emails.length) {
      toast(t('contacts.room-resource-needs'), { tone: 'bad' });
      return;
    }
    setBusy(true);
    try {
      const contact = {
        ...draft,
        name: full && !draft.name.given && !draft.name.family ? { ...draft.name, full, ...splitTyped(full) } : { ...draft.name, full },
        emails,
        phones: draft.phones.filter((p) => p.value.trim()),
        addresses: draft.addresses.filter((a) => a.street || a.city || a.postcode || a.country),
        birthday: draft.birthday || null,
        note: draft.note || null,
        org: draft.org || null,
        title: draft.title || null,
        kind: draft.kind || 'individual',
        room: bookable(draft) ? { capacity: Number(draft.room?.capacity) > 0 ? Math.round(Number(draft.room.capacity)) : null, where: String(draft.room?.where || '').trim() || null, equipment: (draft.room?.equipment || []).map((s) => s.trim()).filter(Boolean) } : null,
      };
      const saved = await shell.contacts.save({ contact });
      setDraft(null);
      setPeek(null);
      setSelectedId(saved.id);
      await refresh();
      toast(t('contacts.kept-name', { name: saved.display }), { tone: 'good' });
    } catch (err) {
      toast(err.message, { tone: 'bad' });
    } finally {
      setBusy(false);
    }
  }, [draft, shell, refresh, toast]);

  const remove = useCallback(async () => {
    if (!selected || peek) return;
    await shell.contacts.remove({ id: selected.id });
    setSelectedId(null);
    setDraft(null);
    await refresh();
    toast(t('contacts.removed-name', { name: selected.display }));
  }, [selected, peek, shell, refresh, toast]);

  /** What an import did, said: and for a CSV, what it left out. */
  const imported = useCallback(async (r) => {
    setPeek(null);
    await refresh();
    const done = r.same ? t('contacts.added-added-updated-updated', { added: r.added, updated: r.updated, same: r.same }) : t('contacts.added-added-updated', { added: r.added, updated: r.updated });
    const left = leftOut(r.skipped, r.unread);
    toast(left ? `${done} ${left}` : done, { tone: 'good', ms: left ? 9000 : 6000 });
  }, [refresh, toast]);

  const importFile = useCallback(
    async (file = null) => {
      const target = file || (await pickOpen(shell, 'contacts'));
      if (!target) return;
      if (/\.(csv|tsv)$/i.test(target)) { setCsv({ path: target }); return; }
      setBusy(true);
      try {
        await imported(await shell.contacts.importFile({ path: target }));
      } catch (err) {
        toast(err.message, { tone: 'bad', ms: 8000 });
      } finally {
        setBusy(false);
      }
    },
    [shell, imported, toast]
  );

  const exportAll = useCallback(async () => {
    const target = await pickSave(shell, 'contacts', 'contacts.vcf');
    if (!target) return;
    try {
      const r = await shell.contacts.exportFile({ path: target });
      toast(tn(r.count, 'contacts.wrote-count-card', { file: target.split(/[\\/]/).pop() }), { tone: 'good' });
    } catch (err) {
      toast(err.message, { tone: 'bad' });
    }
  }, [shell, toast]);

  const writeTo = useCallback(
    (email) => {
      if (!email) return;
      shell.win.create({ app: 'mail', query: { to: email } });
    },
    [shell]
  );

  // A person, not a room, with an address can be asked into Talk; with no Talk installed there is no button.
  const talkHere = canInviteToTalk(shell);
  const talkable = talkableCard(selected);
  const talkTo = useCallback((c) => inviteCardToTalk(shell, c), [shell]);
  const askToTalk = useCallback(() => talkTo(selected), [talkTo, selected]);

  const appMenu = useAppMenu({ shell, appKey: 'contacts', onNew: startNew, onOpen: () => importFile() });

  const commands = useMemo(
    () => ({
      'contact.new': { label: t('contacts.new-contact'), icon: 'plus', key: 'Mod+N', run: startNew },
      'contact.edit': { label: t('common.edit'), icon: 'textbox', run: edit },
      'contact.delete': { label: t('common.delete'), icon: 'trash', key: 'Delete', run: remove },
      'contact.import': { label: t('common.import-2'), icon: 'import', key: 'Mod+O', run: () => importFile() },
      'contact.export': { label: t('common.export-2'), icon: 'export', run: exportAll },
      // The chosen card or the shown list, on paper (contacts-print.js); not while a card is being written.
      'file.print': { label: t('common.print-2'), icon: 'print', key: 'Mod+P', global: true, when: () => !draft && list.length > 0, run: () => setPrinting(true) },
      'contact.mail': { label: t('contacts.send-mail'), icon: 'send', run: () => writeTo(selected?.emails?.[0]?.value) },
      ...(talkHere ? { 'contact.talk': { label: t('contacts.invite-to-talk'), icon: 'talk', run: askToTalk } } : {}),
      'contact.find': { label: t('common.find'), icon: 'find', key: 'Mod+F', run: () => searchRef.current?.focus() },
    }),
    [startNew, edit, remove, importFile, exportAll, writeTo, selected, talkHere, askToTalk, draft, list]
  );
  useCommands(commands, [selected, draft]);
  // A right-click chooses the card and opens the menu at once: its items run the commands as they are when
  // pressed, for the card right-clicked, not as they were for the card chosen before it.
  const commandsNow = useRef(commands);
  commandsNow.current = commands;
  const menuNow = (ids) => menuItems(commands, ids).map((item, i) => (item === '-' ? item : { ...item, run: () => commandsNow.current[ids[i]]?.run() }));

  const title = peek ? `${peek.name} (${peek.contacts.length})` : tn(contacts.length, 'contacts.count-contact');
  // Why a card's buttons are greyed, said on them: a file's cards are not kept yet, or none is chosen.
  const cardWhy = peek ? t('contacts.cards-file-not') : !selected ? t('contacts.choose') : null;

  /* ── the card ─────────────────────────────────────────────────────────── */

  const card = selected && !draft ? (
    <div className="ct-card">
      <div className="ct-head">
        <Avatar contact={selected} size={72} shell={shell} />
        <div className="ct-who">
          <h2>{selected.display}</h2>
          {selected.title || selected.org ? <div className="ct-sub">{[selected.title, selected.org].filter(Boolean).join(' · ')}</div> : null}
          {bookable(selected) ? <div className="ct-sub ct-room-line">{roomLine(selected)}</div> : null}
          {bookable(selected) && selected.room?.equipment?.length ? <div className="ct-tags ct-equipment">{selected.room.equipment.map((x) => <Chip key={x}>{x}</Chip>)}</div> : null}
          {selected.categories?.length ? <div className="ct-tags">{selected.categories.map((c) => <Chip key={c}>{c}</Chip>)}</div> : null}
        </div>
      </div>
      {peek ? (
        <div className="ct-offer">
          <Icon name="info" size={14} />
          <span>{t('contacts.name-not-yet', { name: peek.name })}</span>
          <Button primary label={peek.contacts.length === 1 ? t('contacts.add-this') : t('contacts.add-all-count', { count: peek.contacts.length })} onClick={() => importFile(peek.path)} />
        </div>
      ) : null}
      <dl className="ct-fields">
        {(selected.emails || []).map((e, i) => (
          <React.Fragment key={`e${i}`}>
            <dt>{e.label || (e.type && e.type !== 'other' ? TYPE_NAMES[e.type] || e.type : t('contacts.email'))}</dt>
            <dd><button type="button" className="ct-link" onClick={() => writeTo(e.value)} title={t('common.write-a-message')}>{e.value}</button></dd>
          </React.Fragment>
        ))}
        {(selected.phones || []).map((p, i) => (
          <React.Fragment key={`p${i}`}>
            <dt>{p.label || (p.type && p.type !== 'other' ? TYPE_NAMES[p.type] || p.type : t('contacts.phone'))}</dt>
            <dd>{p.value}</dd>
          </React.Fragment>
        ))}
        {(selected.addresses || []).map((a, i) => (
          <React.Fragment key={`a${i}`}>
            <dt>{a.label || (a.type && a.type !== 'other' ? TYPE_NAMES[a.type] || a.type : t('contacts.address'))}</dt>
            <dd className="ct-addr">{[a.street, a.city, a.region, a.postcode, a.country].filter(Boolean).join('\n')}</dd>
          </React.Fragment>
        ))}
        {selected.birthday ? (<><dt>{t('contacts.birthday-2')}</dt><dd>{selected.birthday}</dd></>) : null}
        {(selected.urls || []).map((u, i) => (
          <React.Fragment key={`u${i}`}>
            <dt>{u.label || t('contacts.web')}</dt>
            <dd><a href={u.value} onClick={(e) => { e.preventDefault(); shell.shell.openExternal({ url: u.value }); }}>{u.value}</a></dd>
          </React.Fragment>
        ))}
        {selected.note ? (<><dt>{t('contacts.notes')}</dt><dd className="ct-note">{selected.note}</dd></>) : null}
      </dl>
    </div>
  ) : null;

  /* ── the editor ───────────────────────────────────────────────────────── */

  const set = (patch) => setDraft((d) => ({ ...d, ...patch }));
  const setName = (patch) => setDraft((d) => ({ ...d, name: { ...d.name, ...patch } }));
  const setRow = (list, i, patch) => setDraft((d) => ({ ...d, [list]: d[list].map((row, j) => (j === i ? { ...row, ...patch } : row)) }));
  const addRow = (list, row) => setDraft((d) => ({ ...d, [list]: [...d[list], row] }));
  const dropRow = (list, i) => setDraft((d) => ({ ...d, [list]: d[list].filter((_, j) => j !== i) }));

  const editor = draft ? (
    <div className="ct-editor">
      <div className="ct-head">
        <Avatar contact={{ ...draft, display: draft.name.full || [draft.name.given, draft.name.family].filter(Boolean).join(' ') }} size={72} />
        <div className="ct-who grow">
          <Input className="rw-input ct-name" value={draft.name.full} placeholder={t('common.name')} autoFocus onChange={(e) => { const full = e.target.value; setDraft((d) => ({ ...d, name: { ...d.name, full, ...splitTyped(full) } })); }} />
          <div className="ct-row2">
            <Input value={draft.title} placeholder={t('contacts.job-title')} onChange={(e) => set({ title: e.target.value })} />
            <Input value={draft.org} placeholder={t('common.company')} onChange={(e) => set({ org: e.target.value })} />
          </div>
        </div>
      </div>
      <div className="ct-section ct-two">
        <Field label={t('contacts.this-card-is')}>
          <Select className="ct-kind" value={bookable(draft) ? draft.kind : 'individual'} onChange={(e) => { const kind = e.target.value; set({ kind, room: kind === 'individual' ? null : draft.room || { capacity: null, where: '', equipment: [] } }); }}>
            {['individual', 'room', 'resource'].map((k) => <option key={k} value={k}>{KIND_NAMES[k]}</option>)}
          </Select>
        </Field>
      </div>
      {bookable(draft) ? (
        <div className="ct-section ct-booking">
          <h4>{t('contacts.booking')}</h4>
          <p className="ct-booking-note">{t('contacts.booked-inviting-mailbox')}</p>
          <div className="ct-two">
            {draft.kind === 'room' ? <Field label={t('contacts.seats')}><Input className="ct-capacity" type="number" min="1" value={draft.room?.capacity ?? ''} onChange={(e) => set({ room: { ...draft.room, capacity: e.target.value } })} /></Field> : null}
            <Field label={t('common.where')}><Input className="ct-where" value={draft.room?.where || ''} placeholder={t('contacts.floor-2-north')} onChange={(e) => set({ room: { ...draft.room, where: e.target.value } })} /></Field>
          </div>
          <Field label={t('contacts.equipment')} hint={t('contacts.comma-separated')}><Input className="ct-equipment-input" value={(draft.room?.equipment || []).join(', ')} placeholder={t('contacts.screen-video-call')} onChange={(e) => set({ room: { ...draft.room, equipment: e.target.value.split(',').map((x) => x.trimStart()) } })} /></Field>
        </div>
      ) : null}
      <div className="ct-section">
        <h4>{t('common.email')}</h4>
        {draft.emails.map((e, i) => (
          <div className="ct-line" key={i}>
            <Select value={e.type} aria-label={t('common.type')} onChange={(ev) => setRow('emails', i, { type: ev.target.value })}>{TYPES.email.map((t) => <option key={t} value={t}>{TYPE_NAMES[t] ?? t}</option>)}</Select>
            <Input value={e.value} aria-label={t('common.email')} placeholder="name@example.com" onChange={(ev) => setRow('emails', i, { value: ev.target.value })} />{/* words-ok: an example address */}
            <Button icon="close" title={t('common.remove')} onClick={() => dropRow('emails', i)} />
          </div>
        ))}
        <Button ghost icon="plus" label={t('contacts.add-email')} onClick={() => addRow('emails', { value: '', type: 'home', pref: false, label: null })} />
      </div>
      <div className="ct-section">
        <h4>{t('common.phone')}</h4>
        {draft.phones.map((p, i) => (
          <div className="ct-line" key={i}>
            <Select value={p.type} aria-label={t('common.type')} onChange={(ev) => setRow('phones', i, { type: ev.target.value })}>{TYPES.phone.map((t) => <option key={t} value={t}>{TYPE_NAMES[t] ?? t}</option>)}</Select>
            <Input value={p.value} aria-label={t('common.phone')} placeholder="+44 7700 900123" onChange={(ev) => setRow('phones', i, { value: ev.target.value })} />
            <Button icon="close" title={t('common.remove')} onClick={() => dropRow('phones', i)} />
          </div>
        ))}
        <Button ghost icon="plus" label={t('contacts.add-phone')} onClick={() => addRow('phones', { value: '', type: 'work', pref: false, label: null })} />
      </div>
      <div className="ct-section">
        <h4>{t('common.address')}</h4>
        {draft.addresses.map((a, i) => (
          <div className="ct-address" key={i}>
            <div className="ct-line">
              <Select value={a.type} aria-label={t('common.type')} onChange={(ev) => setRow('addresses', i, { type: ev.target.value })}>{TYPES.address.map((t) => <option key={t} value={t}>{TYPE_NAMES[t] ?? t}</option>)}</Select>
              <Input value={a.street} placeholder={t('contacts.street')} onChange={(ev) => setRow('addresses', i, { street: ev.target.value })} />
              <Button icon="close" title={t('common.remove')} onClick={() => dropRow('addresses', i)} />
            </div>
            <div className="ct-line four">
              <Input value={a.city} placeholder={t('common.city')} onChange={(ev) => setRow('addresses', i, { city: ev.target.value })} />
              <Input value={a.region} placeholder={t('common.region')} onChange={(ev) => setRow('addresses', i, { region: ev.target.value })} />
              <Input value={a.postcode} placeholder={t('contacts.postcode')} onChange={(ev) => setRow('addresses', i, { postcode: ev.target.value })} />
              <Input value={a.country} placeholder={t('contacts.country')} onChange={(ev) => setRow('addresses', i, { country: ev.target.value })} />
            </div>
          </div>
        ))}
        <Button ghost icon="plus" label={t('contacts.add-address')} onClick={() => addRow('addresses', { street: '', city: '', region: '', postcode: '', country: '', type: 'home', pref: false, label: null })} />
      </div>
      <div className="ct-section ct-two">
        <Field label={t('contacts.birthday')}><Input type="date" value={draft.birthday || ''} onChange={(e) => set({ birthday: e.target.value })} /></Field>
        <Field label={t('common.categories')} hint={t('contacts.comma-separated')}><Input value={(draft.categories || []).join(', ')} onChange={(e) => set({ categories: e.target.value.split(',').map((s) => s.trim()).filter(Boolean) })} /></Field>
      </div>
      <div className="ct-section">
        <Field label={t('common.notes')}><textarea className="rw-input ct-notes" rows={4} value={draft.note || ''} onChange={(e) => set({ note: e.target.value })} /></Field>
      </div>
      <div className="ct-actions">
        <Button label={t('common.cancel')} onClick={() => setDraft(null)} />
        <Button primary label={busy ? t('common.saving') : t('common.save')} disabled={busy} onClick={saveDraft} />
      </div>
    </div>
  ) : null;

  return (
    <AppFrame
      app={app}
      shell={shell}
      title={title}
      menu={appMenu}
      ribbon={
        <Ribbon
          tabs={[{ id: 'home', label: t('common.home') }, { id: 'view', label: t('common.view') }]}
          active={tab}
          onTab={setTab}
          quick={
            <>
              <Button icon="plus" title={t('contacts.new-contact-ctrl')} onClick={startNew} />
              <Button icon="trash" title={t('common.delete')} onClick={remove} disabled={!selected || Boolean(peek)} />
            </>
          }
        >
          {tab === 'home' ? (
            <>
              <Group label={t('common.new')}>
                <Button tall icon="plus" label={t('contacts.new-contact')} onClick={startNew} />
                <Button tall icon="home" label={t('contacts.new-room')} title={t('contacts.meeting-room-resource')} onClick={startRoom} />
              </Group>
              <Group label={t('common.card')}>
                <Button tall icon="textbox" label={t('common.edit')} title={cardWhy || undefined} onClick={edit} disabled={!selected || Boolean(peek)} />
                <Button tall icon="trash" label={t('common.delete')} title={cardWhy || undefined} onClick={remove} disabled={!selected || Boolean(peek)} />
                <Button tall icon="send" label={t('contacts.send-mail')} title={!selected ? t('contacts.choose') : !selected.emails?.length ? t('contacts.card-no-email') : undefined} onClick={() => writeTo(selected?.emails?.[0]?.value)} disabled={!selected?.emails?.length} />
                {talkHere ? <Button tall icon="talk" className="ct-talk-invite" label={t('contacts.invite-to-talk')} title={!selected ? t('contacts.choose') : bookable(selected) ? t('contacts.room-resource-booked') : !selected.emails?.length ? t('contacts.card-no-email') : t('contacts.asks-name-connect', { name: selected.display || selected.emails[0].value })} onClick={askToTalk} disabled={!talkable} /> : null}
              </Group>
              <Group label={t('common.files')}>
                <Button tall icon="import" label={t('common.import')} title={t('contacts.vcf-csv-another')} onClick={() => importFile()} />
                <Button tall icon="export" label={t('common.export')} title={contacts.length ? t('contacts.all-cards') : t('contacts.no-cards-export')} onClick={exportAll} disabled={!contacts.length} />
                <Button tall icon="print" label={t('common.print')} title={t('contacts.print-chosen-contact')} onClick={() => setPrinting(true)} disabled={Boolean(draft) || !list.length} />
              </Group>
              <Group label={t('common.accounts')}>
                <Button tall icon="globe" label={t('common.accounts')} title={t('common.accounts-cal-dav')} onClick={() => setAccountsOpen(true)} />
                <Button tall icon="refresh" label={t('common.sync')} title={t('common.sync-every-account')} onClick={syncAll} />
              </Group>
            </>
          ) : (
            <Group label={t('common.find')}>
              <Button tall icon="find" label={t('common.find')} onClick={() => searchRef.current?.focus()} />
            </Group>
          )}
        </Ribbon>
      }
    >
      <style>{CSS}</style>
      {menu.node}
      {accountsOpen ? <AccountsDialog shell={shell} kind="contacts" toast={toast} onClose={() => setAccountsOpen(false)} /> : null}
      {printing ? (
        <PrintDialog
          shell={shell}
          job={{
            name: selected?.display || peek?.name || t('common.contacts'),
            defaults: { what: selected ? 'card' : 'list' },
            html: (options) => (options.what === 'card' && selected
              ? contactPrintHtml(selected, { options, ...pageWords() })
              : contactListPrintHtml(list, { title: peek?.name || '', matched: peek ? '' : query, options, ...pageWords() })),
            choices: ({ options, set }) => (
              <Field label={t('common.print')}>
                <Select value={options.what === 'card' && selected ? 'card' : 'list'} onChange={(e) => set({ what: e.target.value })} style={{ width: 260 }}>
                  {selected ? <option value="card">{t('contacts.the-chosen-contact')}</option> : null}
                  <option value="list">{t('contacts.every-contact-shown', { count: list.length })}</option>
                </Select>
              </Field>
            ),
          }}
          onClose={() => setPrinting(false)}
        />
      ) : null}
      {csv ? <CsvImport shell={shell} path={csv.path} toast={toast} onClose={() => setCsv(null)} onDone={(r) => { setCsv(null); imported(r); }} /> : null}
      <Panel width={280} resizable>
        <div className="ct-search">
          <Search value={query} onChange={setQuery} placeholder={t('contacts.search-contacts')} autoFocus={false} />
        </div>
        {peek ? (
          <div className="ct-peek">
            <Icon name="file" size={14} />
            <span className="grow">{peek.name}</span>
            <Button ghost icon="close" title={t('contacts.back-contacts')} onClick={() => { setPeek(null); setSelectedId(null); }} />
          </div>
        ) : null}
        {/* A list a screen reader reads as one: each card an option, the chosen one selected,
            one stop in the Tab order and the arrow keys through the rest, as Outlook's People list. */}
        <div
          className="ct-list"
          role="listbox"
          aria-label={t('common.contacts')}
          onKeyDown={(e) => {
            const all = [...e.currentTarget.querySelectorAll('.ct-item')];
            const at = all.indexOf(document.activeElement);
            if (at < 0) return;
            const to = e.key === 'ArrowDown' ? at + 1 : e.key === 'ArrowUp' ? at - 1 : e.key === 'Home' ? 0 : e.key === 'End' ? all.length - 1 : -1;
            if (to < 0 || to >= all.length || !/^(ArrowDown|ArrowUp|Home|End)$/.test(e.key)) return;
            e.preventDefault();
            all[to].focus();
            all[to].click();
          }}
        >
          {groups.map((g, gi) => (
            <div key={g.letter} role="group" aria-label={g.letter}>
              <div className="ct-letter" aria-hidden="true">{g.letter}</div>
              {g.items.map((c, ci) => (
                <button
                  type="button"
                  key={c.id}
                  role="option"
                  aria-selected={c.id === selectedId}
                  tabIndex={c.id === selectedId || (!list.some((x) => x.id === selectedId) && gi === 0 && ci === 0) ? 0 : -1}
                  className={`ct-item${c.id === selectedId ? ' current' : ''}`}
                  onClick={() => { setSelectedId(c.id); setDraft(null); }}
                  onContextMenu={(e) => {
                    setSelectedId(c.id);
                    // Invite to Talk for the card right-clicked, not the one chosen before it.
                    const talk = talkHere ? [{ label: t('contacts.invite-to-talk'), icon: 'talk', disabled: !talkableCard(c), run: () => talkTo(c) }] : [];
                    menu.open(e, [...menuNow(['contact.edit', 'contact.mail']), ...talk, '-', ...menuNow(['contact.delete'])]);
                  }}
                >
                  <Avatar contact={c} size={30} shell={shell} />
                  <span className="ct-item-text">
                    <span className="name">{c.display || t('contacts.no-name')}</span>
                    <span className="sub">{bookable(c) ? roomLine(c) : c.emails?.[0]?.value || c.org || c.phones?.[0]?.value || ''}</span>
                  </span>
                </button>
              ))}
            </div>
          ))}
          {!list.length ? <div className="ct-none" role="option" aria-selected="false" aria-disabled="true">{query ? t('contacts.nothing-matches') : peek ? t('contacts.file-holds-no') : t('contacts.no-contacts-yet-2')}</div> : null}
        </div>
      </Panel>
      <Content>
        {editor || card || (
          <Empty icon="contacts" title={contacts.length ? t('contacts.choose-a-contact') : t('contacts.no-contacts-yet')}>
            {contacts.length ? t('contacts.pick-one-left') : t('contacts.add-card-bring')}
            <div style={{ marginTop: 14, display: 'flex', gap: 8, justifyContent: 'center' }}>
              <Button primary icon="plus" label={t('contacts.new-contact')} onClick={startNew} />
              <Button icon="import" label={t('common.import-2')} onClick={() => importFile()} />
            </div>
          </Empty>
        )}
      </Content>
    </AppFrame>
  );
}

/** What a CSV import left out, in a sentence; '' when nothing. */
function leftOut(skipped = 0, unread = []) {
  const parts = [];
  if (skipped) parts.push(tn(skipped, 'contacts.left-out-count'));
  if (unread?.length) parts.push(tn(unread.length, 'contacts.not-read-names', { names: unread.join(', ') }));
  return parts.join(' ');
}

/** What a CSV column can be read as, in the words the preview shows. */
const CSV_FIELD_NAMES = {
  '': t('contacts.leave-out'), full: t('contacts.full-name'), prefix: t('contacts.title-before-name'), first: t('contacts.first-name'), middle: t('contacts.middle-name'), last: t('contacts.last-name'), suffix: t('contacts.after-the-name'),
  nickname: t('common.nickname'), org: t('common.company'), department: t('common.department'), jobTitle: t('contacts.job-title'), email: t('common.email'), phone: t('common.phone'),
  street: t('contacts.street'), city: t('common.city'), region: t('common.region'), postcode: t('contacts.postcode'), country: t('contacts.country'), pobox: t('contacts.po-box'), extended: t('contacts.address-second-line'), formatted: t('contacts.address-one-line'),
  birthday: t('contacts.birthday'), website: t('common.website'), note: t('common.notes'), categories: t('common.categories'), type: t('contacts.kind-column-before'),
};
const CSV_CHOICES = ['', 'full', 'prefix', 'first', 'middle', 'last', 'suffix', 'nickname', 'org', 'department', 'jobTitle', 'email', 'phone', 'street', 'city', 'region', 'postcode', 'country', 'birthday', 'website', 'note', 'categories'];

/**
 * A CSV checked before it comes in, as Outlook's import maps its fields:
 * each column, its first value and what it was matched to, which can be
 * changed; the first few cards as they would be kept; and what would be left
 * out. Import brings them in with the columns as they stand.
 */
function CsvImport({ shell, path, toast, onClose, onDone }) {
  const [columns, setColumns] = useState({});
  const [seen, setSeen] = useState(null);
  const [busy, setBusy] = useState(false);
  useEffect(() => {
    let live = true;
    shell.contacts.peekCsv({ path, columns }).then((r) => { if (live) setSeen(r); }).catch((err) => { toast(err.message, { tone: 'bad', ms: 8000 }); onClose(); });
    return () => { live = false; };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [shell, path, columns]);
  const go = async () => {
    setBusy(true);
    try {
      onDone(await shell.contacts.importFile({ path, columns }));
    } catch (err) {
      toast(err.message, { tone: 'bad', ms: 8000 });
      setBusy(false);
    }
  };
  const left = seen ? leftOut(seen.skipped.length, seen.unread) : '';
  return (
    <Dialog
      title={t('contacts.import-name', { name: seen?.name || path.split(/[\\/]/).pop() })}
      width={680}
      className="ct-csv"
      onClose={onClose}
      actions={
        <>
          <Button label={t('common.cancel')} onClick={onClose} />
          <Button primary className="ct-csv-go" label={busy ? t('common.importing') : seen ? tn(seen.count, 'contacts.import-count') : t('common.import')} disabled={!seen?.count || busy} onClick={go} />
        </>
      }
    >
      {seen ? (
        <div className="ct-csv-body">
          <p className="ct-csv-note">{t('contacts.check-each-column')}</p>
          <div className="ct-csv-cols" role="table" aria-label={t('common.columns')}>
            <div className="ct-csv-row head" role="row"><span role="columnheader">{t('common.column')}</span><span role="columnheader">{t('contacts.first-value')}</span><span role="columnheader">{t('contacts.read-as')}</span></div>
            {seen.columns.map((c) => (
              <div key={c.index} className={`ct-csv-row${c.field ? '' : ' out'}`} role="row" data-column={c.header}>
                <span role="cell" className="h">{c.header || t('contacts.no-heading')}</span>
                <span role="cell" className="v" title={c.sample}>{c.sample}</span>
                <span role="cell">
                  <Select className="ct-csv-field" aria-label={t('contacts.what-column-holds', { column: c.header })} value={c.field} onChange={(e) => setColumns((was) => ({ ...was, [c.index]: e.target.value }))}>
                    {[...new Set([...(CSV_CHOICES.includes(c.auto) ? [] : [c.auto]), ...(CSV_CHOICES.includes(c.field) ? [] : [c.field]), ...CSV_CHOICES])].map((f) => <option key={f} value={f}>{CSV_FIELD_NAMES[f] ?? f}</option>)}
                  </Select>
                </span>
              </div>
            ))}
          </div>
          <div className="ct-csv-cards">
            <div className="ct-csv-cards-head">{tn(seen.count, 'contacts.count-card-first')}</div>
            {seen.sample.map((c) => (
              <div key={c.id} className="ct-csv-card">
                <b>{c.display || t('contacts.no-name')}</b>
                <span>{[c.title, c.org].filter(Boolean).join(' · ')}</span>
                <span>{(c.emails || []).map((e) => e.value).join(', ')}</span>
                <span>{(c.phones || []).map((p) => `${p.label || TYPE_NAMES[p.type] || p.type} ${p.value}`).join(', ')}</span>
              </div>
            ))}
          </div>
          {left ? <p className="ct-csv-left">{left}</p> : null}
        </div>
      ) : <div className="ct-csv-note">{t('common.reading-the-file')}</div>}
    </Dialog>
  );
}

function splitTyped(full) {
  const words = String(full || '').trim().split(/\s+/).filter(Boolean);
  const prefixes = new Set(['mr', 'mrs', 'ms', 'miss', 'dr', 'prof', 'mr.', 'mrs.', 'ms.', 'dr.', 'prof.']);
  const prefix = words.length > 1 && prefixes.has(words[0].toLowerCase()) ? words.shift() : '';
  const given = words.shift() || '';
  const family = words.pop() || '';
  return { given, family, middle: words.join(' '), prefix };
}

/** Photos asked for once a card, by its id and when it last changed. */
const photos = new Map();

/** A card's photo, asked for when it is first drawn: a list sends only that there is one. */
function usePhoto(shell, contact) {
  const key = contact?.id && contact.hasPhoto && !contact.photoUrl ? `${contact.id}:${contact.updatedAt || ''}` : null;
  const [url, setUrl] = useState(() => (key ? photos.get(key) ?? null : null));
  useEffect(() => {
    if (!key || !shell) return undefined;
    if (photos.has(key)) { setUrl(photos.get(key)); return undefined; }
    let live = true;
    shell.contacts.get({ id: contact.id }).then((full) => {
      photos.set(key, full?.photoUrl || null);
      if (live) setUrl(full?.photoUrl || null);
    }).catch(() => {});
    return () => { live = false; };
  }, [key, shell, contact?.id]);
  return contact?.photoUrl || url;
}

function Avatar({ contact, size, shell = null }) {
  const style = { width: size, height: size, fontSize: Math.round(size * 0.38) };
  const photoUrl = usePhoto(shell, contact);
  if (photoUrl) return <img className="ct-avatar" src={photoUrl} alt="" style={style} />;
  const hue = [...String(contact.display || contact.name?.full || '')].reduce((h, ch) => (h * 31 + ch.charCodeAt(0)) % 360, 7);
  return <span className="ct-avatar" style={{ ...style, background: `hsl(${hue} 45% 82%)`, color: `hsl(${hue} 50% 28%)` }}>{initialsOf(contact)}</span>;
}

const CSS = `
.ct-search { padding: 8px 10px 4px; }
.ct-peek { display: flex; align-items: center; gap: 8px; margin: 4px 10px; padding: 6px 8px; border-radius: var(--r-2); background: var(--sunken); font-size: 12px; }
.ct-peek .grow { flex: 1; min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.ct-list { overflow: auto; flex: 1; min-height: 0; padding: 4px 6px 12px; }
.ct-letter { padding: 10px 8px 4px; font-size: 11px; font-weight: 600; color: var(--ink-3); letter-spacing: .04em; }
.ct-item { display: flex; align-items: center; gap: 10px; width: 100%; padding: 6px 8px; border: 0; border-radius: var(--r-2); background: none; text-align: left; font: inherit; color: var(--ink); cursor: pointer; }
.ct-item:hover { background: var(--hover); }
.ct-item.current { background: var(--selected); }
.ct-item-text { display: flex; flex-direction: column; min-width: 0; }
.ct-item-text .name { font-weight: 500; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.ct-item-text .sub { font-size: 12px; color: var(--ink-3); overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.ct-none { padding: 24px 12px; color: var(--ink-3); font-size: 13px; text-align: center; }
.ct-avatar { display: inline-flex; align-items: center; justify-content: center; flex: none; border-radius: 50%; object-fit: cover; font-weight: 600; letter-spacing: .02em; }
.ct-card, .ct-editor { max-width: 720px; margin: 0 auto; padding: 28px 32px 40px; }
.ct-head { display: flex; align-items: center; gap: 20px; margin-bottom: 18px; }
.ct-who h2 { margin: 0 0 4px; font-size: 22px; font-weight: 600; }
.ct-who.grow { flex: 1; display: flex; flex-direction: column; gap: 8px; }
.ct-sub { color: var(--ink-2); font-size: 14px; }
.ct-tags { display: flex; gap: 6px; margin-top: 8px; }
.ct-offer { display: flex; align-items: center; gap: 10px; margin: 0 0 16px; padding: 10px 12px; border-radius: var(--r-2); background: var(--sunken); font-size: 13px; }
.ct-offer span { flex: 1; }
.ct-fields { display: grid; grid-template-columns: 110px 1fr; gap: 10px 16px; margin: 0; font-size: 14px; }
.ct-fields dt { color: var(--ink-3); text-transform: lowercase; padding-top: 1px; }
.ct-fields dd { margin: 0; min-width: 0; overflow-wrap: anywhere; }
.ct-addr, .ct-note { white-space: pre-line; }
/* A room's or a resource's booking details. */
.ct-booking-note { margin: 0 0 8px; font-size: 12.5px; color: var(--ink-3); }
.ct-room-line { color: var(--ink-2); }
.ct-link { border: 0; background: none; padding: 0; font: inherit; color: var(--accent-text); cursor: pointer; text-align: left; }
.ct-link:hover { text-decoration: underline; }
.ct-name { font-size: 20px; font-weight: 600; }
.ct-row2 { display: grid; grid-template-columns: 1fr 1fr; gap: 8px; }
.ct-section { margin: 14px 0; display: flex; flex-direction: column; gap: 8px; }
.ct-section h4 { margin: 0; font-size: 12px; font-weight: 600; color: var(--ink-3); letter-spacing: .04em; text-transform: uppercase; }
.ct-line { display: grid; grid-template-columns: 110px 1fr 34px; gap: 8px; align-items: center; }
.ct-line.four { grid-template-columns: 1fr 1fr 1fr 1fr; }
.ct-address { display: flex; flex-direction: column; gap: 6px; }
.ct-two { display: grid; grid-template-columns: 1fr 1fr; gap: 12px; }
.ct-notes { width: 100%; resize: vertical; font: inherit; }
.ct-actions { display: flex; justify-content: flex-end; gap: 8px; margin-top: 18px; }
.ct-csv-body { display: flex; flex-direction: column; gap: 10px; font-size: 13px; }
.ct-csv-note, .ct-csv-left { margin: 0; color: var(--ink-2); }
.ct-csv-cols { max-height: 300px; overflow: auto; border: 1px solid var(--line); border-radius: var(--r-2); }
.ct-csv-row { display: grid; grid-template-columns: minmax(0, 1fr) minmax(0, 1fr) 200px; gap: 8px; align-items: center; padding: 3px 8px; border-bottom: 1px solid var(--line); }
.ct-csv-row:last-child { border-bottom: 0; }
.ct-csv-row.head { position: sticky; top: 0; z-index: 1; background: var(--surface); font-size: 11px; font-weight: 600; color: var(--ink-3); padding: 6px 8px; }
.ct-csv-row .h, .ct-csv-row .v { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.ct-csv-row .v { color: var(--ink-3); }
.ct-csv-row.out .h { color: var(--ink-3); }
.ct-csv-cards { display: flex; flex-direction: column; gap: 4px; }
.ct-csv-cards-head { font-weight: 600; }
.ct-csv-card { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 8px; padding: 4px 8px; border-radius: var(--r-2); background: var(--sunken); }
.ct-csv-card > * { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
`;
