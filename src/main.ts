import './shared/fonts';
import './shared/styles.css';
import './app.css';
import { sb, whoami, errText, type Whoami } from './shared/supabase';
import { requireSession, ensureMfa, signOut, notice } from './shared/auth';
import { h, mount, toast, fmtDate, fmtDateTime } from './shared/ui';
import { t, lang } from './shared/i18n';
import { shell, card, field, sheet } from './shared/shell';
import { navGroups } from './shared/nav';
import { tx, type TKey } from './text';

type DType = { code: string; name: string; name_th?: string; cycle: number; cls: string; ack: boolean; active: boolean };
type Settings = { types: DType[]; format: string; first_ver: string; remind_days: number; class_levels: string[] };
type Me = { admin: boolean; controls: string[]; approves: string[]; to_check: number; to_approve: number; reviews_due: number; to_ack: number };
type Lib = { id: string; no: string; title: string; title_th: string | null; type_code: string; type_name: string; unit_name: string; classification: string;
  version: string; effective_on: string; next_review: string | null; status: string; read_ack: boolean; acked: boolean; pdf_path: string | null };
type Doc = { id: string; no: string; title: string; title_th: string | null; type_code: string; type_name: string; unit_id: string; unit_name: string; classification: string;
  owner_id: string | null; owner_name: string | null; checker_id: string | null; checker_name: string | null; approver_id: string | null; approver_name: string | null;
  review_cycle: number; read_ack: boolean; scope: 'all' | 'units'; units: string[]; description: string | null; status: string; version: string | null;
  effective_on: string | null; next_review: string | null; pdf_path: string | null; source_path: string | null; source_name: string | null; manages: boolean;
  open_change: { id: string; kind: string; status: string } | null };
type Change = { id: string; kind: string; version: string | null; note: string | null; status: string; pdf_path: string | null; source_path: string | null; source_name: string | null;
  requested_by: string | null; requested_at: string; checked_by: string | null; checked_at: string | null; check_note: string | null;
  decided_by: string | null; decided_at: string | null; decision_note: string | null };
type QItem = Change & { doc_id: string; no: string; title: string; unit_name: string; step: 'check' | 'approve'; current_version: string | null };
type Unit = { id: string; code: string; name: string; parent_id: string | null; active: boolean; doc_code: string | null };
type Person = { id: string; full_name: string; unit_id: string | null };
type Role = { unit_id: string; employee_id: string; role: 'controller' | 'approver' | 'delegate'; name: string };

const TABS = ['dashboard', 'work', 'library', 'register', 'settings'] as const;
type Tab = typeof TABS[number];
const SIDE: readonly string[] = ['dashboard', 'work'];
const root = document.getElementById('app')!;
let me: Whoami;
let dm: Me = { admin: false, controls: [], approves: [], to_check: 0, to_approve: 0, reviews_due: 0, to_ack: 0 };
let set: Settings = { types: [], format: '', first_ver: '1.0', remind_days: 60, class_levels: [] };
let lib: Lib[] = [], reg: Doc[] = [], queue: QItem[] = [], units: Unit[] = [], people: Person[] = [], roles: Role[] = [];
let tab: Tab = (TABS as readonly string[]).includes(location.hash.slice(1)) ? location.hash.slice(1) as Tab : 'library';
let openDoc: Doc | null = null;
let fq = '', fType = '', fUnit = '', fStatus = '';

const today = () => new Date(Date.now() + 7 * 3600e3).toISOString().slice(0, 10);
const d = (iso: string | null | undefined) => (iso ? fmtDate(iso.slice(0, 10), lang) : '');
const opt = (v: string, label: string, sel = false) => h('option', { value: v, selected: sel || undefined }, label);
const title = (x: { title: string; title_th: string | null }) => (lang === 'th' && x.title_th ? x.title_th : x.title);
const typeName = (code: string) => { const y = set.types.find((x) => x.code === code); return y ? (lang === 'th' && y.name_th ? y.name_th : y.name) : code; };
const unitName = (id: string | null) => units.find((u) => u.id === id)?.name ?? '';
const pname = (id: string | null) => people.find((p) => p.id === id)?.full_name ?? '';
const kpi = (v: string | number, l: string, tone = '', go?: () => void) =>
  h(go ? 'button' : 'div', { class: `kpi ${tone}`, onclick: go }, h('div', { class: 'v' }, v), h('div', { class: 'l' }, l));
const stPill = (s: string) => h('span', { class: `pill ${s === 'Effective' ? 'grn' : s === 'Obsolete' ? '' : s === 'Draft' ? '' : 'amb'}` }, tx(('st_' + s) as TKey));
const cPill = (s: string) => h('span', { class: `pill ${s === 'done' ? 'grn' : s === 'rejected' ? 'red' : s === 'cancelled' ? '' : 'amb'}` }, tx(('c_' + s) as TKey));
const reviewLate = (x: { next_review: string | null; status: string }) => x.status === 'Effective' && !!x.next_review && x.next_review < today();
const canCreate = () => dm.admin || dm.controls.length > 0;
const goTab = (k: Tab) => { tab = k; openDoc = null; history.replaceState(null, '', '#' + k); render(); };
const tabsFor = () => TABS.filter((k) => !SIDE.includes(k) && (k !== 'settings' || dm.admin) && (k !== 'register' || dm.admin || reg.length > 0 || canCreate()));

async function rpc<T = unknown>(fn: string, args: Record<string, unknown>): Promise<T> {
  const { data, error } = await sb.rpc(fn, args);
  if (error) { toast(errText(error), 'err'); throw error; }
  return data as T;
}
async function mfa() { return ensureMfa(root, render); }

async function openFile(path: string | null) {
  if (!path) return;
  const w = window.open('', '_blank', 'noopener');
  const { data, error } = await sb.storage.from('dc-files').createSignedUrl(path, 300);
  if (error || !data) { w?.close(); toast(errText(error), 'err'); return; }
  if (w) w.location.href = data.signedUrl; else location.href = data.signedUrl;
}

async function start() {
  await requireSession(root);
  try { me = await whoami(); } catch (e) { notice(root, tx('title'), errText(e)); return; }
  if (!me.employee) { notice(root, tx('title'), t('notLinked'), h('button', { class: 'go', onclick: signOut }, t('signOut'))); return; }
  try { await loadAll(); } catch (e) { notice(root, tx('title'), errText(e), h('a', { class: 'go', href: '../' }, '← ' + t('appName'))); return; }
  if (!tabsFor().includes(tab as never) && !SIDE.includes(tab)) tab = 'library';
  render();
}

async function loadAll() {
  const [m, s, l, r, q, u, p, ro] = await Promise.all([
    sb.rpc('dc_me'), sb.rpc('dc_settings'), sb.rpc('dc_library'), sb.rpc('dc_register'), sb.rpc('dc_queue'),
    sb.from('units').select('id, code, name, parent_id, active, doc_code').order('code'), sb.rpc('dc_people'), sb.rpc('dc_roles'),
  ]);
  for (const x of [m, s, l, r, q]) if (x.error) throw x.error;
  dm = m.data as Me; set = s.data as Settings; lib = l.data as Lib[]; reg = r.data as Doc[]; queue = q.data as QItem[];
  units = (u.data ?? []) as Unit[]; people = (p.data ?? []) as Person[]; roles = (ro.data ?? []) as Role[];
  if (openDoc) openDoc = reg.find((x) => x.id === openDoc!.id) ?? null;
}
async function refresh() { await loadAll(); render(); }

function render() {
  const waiting = dm.to_check + dm.to_approve + dm.reviews_due + dm.to_ack;
  const acts: Node[] = [];
  if (tab === 'register' && !openDoc && canCreate()) acts.push(h('button', { class: 'btn p', onclick: () => editDoc() }, '+ ' + tx('newDoc')));
  const view = shell({
    root, active: tab === 'dashboard' ? 'dash' : tab === 'work' ? 'work' : 'dc', brand: tx('title'),
    groups: navGroups(me, '../', { dash: { href: undefined, onclick: () => goTab('dashboard') }, work: { href: undefined, onclick: () => goTab('work'), count: waiting || undefined } }),
    title: openDoc ? `${openDoc.no} · ${title(openDoc)}` : tx(tab), crumb: tx('title'), user: me.employee?.email ?? '', acts, onLang: render, tab: openDoc ? 'register' : tab,
    tabs: tabsFor().map((k) => ({ key: k, label: tx(k), onclick: () => goTab(k) })),
  });
  mount(view, openDoc ? docView(openDoc) : tab === 'dashboard' ? dashboardView() : tab === 'work' ? workView() : tab === 'register' ? registerView()
    : tab === 'settings' ? settingsView() : libraryView());
}

// ---------- dashboard and my work ----------
function dashboardView(): Node[] {
  const late = reg.filter(reviewLate);
  return [
    h('div', { class: 'kpis' },
      kpi(lib.length, tx('inLibrary'), '', () => goTab('library')),
      kpi(dm.to_ack, tx('toAck'), dm.to_ack ? 'amb' : '', () => goTab('work')),
      kpi(dm.to_check + dm.to_approve, `${tx('toCheck')} / ${tx('toApprove')}`, dm.to_check + dm.to_approve ? 'amb' : '', () => goTab('work')),
      kpi(dm.reviews_due, tx('reviewsDue'), late.length ? 'red' : dm.reviews_due ? 'amb' : '', () => goTab('work'))),
    reg.length ? card(tx('register'), h('div', { class: 'tw' }, h('table', { class: 't' },
      h('thead', null, h('tr', null, h('th', null, tx('status')), h('th', null, ''))),
      h('tbody', null, ['Draft', 'In review', 'Effective', 'Under revision', 'Obsolete'].map((s) => h('tr', null, h('td', null, stPill(s)),
        h('td', { class: 'mono' }, String(reg.filter((x) => x.status === s).length))))))), { flush: true }) : null,
    h('div', { class: 'mut sm' }, tx('egrcNote')),
  ].filter(Boolean) as Node[];
}

function workView(): Node[] {
  const acks = lib.filter((x) => x.read_ack && !x.acked);
  const reviews = reg.filter((x) => x.manages && x.status === 'Effective' && !x.open_change && x.next_review
    && x.next_review <= new Date(Date.now() + 7 * 3600e3 + set.remind_days * 864e5).toISOString().slice(0, 10));
  if (!queue.length && !acks.length && !reviews.length) return [h('div', { class: 'empty' }, tx('myWorkEmpty'))];
  return [
    queue.length ? card(`${tx('toCheck')} / ${tx('toApprove')} (${queue.length})`, h('ul', { class: 'list' }, queue.map((q) => h('li', null,
      h('div', { class: 'grow' }, h('div', null, h('b', null, q.no), ' · ', q.title), h('div', { class: 'xs mut' },
        `${tx(('k_' + q.kind) as TKey)}${q.version ? ' v' + q.version : ''} · ${q.unit_name} · ${tx('requestedBy')} ${q.requested_by ?? ''} · ${fmtDateTime(q.requested_at, lang)}`),
        q.note ? h('div', { class: 'sm pre' }, q.note) : null, q.check_note ? h('div', { class: 'xs mut' }, `${tx('checker')}: ${q.checked_by ?? ''} · ${q.check_note}`) : null),
      h('div', { class: 'row' },
        q.pdf_path ? h('button', { class: 'btn sm', onclick: () => openFile(q.pdf_path) }, tx('openPdf')) : null,
        q.source_path ? h('button', { class: 'btn sm', onclick: () => openFile(q.source_path) }, tx('source')) : null,
        h('button', { class: 'btn sm p', onclick: () => decide(q) }, q.step === 'check' ? tx('check') : tx('approve'))))))) : null,
    acks.length ? card(`${tx('toAck')} (${acks.length})`, h('ul', { class: 'list' }, acks.map((x) => h('li', null,
      h('div', { class: 'grow' }, h('div', null, h('b', null, x.no), ' · ', title(x)), h('div', { class: 'xs mut' }, `v${x.version} · ${x.unit_name}`)),
      h('div', { class: 'row' }, h('button', { class: 'btn sm', onclick: () => openFile(x.pdf_path) }, tx('openPdf')),
        h('button', { class: 'btn sm p', onclick: () => ack(x.id) }, tx('ack'))))))) : null,
    reviews.length ? card(`${tx('reviewsDue')} (${reviews.length})`, h('ul', { class: 'list' }, reviews.map((x) => h('li', { class: 'r', onclick: () => { openDoc = x; tab = 'register'; render(); } },
      h('div', { class: 'grow' }, h('div', null, h('b', null, x.no), ' · ', title(x)), h('div', { class: 'xs mut' }, `${tx('nextReview')} ${d(x.next_review)}`)),
      reviewLate(x) ? h('span', { class: 'pill red' }, tx('overdue')) : null)))) : null,
  ].filter(Boolean) as Node[];
}

function decide(q: QItem) {
  const note = h('textarea', { rows: 3 }) as HTMLTextAreaElement;
  const go = async (ok: boolean) => {
    if (!ok && !note.value.trim()) { toast(tx('rejectNeedsNote'), 'err'); return; }
    if (!(await mfa())) return;
    try { await rpc(q.step === 'check' ? 'dc_change_check' : 'dc_change_decide', { p_id: q.id, p_ok: ok, p_note: note.value }); } catch { return; }
    close(); toast(tx('saved')); await refresh();
  };
  const { close } = sheet(`${q.step === 'check' ? tx('check') : tx('approve')} · ${q.no}`, [
    h('div', { class: 'sm' }, `${tx(('kd_' + q.kind) as TKey)}${q.version ? ' · v' + q.version : ''}${q.current_version && q.kind === 'change' ? ` (${tx('current')} v${q.current_version})` : ''}`),
    q.note ? h('div', { class: 'banner info pre' }, q.note) : h('div'),
    field(tx('decisionNote'), note, { full: true }),
  ], [h('button', { type: 'button', class: 'btn p', onclick: () => go(true) }, q.step === 'check' ? tx('check') : tx('approve')),
    h('button', { type: 'button', class: 'btn d', onclick: () => go(false) }, tx('reject'))]);
}

async function ack(id: string) {
  try { await rpc('dc_ack', { p_doc: id }); } catch { return; }
  toast(tx('saved')); await refresh();
}

// ---------- library ----------
function libraryView(): Node[] {
  const q = fq.toLowerCase();
  const rows = lib.filter((x) => (!q || `${x.no} ${x.title} ${x.title_th ?? ''}`.toLowerCase().includes(q)) && (!fType || x.type_code === fType));
  const search = h('input', { type: 'search', placeholder: tx('search'), value: fq, oninput: (e: Event) => { fq = (e.target as HTMLInputElement).value; render(); setTimeout(() => (document.querySelector('.filters input') as HTMLInputElement | null)?.focus(), 0); } });
  return [
    h('div', { class: 'mut sm' }, tx('libraryHelp')),
    h('div', { class: 'filters' }, search,
      h('select', { onchange: (e: Event) => { fType = (e.target as HTMLSelectElement).value; render(); } }, opt('', tx('allTypes'), !fType), set.types.map((y) => opt(y.code, typeName(y.code), y.code === fType)))),
    card(null, rows.length ? h('div', { class: 'tw' }, h('table', { class: 't' },
      h('thead', null, h('tr', null, h('th', null, tx('no')), h('th', null, tx('docTitle')), h('th', null, tx('type')), h('th', null, tx('unit')), h('th', null, tx('version')), h('th', null, tx('effective')), h('th', null, ''))),
      h('tbody', null, rows.map((x) => h('tr', null,
        h('td', null, h('span', { class: 'ref' }, x.no)), h('td', null, title(x), x.status === 'Under revision' ? h('div', { class: 'xs mut' }, tx('st_Under revision')) : null),
        h('td', { class: 'sm' }, typeName(x.type_code)), h('td', { class: 'sm' }, x.unit_name), h('td', { class: 'mono sm' }, 'v' + x.version), h('td', { class: 'sm' }, d(x.effective_on)),
        h('td', null, h('div', { class: 'row' },
          x.pdf_path ? h('button', { class: 'btn sm', onclick: () => openFile(x.pdf_path) }, tx('openPdf')) : null,
          x.read_ack ? (x.acked ? h('span', { class: 'pill grn' }, tx('acked')) : h('button', { class: 'btn sm p', onclick: () => ack(x.id) }, tx('ack'))) : null))))))) :
      h('div', { class: 'empty' }, tx('nothing')), { flush: true }),
  ];
}

// ---------- register ----------
function registerView(): Node[] {
  const q = fq.toLowerCase();
  const rows = reg.filter((x) => (!q || `${x.no} ${x.title} ${x.title_th ?? ''}`.toLowerCase().includes(q)) && (!fType || x.type_code === fType)
    && (!fUnit || x.unit_id === fUnit) && (!fStatus || x.status === fStatus));
  const unitIds = [...new Set(reg.map((x) => x.unit_id))];
  return [
    !canCreate() && !reg.length ? h('div', { class: 'banner info' }, tx('noControl')) : h('div'),
    h('div', { class: 'filters' },
      h('input', { type: 'search', placeholder: tx('search'), value: fq, onchange: (e: Event) => { fq = (e.target as HTMLInputElement).value; render(); } }),
      h('select', { onchange: (e: Event) => { fType = (e.target as HTMLSelectElement).value; render(); } }, opt('', tx('allTypes'), !fType), set.types.map((y) => opt(y.code, typeName(y.code), y.code === fType))),
      h('select', { onchange: (e: Event) => { fUnit = (e.target as HTMLSelectElement).value; render(); } }, opt('', tx('allUnits'), !fUnit), unitIds.map((u) => opt(u, unitName(u), u === fUnit))),
      h('select', { onchange: (e: Event) => { fStatus = (e.target as HTMLSelectElement).value; render(); } }, opt('', tx('allStatus'), !fStatus),
        ['Draft', 'In review', 'Effective', 'Under revision', 'Obsolete'].map((s) => opt(s, tx(('st_' + s) as TKey), s === fStatus)))),
    card(null, rows.length ? h('div', { class: 'tw' }, h('table', { class: 't' },
      h('thead', null, h('tr', null, h('th', null, tx('no')), h('th', null, tx('docTitle')), h('th', null, tx('unit')), h('th', null, tx('version')), h('th', null, tx('nextReview')), h('th', null, tx('status')))),
      h('tbody', null, rows.map((x) => h('tr', { class: 'r', onclick: () => { openDoc = x; history.replaceState(null, '', '#register'); render(); window.scrollTo(0, 0); } },
        h('td', null, h('span', { class: 'ref' }, x.no)), h('td', null, title(x), h('div', { class: 'xs mut' }, typeName(x.type_code))),
        h('td', { class: 'sm' }, x.unit_name), h('td', { class: 'mono sm' }, x.version ? 'v' + x.version : '—'),
        h('td', { class: 'sm' }, d(x.next_review), reviewLate(x) ? h('div', null, h('span', { class: 'pill red' }, tx('overdue'))) : null),
        h('td', null, stPill(x.status), x.open_change ? h('div', { class: 'xs mut' }, tx(('c_' + x.open_change.status) as TKey)) : null)))))) :
      h('div', { class: 'empty' }, tx('nothing')), { flush: true }),
  ];
}

function docView(x: Doc): Node[] {
  const box = h('div', null, h('div', { class: 'empty' }, '…'));
  void sb.rpc('dc_doc', { p_id: x.id }).then(({ data, error }) => {
    if (error) { box.replaceChildren(h('div', { class: 'banner bad' }, errText(error))); return; }
    const info = data as { changes: Change[]; acks: number };
    box.replaceChildren(card(tx('history'), info.changes.length ? h('ul', { class: 'list' }, info.changes.map((c) => h('li', null,
      h('div', { class: 'grow' },
        h('div', null, h('b', null, tx(('k_' + c.kind) as TKey)), c.version && ['new', 'change'].includes(c.kind) ? ` · v${c.version}` : '', ' ', cPill(c.status)),
        h('div', { class: 'xs mut' }, `${tx('requestedBy')} ${c.requested_by ?? ''} · ${fmtDateTime(c.requested_at, lang)}`),
        c.note ? h('div', { class: 'sm pre' }, c.note) : null,
        c.checked_at ? h('div', { class: 'xs mut' }, `${tx('checker')}: ${c.checked_by ?? ''} · ${fmtDateTime(c.checked_at, lang)}${c.check_note ? ' · ' + c.check_note : ''}`) : null,
        c.decided_at ? h('div', { class: 'xs mut' }, `${tx('approver')}: ${c.decided_by ?? ''} · ${fmtDateTime(c.decided_at, lang)}${c.decision_note ? ' · ' + c.decision_note : ''}`) : null),
      h('div', { class: 'row' }, c.pdf_path ? h('button', { class: 'btn sm', onclick: () => openFile(c.pdf_path) }, 'PDF') : null,
        c.source_path ? h('button', { class: 'btn sm', onclick: () => openFile(c.source_path) }, tx('source')) : null,
        ['checking', 'approving'].includes(c.status) && x.manages ? h('button', { class: 'btn sm', onclick: async () => {
          try { await rpc('dc_change_cancel', { p_id: c.id }); } catch { return; } toast(tx('saved')); await refresh();
        } }, tx('cancelReq')) : null)))) : h('div', { class: 'empty' }, tx('nothing')),
      { acts: x.read_ack && x.version ? [h('span', { class: 'xs mut' }, `${info.acks} ${tx('acksN')}`)] : [] }));
  });
  const acts: Node[] = [];
  if (x.manages && !x.open_change) {
    if (x.status !== 'Obsolete') acts.push(h('button', { class: 'btn sm', onclick: () => editDoc(x) }, tx('edit')));
    if (x.status === 'Draft') acts.push(h('button', { class: 'btn sm p', onclick: () => request(x, 'new') }, tx('k_new')));
    if (x.status === 'Effective') acts.push(
      h('button', { class: 'btn sm p', onclick: () => request(x, 'change') }, tx('k_change')),
      h('button', { class: 'btn sm', onclick: () => request(x, 'review') }, tx('k_review')),
      h('button', { class: 'btn sm d', onclick: () => request(x, 'retire') }, tx('k_retire')));
    if (x.status === 'Draft' && !x.version) acts.push(h('button', { class: 'btn sm ghost d', onclick: async () => {
      if (!confirm(tx('deleteQ'))) return;
      try { await rpc('dc_draft_delete', { p_id: x.id }); } catch { return; }
      toast(tx('deleted')); openDoc = null; await refresh();
    } }, tx('deleteDraft')));
  }
  const row = (k: TKey, v: Node | string | null) => h('div', { class: 'kv' }, h('div', { class: 'k' }, tx(k)), h('div', { class: 'v' }, v ?? '—'));
  return [
    h('button', { class: 'backbtn', onclick: () => { openDoc = null; render(); } }, '← ' + tx('back')),
    x.open_change ? h('div', { class: 'banner warn' }, `${tx('openRequest')}: ${tx(('k_' + x.open_change.kind) as TKey)} · ${tx(('c_' + x.open_change.status) as TKey)}`) : h('div'),
    card(null, [
      h('div', { class: 'row' }, stPill(x.status), x.version ? h('span', { class: 'pill' }, 'v' + x.version) : null, reviewLate(x) ? h('span', { class: 'pill red' }, tx('overdue')) : null),
      h('div', { class: 'grid2' },
        h('div', null, row('type', typeName(x.type_code)), row('unit', x.unit_name), row('classification', x.classification), row('owner', x.owner_name),
          row('checker', x.checker_name ?? tx('none')), row('approver', x.approver_name ?? tx('none'))),
        h('div', null, row('effective', d(x.effective_on)), row('reviewCycle', String(x.review_cycle)), row('nextReview', d(x.next_review)),
          row('readAck', x.read_ack ? tx('yes') : tx('no2')), row('scope', x.scope === 'all' ? tx('scopeAll') : x.units.map(unitName).join(', ')),
          row('current', x.pdf_path ? h('span', { class: 'row' }, h('button', { class: 'btn sm', onclick: () => openFile(x.pdf_path) }, tx('openPdf')),
            x.source_path ? h('button', { class: 'btn sm', onclick: () => openFile(x.source_path) }, x.source_name ?? tx('source')) : null) : '—'))),
      x.description ? h('div', { class: 'sm pre' }, x.description) : h('div'),
    ], { acts }),
    box,
  ];
}

function personSelect(sel: string | null, allowEmpty = true) {
  return h('select', null, allowEmpty ? opt('', tx('none'), !sel) : null, people.map((p) => opt(p.id, p.full_name, p.id === sel))) as HTMLSelectElement;
}

function editDoc(x?: Doc) {
  const myUnits = dm.admin ? units.filter((u) => u.active) : units.filter((u) => dm.controls.includes(u.id));
  const ttl = h('input', { value: x?.title ?? '', required: true }) as HTMLInputElement;
  const ttlTh = h('input', { value: x?.title_th ?? '' }) as HTMLInputElement;
  const draft = !x || x.status === 'Draft';
  const type = h('select', { disabled: !draft || undefined }, set.types.filter((y) => y.active || y.code === x?.type_code).map((y) => opt(y.code, `${y.code} · ${typeName(y.code)}`, y.code === x?.type_code))) as HTMLSelectElement;
  const unit = h('select', { disabled: !draft || undefined }, (x && !myUnits.some((u) => u.id === x.unit_id) ? [...myUnits, units.find((u) => u.id === x.unit_id)!].filter(Boolean) : myUnits)
    .map((u) => opt(u.id, `${u.code} · ${u.name}`, u.id === x?.unit_id))) as HTMLSelectElement;
  const cls = h('select', null, set.class_levels.map((c) => opt(c, c, c === (x?.classification ?? '')))) as HTMLSelectElement;
  const owner = personSelect(x?.owner_id ?? me.employee?.id ?? null, false);
  const checker = personSelect(x?.checker_id ?? null);
  const approver = personSelect(x?.approver_id ?? null);
  const cycle = h('input', { type: 'number', min: 1, max: 120, value: String(x?.review_cycle ?? '') }) as HTMLInputElement;
  const ackBox = h('input', { type: 'checkbox', checked: x?.read_ack ?? false }) as HTMLInputElement;
  const scope = h('select', null, opt('all', tx('scopeAll'), (x?.scope ?? 'all') === 'all'), opt('units', tx('scopeUnits'), x?.scope === 'units')) as HTMLSelectElement;
  const picked = new Set<string>(x?.units ?? []);
  const unitBox = h('div', { class: 'checks' }, units.filter((u) => u.active).map((u) => h('label', null,
    h('input', { type: 'checkbox', checked: picked.has(u.id), onchange: (e: Event) => { if ((e.target as HTMLInputElement).checked) picked.add(u.id); else picked.delete(u.id); } }), `${u.code} · ${u.name}`)));
  const unitWrap = h('div', null, h('div', { class: 'dsec' }, tx('pickUnits')), h('div', { class: 'xs mut' }, tx('scopeHelp')), unitBox);
  const showUnits = () => { unitWrap.hidden = scope.value !== 'units'; };
  scope.onchange = showUnits; showUnits();
  const fill = () => { const y = set.types.find((z) => z.code === type.value); if (!y || x) return; cycle.value = String(y.cycle); ackBox.checked = !!y.ack; cls.value = y.cls; };
  type.onchange = fill; if (!x) fill();
  const desc = h('textarea', { rows: 3 }, x?.description ?? '') as HTMLTextAreaElement;
  const { close } = sheet(x ? `${tx('edit')} · ${x.no}` : tx('newDoc'), [
    h('div', { class: 'fg' }, field(tx('docTitle'), ttl, { full: true }), field(tx('titleTh'), ttlTh, { full: true }), field(tx('type'), type), field(tx('unit'), unit),
      field(tx('classification'), cls), field(tx('reviewCycle'), cycle), field(tx('owner'), owner), field(tx('checker'), checker, { help: tx('checkerHelp') }),
      field(tx('approver'), approver, { help: tx('approverHelp') }), field(tx('scope'), scope),
      h('label', { class: 'chk' }, ackBox, ' ', tx('readAck')), field(tx('description'), desc, { full: true })),
    unitWrap,
  ], [h('button', { type: 'submit', class: 'btn p' }, tx('save'))], async () => {
    let saved: Doc;
    try {
      saved = await rpc<Doc>('dc_doc_save', { p: { id: x?.id, title: ttl.value, title_th: ttlTh.value, type_code: type.value, unit_id: unit.value, classification: cls.value,
        owner_id: owner.value, checker_id: checker.value, approver_id: approver.value, review_cycle: cycle.value, read_ack: ackBox.checked, scope: scope.value,
        units: [...picked], description: desc.value } });
    } catch { return; }
    close(); toast(tx('saved')); await loadAll(); openDoc = reg.find((r) => r.id === saved.id) ?? null; tab = 'register'; render();
  });
}

function nextVersion(v: string | null) {
  if (!v) return set.first_ver || '1.0';
  const n = parseFloat(v);
  return Number.isFinite(n) ? `${Math.floor(n) + 1}.0` : v + '.1';
}

function request(x: Doc, kind: 'new' | 'change' | 'review' | 'retire') {
  const withFiles = kind === 'new' || kind === 'change';
  const pdf = h('input', { type: 'file', accept: 'application/pdf,.pdf', required: withFiles || undefined }) as HTMLInputElement;
  const src = h('input', { type: 'file', accept: '.doc,.docx,.xls,.xlsx,.ppt,.pptx,.odt,.ods' }) as HTMLInputElement;
  const ver = h('input', { value: nextVersion(kind === 'new' ? null : x.version), required: withFiles || undefined }) as HTMLInputElement;
  const note = h('textarea', { rows: 3, required: kind === 'change' || kind === 'retire' || undefined }) as HTMLTextAreaElement;
  const btn = h('button', { type: 'submit', class: `btn ${kind === 'retire' ? 'd' : 'p'}` }, tx('send')) as HTMLButtonElement;
  const { close } = sheet(`${tx(('kd_' + kind) as TKey)} · ${x.no}`, [
    withFiles ? h('div', { class: 'fg' }, field(tx('verNo'), ver), field(tx('pdf'), pdf, { help: tx('pdfHelp'), full: true }), field(tx('srcFile'), src, { help: tx('srcHelp'), full: true })) : h('div'),
    field(kind === 'review' ? tx('reviewNote') : kind === 'retire' ? tx('retireNote') : tx('changeNote'), note, { full: true }),
  ], [btn], async () => {
    btn.disabled = true; btn.textContent = tx('uploading');
    try {
      const folder = `doc/${x.id}/${crypto.randomUUID()}`;
      const up = async (f: File | undefined) => {
        if (!f) return null;
        const name = f.name.replace(/[^\w.\-]+/g, '_').slice(-80);
        const path = `${folder}/${name}`;
        const { error } = await sb.storage.from('dc-files').upload(path, f, { contentType: f.type || undefined, upsert: false });
        if (error) throw error;
        return { path, name: f.name };
      };
      const p = withFiles ? await up(pdf.files?.[0]) : null;
      const s = withFiles ? await up(src.files?.[0]) : null;
      await rpc('dc_change_submit', { p: { doc_id: x.id, kind, version: ver.value, note: note.value, pdf_path: p?.path ?? null, source_path: s?.path ?? null, source_name: s?.name ?? null } });
    } catch (e) { toast(errText(e), 'err'); btn.disabled = false; btn.textContent = tx('send'); return; }
    close(); toast(tx('sent')); await refresh();
  });
}

// ---------- settings ----------
function settingsView(): Node[] {
  const typeRows = set.types.map((y) => ({ ...y }));
  const roleCard = card(tx('roles'), [h('div', { class: 'xs mut' }, tx('rolesHelp')), h('div', { class: 'tw' }, h('table', { class: 't' },
    h('thead', null, h('tr', null, h('th', null, tx('unit')), h('th', null, tx('controller')), h('th', null, tx('approverRole')), h('th', null, tx('delegate')))),
    h('tbody', null, units.filter((u) => u.active).map((u) => h('tr', null, h('td', null, h('span', { class: 'ref' }, u.code), ' ', u.name),
      ...(['controller', 'approver', 'delegate'] as const).map((r) => h('td', null,
        ...roles.filter((x) => x.unit_id === u.id && x.role === r).map((x) => h('span', { class: 'pill' }, x.name, ' ',
          h('button', { type: 'button', class: 'lnk', onclick: () => setRole(u.id, x.employee_id, r, false) }, '✕'))),
        h('button', { type: 'button', class: 'btn sm ghost', onclick: () => pickRole(u, r) }, '+'))))))))], { flush: true });
  return [
    card(tx('types'), h('div', { class: 'tw' }, h('table', { class: 't' },
      h('thead', null, h('tr', null, ...(['code', 'name', 'cycle', 'cls', 'ackCol', 'active'] as TKey[]).map((k) => h('th', null, tx(k))))),
      h('tbody', null, typeRows.map((y) => h('tr', null, h('td', null, h('span', { class: 'ref' }, y.code)), h('td', null, typeName(y.code)), h('td', null, String(y.cycle)),
        h('td', null, y.cls), h('td', null, y.ack ? tx('yes') : tx('no2')), h('td', null, y.active ? tx('yes') : tx('no2'))))))),
      { flush: true, acts: [h('button', { class: 'btn sm', onclick: editSettings }, tx('edit'))] }),
    card(null, h('div', { class: 'sm' }, `${tx('format')}: ${set.format} · ${tx('firstVer')}: ${set.first_ver} · ${tx('remindDays')}: ${set.remind_days}`)),
    card(tx('docCodes'), [h('div', { class: 'xs mut' }, tx('docCodesHelp')), h('div', { class: 'tw' }, h('table', { class: 't' },
      h('thead', null, h('tr', null, h('th', null, tx('unit')), h('th', null, tx('docCode')))),
      h('tbody', null, units.filter((u) => u.active).map((u) => h('tr', null, h('td', null, h('span', { class: 'ref' }, u.code), ' ', u.name),
        h('td', { class: 'mono' }, u.doc_code ?? '—'))))))], { flush: true, acts: [h('button', { class: 'btn sm', onclick: editCodes }, tx('edit'))] }),
    roleCard,
  ];
}

function editCodes() {
  const rows = units.filter((u) => u.active).map((u) => ({ u, inp: h('input', { value: u.doc_code ?? '', maxlength: 10, size: 8 }) as HTMLInputElement }));
  const { close } = sheet(tx('docCodes'), [h('div', { class: 'xs mut' }, tx('docCodesHelp')), h('div', { class: 'tw' }, h('table', { class: 't' },
    h('thead', null, h('tr', null, h('th', null, tx('unit')), h('th', null, tx('docCode')))),
    h('tbody', null, rows.map(({ u, inp }) => h('tr', null, h('td', null, h('span', { class: 'ref' }, u.code), ' ', u.name), h('td', null, inp))))))],
    [h('button', { type: 'submit', class: 'btn p' }, tx('save'))], async () => {
      const changed = rows.filter(({ u, inp }) => inp.value.trim().toUpperCase() !== (u.doc_code ?? '')).map(({ u, inp }) => ({ unit_id: u.id, doc_code: inp.value }));
      if (!changed.length) { close(); return; }
      if (!(await mfa())) return;
      try { await rpc('dc_unit_codes_save', { p: changed }); } catch { return; }
      close(); toast(tx('saved')); await refresh();
    });
}

function pickRole(u: Unit, r: 'controller' | 'approver' | 'delegate') {
  const p = personSelect(null, false);
  const { close } = sheet(`${u.code} · ${r === 'controller' ? tx('controller') : r === 'approver' ? tx('approverRole') : tx('delegate')}`, [field(tx('pick'), p, { full: true })],
    [h('button', { type: 'submit', class: 'btn p' }, tx('add'))], async () => { if (await setRole(u.id, p.value, r, true)) close(); });
}

async function setRole(unit: string, emp: string, role: string, on: boolean) {
  if (!(await mfa())) return false;
  try { await rpc('dc_role_set', { p_unit: unit, p_employee: emp, p_role: role, p_on: on }); } catch { return false; }
  toast(tx('saved')); await refresh(); return true;
}

function editSettings() {
  const rows = set.types.map((y) => ({ ...y }));
  const body = h('tbody');
  const draw = () => body.replaceChildren(...rows.map((y, i) => h('tr', null,
    h('td', null, h('input', { value: y.code, size: 5, oninput: (e: Event) => { y.code = (e.target as HTMLInputElement).value.toUpperCase().trim(); } })),
    h('td', null, h('input', { value: y.name, oninput: (e: Event) => { y.name = (e.target as HTMLInputElement).value; } })),
    h('td', null, h('input', { value: y.name_th ?? '', oninput: (e: Event) => { y.name_th = (e.target as HTMLInputElement).value; } })),
    h('td', null, h('input', { type: 'number', min: 1, max: 120, value: String(y.cycle), oninput: (e: Event) => { y.cycle = +(e.target as HTMLInputElement).value || 12; } })),
    h('td', null, h('select', { onchange: (e: Event) => { y.cls = (e.target as HTMLSelectElement).value; } }, set.class_levels.map((c) => opt(c, c, c === y.cls)))),
    h('td', null, h('input', { type: 'checkbox', checked: y.ack, onchange: (e: Event) => { y.ack = (e.target as HTMLInputElement).checked; } })),
    h('td', null, h('input', { type: 'checkbox', checked: y.active, onchange: (e: Event) => { y.active = (e.target as HTMLInputElement).checked; } })),
    h('td', null, h('button', { type: 'button', class: 'lnk', onclick: () => { rows.splice(i, 1); draw(); } }, tx('remove'))))));
  draw();
  const fmt = h('input', { value: set.format, required: true }) as HTMLInputElement;
  const first = h('input', { value: set.first_ver }) as HTMLInputElement;
  const remind = h('input', { type: 'number', min: 1, max: 365, value: String(set.remind_days) }) as HTMLInputElement;
  const { close } = sheet(tx('settings'), [
    h('div', { class: 'tw' }, h('table', { class: 't' }, h('thead', null, h('tr', null, ...(['code', 'name', 'nameTh', 'cycle', 'cls', 'ackCol', 'active'] as TKey[]).map((k) => h('th', null, tx(k))), h('th', null, ''))), body)),
    h('button', { type: 'button', class: 'btn sm', onclick: () => { rows.push({ code: '', name: '', name_th: '', cycle: 12, cls: 'Internal', ack: false, active: true }); draw(); } }, tx('addType')),
    h('div', { class: 'fg' }, field(tx('format'), fmt, { help: tx('formatHelp'), full: true }), field(tx('firstVer'), first), field(tx('remindDays'), remind)),
  ], [h('button', { type: 'submit', class: 'btn p' }, tx('save'))], async () => {
    if (!(await mfa())) return;
    try { await rpc('dc_settings_save', { p: { types: rows, format: fmt.value, first_ver: first.value, remind_days: remind.value, class_levels: set.class_levels } }); } catch { return; }
    close(); toast(tx('saved')); await refresh();
  });
}

void start();
