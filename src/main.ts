import './shared/fonts';
import './shared/styles.css';
import './app.css';
import { sb, whoami, errText, type Whoami } from './shared/supabase';
import { requireSession, ensureMfa, signOut, notice, confirmItsYou } from './shared/auth';
import { h, mount, toast, fmtDate, fmtDateTime } from './shared/ui';
import { t, lang } from './shared/i18n';
import { shell, card, field, sheet } from './shared/shell';
import { navGroups } from './shared/nav';
import { tx, type TKey } from './text';
import { ty, type T2 } from './text2';
import type { CheckResult, FillData } from './docx';
const wordTools = () => import('./docx');

type DType = { code: string; name: string; name_th?: string; cycle: number; cls: string; ack: boolean; active: boolean };
type Settings = { types: DType[]; format: string; first_ver: string; remind_days: number; class_levels: string[]; fonts?: string[]; company?: string | null; company_th?: string | null; page_styles?: PageStyle[]; logo_path?: string | null };
type PageStyle = { key: string; name: string; name_th?: string; header: string[]; footer: string[] };
type Layout = { style?: string | null; cover?: boolean; toc?: boolean; history?: boolean };
type Me = { admin: boolean; rights?: string[]; controls: string[]; approves: string[]; to_check: number; to_approve: number; reviews_due: number; to_ack: number; to_send?: number; to_accept?: number; my_waiting?: number };
type Lib = { id: string; no: string; title: string; title_th: string | null; type_code: string; type_name: string; unit_name: string; classification: string;
  version: string; effective_on: string; next_review: string | null; status: string; read_ack: boolean; acked: boolean; pdf_path: string | null; from_design?: boolean; form_path?: string | null; form_name?: string | null };
type Doc = { id: string; no: string; title: string; title_th: string | null; type_code: string; type_name: string; unit_id: string; unit_name: string; classification: string;
  owner_id: string | null; owner_name: string | null; checker_id: string | null; checker_name: string | null; approver_id: string | null; approver_name: string | null;
  review_cycle: number; read_ack: boolean; scope: 'all' | 'units'; units: string[]; description: string | null; status: string; version: string | null;
  effective_on: string | null; next_review: string | null; pdf_path: string | null; source_path: string | null; source_name: string | null; manages: boolean; from_design?: boolean; registered?: boolean;
  open_change: { id: string; kind: string; status: string } | null };
type Change = { id: string; kind: string; version: string | null; note: string | null; status: string; pdf_path: string | null; source_path: string | null; source_name: string | null;
  requested_by: string | null; requested_at: string; checked_by: string | null; checked_at: string | null; check_note: string | null;
  decided_by: string | null; decided_at: string | null; decision_note: string | null; check_result?: CheckResult | null; from_design?: boolean };
type QItem = Change & { doc_id: string; no: string; title: string; unit_name: string; step: 'check' | 'approve'; current_version: string | null; mine?: boolean; can_decide?: boolean; waiting_for?: string | null };
type Unit = { id: string; code: string; name: string; parent_id: string | null; active: boolean; doc_code: string | null };
type Person = { id: string; full_name: string; unit_id: string | null };
type FType = 'heading' | 'info' | 'text' | 'long' | 'number' | 'date' | 'choice' | 'checks' | 'yesno' | 'rating' | 'table' | 'photo' | 'file' | 'signature' | 'auto';
type Field = { key: string; label: string; label_th?: string; type: FType; required?: boolean; options?: string[]; columns?: { key: string; label: string }[]; help?: string; source?: 'unit' | 'period' | 'name' | 'date' };
type Tpl = { id: string; no: string; title: string; title_th: string | null; unit_name: string; version: string | null; source_path: string | null; source_name: string | null; pdf_path: string | null };
type Form = { id: string; doc_id: string; no: string; title: string; title_th: string | null; version: string | null; status: string; unit_name: string; fields: Field[]; draft_fields: Field[] | null; fields_version: string | null; manages: boolean; layout: Layout; draft_layout: Layout | null };
type Period = { start: string; end: string; due: string };
type SubRow = { id: string; unit_id: string; period_start: string; status: 'submitted' | 'accepted' | 'returned'; submitted_at: string; submitted_by: string | null; review_note: string | null };
type Req = { id: string; title: string; title_th: string | null; owner_unit: string; owner_unit_name: string; kind: 'form' | 'file'; form_id: string | null; form_doc_id: string | null; form_no: string | null;
  form_title: string | null; form_version: string | null; form_fields: Field[] | null; frequency: 'monthly' | 'quarterly' | 'yearly' | 'once'; due_days: number; starts_on: string;
  ends_on: string | null; units: string[]; submitters: string[]; instructions: string | null; active: boolean; sets: boolean; my_units: string[]; periods: Period[]; subs: SubRow[] ; no_sender?: string[] };
type Role = { unit_id: string; employee_id: string; role: 'controller' | 'approver' | 'delegate'; name: string };

const TABS = ['dashboard', 'work', 'library', 'register', 'templates', 'reports', 'settings'] as const;
type Tab = typeof TABS[number];
const SIDE: readonly string[] = ['dashboard', 'work'];
const root = document.getElementById('app')!;
let me: Whoami;
let dm: Me = { admin: false, controls: [], approves: [], to_check: 0, to_approve: 0, reviews_due: 0, to_ack: 0 };
let set: Settings = { types: [], format: '', first_ver: '1.0', remind_days: 60, class_levels: [] };
let logoUrl = '';
let tpls: Tpl[] = [], forms: Form[] = [], reqs: Req[] = [];
let lib: Lib[] = [], reg: Doc[] = [], queue: QItem[] = [], units: Unit[] = [], people: Person[] = [], roles: Role[] = [];
/** The page in the address: Self/Team in the menu opens the overview, shown as #team (old #dashboard links still work). */
const hashKey = () => { const k = location.hash.slice(1); return k === 'team' ? 'dashboard' : k === 'approvals' ? 'work' : k; };
// My work's own tabs; old #approvals links open Approve
type WTab = 'draft' | 'review' | 'send' | 'check' | 'approve';
let wTab: WTab | null = location.hash === '#approvals' ? 'approve' : null;
let tab: Tab = (TABS as readonly string[]).includes(hashKey()) ? hashKey() as Tab : 'library';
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
// what the person may do here (Admin > Users Management > Roles & rights)
const may = (r: string) => Boolean(me.access.admin) || (dm.rights ?? (dm.admin ? ['doc.any', 'roles.set', 'settings', 'styles'] : [])).includes(r);
const anySettings = () => may('settings') || may('roles.set') || may('styles');
const canCreate = () => dm.admin || dm.controls.length > 0;
/** In the register: everything except a form that is still being designed before it is submitted. */
const inReg = (x: { registered?: boolean }) => x.registered !== false;
const designsOnly = () => reg.filter((x) => !inReg(x) && x.manages);
/** A form's number, or a "not in the register yet" mark for a design that has no number yet. */
const formNo = (docId: string, no: string) => (reg.some((x) => x.id === docId && !inReg(x)) ? h('span', { class: 'pill amb' }, ty('notInReg')) : h('b', null, no));
const canSetReq = () => dm.admin || dm.controls.length > 0 || dm.approves.length > 0;
const goTab = (k: Tab) => { if (!leaveBuilder()) return; builder = null; tab = k; openDoc = null; history.replaceState(null, '', '#' + k); render(); };
const tabsFor = () => TABS.filter((k) => !SIDE.includes(k) && (k !== 'settings' || anySettings()) && (k !== 'register' || dm.admin || reg.length > 0 || canCreate())
  && (k !== 'templates' || tpls.length > 0 || forms.length > 0 || canCreate()) && (k !== 'reports' || reqs.length > 0 || canSetReq()));

async function rpc<T = unknown>(fn: string, args: Record<string, unknown>): Promise<T> {
  const { data, error } = await sb.rpc(fn, args);
  if (error) { toast(errText(error), 'err'); throw error; }
  return data as T;
}
async function mfa() { return ensureMfa(root, render); }

async function openFile(path: string | null) {
  if (!path) return;
  // open the tab now, while the click still counts, then send it to the file; the app tab stays where it is
  // ('noopener' would make window.open return nothing, and the file would load in this tab instead)
  const w = window.open('', '_blank');
  if (w) w.opener = null;
  const { data, error } = await sb.storage.from('dc-files').createSignedUrl(path, 300);
  if (error || !data) { w?.close(); toast(errText(error), 'err'); return; }
  if (w) w.location.href = data.signedUrl; else if (!window.open(data.signedUrl, '_blank')) location.href = data.signedUrl;
}

async function start() {
  await requireSession(root);
  try { me = await whoami(); } catch (e) { notice(root, tx('title'), errText(e)); return; }
  if (!me.employee) { notice(root, tx('title'), t('notLinked'), h('button', { class: 'go', onclick: signOut }, t('signOut'))); return; }
  try { await loadAll(); } catch (e) { notice(root, tx('title'), errText(e), h('a', { class: 'go', href: '../' }, '← ' + t('appName'))); return; }
  // Search opens a document with #open=<id>: the register entry for its controllers, else the library filtered to its number
  const oid = /^#open=([0-9a-f-]{36})$/.exec(location.hash)?.[1];
  if (oid) {
    const rd = reg.find((x) => x.id === oid), ld = lib.find((x) => x.id === oid);
    if (rd) { tab = 'register'; openDoc = rd; } else { tab = 'library'; if (ld) fq = ld.no; }
    history.replaceState(null, '', '#' + tab);
  }
  const view = /^#view=([0-9a-f-]{36})$/.exec(location.hash)?.[1];
  if (view) { tab = 'library'; history.replaceState(null, '', '#library'); }
  if (!tabsFor().includes(tab as never) && !SIDE.includes(tab)) tab = 'library';
  render();
  if (view) void viewDesign(view);
}

async function loadAll() {
  const [m, s, l, r, q, u, p, ro, tp, fo, rq] = await Promise.all([
    sb.rpc('dc_me'), sb.rpc('dc_settings'), sb.rpc('dc_library'), sb.rpc('dc_register'), sb.rpc('dc_queue'),
    sb.from('units').select('id, code, name, parent_id, active, doc_code').order('code'), sb.rpc('dc_people'), sb.rpc('dc_roles'),
    sb.rpc('dc_templates'), sb.rpc('dc_forms'), sb.rpc('dc_requirements'),
  ]);
  for (const x of [m, s, l, r, q]) if (x.error) throw x.error;
  dm = m.data as Me; set = s.data as Settings; lib = l.data as Lib[]; reg = r.data as Doc[]; queue = q.data as QItem[];
  tpls = (tp.data ?? []) as Tpl[]; forms = (fo.data ?? []) as Form[]; reqs = (rq.data ?? []) as Req[];
  units = (u.data ?? []) as Unit[]; people = (p.data ?? []) as Person[]; roles = (ro.data ?? []) as Role[];
  if (openDoc) openDoc = reg.find((x) => x.id === openDoc!.id) ?? null;
  logoUrl = '';
  if (set.logo_path) { const { data } = await sb.storage.from('dc-files').createSignedUrl(set.logo_path, 3600); logoUrl = data?.signedUrl ?? ''; }
}
async function refresh() { await loadAll(); render(); }

function render() {
  const waiting = myDrafts().filter((x) => !x.open_change).length + myForms().length + myReviews().length + (dm.to_send ?? 0) + (dm.to_accept ?? 0) + dm.to_check + dm.to_approve;
  const acts: Node[] = [];
  if (tab === 'register' && !openDoc && canCreate()) acts.push(h('button', { class: 'btn p', onclick: () => editDoc() }, '+ ' + tx('newDoc')));
  if (tab === 'templates' && canCreate() && !builder) acts.push(h('button', { class: 'btn', onclick: () => newForm() }, '+ ' + ty('newForm')));
  if (tab === 'reports' && canSetReq()) acts.push(h('button', { class: 'btn p', onclick: () => editReq() }, '+ ' + ty('newReq')));
  const view = shell({
    root, active: tab === 'dashboard' ? 'dash' : tab === 'work' ? 'work' : 'dc', brand: tx('title'),
    groups: navGroups(me, '../', { dash: { href: undefined, onclick: () => goTab('dashboard') }, work: { href: undefined, onclick: () => goTab('work'), count: waiting || undefined } }),
    title: openDoc ? `${openDoc.no} · ${title(openDoc)}` : tx(tab), crumb: tx('title'), user: me.employee?.email ?? '', acts, onLang: render, tab: openDoc ? 'register' : tab,
    tabs: tabsFor().map((k) => ({ key: k, label: tx(k), onclick: () => goTab(k), })),
  });
  mount(view, openDoc ? docView(openDoc) : tab === 'dashboard' ? dashboardView() : tab === 'work' ? workView() : tab === 'register' ? registerView()
    : tab === 'settings' ? settingsView() : tab === 'templates' ? templatesView() : tab === 'reports' ? reportsView() : libraryView());
}

// ---------- dashboard and my work ----------
function dashboardView(): Node[] {
  const late = reg.filter((x) => inReg(x) && reviewLate(x));
  return [
    h('div', { class: 'kpis' },
      kpi(lib.length, tx('inLibrary'), '', () => goTab('library')),
      kpi(dm.to_ack, tx('toAck'), dm.to_ack ? 'amb' : '', () => { location.href = '../selfservice/#docs'; }),
      kpi(dm.to_check + dm.to_approve, `${tx('toCheck')} / ${tx('toApprove')}`, dm.to_check + dm.to_approve ? 'amb' : '', () => { wTab = dm.to_approve ? 'approve' : 'check'; goTab('work'); }),
      kpi(dm.reviews_due, tx('reviewsDue'), late.length ? 'red' : dm.reviews_due ? 'amb' : '', () => goTab('work'))),
    reg.length ? card(tx('register'), h('div', { class: 'tw' }, h('table', { class: 't' },
      h('thead', null, h('tr', null, h('th', null, tx('status')), h('th', null, ''))),
      h('tbody', null, ['Draft', 'In review', 'Effective', 'Under revision', 'Obsolete'].map((s) => h('tr', null, h('td', null, stPill(s)),
        h('td', { class: 'mono' }, String(reg.filter((x) => inReg(x) && x.status === s).length))))))), { flush: true }) : null,
    h('div', { class: 'mut sm' }, tx('egrcNote')),
  ].filter(Boolean) as Node[];
}

/** My document work: drafts I am writing, changes in progress, forms I am designing, reviews due and reports. Checking and approving live in Approvals; reading in Self > Documents. */
const myDrafts = () => reg.filter((x) => inReg(x) && x.manages && (x.status === 'Draft' || x.open_change !== null));
const myForms = () => forms.filter((f) => f.manages && (!!f.draft_fields || reg.some((x) => x.id === f.doc_id && !inReg(x))));
const myReviews = () => reg.filter((x) => x.manages && x.status === 'Effective' && !x.open_change && x.next_review
  && x.next_review <= new Date(Date.now() + 7 * 3600e3 + reviewWindow(x.review_cycle) * 864e5).toISOString().slice(0, 10));
/** Days before the next review that it counts as due: the reminder setting, but at most a third of the review cycle. */
function reviewWindow(cycle: number | null) { return Math.min(set.remind_days, Math.max(1, Math.floor((cycle ?? 12) * 30 / 3))); }
function workView(): Node[] {
  const drafts = myDrafts().filter((x) => !x.open_change), changes = myDrafts().filter((x) => x.open_change), fdrafts = myForms(), reviews = myReviews();
  const sendRows = toSendRows(), nSend = sendRows.length, nAccept = dm.to_accept ?? 0;
  const bare = designsOnly().filter((x) => !forms.some((f) => f.doc_id === x.id));
  const toCheck = queue.filter((q) => q.can_decide !== false && q.step === 'check'), toApprove = queue.filter((q) => q.can_decide !== false && q.step === 'approve');
  const counts: Record<WTab, number> = { draft: drafts.length + fdrafts.length + bare.length, review: reviews.length + changes.length + nAccept, send: nSend, check: toCheck.length, approve: toApprove.length };
  if (!wTab) wTab = counts.approve ? 'approve' : counts.check ? 'check' : counts.send ? 'send' : counts.review ? 'review' : 'draft';
  const strip = h('div', { class: 'ptabs' }, ([['draft', ty('wt_draft')], ['review', ty('wt_review')], ['check', tx('toCheck')], ['approve', tx('toApprove')], ['send', ty('submission')]] as [WTab, string][])
    .map(([k, l]) => h('button', { class: wTab === k ? 'on' : '', onclick: () => { wTab = k; render(); } }, l, counts[k] ? h('span', { class: 'cnt' }, String(counts[k])) : null)));
  const openD = (x: Doc) => () => { openDoc = x; tab = 'register'; render(); window.scrollTo(0, 0); };
  const empty = (k: T2) => h('div', { class: 'empty' }, ty(k));
  let body: (Node | null)[] = [];
  if (wTab === 'draft') {
    body = [
      drafts.length ? card(`${ty('myDrafts')} (${drafts.length})`, h('ul', { class: 'list' }, drafts.map((x) => h('li', { class: 'r', onclick: openD(x) },
        h('div', { class: 'grow' }, h('div', null, h('b', null, x.no), ' · ', title(x)), h('div', { class: 'xs mut' }, ty('draftNext'))), stPill(x.status)))), { flush: true }) : null,
      fdrafts.length || bare.length ? card(`${ty('formsDesigning')} (${fdrafts.length + bare.length})`, h('ul', { class: 'list' }, [
        ...fdrafts.map((f) => ({ id: f.doc_id, no: f.no, t: title(f), unit: f.unit_name })), ...bare.map((x) => ({ id: x.id, no: x.no, t: title(x), unit: x.unit_name }))].map((f) =>
        h('li', { class: 'r', onclick: () => openBuilder(f.id) },
          h('div', { class: 'grow' }, h('div', null, formNo(f.id, f.no), ' · ', f.t), h('div', { class: 'xs mut' }, `${reg.some((x) => x.id === f.id && !inReg(x)) ? ty('designNext') : ty('draftWaiting')} · ${f.unit}`)),
          h('span', { class: 'btn sm' }, ty('design'))))), { flush: true }) : null,
    ];
    if (!drafts.length && !fdrafts.length && !bare.length) body = [empty('wt_draftNone')];
  } else if (wTab === 'review') {
    const waitOf = (x: Doc) => queue.find((q) => q.doc_id === x.id);
    body = [
      changes.length ? card(`${ty('myWaiting')} (${changes.length})`, h('ul', { class: 'list' }, changes.map((x) => { const q = waitOf(x);
        return h('li', { class: 'r', onclick: openD(x) }, h('div', { class: 'grow' }, h('div', null, h('b', null, x.no), ' · ', title(x)),
          h('div', { class: 'xs mut' }, `${tx(('k_' + x.open_change!.kind) as TKey)} · ${q?.waiting_for ? `${q.step === 'check' ? ty('waitCheck') : ty('waitApprove')}: ${q.waiting_for}` : ty('sentForApproval')}`)), stPill(x.status)); })), { flush: true }) : null,
      reviews.length ? card(`${tx('reviewsDue')} (${reviews.length})`, h('ul', { class: 'list' }, reviews.map((x) => h('li', { class: 'r', onclick: openD(x) },
        h('div', { class: 'grow' }, h('div', null, h('b', null, x.no), ' · ', title(x)), h('div', { class: 'xs mut' }, `${tx('nextReview')} ${d(x.next_review)}`)),
        reviewLate(x) ? h('span', { class: 'pill red' }, tx('overdue')) : null))), { flush: true }) : null,
      nAccept ? card(ty('reports'), h('ul', { class: 'list' },
        h('li', { class: 'r', onclick: () => goTab('reports') }, h('div', { class: 'grow' }, ty('toAccept')), h('span', { class: 'pill amb' }, String(nAccept)))), { flush: true }) : null,
    ];
    if (!changes.length && !reviews.length && !nAccept) body = [empty('wt_reviewNone')];
  } else if (wTab === 'send') {
    body = [sendRows.length ? card(`${ty('submission')} (${sendRows.length})`, h('ul', { class: 'list' }, sendRows), { flush: true }) : empty('nothingToSend')];
  } else {
    const items = wTab === 'check' ? toCheck : toApprove;
    body = items.length ? approvalCards(items) : [empty(wTab === 'check' ? 'wt_checkNone' : 'wt_approveNone')];
    if (wTab === 'approve') body.push(h('div', { class: 'mut sm' }, ty('approvalsHelp')));
  }
  return [strip, ...(body.filter(Boolean) as Node[])];
}

/** Requests I can check or approve now. My own requests waiting show in My work, with who they wait for. */
function approvalCards(act: QItem[]): Node[] {
  const line = (q: QItem) => h('div', { class: 'grow' }, h('div', null, h('b', null, q.no), ' · ', q.title), h('div', { class: 'xs mut' },
    `${tx(('k_' + q.kind) as TKey)}${q.version ? ' v' + q.version : ''} · ${q.unit_name} · ${tx('requestedBy')} ${q.requested_by ?? ''} · ${fmtDateTime(q.requested_at, lang)}`),
    q.note ? h('div', { class: 'sm pre' }, q.note) : null, q.check_result ? checkLine(q.check_result) : null, q.check_note ? h('div', { class: 'xs mut' }, `${tx('checker')}: ${q.checked_by ?? ''} · ${q.check_note}`) : null,
    q.mine && q.can_decide ? h('div', { class: 'xs amb' }, ty('selfOnlyAdmin')) : null);
  const files = (q: QItem) => [q.from_design ? h('button', { class: 'btn sm', onclick: () => viewDesign(q.doc_id, { draft: true, version: q.version }) }, ty('openDesign')) : null, q.pdf_path ? h('button', { class: 'btn sm', onclick: () => openFile(q.pdf_path) }, tx('openPdf')) : null,
    q.source_path ? h('button', { class: 'btn sm', onclick: () => openFile(q.source_path) }, tx('source')) : null];
  return [
    act.length ? card(`${tx('toCheck')} / ${tx('toApprove')} (${act.length})`, h('ul', { class: 'list' }, act.map((q) => h('li', null, line(q),
      h('div', { class: 'row' }, ...files(q), h('button', { class: 'btn sm p', onclick: () => decide(q) }, q.step === 'check' ? tx('check') : tx('approve'))))))) : null,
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
    q.mine ? h('div', { class: 'banner warn' }, ty('selfOnlyAdminLong')) : h('div'),
    q.check_result ? checkView(q.check_result) : h('div'),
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
          x.pdf_path ? h('button', { class: 'btn sm', onclick: () => openFile(x.pdf_path) }, tx('openPdf')) : x.from_design ? h('button', { class: 'btn sm', onclick: () => viewDesign(x.id) }, ty('openDoc')) : null,
          x.form_path ? h('button', { class: 'btn sm', title: x.form_name ?? '', onclick: () => openFile(x.form_path!) }, ty('dlForm')) : null,
          x.read_ack && !x.acked ? h('a', { class: 'btn sm', href: '../selfservice/#docs', title: ty('readInSelf') }, ty('readInSelfBtn')) : null))))))) :
      h('div', { class: 'empty' }, tx('nothing')), { flush: true }),
  ];
}

// ---------- register ----------
function registerView(): Node[] {
  const q = fq.toLowerCase();
  const rows = reg.filter((x) => inReg(x) && (!q || `${x.no} ${x.title} ${x.title_th ?? ''}`.toLowerCase().includes(q)) && (!fType || x.type_code === fType)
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

function adminDelete(x: Doc) {
  const why = h('textarea', { rows: 2, required: true, maxlength: 200 });
  const no = h('input', { required: true, autocomplete: 'off', placeholder: x.no });
  const sh = sheet(`${ty('adminDelete')} · ${x.no}`, [
    h('div', { class: 'banner bad' }, ty('adminDeleteWarn')),
    field(ty('adminDeleteWhy'), why, { full: true }),
    field(`${ty('adminDeleteType')} ${x.no}`, no, { full: true }),
  ], [h('button', { class: 'btn d', type: 'submit' }, ty('adminDelete'))], async () => {
    if (no.value.trim() !== x.no) { toast(ty('adminDeleteNo'), 'err'); return; }
    if (!(await confirmItsYou())) return;
    let res: { no: string; files: string[] };
    try { res = await rpc('dc_delete', { p_doc: x.id, p_reason: why.value.trim() }) as { no: string; files: string[] }; } catch { return; }
    if (res.files.length) await sb.storage.from('dc-files').remove(res.files);
    sh.close(); toast(ty('adminDeleted')); openDoc = null; await refresh();
  });
}

function docView(x: Doc): Node[] {
  const box = h('div', null, h('div', { class: 'empty' }, h('span', { class: 'spin sm', role: 'status', 'aria-label': '…' })));
  void sb.rpc('dc_doc', { p_id: x.id }).then(({ data, error }) => {
    if (error) { box.replaceChildren(h('div', { class: 'banner bad' }, errText(error))); return; }
    const info = data as { changes: Change[]; acks: number };
    box.replaceChildren(card(tx('history'), info.changes.length ? h('ul', { class: 'list' }, info.changes.map((c) => h('li', null,
      h('div', { class: 'grow' },
        h('div', null, h('b', null, tx(('k_' + c.kind) as TKey)), c.version && ['new', 'change'].includes(c.kind) ? ` · v${c.version}` : '', ' ', cPill(c.status)),
        h('div', { class: 'xs mut' }, `${tx('requestedBy')} ${c.requested_by ?? ''} · ${fmtDateTime(c.requested_at, lang)}`),
        c.note ? h('div', { class: 'sm pre' }, c.note) : null,
        c.check_result ? checkLine(c.check_result) : null,
        c.checked_at ? h('div', { class: 'xs mut' }, `${tx('checker')}: ${c.checked_by ?? ''} · ${fmtDateTime(c.checked_at, lang)}${c.check_note ? ' · ' + c.check_note : ''}`) : null,
        c.decided_at ? h('div', { class: 'xs mut' }, `${tx('approver')}: ${c.decided_by ?? ''} · ${fmtDateTime(c.decided_at, lang)}${c.decision_note ? ' · ' + c.decision_note : ''}`) : null),
      h('div', { class: 'row' }, c.from_design ? h('span', { class: 'pill' }, ty('fromDesignPill')) : null, c.pdf_path ? h('button', { class: 'btn sm', onclick: () => openFile(c.pdf_path) }, 'PDF') : null,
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
  // Admin only: delete the whole document (every version and its files), with a reason; kept in the audit log
  if (may('doc.delete')) acts.push(h('button', { class: 'btn sm ghost d', onclick: () => adminDelete(x) }, ty('adminDelete')));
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
          row('current', !x.pdf_path && !x.from_design && x.source_path && x.version ? h('button', { class: 'btn sm', onclick: () => openFile(x.source_path) }, x.source_name ?? tx('source')) : x.from_design && !x.pdf_path && x.version ? h('button', { class: 'btn sm', onclick: () => viewDesign(x.id) }, ty('openDoc')) : x.pdf_path ? h('span', { class: 'row' }, h('button', { class: 'btn sm', onclick: () => openFile(x.pdf_path) }, tx('openPdf')),
            x.source_path ? h('button', { class: 'btn sm', onclick: () => openFile(x.source_path) }, x.source_name ?? tx('source')) : null) : '—'))),
      x.description ? h('div', { class: 'sm pre' }, x.description) : h('div'),
    ], { acts }),
    box,
  ];
}

function personSelect(sel: string | null, allowEmpty = true) {
  return h('select', null, allowEmpty ? opt('', tx('none'), !sel) : null, people.map((p) => opt(p.id, p.full_name, p.id === sel))) as HTMLSelectElement;
}

function editDoc(x?: Doc, o: { register?: boolean } = {}) {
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
  if (o.register) type.disabled = true;
  const { close } = sheet(o.register ? ty('submitReg') : x ? `${tx('edit')} · ${x.no}` : tx('newDoc'), [
    o.register ? h('div', { class: 'xs mut' }, ty('submitRegHelp')) : h('div'),
    h('div', { class: 'fg' }, field(tx('docTitle'), ttl, { full: true }), field(tx('titleTh'), ttlTh, { full: true }), field(tx('type'), type), field(tx('unit'), unit),
      field(tx('classification'), cls), field(tx('reviewCycle'), cycle), field(tx('owner'), owner), field(tx('checker'), checker, { help: tx('checkerHelp') }),
      field(tx('approver'), approver, { help: tx('approverHelp') }), field(tx('scope'), scope),
      h('label', { class: 'chk' }, ackBox, ' ', tx('readAck')), field(tx('description'), desc, { full: true })),
    unitWrap,
  ], [h('button', { type: 'submit', class: 'btn p' }, tx('save'))], async () => {
    let saved: Doc;
    try {
      saved = await rpc<Doc>(o.register ? 'dc_design_register' : 'dc_doc_save', { p: { id: x?.id, title: ttl.value, title_th: ttlTh.value, type_code: type.value, unit_id: unit.value, classification: cls.value,
        owner_id: owner.value, checker_id: checker.value, approver_id: approver.value, review_cycle: cycle.value, read_ack: ackBox.checked, scope: scope.value,
        units: [...picked], description: desc.value } });
    } catch { return; }
    close(); toast(o.register ? ty('registeredAs').replace('{no}', saved.no) : tx('saved')); if (o.register) builder = null;
    await loadAll(); openDoc = reg.find((r) => r.id === saved.id) ?? null; tab = 'register'; history.replaceState(null, '', '#register'); render();
  });
}

function nextVersion(v: string | null) {
  if (!v) return set.first_ver || '1.0';
  const n = parseFloat(v);
  return Number.isFinite(n) ? `${Math.floor(n) + 1}.0` : v + '.1';
}

function request(x: Doc, kind: 'new' | 'change' | 'review' | 'retire') {
  const withFiles = kind === 'new' || kind === 'change';
  // A Form (FM) document can be issued from its design template, with no files to upload.
  const canDesign = withFiles && x.type_code === 'FM';
  const ds = canDesign ? designOf(x.id, true) : null;
  let useDesign = !!ds && (kind === 'new' || !!x.from_design || !x.pdf_path);
  const pdf = h('input', { type: 'file', accept: 'application/pdf,.pdf' }) as HTMLInputElement;
  // A form has no reading copy: its editable file is enough, and staff download it to fill in
  const isForm = x.type_code === 'FM';
  pdf.required = withFiles && !isForm;
  const src = h('input', { type: 'file', accept: '.doc,.docx,.xls,.xlsx,.ppt,.pptx,.odt,.ods' }) as HTMLInputElement;
  const ver = h('input', { value: nextVersion(kind === 'new' ? null : x.version), required: withFiles || undefined }) as HTMLInputElement;
  const note = h('textarea', { rows: 3, required: kind === 'change' || kind === 'retire' || undefined }) as HTMLTextAreaElement;
  const btn = h('button', { type: 'submit', class: `btn ${kind === 'retire' ? 'd' : 'p'}` }, tx('send')) as HTMLButtonElement;
  const ckBox = h('div');
  let ck: CheckResult | null = null, ckRun: Promise<void> = Promise.resolve();
  const runCheck = () => {
    ck = null; const f = src.files?.[0];
    if (!f || !/\.docx$/i.test(f.name)) { ckBox.replaceChildren(); return; }
    ckBox.replaceChildren(h('div', { class: 'xs mut' }, ty('ck_running')));
    ckRun = wordTools().then((w) => w.checkDocx(f, f.name, { no: x.no, version: ver.value.trim() || null, fonts: set.fonts ?? [] }))
      .then((r) => { ck = r; ckBox.replaceChildren(checkView(r, true)); })
      .catch(() => { ckBox.replaceChildren(h('div', { class: 'banner warn' }, ty('ck_failed'))); });
  };
  src.onchange = runCheck; ver.onchange = () => { if (src.files?.[0]) runCheck(); };
  const fileBox = h('div', { class: 'fg full' }, isForm ? field(ty('formFile'), src, { help: ty('formFileHelp'), full: true }) : null,
    field(isForm ? ty('formPdf') : tx('pdf'), pdf, { help: isForm ? ty('formPdfHelp') : tx('pdfHelp'), full: true }),
    !isForm ? field(tx('srcFile'), src, { help: tx('srcHelp'), full: true }) : null, h('div', { class: 'full' }, ckBox));
  const choice = (on: boolean, label: string, help: Node | string, dis = false) => h('label', { class: `dpick ${on ? 'on' : ''} ${dis ? 'dis' : ''}` },
    h('input', { type: 'radio', name: 'dsrc', checked: on, disabled: dis || undefined, onchange: () => { useDesign = label === ty('fromDesign'); drawPick(); } }),
    h('div', null, h('div', { class: 'sm' }, label), h('div', { class: 'xs mut' }, help)));
  const srcPick = h('div', { class: 'dpicks' });
  const drawPick = () => {
    pdf.required = withFiles && !useDesign && !isForm;
    fileBox.hidden = useDesign;
    const f = ds?.form;
    srcPick.replaceChildren(h('div', { class: 'dsec' }, ty('contentFrom')),
      choice(useDesign, ty('fromDesign'), ds
        ? h('span', null, `${ty('fromDesignHelp', ds.fields.filter((z) => z.type !== 'heading').length)}${f?.draft_fields ? ' ' + ty('designHasDraft') : ''} `,
          h('button', { type: 'button', class: 'lnk', onclick: (e: Event) => { e.preventDefault(); void viewDesign(x.id, { draft: true, version: ver.value.trim() || null }); } }, ty('preview')))
        : h('span', null, ty('noDesignYet'), ' ', h('button', { type: 'button', class: 'lnk', onclick: (e: Event) => { e.preventDefault(); close(); openBuilder(x.id); } }, ty('designIt'))), !ds),
      choice(!useDesign, ty('uploadFiles'), ty('uploadFilesHelp')));
  };
  const { close } = sheet(`${tx(('kd_' + kind) as TKey)} · ${x.no}`, [
    withFiles ? h('div', { class: 'fg' }, field(tx('verNo'), ver), canDesign ? h('div', { class: 'full' }, srcPick) : null, fileBox) : h('div'),
    field(kind === 'review' ? tx('reviewNote') : kind === 'retire' ? tx('retireNote') : tx('changeNote'), note, { full: true }),
  ], [btn], async () => {
    btn.disabled = true; btn.textContent = tx('uploading');
    await ckRun;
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
      const files = withFiles && !useDesign;
      if (files && isForm && !pdf.files?.[0] && !src.files?.[0]) { toast(ty('formFileNeeded'), 'err'); btn.disabled = false; btn.textContent = tx('send'); return; }
      const p = files ? await up(pdf.files?.[0]) : null;
      const s = files ? await up(src.files?.[0]) : null;
      await rpc('dc_change_submit', { p: { doc_id: x.id, kind, version: ver.value, note: note.value, pdf_path: p?.path ?? null, source_path: s?.path ?? null, source_name: s?.name ?? null,
        check: s && ck ? ck : null, from_design: withFiles && useDesign } });
    } catch (e) { toast(errText(e), 'err'); btn.disabled = false; btn.textContent = tx('send'); return; }
    close(); toast(tx('sent')); await refresh();
  });
  if (canDesign) drawPick();
}

// ---------- settings ----------
type STab = 'types' | 'units' | 'roles' | 'pages';
let sTab: STab = 'types';
function settingsView(): Node[] {
  const typeRows = set.types.map((y) => ({ ...y }));
  const roleCard = card(tx('roles'), [h('div', { class: 'xs mut' }, tx('rolesHelp')), h('div', { class: 'tw' }, h('table', { class: 't' },
    h('thead', null, h('tr', null, h('th', null, tx('unit')), h('th', null, tx('controller')), h('th', null, tx('approverRole')), h('th', null, tx('delegate')))),
    h('tbody', null, units.filter((u) => u.active).map((u) => h('tr', null, h('td', null, h('span', { class: 'ref' }, u.code), ' ', u.name),
      ...(['controller', 'approver', 'delegate'] as const).map((r) => h('td', null,
        ...roles.filter((x) => x.unit_id === u.id && x.role === r).map((x) => h('span', { class: 'pill' }, x.name, ' ',
          h('button', { type: 'button', class: 'lnk', onclick: () => setRole(u.id, x.employee_id, r, false) }, '✕'))),
        h('button', { type: 'button', class: 'btn sm ghost', onclick: () => pickRole(u, r) }, '+'))))))))], { flush: true });
  const stOk = (k: STab) => (k === 'roles' ? may('roles.set') : k === 'pages' ? may('styles') : may('settings'));
  if (!stOk(sTab)) sTab = (['types', 'units', 'roles', 'pages'] as STab[]).find(stOk) ?? sTab;
  const strip = h('div', { class: 'ptabs' }, ([['types', ty('st_types')], ['units', ty('st_units')], ['roles', tx('roles')], ['pages', ty('st_pages')]] as [STab, string][]).filter(([k]) => stOk(k))
    .map(([k, l]) => h('button', { class: sTab === k ? 'on' : '', onclick: () => { sTab = k; render(); } }, l)));
  if (sTab === 'units') return [strip, card(tx('docCodes'), [h('div', { class: 'xs mut' }, tx('docCodesHelp')), h('div', { class: 'tw' }, h('table', { class: 't' },
      h('thead', null, h('tr', null, h('th', null, tx('unit')), h('th', null, tx('docCode')))),
      h('tbody', null, units.filter((u) => u.active).map((u) => h('tr', null, h('td', null, h('span', { class: 'ref' }, u.code), ' ', u.name),
        h('td', { class: 'mono' }, u.doc_code ?? '—'))))))], { flush: true, acts: [h('button', { class: 'btn sm', onclick: editCodes }, tx('edit'))] })];
  if (sTab === 'roles') return [strip, roleCard];
  if (sTab === 'pages') return [strip, pageStylesCard()];
  return [strip,
    card(tx('types'), h('div', { class: 'tw' }, h('table', { class: 't' },
      h('thead', null, h('tr', null, ...(['code', 'name', 'cycle', 'cls', 'ackCol', 'active'] as TKey[]).map((k) => h('th', null, tx(k))))),
      h('tbody', null, typeRows.map((y) => h('tr', null, h('td', null, h('span', { class: 'ref' }, y.code)), h('td', null, typeName(y.code)), h('td', null, String(y.cycle)),
        h('td', null, y.cls), h('td', null, y.ack ? tx('yes') : tx('no2')), h('td', null, y.active ? tx('yes') : tx('no2'))))))),
      { flush: true, acts: [h('button', { class: 'btn sm', onclick: editSettings }, tx('edit'))] }),
    card(null, h('div', { class: 'sm' }, `${tx('format')}: ${set.format} · ${tx('firstVer')}: ${set.first_ver} · ${tx('remindDays')}: ${set.remind_days}`)),
  ];
}

// ---------- page styles (header and footer) ----------
const HDR_ITEMS = ['logo', 'company', 'title'] as const, FTR_ITEMS = ['no', 'version', 'class', 'page'] as const;
const styleName = (st: PageStyle) => (lang === 'th' && st.name_th ? st.name_th : st.name);
function pageStylesCard(): Node {
  const styles = set.page_styles ?? [];
  return card(ty('pageStyles'), [h('div', { class: 'xs mut' }, ty('pageStylesHelp')),
    h('ul', { class: 'list' }, styles.map((st) => h('li', null, h('div', { class: 'grow' }, h('b', null, styleName(st)),
      h('div', { class: 'xs mut' }, `${ty('headerItems')}: ${st.header.map((k) => ty(('hi_' + k) as T2)).join(', ') || '—'}`),
      h('div', { class: 'xs mut' }, `${ty('footerItems')}: ${st.footer.map((k) => ty(('hi_' + k) as T2)).join(', ') || '—'}`))))),
    h('div', { class: 'row' }, h('span', { class: 'sm' }, ty('logo') + ':'), logoUrl ? h('img', { class: 'logo-sm', src: logoUrl, alt: '' }) : h('span', { class: 'xs mut' }, ty('noLogo')))],
  { acts: [h('button', { class: 'btn sm', onclick: editPageStyles }, tx('edit'))] });
}
function editPageStyles() {
  const rows: PageStyle[] = structuredClone(set.page_styles ?? []);
  const box = h('div', { class: 'fdesign' });
  const logoIn = h('input', { type: 'file', accept: 'image/png,image/jpeg,image/webp' }) as HTMLInputElement;
  let dropLogo = false;
  const draw = () => box.replaceChildren(...rows.map((st, i) => {
    const chk = (list: string[], k: string) => h('label', null, h('input', { type: 'checkbox', checked: list.includes(k), onchange: (e: Event) => {
      const on = (e.target as HTMLInputElement).checked; const at = list.indexOf(k); if (on && at < 0) list.push(k); if (!on && at >= 0) list.splice(at, 1); } }), ' ', ty(('hi_' + k) as T2));
    return h('div', { class: 'frow' },
      h('div', { class: 'fg' }, field(ty('styleName'), h('input', { value: st.name, required: true, oninput: (e: Event) => { st.name = (e.target as HTMLInputElement).value; } })),
        field(ty('styleNameTh'), h('input', { value: st.name_th ?? '', oninput: (e: Event) => { st.name_th = (e.target as HTMLInputElement).value; } }))),
      h('div', { class: 'dsec' }, ty('headerItems')), h('div', { class: 'checks' }, HDR_ITEMS.map((k) => chk(st.header, k))),
      h('div', { class: 'dsec' }, ty('footerItems')), h('div', { class: 'checks' }, FTR_ITEMS.map((k) => chk(st.footer, k))),
      rows.length > 1 ? h('button', { type: 'button', class: 'btn sm ghost d', onclick: () => { rows.splice(i, 1); draw(); } }, ty('remove')) : h('div'));
  }), h('button', { type: 'button', class: 'btn sm', onclick: () => { rows.push({ key: 'style' + Math.random().toString(36).slice(2, 7), name: '', header: ['title'], footer: ['page'] }); draw(); } }, '+ ' + ty('addStyle')));
  draw();
  const btn = h('button', { type: 'submit', class: 'btn p' }, tx('save')) as HTMLButtonElement;
  const { close } = sheet(ty('pageStyles'), [box, h('div', { class: 'dsec' }, ty('logo')), h('div', { class: 'xs mut' }, ty('logoHelp')),
    h('div', { class: 'row' }, logoUrl ? h('img', { class: 'logo-sm', src: logoUrl, alt: '' }) : null, logoIn,
      set.logo_path ? h('label', { class: 'chk' }, h('input', { type: 'checkbox', onchange: (e: Event) => { dropLogo = (e.target as HTMLInputElement).checked; } }), ' ', ty('removeLogo')) : null)],
  [btn], async () => {
    if (!(await mfa())) return;
    btn.disabled = true;
    let logo = dropLogo ? null : set.logo_path ?? null;
    const f = logoIn.files?.[0];
    if (f) {
      if (f.size > 1e6 || !/^image\/(png|jpeg|webp)$/.test(f.type)) { toast(ty('logoBad'), 'err'); btn.disabled = false; return; }
      const path = `set/${crypto.randomUUID()}/${f.name.replace(/[^\w.\-]+/g, '_').slice(-60)}`;
      const { error } = await sb.storage.from('dc-files').upload(path, f, { contentType: f.type, upsert: false });
      if (error) { toast(errText(error), 'err'); btn.disabled = false; return; }
      logo = path;
    }
    try { await rpc('dc_page_styles_save', { p_styles: rows, p_logo: logo }); } catch { btn.disabled = false; return; }
    close(); toast(tx('saved')); await refresh();
  });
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

// ---------- Word check ----------
const ckText = (i: CheckResult['items'][number]) => ty(('ck_' + i.code) as T2, i.count, i.detail ?? '');
function checkView(r: CheckResult, sending = false): Node {
  const warn = r.items.filter((i) => i.level === 'warn'), info = r.items.filter((i) => i.level === 'info');
  return h('div', { class: `banner ${warn.length ? 'warn' : 'ok'}` },
    h('div', null, h('b', null, ty('ck_title')), ' · ', r.file),
    warn.length ? [h('div', null, ty('ck_warn')), h('ul', null, warn.map((i) => h('li', null, ckText(i))))] : h('div', null, ty('ck_ok')),
    info.length ? [h('div', { class: 'xs' }, ty('ck_info')), h('ul', { class: 'xs' }, info.map((i) => h('li', null, ckText(i))))] : null,
    sending && warn.length ? h('div', { class: 'xs' }, ty('ck_sendAnyway')) : null);
}
function checkLine(r: CheckResult): Node {
  const warn = r.items.filter((i) => i.level === 'warn');
  return h('div', { class: `xs ${warn.length ? 'red' : 'mut'}` }, `${ty('ck_title')}: ${warn.length ? warn.map(ckText).join(' ') : ty('ck_ok')}`);
}

// ---------- templates and fill-in forms ----------
const fLabel = (f: { label: string; label_th?: string }) => (lang === 'th' && f.label_th ? f.label_th : f.label);
const dl = (blob: Blob, name: string) => { const a = h('a', { href: URL.createObjectURL(blob), download: name }); document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 2000); };
const ANSWERLESS: FType[] = ['heading', 'info', 'signature', 'auto'];

function templatesView(): Node[] {
  if (builder) return builderView();
  const mine = reg.filter((x) => inReg(x) && x.manages && x.status !== 'Obsolete');
  return [
    card(ty('tplWord'), [h('div', { class: 'xs mut' }, ty('tplWordHelp')), tpls.length ? h('ul', { class: 'list' }, tpls.map((x) => h('li', null,
      h('div', { class: 'grow' }, h('div', null, h('b', null, x.no), ' · ', title(x)), h('div', { class: 'xs mut' }, `v${x.version ?? ''} · ${x.unit_name} · ${x.source_name ?? ''}`)),
      h('div', { class: 'row' }, h('button', { class: 'btn sm', onclick: () => openFile(x.source_path) }, ty('tplBlank')),
        mine.length && /\.docx$/i.test(x.source_name ?? '') ? h('button', { class: 'btn sm p', onclick: () => fillTemplate(x) }, ty('tplFill')) : null))))
      : h('div', { class: 'empty' }, ty('tplNone'))]),
    card(ty('forms'), [h('div', { class: 'xs mut' }, ty('formsHelp')), forms.length || designsOnly().length ? h('ul', { class: 'list' }, [
      ...designsOnly().filter((x) => !forms.some((f) => f.doc_id === x.id)).map((x) => h('li', null,
        h('div', { class: 'grow' }, h('div', null, formNo(x.id, x.no), ' · ', title(x)), h('div', { class: 'xs mut' }, `${ty('notLive')} · ${x.unit_name}`)),
        h('div', { class: 'row' }, h('button', { class: 'btn sm p', onclick: () => openBuilder(x.id) }, ty('design'))))),
      ...forms.map((f) => h('li', null,
      h('div', { class: 'grow' }, h('div', null, formNo(f.doc_id, f.no), ' · ', title(f), ' ', f.status !== 'Effective' && reg.every((x) => x.id !== f.doc_id || inReg(x)) ? stPill(f.status) : null),
        h('div', { class: 'xs mut' }, f.fields.length ? `${ty('liveVer')} v${f.fields_version ?? f.version ?? ''} · ${f.unit_name} · ${f.fields.filter((x) => !ANSWERLESS.includes(x.type)).length} ${ty('fields')}`
          : `${ty('notLive')} · ${f.unit_name}`),
        f.draft_fields ? h('div', { class: 'xs' }, h('span', { class: 'pill amb' }, ty('draftWaiting'))) : null),
      h('div', { class: 'row' }, f.fields.length ? h('button', { class: 'btn sm', onclick: async () => tryForm(await formMetaFor(f.doc_id, { ...f, fields: f.fields }), f.fields) }, ty('tryIt')) : null,
        f.manages ? h('button', { class: 'btn sm p', onclick: () => openBuilder(f.doc_id) }, ty('design')) : null)))])
      : h('div', { class: 'empty' }, ty('formsNone'))]),
  ];
}

function fillTemplate(t: Tpl) {
  const mine = reg.filter((x) => inReg(x) && x.manages && x.status !== 'Obsolete');
  const tp = h('select', null, tpls.filter((x) => /\.docx$/i.test(x.source_name ?? '')).map((x) => opt(x.id, `${x.no} · ${title(x)}`, x.id === t.id))) as HTMLSelectElement;
  const doc = h('select', null, mine.map((x) => opt(x.id, `${x.no} · ${title(x)}`))) as HTMLSelectElement;
  const btn = h('button', { type: 'submit', class: 'btn p' }, ty('tplMake')) as HTMLButtonElement;
  const { close } = sheet(ty('tplFillTitle'), [h('div', { class: 'xs mut' }, ty('tplFillHelp')),
    h('div', { class: 'fg' }, field(ty('tplPick'), tp, { full: true }), field(ty('docPick'), doc, { full: true }))], [btn], async () => {
    const tpl = tpls.find((x) => x.id === tp.value); if (!tpl?.source_path) return;
    btn.disabled = true;
    try {
      const { data: file, error } = await sb.storage.from('dc-files').download(tpl.source_path);
      if (error || !file) throw error ?? new Error('download');
      const fd = await rpc<FillData>('dc_fill_data', { p_doc: doc.value });
      if (!fd) throw new Error('No access.');
      const out = await (await wordTools()).fillDocx(file, fd);
      dl(out, `${fd.no} v${fd.version}.docx`);
    } catch (e) { toast(errText(e), 'err'); btn.disabled = false; return; }
    close();
  });
}

/** A new form: design it first and submit it to the register when finished, or design one for a Form already in the register. */
function newForm() {
  const free = reg.filter((x) => inReg(x) && x.manages && x.type_code === 'FM' && x.status !== 'Obsolete' && !forms.some((f) => f.doc_id === x.id));
  const myUnits = dm.admin ? units.filter((u) => u.active) : units.filter((u) => dm.controls.includes(u.id));
  let mode: 'new' | 'reg' = 'new';
  const ttl = h('input', { required: true }) as HTMLInputElement, ttlTh = h('input') as HTMLInputElement;
  const unit = h('select', null, myUnits.map((u) => opt(u.id, `${u.code} · ${u.name}`))) as HTMLSelectElement;
  const doc = h('select', null, free.map((x) => opt(x.id, `${x.no} · ${title(x)}`))) as HTMLSelectElement;
  const newBox = h('div', { class: 'fg' }, field(ty('formTitle'), ttl, { full: true }), field(tx('titleTh'), ttlTh, { full: true }), field(tx('unit'), unit, { full: true, help: ty('newDesignHelp') }));
  const regBox = field(ty('formFor'), doc, { full: true, help: ty('formForHelp') });
  const pick = h('div', { class: 'dpicks' });
  const draw = () => {
    newBox.hidden = mode !== 'new'; regBox.hidden = mode !== 'reg'; ttl.required = mode === 'new';
    const ch = (m: 'new' | 'reg', label: string, help: string) => h('label', { class: `dpick ${mode === m ? 'on' : ''}` },
      h('input', { type: 'radio', name: 'nf', checked: mode === m, onchange: () => { mode = m; draw(); } }), h('div', null, h('div', { class: 'sm' }, label), h('div', { class: 'xs mut' }, help)));
    pick.replaceChildren(ch('new', ty('nfNew'), ty('nfNewHelp')), ch('reg', ty('nfReg'), ty('nfRegHelp')));
  };
  if (!myUnits.length && !free.length) { toast(ty('noFmDocs'), 'err'); return; }
  if (!myUnits.length) mode = 'reg';
  const { close } = sheet(ty('newForm'), [free.length && myUnits.length ? pick : h('div'), mode === 'new' || myUnits.length ? newBox : h('div'), regBox],
    [h('button', { type: 'submit', class: 'btn p' }, ty('design'))], async () => {
      if (mode === 'reg') { close(); openBuilder(doc.value); return; }
      let d: Doc;
      try { d = await rpc<Doc>('dc_design_new', { p: { title: ttl.value, title_th: ttlTh.value, unit_id: unit.value } }); } catch { return; }
      close(); await loadAll(); openBuilder(d.id);
    });
  draw();
}

// ----- the builder: sections of blocks, with the printed page beside it -----
type Section = { key: string; title: string; title_th: string; blocks: Field[] };
type Builder = { docId: string; registered: boolean; no: string; title: string; title_th: string | null; version: string | null; live: boolean; sections: Section[]; dirty: boolean; showPv: boolean; layout: Layout; info: FillData | null };
let builder: Builder | null = null;
const BLOCKS: FType[] = ['text', 'long', 'number', 'date', 'choice', 'checks', 'yesno', 'rating', 'table', 'photo', 'file', 'info', 'signature', 'auto'];
const AUTO_SRC = ['unit', 'period', 'name', 'date'] as const;
const lines = (v: string) => v.split('\n').map((z) => z.trim()).filter(Boolean);
const uid = () => Math.random().toString(36).slice(2, 8);
const builderDirty = () => !!builder?.dirty;
const leaveBuilder = () => !builderDirty() || confirm(ty('leaveUnsaved'));

function toSections(fields: Field[]): Section[] {
  const out: Section[] = [];
  for (const f of fields) {
    if (f.type === 'heading') { out.push({ key: f.key, title: f.label, title_th: f.label_th ?? '', blocks: [] }); continue; }
    if (!out.length) out.push({ key: 's' + uid(), title: '', title_th: '', blocks: [] });
    out[out.length - 1].blocks.push(structuredClone(f));
  }
  return out.length ? out : [{ key: 's' + uid(), title: '', title_th: '', blocks: [{ key: 'f' + uid(), label: '', type: 'text' }] }];
}
function fromSections(ss: Section[]): Field[] {
  return ss.flatMap((s) => [...(s.title.trim() ? [{ key: s.key, label: s.title.trim(), label_th: s.title_th.trim() || undefined, type: 'heading' as FType }] : []),
    ...s.blocks.map((f) => ({ key: f.key, label: f.label.trim(), label_th: f.label_th?.trim() || undefined, type: f.type,
      required: !ANSWERLESS.includes(f.type) && !!f.required, help: f.help?.trim() || undefined,
      options: ['choice', 'checks'].includes(f.type) ? f.options ?? [] : undefined, columns: f.type === 'table' ? f.columns ?? [] : undefined,
      source: f.type === 'auto' ? f.source ?? 'unit' : undefined }))]);
}

function openBuilder(docId: string) {
  const x = reg.find((d) => d.id === docId); const f = forms.find((y) => y.doc_id === docId);
  if (!x) return;
  builder = { docId, registered: inReg(x), no: inReg(x) ? x.no : `FM-${units.find((u) => u.id === x.unit_id)?.doc_code || units.find((u) => u.id === x.unit_id)?.code || ''}-…`, title: x.title, title_th: x.title_th, version: x.version, live: !!f?.fields.length,
    sections: toSections(f?.draft_fields ?? (f?.fields.length ? f.fields : [{ key: 'f1', label: ty('details'), type: 'long', required: true }])), dirty: false, showPv: false,
    layout: { style: set.page_styles?.[0]?.key ?? null, cover: false, toc: false, history: false, ...(f?.layout ?? {}), ...(f?.draft_layout ?? {}) }, info: null };
  const B = builder;
  void sb.rpc('dc_fill_data', { p_doc: docId }).then(({ data }) => { if (builder === B && data) { B.info = data as FillData; const dirty = B.dirty; render(); B.dirty = dirty; } });
  tab = 'templates'; openDoc = null; history.replaceState(null, '', '#templates'); render();
}

function builderView(): Node[] {
  const B = builder!;
  const status = h('span', { class: 'pill amb', hidden: !B.dirty || undefined }, ty('unsaved'));
  const pv = h('div', { class: 'pvpage' });
  const meta = (): FormMeta => ({ no: B.no, title: B.title, title_th: B.title_th, version: B.version, fields: fromSections(B.sections), layout: B.layout, info: B.info });
  const drawPv = () => pv.replaceChildren(paperOf(meta(), null));
  const touch = () => { B.dirty = true; status.hidden = false; drawPv(); };
  const redraw = () => { B.dirty = true; render(); };
  const save = async () => {
    const fields = fromSections(B.sections);
    if (B.sections.slice(1).some((s) => !s.title.trim())) { toast(ty('secNeedsTitle'), 'err'); return; }
    try { await rpc('dc_form_save', { p_doc: B.docId, p_fields: fields, p_layout: B.layout }); } catch { return; }
    B.dirty = false; toast(ty('draftSaved')); await loadAll(); render();
  };
  const moveIn = <T,>(arr: T[], i: number, d: number) => { const j = i + d; if (j < 0 || j >= arr.length) return; [arr[i], arr[j]] = [arr[j], arr[i]]; redraw(); };
  const inp = (v: string | undefined, on: (s: string) => void, attrs: Record<string, unknown> = {}) =>
    h('input', { value: v ?? '', ...attrs, oninput: (e: Event) => { on((e.target as HTMLInputElement).value); touch(); } });
  const area = (v: string, on: (s: string) => void, rows = 3) => h('textarea', { rows, oninput: (e: Event) => { on((e.target as HTMLTextAreaElement).value); touch(); } }, v);

  const blockCard = (s: Section, f: Field, i: number) => {
    const settings: Node[] = [];
    const lab = f.type === 'info' ? ty('infoText') : f.type === 'signature' ? ty('signWho') : ty('label');
    if (f.type === 'info') settings.push(field(lab, area(f.label, (v) => { f.label = v; }), { full: true }), field(ty('labelTh'), area(f.label_th ?? '', (v) => { f.label_th = v; }), { full: true }));
    else settings.push(field(lab, inp(f.label, (v) => { f.label = v; })), field(ty('labelTh'), inp(f.label_th, (v) => { f.label_th = v; })));
    if (['choice', 'checks'].includes(f.type)) settings.push(field(ty('options'), area((f.options ?? []).join('\n'), (v) => { f.options = lines(v); }), { full: true }));
    if (f.type === 'table') settings.push(field(ty('columns'), area((f.columns ?? []).map((c) => c.label).join('\n'), (v) => {
      f.columns = lines(v).map((n, j) => ({ key: f.columns?.[j]?.key ?? 'c' + (j + 1), label: n }));
    }), { full: true }));
    if (f.type === 'auto') settings.push(field(ty('autoShows'), h('select', { onchange: (e: Event) => { f.source = (e.target as HTMLSelectElement).value as Field['source']; touch(); } },
      AUTO_SRC.map((k) => opt(k, ty(('auto_' + k) as T2), k === (f.source ?? 'unit'))))));
    if (!['info', 'signature', 'auto'].includes(f.type)) settings.push(field(ty('help'), inp(f.help, (v) => { f.help = v; })));
    if (!ANSWERLESS.includes(f.type)) settings.push(h('label', { class: 'chk' }, h('input', { type: 'checkbox', checked: !!f.required, onchange: (e: Event) => { f.required = (e.target as HTMLInputElement).checked; touch(); } }), ' ', ty('required')));
    return h('div', { class: 'fblk' },
      h('div', { class: 'row' }, h('span', { class: 'pill' }, ty(('ft_' + f.type) as T2)), h('span', { class: 'grow' }),
        h('button', { type: 'button', class: 'btn sm ghost', title: ty('up'), onclick: () => moveIn(s.blocks, i, -1), disabled: i === 0 || undefined }, '↑'),
        h('button', { type: 'button', class: 'btn sm ghost', title: ty('down'), onclick: () => moveIn(s.blocks, i, 1), disabled: i === s.blocks.length - 1 || undefined }, '↓'),
        h('button', { type: 'button', class: 'btn sm ghost', title: ty('copy'), onclick: () => { s.blocks.splice(i + 1, 0, { ...structuredClone(f), key: 'f' + uid() }); redraw(); } }, '⧉'),
        h('button', { type: 'button', class: 'btn sm ghost d', title: ty('remove'), onclick: () => { s.blocks.splice(i, 1); redraw(); } }, '✕')),
      h('div', { class: 'fg' }, settings));
  };
  const addMenu = (s: Section) => {
    const sel = h('select', null, BLOCKS.map((k) => opt(k, ty(('ft_' + k) as T2)))) as HTMLSelectElement;
    return h('div', { class: 'row pad0' }, sel, h('button', { type: 'button', class: 'btn sm', onclick: () => {
      const t = sel.value as FType;
      s.blocks.push({ key: 'f' + uid(), label: t === 'signature' ? ty('signDefault') : '', type: t, options: ['choice', 'checks'].includes(t) ? [] : undefined,
        columns: t === 'table' ? [] : undefined, source: t === 'auto' ? 'unit' : undefined });
      redraw();
    } }, '+ ' + ty('addBlock')));
  };
  const secCards = B.sections.map((s, i) => card(`${ty('section')} ${i + 1}`, [
    h('div', { class: 'fg' }, field(i === 0 ? ty('secTitleOpt') : ty('secTitle'), inp(s.title, (v) => { s.title = v; })), field(ty('secTitleTh'), inp(s.title_th, (v) => { s.title_th = v; }))),
    s.blocks.length ? h('div', { class: 'fblks' }, s.blocks.map((f, j) => blockCard(s, f, j))) : h('div', { class: 'xs mut' }, ty('noBlocks')),
    addMenu(s),
  ], { acts: [
    h('button', { type: 'button', class: 'btn sm ghost', onclick: () => moveIn(B.sections, i, -1), disabled: i === 0 || undefined }, '↑'),
    h('button', { type: 'button', class: 'btn sm ghost', onclick: () => moveIn(B.sections, i, 1), disabled: i === B.sections.length - 1 || undefined }, '↓'),
    h('button', { type: 'button', class: 'btn sm ghost', onclick: () => { B.sections.splice(i + 1, 0, { ...structuredClone(s), key: 's' + uid(), title: s.title ? s.title + ' (2)' : '', blocks: s.blocks.map((b) => ({ ...structuredClone(b), key: 'f' + uid() })) }); redraw(); } }, ty('copy')),
    B.sections.length > 1 ? h('button', { type: 'button', class: 'btn sm ghost d', onclick: () => { if (s.blocks.length && !confirm(ty('removeSecQ'))) return; B.sections.splice(i, 1); redraw(); } }, ty('remove')) : null,
  ].filter((n): n is HTMLButtonElement => !!n) }));
  drawPv();
  const toRegister = async () => {
    if (B.dirty) { toast(ty('saveBeforeReg'), 'err'); return; }
    const x = reg.find((d) => d.id === B.docId); if (x) editDoc(x, { register: true });
  };
  const dropDesign = async () => {
    if (!confirm(ty('dropDesignAsk'))) return;
    try { await rpc('dc_draft_delete', { p_id: B.docId }); } catch { return; }
    builder = null; toast(tx('deleted')); await refresh();
  };
  const top = card(B.registered ? `${ty('design')} · ${B.no}` : ty('newDesign'), [
    !B.registered ? h('div', { class: 'banner info' }, ty('designFirstHelp')) : h('div'),
    h('div', { class: 'sm' }, lang === 'th' && B.title_th ? B.title_th : B.title),
    h('div', { class: 'fg' },
      field(ty('pageStyle'), h('select', { onchange: (e: Event) => { B.layout.style = (e.target as HTMLSelectElement).value || null; touch(); } },
        opt('', ty('noStyle'), !B.layout.style), (set.page_styles ?? []).map((st) => opt(st.key, styleName(st), st.key === B.layout.style)))),
      h('div', { class: 'checks' }, (['cover', 'toc', 'history'] as const).map((k) => h('label', null,
        h('input', { type: 'checkbox', checked: !!B.layout[k], onchange: (e: Event) => { B.layout[k] = (e.target as HTMLInputElement).checked; touch(); } }), ' ', ty(('lay_' + k) as T2))))),
    B.registered ? h('div', { class: 'banner info' }, B.live ? ty('draftRuleLive').replace('{no}', B.no) : ty('draftRuleNew').replace('{no}', B.no)) : h('div'),
    h('div', { class: 'fbtog row' }, h('button', { type: 'button', class: `btn sm ${B.showPv ? '' : 'p'}`, onclick: () => { B.showPv = false; render(); } }, ty('edit')),
      h('button', { type: 'button', class: `btn sm ${B.showPv ? 'p' : ''}`, onclick: () => { B.showPv = true; render(); } }, ty('preview'))),
  ], { acts: [status,
    h('button', { type: 'button', class: 'btn sm', onclick: () => tryForm(meta(), meta().fields) }, ty('tryIt')),
    h('button', { type: 'button', class: 'btn sm', onclick: () => printForm(meta(), null) }, ty('print')),
    h('button', { type: 'button', class: `btn sm ${B.registered ? 'p' : ''}`, onclick: save }, ty('saveDraft')),
    !B.registered ? h('button', { type: 'button', class: 'btn sm p', onclick: toRegister }, ty('submitReg')) : null,
    !B.registered ? h('button', { type: 'button', class: 'btn sm ghost d', onclick: dropDesign }, ty('dropDesign')) : null].filter((n): n is HTMLElement => !!n) });
  return [
    h('button', { class: 'backbtn', onclick: () => { if (!leaveBuilder()) return; builder = null; render(); } }, '← ' + ty('forms')),
    top,
    h('div', { class: `fb ${B.showPv ? 'show-pv' : ''}` },
      h('div', { class: 'ed' }, secCards, h('button', { type: 'button', class: 'btn', onclick: () => { B.sections.push({ key: 's' + uid(), title: '', title_th: '', blocks: [] }); redraw(); } }, '+ ' + ty('addSection'))),
      h('div', { class: 'pv' }, h('div', { class: 'xs mut' }, ty('pvHelp')), pv)),
  ];
}

type Answers = Record<string, unknown>;
type FillCtx = { reqId?: string; auto?: Partial<Record<'unit' | 'period' | 'name' | 'date', string>> };
type Attach = { path: string; name: string };
/** Draws a form's fields; returns the node, a reader for the answers and whether an upload is still running. */
function formFields(fields: Field[], answers: Answers, edit: boolean, ctx: FillCtx = {}): { node: Node; read: () => Answers; busy: () => boolean } {
  const readers: (() => void)[] = []; const out: Answers = { ...answers }; let uploading = 0;
  const node = h('div', { class: 'ffill' }, fields.map((f) => {
    if (f.type === 'heading') return h('div', { class: 'dsec' }, fLabel(f));
    if (f.type === 'info') return h('div', { class: 'banner info pre' }, fLabel(f));
    const v = answers[f.key];
    const lab = fLabel(f) + (f.required && edit && !ANSWERLESS.includes(f.type) ? ' *' : '');
    if (f.type === 'signature') return h('div', { class: 'kv' }, h('div', { class: 'k' }, lab), h('div', { class: 'v xs mut' }, ty('signOnPaper')));
    if (f.type === 'auto') {
      const val = edit ? ctx.auto?.[f.source ?? 'unit'] ?? '' : (v as string | undefined) ?? '';
      if (edit) readers.push(() => { out[f.key] = val; });
      return h('div', { class: 'kv' }, h('div', { class: 'k' }, lab), h('div', { class: 'v' }, val || h('span', { class: 'xs mut' }, ty('autoLater'))));
    }
    if (!edit) {
      let shown: Node | string = v == null || v === '' ? '—' : String(v);
      if (f.type === 'yesno') shown = v === true ? ty('yes') : v === false ? ty('no') : '—';
      if (f.type === 'date' && typeof v === 'string' && v) shown = d(v);
      if (f.type === 'checks') shown = Array.isArray(v) && v.length ? (v as string[]).join(', ') : '—';
      if (f.type === 'rating') shown = typeof v === 'number' ? `${'★'.repeat(v)}${'☆'.repeat(5 - v)} (${v}/5)` : '—';
      if (f.type === 'table') shown = tableOf(f, Array.isArray(v) ? v as Record<string, string>[] : [], false).node;
      if ((f.type === 'photo' || f.type === 'file') && v && typeof v === 'object') { const a = v as Attach; shown = h('button', { type: 'button', class: 'btn sm', onclick: () => openFile(a.path) }, `${ty('open')} ${a.name}`); }
      return h('div', { class: 'kv' }, h('div', { class: 'k' }, lab), h('div', { class: 'v pre' }, shown));
    }
    let input: HTMLElement;
    if (f.type === 'long') { const el = h('textarea', { rows: 3 }, typeof v === 'string' ? v : '') as HTMLTextAreaElement; input = el; readers.push(() => { out[f.key] = el.value.trim(); }); }
    else if (f.type === 'choice') { const el = h('select', null, opt('', '—', !v), (f.options ?? []).map((o) => opt(o, o, o === v))) as HTMLSelectElement; input = el; readers.push(() => { out[f.key] = el.value; }); }
    else if (f.type === 'checks') {
      const picked = new Set<string>(Array.isArray(v) ? v as string[] : []);
      input = h('div', { class: 'checks' }, (f.options ?? []).map((o) => h('label', null, h('input', { type: 'checkbox', checked: picked.has(o),
        onchange: (e: Event) => { if ((e.target as HTMLInputElement).checked) picked.add(o); else picked.delete(o); } }), ' ', o)));
      readers.push(() => { out[f.key] = (f.options ?? []).filter((o) => picked.has(o)); });
    }
    else if (f.type === 'yesno') { const el = h('select', null, opt('', '—', v == null), opt('y', ty('yes'), v === true), opt('n', ty('no'), v === false)) as HTMLSelectElement; input = el;
      readers.push(() => { out[f.key] = el.value === 'y' ? true : el.value === 'n' ? false : null; }); }
    else if (f.type === 'rating') {
      let cur = typeof v === 'number' ? v : 0;
      const wrap = h('div', { class: 'rate' });
      const draw = () => wrap.replaceChildren(...[1, 2, 3, 4, 5].map((n) => h('button', { type: 'button', class: `btn sm ${n <= cur ? 'p' : ''}`, onclick: () => { cur = cur === n ? 0 : n; draw(); } }, String(n))));
      draw(); input = wrap; readers.push(() => { out[f.key] = cur || null; });
    }
    else if (f.type === 'table') { const t = tableOf(f, Array.isArray(v) ? v as Record<string, string>[] : [], true); input = t.node as HTMLElement; readers.push(() => { out[f.key] = t.read(); }); }
    else if (f.type === 'photo' || f.type === 'file') {
      let cur = (v && typeof v === 'object' ? v : null) as Attach | null;
      const info = h('span', { class: 'xs mut' }, cur ? cur.name : '');
      const fi = h('input', { type: 'file', accept: f.type === 'photo' ? 'image/*' : undefined, disabled: !ctx.reqId || undefined }) as HTMLInputElement;
      fi.onchange = async () => {
        const file = fi.files?.[0]; if (!file || !ctx.reqId) return;
        if (file.size > 5e6) { toast(ty('tooBig'), 'err'); fi.value = ''; return; }
        if (f.type === 'photo' && !file.type.startsWith('image/')) { toast(ty('notPhoto'), 'err'); fi.value = ''; return; }
        uploading++; info.textContent = tx('uploading');
        const path = `rep/${ctx.reqId}/${crypto.randomUUID()}/${file.name.replace(/[^\w.\-]+/g, '_').slice(-80)}`;
        const { error } = await sb.storage.from('dc-files').upload(path, file, { contentType: file.type || undefined, upsert: false });
        uploading--;
        if (error) { toast(errText(error), 'err'); info.textContent = cur?.name ?? ''; return; }
        cur = { path, name: file.name }; info.textContent = '✓ ' + file.name;
      };
      input = h('div', { class: 'row' }, fi, info, !ctx.reqId ? h('span', { class: 'xs mut' }, ty('noUploadInTry')) : null);
      readers.push(() => { out[f.key] = cur; });
    }
    else { const el = h('input', { type: f.type === 'number' ? 'number' : f.type === 'date' ? 'date' : 'text', step: f.type === 'number' ? 'any' : undefined, value: v == null ? '' : String(v) }) as HTMLInputElement;
      input = el; readers.push(() => { out[f.key] = f.type === 'number' ? (el.value === '' ? null : Number(el.value)) : el.value.trim(); }); }
    return field(lab, input, { full: true, help: f.help });
  }));
  return { node, read: () => { readers.forEach((r) => r()); return out; }, busy: () => uploading > 0 };
}
function tableOf(f: Field, rows: Record<string, string>[], edit: boolean): { node: Node; read: () => Record<string, string>[] } {
  const cols = f.columns ?? [];
  const data = rows.length ? rows.map((r) => ({ ...r })) : edit ? [{}] as Record<string, string>[] : [];
  const tbody = h('tbody');
  const draw = () => tbody.replaceChildren(...data.map((r, i) => h('tr', null, cols.map((c) => h('td', null, edit
    ? h('input', { value: r[c.key] ?? '', oninput: (e: Event) => { r[c.key] = (e.target as HTMLInputElement).value; } }) : (r[c.key] ?? ''))),
    edit ? h('td', null, h('button', { type: 'button', class: 'btn sm ghost d', onclick: () => { data.splice(i, 1); if (!data.length) data.push({}); draw(); } }, '✕')) : null)));
  draw();
  const node = h('div', { class: 'tblwrap' }, h('table', { class: 'tbl qlines' }, h('thead', null, h('tr', null, cols.map((c) => h('th', null, c.label)), edit ? h('th') : null)), tbody),
    edit ? h('button', { type: 'button', class: 'btn sm', onclick: () => { data.push({}); draw(); } }, '+ ' + ty('addRow')) : null);
  return { node, read: () => data.map((r) => Object.fromEntries(cols.map((c) => [c.key, (r[c.key] ?? '').trim()]))).filter((r) => Object.values(r).some(Boolean)) };
}

type FormMeta = { no: string; title: string; title_th: string | null; version: string | null; fields: Field[]; layout?: Layout | null; info?: FillData | null };
async function formMetaFor(docId: string | null, base: FormMeta): Promise<FormMeta> {
  if (!docId) return base;
  const { data } = await sb.rpc('dc_form_print', { p_doc: docId });
  const x = data as (FillData & { layout: Layout }) | null;
  return { ...base, layout: x?.layout ?? null, info: x };
}
function tryForm(f: FormMeta, fields: Field[]) {
  const ff = formFields(fields, {}, true, { auto: { unit: unitName(me.employee?.unit_id ?? null) || '—', period: '—', name: me.employee?.full_name ?? '', date: d(today()) } });
  sheet(`${ty('tryIt')} · ${f.no}`, [h('div', { class: 'sm' }, title(f)), h('div', { class: 'xs mut' }, ty('tryHelp')), ff.node],
    [h('button', { type: 'button', class: 'btn', onclick: () => printForm(f, { unit: '', period: '', answers: ff.read() }) }, ty('print'))]);
}

/** The printed page: company name, the form's number and version, then every block. Blank when sub is null. */
function paperOf(f: FormMeta, sub: { unit: string; period: string; answers: Answers; by?: string | null; at?: string | null } | null): HTMLElement {
  const co = lang === 'th' && set.company_th ? set.company_th : set.company ?? '';
  const box = (on: boolean) => (on ? '☑' : '☐');
  const val = (fl: Field): Node | string => {
    const v = sub?.answers[fl.key];
    switch (fl.type) {
      case 'table': {
        const rows = Array.isArray(v) ? v as Record<string, string>[] : [];
        const blank = sub ? [] : [{}, {}, {}] as Record<string, string>[];
        return h('table', { class: 'ptab' }, h('thead', null, h('tr', null, (fl.columns ?? []).map((c) => h('th', null, c.label)))),
          h('tbody', null, [...rows, ...blank].map((r) => h('tr', null, (fl.columns ?? []).map((c) => h('td', null, r[c.key] ?? ' '))))));
      }
      case 'choice': return sub ? (v ? String(v) : '—') : (fl.options ?? []).map((o) => '☐ ' + o).join('   ');
      case 'checks': { const p = Array.isArray(v) ? v as string[] : []; return (fl.options ?? []).map((o) => `${box(p.includes(o))} ${o}`).join('   '); }
      case 'yesno': return sub ? (v === true ? ty('yes') : v === false ? ty('no') : '—') : `☐ ${ty('yes')}   ☐ ${ty('no')}`;
      case 'rating': return [1, 2, 3, 4, 5].map((n) => `${box(v === n)} ${n}`).join('   ');
      case 'photo': case 'file': return sub && v && typeof v === 'object' ? `📎 ${(v as Attach).name}` : sub ? '—' : ' ';
      case 'date': return sub ? (typeof v === 'string' && v ? d(v) : '—') : ' ';
      case 'auto': return sub ? String(v ?? '') : ' ';
      default: return sub ? (v == null || v === '' ? '—' : String(v)) : ' ';
    }
  };
  const L = f.layout ?? {}; const info = f.info ?? null;
  const st = (set.page_styles ?? []).find((x) => x.key === L.style) ?? null;
  const hdr = st ? st.header : ['company', 'title'], ftr = st ? st.footer : ['no', 'version'];
  let secN = 0;
  const secLabel = (fl: Field) => (L.toc ? `${++secN}. ` : '') + fLabel(fl);
  const header = h('div', { class: 'phd' },
    h('div', { class: 'pco' }, hdr.includes('logo') && logoUrl ? h('img', { class: 'plogo', src: logoUrl, alt: '' }) : null, hdr.includes('company') ? h('span', null, co) : null),
    h('div', { class: 'pttl' }, hdr.includes('title') ? h('div', null, title(f)) : null, !st ? h('div', null, `${f.no}${f.version ? ' · v' + f.version : ''}`) : null));
  const footer = ftr.length ? h('div', { class: 'pft' },
    ftr.includes('no') ? h('span', null, f.no) : null, ftr.includes('version') ? h('span', null, f.version ? 'v' + f.version : '') : null,
    ftr.includes('class') ? h('span', null, (info?.classification ?? '').toUpperCase()) : null, h('span', { class: 'grow' }),
    ftr.includes('page') ? h('span', { class: 'pnum' }, ty('pageAuto')) : null) : h('div');
  const row = (k: string, v: string | null | undefined) => h('tr', null, h('th', { class: 'pth' }, k), h('td', null, v || '—'));
  const cover = L.cover ? h('div', { class: 'pcover' },
    h('div', { class: 'pcohd' }, logoUrl ? h('img', { class: 'plogo big', src: logoUrl, alt: '' }) : null, h('div', { class: 'pco' }, co)),
    h('div', { class: 'pcotitle' }, h('div', null, info?.title_th ?? f.title_th ?? ''), h('div', null, info?.title ?? f.title)),
    h('div', { class: 'psub' }, ty('docControl')),
    h('table', { class: 'ptab' }, h('tbody', null, row(ty('c_title'), lang === 'th' && info?.title_th ? info.title_th : info?.title ?? f.title),
      row(ty('c_type'), lang === 'th' && info?.type_th ? info.type_th : info?.type), row(ty('c_class'), info?.classification),
      row(ty('c_owner'), lang === 'th' && info?.unit_th ? info.unit_th : info?.unit), row(ty('c_first'), d(info?.first_issue ?? info?.effective_on)),
      row(ty('c_prev'), d(info?.prev_review)), row(ty('c_eff'), d(info?.effective_on)), row(ty('c_next'), d(info?.next_review)),
      row(ty('c_no'), info?.no ?? f.no), row(ty('c_ver'), info?.version ?? f.version))),
    h('table', { class: 'ptab' }, h('thead', null, h('tr', null, h('th', null, ''), h('th', null, ty('nameNPos')), h('th', null, ty('signature')), h('th', null, ty('date')))),
      h('tbody', null, ([['author', ty('r_author')], ['reviewer', ty('r_reviewer')], ['approver', ty('r_approver')]] as const).map(([k, lab]) => h('tr', null, h('th', { class: 'pth' }, lab),
        h('td', null, (info?.[k] ?? '') + (info?.[`${k}_position` as const] ? ` · ${info[`${k}_position` as const]}` : '')), h('td', { class: 'psign' }, ''), h('td', null, '')))))) : null;
  const toc = L.toc ? h('div', { class: 'ptoc' }, h('div', { class: 'psub' }, ty('contents')),
    h('ol', null, f.fields.filter((x) => x.type === 'heading').map((x) => h('li', null, fLabel(x))))) : null;
  const hist = L.history ? h('div', { class: 'phist' }, h('div', { class: 'psub' }, ty('lay_history')),
    h('table', { class: 'ptab' }, h('thead', null, h('tr', null, h('th', null, ty('rev')), h('th', null, ty('date')), h('th', null, ty('revNote')))),
      h('tbody', null, (info?.history ?? []).length ? info!.history.map((x) => h('tr', null, h('td', null, x.version), h('td', null, d(x.date)), h('td', null, x.note)))
        : h('tr', null, h('td', { colspan: 3 }, ty('noHistory')))))) : null;
  const content = h('div', null,
    sub?.unit ? h('div', { class: 'pto' }, `${tx('unit')}: ${sub.unit} · ${ty('period')}: ${sub.period}`) : null,
    toc, hist,
    f.fields.map((fl) => fl.type === 'heading' ? h('div', { class: 'psub' }, secLabel(fl))
      : fl.type === 'info' ? h('div', { class: 'pinfo' }, fLabel(fl))
      : fl.type === 'signature' ? h('div', { class: 'psig' }, h('div', null, h('div', { class: 'line' }), h('div', null, fLabel(fl)), h('div', { class: 'pmut' }, `${ty('nameDate')}`)))
      : fl.type === 'table' ? h('div', null, h('div', null, fLabel(fl)), val(fl))
      : h('table', { class: 'ptab' }, h('tbody', null, h('tr', null, h('th', { class: 'pth' }, fLabel(fl)), h('td', { class: fl.type === 'long' ? 'plong' : undefined }, val(fl)))))),
    sub?.by ? h('div', { class: 'pterms' }, `${ty('sentBy')} ${sub.by}${sub.at ? ' · ' + fmtDateTime(sub.at, lang) : ''}`) : null);
  return h('div', { class: `paper ${ftr.includes('page') ? 'pg' : ''}` }, cover,
    h('table', { class: 'pframe' }, h('thead', null, h('tr', null, h('td', null, header))), h('tfoot', null, h('tr', null, h('td', null, footer))),
      h('tbody', null, h('tr', null, h('td', null, content)))));
}
function printForm(f: FormMeta, sub: Parameters<typeof paperOf>[1]) {
  const doc = h('div', { class: 'printdoc' }, paperOf(f, sub));
  document.body.appendChild(doc);
  const done = () => { doc.remove(); window.removeEventListener('afterprint', done); };
  window.addEventListener('afterprint', done);
  void Promise.all(Array.from(doc.querySelectorAll('img')).map((im) => im.complete ? null : new Promise((ok) => { im.onload = ok; im.onerror = ok; }))).then(() => window.print());
  setTimeout(done, 60_000);
}

/** A Form document's design template that has something in it (the draft first when asked). */
function designOf(docId: string, draft = false): { form: Form; fields: Field[] } | null {
  const f = forms.find((y) => y.doc_id === docId);
  if (!f) return null;
  const fields = (draft ? f.draft_fields ?? f.fields : f.fields.length ? f.fields : f.draft_fields) ?? [];
  return fields.length ? { form: f, fields } : null;
}
/** Read a document that was issued from its design template: the page on screen, with Print. */
async function viewDesign(docId: string, o: { draft?: boolean; version?: string | null } = {}) {
  const ds = designOf(docId, o.draft);
  const x = reg.find((r) => r.id === docId) ?? lib.find((r) => r.id === docId);
  if (!ds || !x) { toast(ty('noDesign'), 'err'); return; }
  const { data } = await sb.rpc('dc_form_print', { p_doc: docId });
  const info = data as (FillData & { layout: Layout | null; draft_layout: Layout | null }) | null;
  const ver = o.version ?? x.version ?? null;
  const meta: FormMeta = { no: x.no, title: x.title, title_th: x.title_th, version: ver, fields: ds.fields,
    layout: (o.draft ? ds.form.draft_layout ?? info?.draft_layout : null) ?? info?.layout ?? ds.form.layout ?? null,
    info: info ? { ...info, version: ver ?? info.version } : null };
  sheet(`${x.no}${ver ? ' · v' + ver : ''}`, [
    o.draft ? h('div', { class: 'banner info' }, ty('designPending')) : h('div'),
    h('div', { class: 'dview' }, paperOf(meta, null)),
  ], [h('button', { type: 'button', class: 'btn', onclick: () => printForm(meta, null) }, ty('print'))]);
}

// ---------- required reports ----------
const reqTitle = (r: Req) => (lang === 'th' && r.title_th ? r.title_th : r.title);
const perLabel = (r: Req, p: Period) => r.frequency === 'once' ? d(p.start) : r.frequency === 'monthly'
  ? new Date(p.start + 'T00:00:00').toLocaleDateString(lang === 'th' ? 'th-TH' : 'en-GB', { month: 'short', year: 'numeric' }) : `${d(p.start)} – ${d(p.end)}`;
const subOf = (r: Req, unit: string, p: Period) => r.subs.find((s) => s.unit_id === unit && s.period_start === p.start);
const sPill = (st: string, late = false) => h('span', { class: `pill ${st === 'accepted' ? 'grn' : st === 'returned' || late ? 'red' : st === 'submitted' ? 'amb' : ''}` }, late && st === 'missing' ? ty('late') : ty(('s_' + st) as T2));

/** Reports my units are asked to send now (due, late, or sent back), one row each: shown in My work > To send. */
function toSendRows(): Node[] {
  const td = today();
  const sendRows: Node[] = [];
  for (const r of reqs.filter((x) => x.active && x.my_units.length)) {
    for (const u of r.my_units) {
      r.periods.slice(0, 6).forEach((p, i) => {
        const s = subOf(r, u, p);
        if (s && s.status !== 'returned') return;
        if (!s && i > 0 && p.due >= td) return;
        const late = p.due < td;
        sendRows.push(h('li', null, h('div', { class: 'grow' }, h('div', null, h('b', null, reqTitle(r)), ' · ', unitName(u)),
          h('div', { class: 'xs mut' }, `${ty('period')} ${perLabel(r, p)} · ${ty('due')} ${d(p.due)} · ${r.owner_unit_name}`),
          s?.review_note ? h('div', { class: 'xs red' }, s.review_note) : null),
          sPill(s ? s.status : 'missing', late && !s),
          h('button', { class: 'btn sm p', onclick: () => sendReport(r, u, p) }, s ? ty('resend') : ty('sendReport'))));
      });
    }
  }
  return sendRows;
}

function reportsView(): Node[] {
  const td = today();
  const asked = reqs.filter((r) => r.sets);
  const nSend = toSendRows().length;
  return [
    h('div', { class: 'mut sm' }, ty('reportsHow')),
    nSend ? h('div', { class: 'banner info' }, `${ty('reportsToSend')}: ${nSend} · `, h('button', { class: 'linkbtn', onclick: () => { wTab = 'send'; goTab('work'); } }, ty('submission'))) : h('div'),
    asked.length ? card(`${ty('askedFor')} (${asked.length})`, h('ul', { class: 'list' }, asked.map((r) => {
      const p = r.periods[0];
      const subs = p ? r.units.map((u) => subOf(r, u, p)) : [];
      const sent = subs.filter((x) => x && x.status !== 'returned').length, wait = subs.filter((x) => x?.status === 'submitted').length;
      const late = p && p.due < td ? subs.filter((x) => !x || x.status === 'returned').length : 0;
      return h('li', { class: 'r', onclick: () => reqGrid(r) },
        h('div', { class: 'grow' }, h('div', null, h('b', null, reqTitle(r)), r.active ? null : h('span', { class: 'pill' }, ' ✕ ' + ty('active'))),
          h('div', { class: 'xs mut' }, `${ty(('f_' + r.frequency) as T2)} · ${r.kind === 'form' ? `${ty('k_form')} ${r.form_no ?? ''}` : ty('k_file')} · ${r.units.length} ${tx('unit')} · ${r.owner_unit_name}`),
          h('div', { class: 'xs' }, p ? `${perLabel(r, p)} · ${ty('due')} ${d(p.due)} · ${ty('sentOf').replace('{a}', String(sent)).replace('{b}', String(r.units.length))}` : `${ty('startsOn')} ${d(r.starts_on)}`)),
        wait ? h('span', { class: 'pill amb' }, `${wait} ${ty('toAccept')}`) : null, late ? h('span', { class: 'pill red' }, `${late} ${ty('late')}`) : null,
        h('button', { class: 'btn sm', onclick: (e: Event) => { e.stopPropagation(); editReq(r); } }, ty('editReq')));
    })), { flush: true }) : h('div'),
    !nSend && !asked.length && !reqs.length ? h('div', { class: 'empty' }, ty('reqNone')) : h('div'),
  ];
}

/** One required report: every unit and its last six periods; tap a status to open what was sent. */
function reqGrid(r: Req) {
  const td = today(); const ps = r.periods.slice(0, 6);
  const { close } = sheet(reqTitle(r), [
    h('div', { class: 'xs mut' }, `${ty(('f_' + r.frequency) as T2)} · ${r.kind === 'form' ? `${ty('k_form')} ${r.form_no ?? ''}` : ty('k_file')} · ${ty('due')} +${r.due_days} · ${r.owner_unit_name}${r.active ? '' : ' · ✕ ' + ty('active')}`),
    ps.length ? h('div', { class: 'tblwrap' }, h('table', { class: 'tbl' },
      h('thead', null, h('tr', null, h('th', null, tx('unit')), ps.map((p) => h('th', null, perLabel(r, p))))),
      h('tbody', null, r.units.map((u) => h('tr', null, h('td', null, unitName(u), r.no_sender?.includes(u) ? h('div', { class: 'xs red' }, ty('noSender')) : null), ps.map((p) => {
        const s = subOf(r, u, p);
        return h('td', null, s ? h('button', { class: 'linkbtn', onclick: () => { close(); openSub(r, s.id); } }, sPill(s.status)) : sPill('missing', p.due < td));
      }))))))
      : h('div', { class: 'xs mut' }, `${ty('startsOn')} ${d(r.starts_on)}`),
  ], [h('button', { type: 'button', class: 'btn', onclick: () => { close(); editReq(r); } }, ty('editReq'))]);
}

function sendReport(r: Req, unit: string, p: Period) {
  const prev = subOf(r, unit, p);
  const btn = h('button', { type: 'submit', class: 'btn p' }, prev ? ty('resend') : ty('sendReport')) as HTMLButtonElement;
  const note = h('textarea', { rows: 2 }) as HTMLTextAreaElement;
  const fileIn = h('input', { type: 'file', required: true }) as HTMLInputElement;
  let ff: ReturnType<typeof formFields> | null = null;
  const body: Node[] = [h('div', { class: 'sm' }, `${unitName(unit)} · ${ty('period')} ${perLabel(r, p)} · ${ty('due')} ${d(p.due)}`),
    r.instructions ? h('div', { class: 'banner info pre' }, r.instructions) : h('div'),
    prev?.review_note ? h('div', { class: 'banner warn pre' }, prev.review_note) : h('div')];
  const start = async () => {
    let old: Answers = {};
    if (prev) { const { data } = await sb.rpc('dc_submission', { p_id: prev.id }); old = ((data as { answers?: Answers } | null)?.answers) ?? {}; }
    if (r.kind === 'form') { ff = formFields(r.form_fields ?? [], old, true, { reqId: r.id, auto: { unit: unitName(unit), period: perLabel(r, p), name: me.employee?.full_name ?? '', date: d(today()) } }); body.push(h('div', { class: 'xs mut' }, `${r.form_no ?? ''} · ${ty('formVer')} ${r.form_version ?? ''}`), ff.node); }
    else body.push(field(ty('file'), fileIn, { full: true }));
    body.push(field(ty('note'), note, { full: true }));
    const { close } = sheet(reqTitle(r), body, [btn], async () => {
      if (ff?.busy()) { toast(tx('uploading'), 'err'); return; }
      btn.disabled = true;
      try {
        let file: { path: string; name: string } | null = null;
        if (r.kind === 'file') {
          const f = fileIn.files?.[0]; if (!f) throw new Error(ty('file'));
          const path = `rep/${r.id}/${crypto.randomUUID()}/${f.name.replace(/[^\w.\-]+/g, '_').slice(-80)}`;
          const { error } = await sb.storage.from('dc-files').upload(path, f, { contentType: f.type || undefined, upsert: false });
          if (error) throw error;
          file = { path, name: f.name };
        }
        await rpc('dc_submit', { p: { requirement_id: r.id, unit_id: unit, period_start: p.start, answers: ff ? ff.read() : null, file_path: file?.path ?? null, file_name: file?.name ?? null, note: note.value } });
      } catch (e) { if (!(e as { code?: string }).code) toast(errText(e), 'err'); btn.disabled = false; return; }
      close(); toast(tx('sent')); await refresh();
    });
  };
  void start();
}

async function openSub(r: Req, id: string) {
  const { data, error } = await sb.rpc('dc_submission', { p_id: id });
  if (error || !data) { toast(errText(error), 'err'); return; }
  const s = data as { id: string; unit_name: string; period_start: string; status: string; answers: Answers | null; form_doc_version: string | null; file_path: string | null; file_name: string | null;
    note: string | null; form_fields: Field[] | null; submitted_by_name: string | null; submitted_at: string; reviewed_by_name: string | null; reviewed_at: string | null; review_note: string | null; can_review: boolean; submitted_by: string | null };
  const p = r.periods.find((x) => x.start === s.period_start) ?? { start: s.period_start, end: s.period_start, due: s.period_start };
  const rn = h('textarea', { rows: 2 }) as HTMLTextAreaElement;
  const review = async (ok: boolean) => {
    if (!ok && !rn.value.trim()) { toast(ty('backNeedsNote'), 'err'); return; }
    try { await rpc('dc_submission_review', { p_id: s.id, p_ok: ok, p_note: rn.value }); } catch { return; }
    close(); toast(tx('saved')); await refresh();
  };
  const sentFields = s.form_fields ?? r.form_fields ?? [];
  const formMeta = { no: r.form_no ?? '', title: r.form_title ?? r.title, title_th: null, version: s.form_doc_version, fields: sentFields };
  const mine = s.submitted_by === me.employee?.id;
  const foot: Node[] = [];
  if (r.kind === 'form') foot.push(h('button', { type: 'button', class: 'btn', onclick: async () => printForm(await formMetaFor(r.form_doc_id, formMeta), { unit: s.unit_name, period: perLabel(r, p), answers: s.answers ?? {}, by: s.submitted_by_name, at: s.submitted_at }) }, ty('print')));
  if (s.can_review && s.status === 'submitted' && !mine) foot.push(h('button', { type: 'button', class: 'btn p', onclick: () => review(true) }, ty('accept')), h('button', { type: 'button', class: 'btn d', onclick: () => review(false) }, ty('sendBack')));
  const { close } = sheet(`${reqTitle(r)} · ${s.unit_name}`, [
    h('div', { class: 'row' }, sPill(s.status), h('span', { class: 'sm' }, `${ty('period')} ${perLabel(r, p)}`)),
    h('div', { class: 'xs mut' }, `${ty('sentBy')} ${s.submitted_by_name ?? ''} · ${fmtDateTime(s.submitted_at, lang)}${s.form_doc_version ? ` · ${ty('formVer')} ${s.form_doc_version}` : ''}`),
    s.reviewed_at ? h('div', { class: 'xs mut' }, `${ty('reviewedBy')} ${s.reviewed_by_name ?? ''} · ${fmtDateTime(s.reviewed_at, lang)}${s.review_note ? ' · ' + s.review_note : ''}`) : h('div'),
    r.kind === 'form' ? formFields(sentFields, s.answers ?? {}, false).node
      : h('div', null, h('button', { type: 'button', class: 'btn sm', onclick: () => openFile(s.file_path) }, `${ty('open')} ${s.file_name ?? ''}`)),
    s.note ? h('div', { class: 'banner info pre' }, s.note) : h('div'),
    s.can_review && s.status === 'submitted' ? (mine ? h('div', { class: 'xs mut' }, ty('ownAccept')) : field(ty('reviewNote'), rn, { full: true })) : h('div'),
  ], foot);
}

function editReq(r?: Req) {
  const ownerOpts = dm.admin ? units.filter((u) => u.active) : units.filter((u) => dm.controls.includes(u.id) || dm.approves.includes(u.id));
  const ttl = h('input', { value: r?.title ?? '', required: true }) as HTMLInputElement;
  const ttlTh = h('input', { value: r?.title_th ?? '' }) as HTMLInputElement;
  const owner = h('select', null, ownerOpts.map((u) => opt(u.id, `${u.code} · ${u.name}`, u.id === r?.owner_unit))) as HTMLSelectElement;
  const kind = h('select', null, opt('form', ty('k_form'), (r?.kind ?? 'form') === 'form'), opt('file', ty('k_file'), r?.kind === 'file')) as HTMLSelectElement;
  const usable = forms.filter((f) => ['Effective', 'Under revision'].includes(f.status));
  const form = h('select', null, opt('', '—', !r?.form_id), usable.map((f) => opt(f.id, `${f.no} · ${title(f)}`, f.id === r?.form_id))) as HTMLSelectElement;
  const formWrap = field(ty('form'), form, { full: true });
  const showForm = () => { formWrap.hidden = kind.value !== 'form'; }; kind.onchange = showForm; showForm();
  const freq = h('select', null, (['monthly', 'quarterly', 'yearly', 'once'] as const).map((k) => opt(k, ty(('f_' + k) as T2), k === (r?.frequency ?? 'monthly')))) as HTMLSelectElement;
  const due = h('input', { type: 'number', min: 0, max: 90, value: String(r?.due_days ?? 5) }) as HTMLInputElement;
  const starts = h('input', { type: 'date', value: r?.starts_on ?? today().slice(0, 8) + '01' }) as HTMLInputElement;
  const ends = h('input', { type: 'date', value: r?.ends_on ?? '' }) as HTMLInputElement;
  const picked = new Set<string>(r?.units ?? []);
  const unitBox = h('div', { class: 'checks' }, units.filter((u) => u.active).map((u) => h('label', null,
    h('input', { type: 'checkbox', checked: picked.has(u.id), onchange: (e: Event) => { if ((e.target as HTMLInputElement).checked) picked.add(u.id); else picked.delete(u.id); } }), `${u.code} · ${u.name}`)));
  const who = new Set<string>(r?.submitters ?? []);
  const whoBox = h('div', { class: 'checks pick' }, people.map((p) => h('label', null,
    h('input', { type: 'checkbox', checked: who.has(p.id), onchange: (e: Event) => { if ((e.target as HTMLInputElement).checked) who.add(p.id); else who.delete(p.id); } }), `${p.full_name}${p.unit_id ? ' · ' + unitName(p.unit_id) : ''}`)));
  const ins = h('textarea', { rows: 3 }, r?.instructions ?? '') as HTMLTextAreaElement;
  const act = h('input', { type: 'checkbox', checked: r?.active ?? true }) as HTMLInputElement;
  const { close } = sheet(r ? `${ty('editReq')} · ${reqTitle(r)}` : ty('newReq'), [
    h('div', { class: 'fg' }, field(ty('reqName'), ttl, { full: true }), field(ty('reqNameTh'), ttlTh, { full: true }), field(ty('ownerUnit'), owner), field(ty('kind'), kind), formWrap,
      field(ty('freq'), freq), field(ty('dueDays'), due), field(ty('startsOn'), starts), field(ty('endsOn'), ends), field(ty('instructions'), ins, { full: true }),
      h('label', { class: 'chk' }, act, ' ', ty('active'))),
    h('div', { class: 'dsec' }, ty('sendUnits')), unitBox,
    h('div', { class: 'dsec' }, ty('submitters')), h('div', { class: 'xs mut' }, ty('submittersHelp')), whoBox,
  ], [h('button', { type: 'submit', class: 'btn p' }, tx('save'))], async () => {
    try {
      await rpc('dc_requirement_save', { p: { id: r?.id, title: ttl.value, title_th: ttlTh.value, owner_unit: owner.value, kind: kind.value, form_id: form.value || null,
        frequency: freq.value, due_days: due.value, starts_on: starts.value, ends_on: ends.value || null, units: [...picked], submitters: [...who], instructions: ins.value, active: act.checked } });
    } catch { return; }
    close(); toast(tx('saved')); await refresh();
  });
}

void start();
