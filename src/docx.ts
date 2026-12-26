// Word (.docx) helpers, run in the browser:
// * checkDocx: what a document controller should fix before sending a file (fonts typed by hand, fonts outside the
//   company list, empty or skipped headings, empty table cells, leftover {{PLACEHOLDERS}}, number and version).
// * fillDocx: fills a template's {{PLACEHOLDERS}} with the register's Document Control details and change history.
import JSZip from 'jszip';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
export type CheckItem = { code: string; count: number; detail?: string; level: 'warn' | 'info' };
export type CheckResult = { ok: boolean; items: CheckItem[]; checked_at: string; file: string };

const textOf = (el: Element) => Array.from(el.getElementsByTagNameNS(W, 't')).map((t) => t.textContent ?? '').join('');
const attr = (el: Element | null | undefined, name: string) => el?.getAttributeNS(W, name) ?? el?.getAttribute('w:' + name) ?? null;

export async function checkDocx(file: Blob, name: string, expect: { no?: string | null; version?: string | null; fonts: string[] }): Promise<CheckResult> {
  const zip = await JSZip.loadAsync(file);
  const docXml = await zip.file('word/document.xml')?.async('string');
  if (!docXml) throw new Error('This is not a Word (.docx) file.');
  const stylesXml = (await zip.file('word/styles.xml')?.async('string')) ?? '';
  const parse = (s: string) => new DOMParser().parseFromString(s, 'application/xml');
  const doc = parse(docXml), styles = parse(stylesXml || '<w:styles xmlns:w="' + W + '"/>');
  const items: CheckItem[] = [];
  const allowed = new Set(expect.fonts.map((f) => f.toLowerCase()));

  // heading styles: style id -> level, from the style's name ("heading 1") or id ("Heading1")
  const level = new Map<string, number>();
  for (const st of Array.from(styles.getElementsByTagNameNS(W, 'style'))) {
    const id = attr(st, 'styleId') ?? '';
    const nm = attr(st.getElementsByTagNameNS(W, 'name')[0], 'val') ?? '';
    const m = /^heading\s*(\d)$/i.exec(nm) ?? /^heading(\d)$/i.exec(id);
    if (m) level.set(id, +m[1]);
  }
  // fonts named in the styles
  const usedFonts = new Map<string, number>();
  const noteFonts = (rf: Element | undefined, n: number) => {
    if (!rf) return;
    for (const a of ['ascii', 'hAnsi', 'cs', 'eastAsia']) { const f = attr(rf, a); if (f) usedFonts.set(f, (usedFonts.get(f) ?? 0) + n); }
  };
  // the document's default font counts as used
  const defaults = styles.getElementsByTagNameNS(W, 'rPrDefault')[0];
  noteFonts(defaults?.getElementsByTagNameNS(W, 'rFonts')[0], 1);

  // body text typed with its own font or size instead of the styles (tables left out: title blocks often size text on purpose)
  const inCell = (n: Node) => { for (let x = n.parentNode; x; x = x.parentNode) { if ((x as Element).localName === 'tc') return true; if ((x as Element).localName === 'body') return false; } return false; };
  let typed = 0, bodyChars = 0, headSized = 0;
  const body = doc.getElementsByTagNameNS(W, 'body')[0];
  for (const r of Array.from(body?.getElementsByTagNameNS(W, 'r') ?? [])) {
    const txt = textOf(r);
    if (!txt.trim()) continue;
    const rPr = Array.from(r.childNodes).find((c) => (c as Element).localName === 'rPr') as Element | undefined;
    const rf = rPr?.getElementsByTagNameNS(W, 'rFonts')[0];
    noteFonts(rf, txt.length);
    if (inCell(r)) continue;
    bodyChars += txt.length;
    const sz = rPr?.getElementsByTagNameNS(W, 'sz')[0];
    const ownFont = !!rf && !!(attr(rf, 'ascii') || attr(rf, 'cs') || attr(rf, 'hAnsi'));
    if (ownFont || sz) typed += txt.length;
    const ps = (r.parentNode as Element | null)?.getElementsByTagNameNS(W, 'pStyle')[0];
    if (sz && level.get(attr(ps, 'val') ?? '')) headSized += txt.length;
  }
  if (typed) { const pct = Math.round((typed / Math.max(bodyChars, 1)) * 100); items.push({ code: 'typed_format', count: pct, detail: String(typed), level: pct >= 20 ? 'warn' : 'info' }); }
  if (headSized) items.push({ code: 'heading_sizes', count: headSized, level: 'info' });
  const others = [...usedFonts.entries()].filter(([f, n]) => n > 0 && !allowed.has(f.toLowerCase())).map(([f]) => f);
  if (others.length && allowed.size) items.push({ code: 'other_fonts', count: others.length, detail: others.slice(0, 6).join(', '), level: 'warn' });

  // headings: empty ones, and levels that skip (a Heading 3 straight after a Heading 1)
  let empty = 0, prev = 0; const skips: string[] = [];
  for (const p of Array.from(body?.getElementsByTagNameNS(W, 'p') ?? [])) {
    const ps = p.getElementsByTagNameNS(W, 'pStyle')[0];
    const lv = level.get(attr(ps, 'val') ?? '') ?? 0;
    if (!lv) continue;
    const t = textOf(p).trim();
    if (!t) { empty++; continue; }
    if (prev && lv > prev + 1) skips.push(t.slice(0, 40));
    prev = lv;
  }
  if (empty) items.push({ code: 'empty_headings', count: empty, level: 'info' });
  if (skips.length) items.push({ code: 'skipped_levels', count: skips.length, detail: skips.slice(0, 3).join(' · '), level: 'info' });

  // tables: empty cells under a header (signature columns are left out, they are signed on paper)
  let emptyCells = 0; const where: string[] = [];
  Array.from(body?.getElementsByTagNameNS(W, 'tbl') ?? []).forEach((tbl, ti) => {
    if ((tbl.parentNode as Element | null)?.localName === 'tc') return;
    const rows = Array.from(tbl.childNodes).filter((n) => (n as Element).localName === 'tr') as Element[];
    if (rows.length < 2) return;
    const head = (Array.from(rows[0].childNodes).filter((n) => (n as Element).localName === 'tc') as Element[]).map((c) => textOf(c));
    let n = 0;
    for (const row of rows.slice(1)) {
      const cells = Array.from(row.childNodes).filter((x) => (x as Element).localName === 'tc') as Element[];
      cells.forEach((c, i) => {
        const h = head[i] ?? '';
        if (/signature|ลงชื่อ|ลายมือ/i.test(h)) return;
        // a signing table's dates are written on paper too
        if (head.some((x) => /signature|ลงชื่อ/i.test(x)) && /date|วันที่/i.test(h)) return;
        if (cells.length !== head.length && i === 0) return;
        if (!textOf(c).trim() && !c.getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/main', 'blip').length && !c.getElementsByTagName('w:drawing').length) n++;
      });
    }
    if (n) { emptyCells += n; where.push(String(ti + 1)); }
  });
  if (emptyCells) items.push({ code: 'empty_cells', count: emptyCells, detail: where.slice(0, 8).join(', '), level: 'warn' });

  // whole text: leftover placeholders, number and version
  const all = textOf(doc.documentElement);
  const left = all.match(/\{\{[A-Z_]+\}\}/g);
  if (left) items.push({ code: 'placeholders', count: left.length, detail: [...new Set(left)].slice(0, 5).join(' '), level: 'warn' });
  if (expect.no && !all.includes(expect.no)) items.push({ code: 'no_missing', count: 1, detail: expect.no, level: 'warn' });
  if (expect.version && !new RegExp(`(^|[^0-9.])${expect.version.replace('.', '\\.')}([^0-9.]|$)`).test(all)) items.push({ code: 'version_missing', count: 1, detail: expect.version, level: 'warn' });
  return { ok: !items.some((i) => i.level === 'warn'), items, checked_at: new Date().toISOString(), file: name };
}

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const TH_MONTHS = ['มกราคม', 'กุมภาพันธ์', 'มีนาคม', 'เมษายน', 'พฤษภาคม', 'มิถุนายน', 'กรกฎาคม', 'สิงหาคม', 'กันยายน', 'ตุลาคม', 'พฤศจิกายน', 'ธันวาคม'];
const EN_MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
export const enDate = (iso: string | null | undefined) => { if (!iso) return '-'; const [y, m, d] = iso.slice(0, 10).split('-').map(Number); return `${d} ${EN_MONTHS[m - 1]} ${y}`; };
export const thDate = (iso: string | null | undefined) => { if (!iso) return '-'; const [y, m, d] = iso.slice(0, 10).split('-').map(Number); return `${d} ${TH_MONTHS[m - 1]} ${y + 543}`; };
const CLASS_TH: Record<string, string> = { Public: 'เอกสารเปิดเผย', Internal: 'เอกสารภายใน', Confidential: 'เอกสารลับ', Restricted: 'เอกสารลับมาก' };

export type FillData = { no: string; title: string; title_th: string | null; type: string; type_th: string | null; classification: string; unit: string; unit_th: string | null;
  version: string; effective_on: string | null; next_review: string | null; first_issue: string | null; prev_review: string | null;
  author: string | null; author_position: string | null; reviewer: string | null; reviewer_position: string | null; approver: string | null; approver_position: string | null;
  history: { version: string; date: string; note: string }[] };

/** The placeholders a template can use, with what each becomes. */
export function fillValues(d: FillData): Record<string, string> {
  return {
    DOC_NO: d.no, TITLE: d.title, TITLE_TH: d.title_th ?? d.title, TYPE: d.type, TYPE_TH: d.type_th ?? d.type,
    CLASS: d.classification, CLASS_TH: CLASS_TH[d.classification] ?? d.classification, CLASS_UPPER: d.classification.toUpperCase(),
    OWNER: d.unit, OWNER_TH: d.unit_th ?? d.unit, VERSION: d.version,
    FIRST_ISSUE: enDate(d.first_issue ?? d.effective_on), FIRST_ISSUE_TH: thDate(d.first_issue ?? d.effective_on),
    PREV_REVIEW: enDate(d.prev_review), PREV_REVIEW_TH: thDate(d.prev_review),
    CUR_REVIEW: enDate(d.effective_on), CUR_REVIEW_TH: thDate(d.effective_on),
    NEXT_REVIEW: enDate(d.next_review), NEXT_REVIEW_TH: thDate(d.next_review),
    AUTHOR: d.author ?? '', AUTHOR_POS: d.author_position ?? '', REVIEWER: d.reviewer ?? '', REVIEWER_POS: d.reviewer_position ?? '',
    APPROVER: d.approver ?? '', APPROVER_POS: d.approver_position ?? '',
  };
}

export async function fillDocx(template: Blob, d: FillData): Promise<Blob> {
  const zip = await JSZip.loadAsync(template);
  const vals = fillValues(d);
  const hist = d.history.length ? d.history : [{ version: d.version, date: d.effective_on ?? '', note: '' }];
  for (const name of Object.keys(zip.files).filter((n) => /^word\/(document|header\d*|footer\d*)\.xml$/.test(n))) {
    let xml = await zip.file(name)!.async('string');
    // change history: the table row holding {{REV}} is repeated once per version
    const at = xml.indexOf('{{REV}}');
    if (at >= 0) {
      const start = Math.max(xml.lastIndexOf('<w:tr>', at), xml.lastIndexOf('<w:tr ', at));
      const end = xml.indexOf('</w:tr>', at) + '</w:tr>'.length;
      if (start >= 0 && end > at) {
        const row = xml.slice(start, end);
        const rows = hist.map((x) => row.replace(/\{\{REV\}\}/g, esc(x.version)).replace(/\{\{REV_DATE\}\}/g, esc(x.date ? enDate(x.date) : '')).replace(/\{\{REV_NOTE\}\}/g, esc(x.note))).join('');
        xml = xml.slice(0, start) + rows + xml.slice(end);
      }
    }
    xml = xml.replace(/\{\{([A-Z_]+)\}\}/g, (m, k: string) => (k in vals ? esc(vals[k]) : m));
    zip.file(name, xml);
  }
  return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
}
