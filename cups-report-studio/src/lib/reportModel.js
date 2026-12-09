// Builds a renderer-neutral report model from project data. Both the PDF and
// the Word exporters render this same model, so preview == PDF == Word content.
import { parsePercent, parseNum, isBlank, longDate, describeBand, bandFor, PENDING, detectClassText, classify } from './calc.js';
import { recordClass, orderedPoints, resolveTokens, catLabel, approvalValid, FR_SECTIONS } from './model.js';
import { reportImage, blobDataUrl } from './images.js';
import { runQC } from './qc.js';

const RED = '#FF0000';
const HEAD_FILL = '#D9D9D9';
const pend = () => ({ text: PENDING, color: RED });

export async function buildReport(p, type) {
  const isFR = type === 'FR';
  const ri = isFR ? p.info.fr : p.info.pr;
  const hidden = new Set((isFR ? p.sections.fr.hidden : p.sections.pr.hidden) || []);
  const tx = isFR ? p.text.fr : p.text.pr;
  const ds = isFR ? 'final' : 'prelim';
  const R = (s) => resolveTokens(s, p, ds);
  const qc = runQC(p, type);
  const logos = { client: await blobDataUrl(p.logos.client, 900), contractor: await blobDataUrl(p.logos.contractor, 900) };
  const sig = async (s) => (s.signatureBlobId ? blobDataUrl(s.signatureBlobId, 500) : null);
  const signers = {};
  for (const r of ['prepared', 'reviewed', 'approved']) signers[r] = { ...ri[r], img: await sig(ri[r]) };

  const model = {
    type,
    fileBase: (ri.reportNo || `${p.info.projectNo || 'CUPS'}-${type}`).replace(/[^\w.-]+/g, '_') + (ri.revision ? `_Rev${ri.revision}` : ''),
    reportNo: ri.reportNo,
    headerTitle: isFR ? 'Final Inspection Report' : R(tx.headerTitle),
    logos,
    legend: !isFR && !hidden.has('legend') ? legendTable(p) : null,
    draft: qc.errors > 0 || (isFR && !approvalValid(p)),
    qc,
    sections: [],
  };

  // ---------------- Cover ----------------
  if (!hidden.has('cover')) {
    model.sections.push({
      orientation: 'portrait', header: false, footer: false,
      blocks: [{
        t: 'cover',
        logos: isFR ? [logos.contractor, logos.client] : [logos.client, logos.contractor],
        title: [isFR ? 'Final Inspection Report' : 'Preliminary Inspection Report', p.info.platform ? `(${p.info.platform})` : ''],
        subtitle: [String(p.info.technique || '').toUpperCase(), 'ON', String(p.info.scopeTitle || '').toUpperCase(), p.info.clientName ? `(${p.info.clientName.toUpperCase()})` : `(${PENDING})`],
        reportNo: ri.reportNo ? (isFR ? `Report No: ${ri.reportNo}` : ri.reportNo) : `Report No: ${PENDING}`,
        dateLine: p.info.startDate && p.info.endDate ? `Inspection date: ${longDate(p.info.startDate)} - ${longDate(p.info.endDate)}` : `Inspection date: ${PENDING}`,
        signers,
      }],
    });
  }

  if (!isFR) {
    // ---------------- Preliminary ----------------
    const blocks = [];
    if (!hidden.has('summary')) blocks.push({ t: 'para', text: R(tx.summary), size: 9 });
    if (!hidden.has('table')) blocks.push(prTable(p));
    model.sections.push({ orientation: 'landscape', header: 'pr', blocks });
    return model;
  }

  // ---------------- Final ----------------
  const front = [];
  if (!hidden.has('revision')) {
    const rows = (tx.revisions || []).map((r) => r.map((c) => ({ text: c || '' })));
    while (rows.length < 5) rows.push([{ text: '' }, { text: '' }, { text: '' }, { text: '' }]);
    front.push({ t: 'heading', text: 'REVISION STATUS / SUMMARY OF CHANGES', center: true, underline: true });
    front.push({ t: 'table', widths: [1, 1.4, 1.4, 1.4], header: [hdr(['Revision', 'Revised Paragraphs', 'Revision Description', 'Reason for Revision'], { fill: null })], body: rows, align: 'center', size: 10, rowHeight: 26 });
    model.sections.push({ orientation: 'portrait', header: 'fr', blocks: front.splice(0) });
  }

  const numbered = FR_SECTIONS.filter((s) => /^\d/.test(s.label) && !hidden.has(s.key));
  const num = {}; numbered.forEach((s, i) => { num[s.key] = `${i + 1}.0`; });
  const title = (k) => FR_SECTIONS.find((s) => s.key === k).label.replace(/^\d+\.0\s*/, '').replace(' (per pipe support)', '');

  if (!hidden.has('toc')) {
    const rows = [];
    numbered.forEach((s) => { rows.push([{ text: num[s.key] }, { text: '' }, { text: title(s.key) }, { pageRef: `sec_${s.key}` }]); rows.push([{ text: '' }, { text: '' }, { text: '' }, { text: '' }]); });
    model.sections.push({ orientation: 'portrait', header: 'fr', blocks: [
      { t: 'heading', text: 'TABLE OF CONTENTS', center: true, underline: true },
      { t: 'table', widths: [0.6, 0.6, 3.3, 1.4], header: [[{ text: 'Section', bold: true, colSpan: 2 }, { text: '' }, { text: 'Description', bold: true }, { text: 'Page No', bold: true }]], body: rows, align: 'center', size: 10, rowHeight: 14 },
    ] });
  }

  const body = [];
  const H = (k) => body.push({ t: 'heading', text: `${num[k]}      ${title(k)}`, id: `sec_${k}`, toc: true });
  if (!hidden.has('exec')) { H('exec'); paras(body, R(tx.exec)); }
  if (!hidden.has('intro')) { H('intro'); paras(body, R(tx.intro)); }
  if (!hidden.has('objective')) { H('objective'); paras(body, R(tx.objective)); }
  if (!hidden.has('scope')) { H('scope'); body.push({ t: 'bullets', items: (tx.scope || []).map(R) }); }
  if (!hidden.has('conclusion')) { H('conclusion'); if (tx.conclusionIntro) paras(body, R(tx.conclusionIntro)); body.push({ t: 'bullets', items: (tx.conclusion || []).map(R) }); }
  if (body.length) model.sections.push({ orientation: 'portrait', header: 'fr', blocks: body.splice(0) });

  if (!hidden.has('equipment')) {
    H('equipment');
    body.push({ t: 'table', widths: [1, 2.6], body: (tx.equipment || []).map(([a, b]) => [{ text: a, bold: true }, { text: b, bold: true }]), align: 'center', size: 9 });
    body.push({ t: 'spacer', h: 6 });
    body.push(gridTable('Piping calibration block', tx.calibration));
    body.push({ t: 'spacer', h: 6 });
    body.push(gridTable('Probe type - Reference dB', tx.probeRef, true));
    body.push({ t: 'spacer', h: 10 });
    paras(body, (tx.acceptance || []).map(R).join('\n\n'));
    body.push({ t: 'bullets', items: p.criteria.bands.map((b) => `${describeBand(b)}  :  ${b.label} Indication`), indent: 60 });
    model.sections.push({ orientation: 'portrait', header: 'fr', blocks: body.splice(0) });
  }

  if (!hidden.has('summaryTable')) {
    H('summaryTable');
    body.push({ t: 'para', text: R(tx.summaryTitle), bold: true });
    body.push(frSummaryTable(p));
    model.sections.push({ orientation: 'portrait', header: 'fr', blocks: body.splice(0) });
  }

  if (!hidden.has('details')) {
    const pts = orderedPoints(p, 'FR');
    let first = true;
    for (let i = 0; i < pts.length; i++) {
      const pt = pts[i];
      const rec = p.final[pt.id] || {};
      const blocks = [];
      if (first) { blocks.push({ t: 'heading', text: `${num.details}      ${title('details')}`, id: 'sec_details', toc: true }); first = false; }
      else blocks.push({ t: 'spacer', h: 24 });
      blocks.push({ t: 'para', text: `${i + 1}) Pipe Support: ${pt.lineNo || PENDING} / ${compactPS(pt.point)}`, size: 10.5 });
      blocks.push({ t: 'spacer', h: 6 });
      blocks.push(detailTable(p, pt, rec));
      blocks.push({ t: 'spacer', h: 18 });
      const photos = (cat) => p.photos.filter((x) => x.pointId === pt.id && x.category === cat).sort((a, b) => (a.order || 0) - (b.order || 0));
      const slot = async (cat, ph) => (ph ? { img: await reportImage(ph, 1800), caption: ph.caption || catLabel(cat) } : { missing: true, caption: catLabel(cat) });
      const gen = photos('general'), bot = photos('bottom'), acc = photos('access'), add = photos('additional');
      const items = [];
      items.push(await slot('general', gen[0]), await slot('bottom', bot[0]));
      for (const ph of [...gen.slice(1), ...bot.slice(1)]) items.push(await slot(ph.category, ph));
      const lower = [];
      lower.push(await slot('access', acc[0]));
      for (const ph of [...acc.slice(1), ...add]) lower.push(await slot(ph.category, ph));
      blocks.push({ t: 'photos', rows: chunk(items, 2) });
      blocks.push({ t: 'spacer', h: 14 });
      blocks.push({ t: 'photos', rows: lower.length === 1 ? [lower] : [[lower[0]], ...chunk(lower.slice(1), 2)] });
      model.sections.push({ orientation: 'portrait', header: 'fr', blocks, pointId: pt.id });

      const scans = photos('scan');
      const needScan = rec.status === 'Completed';
      if (scans.length || needScan) {
        const sb = [{ t: 'spacer', h: 24 }];
        if (!scans.length) sb.push({ t: 'scan', title: `Sample Scan: ${pt.lineNo} (${compactPS(pt.point)})`, missing: true });
        for (const s of scans) sb.push({ t: 'scan', title: s.caption && s.caption !== 'CUPS Scan Image' ? s.caption : `Sample Scan: ${pt.lineNo} (${compactPS(pt.point)})`, img: await reportImage(s, 2200) });
        if (p.options?.frScanOnOwnPage !== false) model.sections.push({ orientation: 'portrait', header: 'fr', blocks: sb, pointId: pt.id });
        else model.sections[model.sections.length - 1].blocks.push(...sb);
      }
    }
  }
  return model;
}

// ------------------------------------------------------------------
const chunk = (a, n) => { const o = []; for (let i = 0; i < a.length; i += n) o.push(a.slice(i, i + n)); return o; };
const compactPS = (s) => String(s || '').replace(/^PS-?/i, 'PS');
const psLong = (s) => { const m = String(s || '').match(/(\d+)/); return m ? `PIPE SUPPORT-${m[1]}` : s || PENDING; };
function paras(arr, text) { String(text || '').split(/\n\s*\n/).filter((t) => t.trim()).forEach((t) => arr.push({ t: 'para', text: t.trim(), justify: true })); }
function hdr(labels, opts = {}) { return labels.map((l) => ({ text: l, bold: true, fill: opts.fill === undefined ? HEAD_FILL : opts.fill })); }
const mm = (v) => { const n = parseNum(v); return n === null ? null : `${n}mm`; };

function gridTable(label, grid, shadeEmpty = false) {
  if (!grid || !grid.length) return { t: 'spacer', h: 0 };
  const cols = grid[0].length;
  const header = [grid[0].map((c, i) => ({ text: i === 0 ? (c || label) : c, bold: true }))];
  const body = grid.slice(1).map((row) => row.map((c, i) => ({ text: c || '', bold: true, fill: shadeEmpty && i > 0 && !c ? '#BFBFBF' : null })));
  return { t: 'table', widths: [2, ...Array(cols - 1).fill(1)], header, body, align: 'center', size: 9, caption: label };
}

function legendTable(p) {
  const bands = p.criteria.bands;
  return {
    t: 'table', widths: bands.map(() => 1), align: 'center', size: 8, maxWidth: 260,
    header: [[{ text: 'CUPS Indication Legend', bold: true, colSpan: bands.length, size: 10 }, ...bands.slice(1).map(() => ({ text: '' }))], bands.map((b) => ({ text: `${b.label} Indication`, bold: true }))],
    body: [bands.map((b) => ({ text: `${describeBand(b)} Wall Loss`, fill: b.fill, color: b.text }))],
  };
}

function resultCell(p, rec, isFR) {
  if (!rec) return pend();
  if (rec.status === 'Restricted') return { text: rec.resultText || (isFR ? 'CUPS restricted scan area' : 'Restricted scan area'), color: isFR ? RED : '#000', fill: isFR ? null : null };
  if (rec.status === 'Not Inspected') return { text: rec.resultText || 'Not inspected', color: RED };
  const wl = parsePercent(rec.wallLoss);
  const cls = recordClass(rec, p.criteria);
  if (wl === null) return rec.resultText ? { text: rec.resultText } : pend();
  const band = bandFor(cls.label, p.criteria);
  if (!cls.label) return { runs: [{ text: `${wl}% ` }, { text: '(Classification Pending Verification)', color: RED }] };
  return { text: isFR ? `${wl}%` : `${wl}% ${cls.label} Indication`, fill: band?.fill, color: band?.text };
}

function remarksText(p, rec, isFR) {
  if (!rec) return pend();
  if (rec.status !== 'Completed') return { text: rec.remarks || (rec.status === 'Restricted' ? 'Restricted scan area' : 'Not inspected'), color: RED };
  if (!isFR) return rec.remarks ? { text: rec.remarks } : { text: '' };
  const cls = recordClass(rec, p.criteria).label;
  const base = ['Minor', 'Major', 'Severe'].includes(cls) ? `${cls} Indication` : '';
  const rem = rec.remarks && !(base && detectClassText(rec.remarks)) ? rec.remarks : '';
  const t = [base, rem].filter(Boolean).join(' - ');
  return t ? { text: t } : pend();
}

function prTable(p) {
  const header = [hdr(['No', 'Line No.', 'Pipe Size', 'Measured Thickness', 'Probe Used', 'DECK AREA', 'Inspection Point', 'Surface Condition', 'Result (%Wall Loss)', 'Remarks'])];
  const body = orderedPoints(p, 'PR').map((pt, i) => {
    const r = p.prelim[pt.id] || {};
    const restricted = r.status !== 'Completed';
    const line = /^unknown\//i.test(pt.lineNo) ? { runs: [{ text: pt.lineNo.slice(0, 8), color: RED }, { text: pt.lineNo.slice(8) }] } : pt.lineNo ? { text: pt.lineNo } : pend();
    return [
      { text: String(i + 1) }, line, pt.pipeSize ? { text: pt.pipeSize } : pend(),
      mm(r.measuredThk) ? { text: mm(r.measuredThk) } : restricted ? { text: 'N/A' } : pend(),
      r.probe ? { text: r.probe } : restricted ? { text: 'N/A' } : { text: '' },
      { text: pt.deck || '' }, pt.point ? { text: pt.point } : pend(),
      { text: r.surface || (restricted ? 'N/A' : '') },
      resultCell(p, r, false), { ...remarksText(p, r, false), color: restricted ? RED : undefined },
    ];
  });
  return { t: 'table', widths: [0.45, 1.25, 0.8, 0.95, 0.95, 1, 0.9, 0.9, 1.6, 0.85], header, body, align: 'center', size: 8, rowHeight: 34, repeatHeader: true };
}

function frSummaryTable(p) {
  const header = [hdr(['No', 'Line No.', 'Inspection Point', 'Pipe Size', 'Nominal Wall Thickness', 'Remaining Wall Thickness', 'Surface Condition', 'Results\n(%Wall Loss)', 'Remarks'])];
  const body = orderedPoints(p, 'FR').map((pt, i) => {
    const r = p.final[pt.id];
    return [
      { text: String(i + 1) }, pt.lineNo ? { text: pt.lineNo } : pend(), { text: pt.point || PENDING }, { text: pt.pipeSize || '' },
      thkCell(r, 'nominal'), thkCell(r, 'remaining'), { text: r?.surface || 'N/A' },
      resultCell(p, r, true), remarksText(p, r, true),
    ];
  });
  return { t: 'table', widths: [0.35, 1.3, 0.8, 0.6, 0.75, 0.75, 0.9, 1.3, 1.6], header, body, align: 'center', size: 7.5, rowHeight: 26, repeatHeader: true, fullWidth: true };
}

function thkCell(r, which) {
  if (!r) return pend();
  if (which === 'nominal') {
    const v = r.refBasis === 'verified' ? r.refWT : r.nominalWT;
    return mm(v) ? { text: mm(v) + (r.refBasis === 'verified' ? '*' : '') } : r.status === 'Completed' ? pend() : { text: 'N/A' };
  }
  return mm(r.remainingWT) ? { text: mm(r.remainingWT) } : r.status === 'Completed' ? pend() : { text: 'N/A' };
}

function detailTable(p, pt, rec) {
  const header = [hdr(['PIPE ID', 'INSPECTION POINT', 'PIPE SIZE (inch)', 'NOMINAL WALL THICKNESS', 'REMAINING WALL THICKNESS', 'APPROX. WALL LOSS (%)', 'REMARKS'])];
  const res = resultCell(p, rec, true);
  return {
    t: 'table', widths: [1.1, 1.1, 0.8, 0.9, 0.9, 1, 1.4], header, align: 'center', size: 8, fullWidth: true,
    body: [[pt.lineNo ? { text: pt.lineNo } : pend(), { text: psLong(pt.point) }, { text: pt.pipeSize || '' }, thkCell(rec, 'nominal'), thkCell(rec, 'remaining'), { ...res, fill: null }, remarksText(p, rec, true)]],
  };
}

export { classify };
