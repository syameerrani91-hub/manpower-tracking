// Renders the report model to PDF with pdfmake (fully client-side).
let pdfMakePromise = null;
async function getPdfMake() {
  if (!pdfMakePromise) {
    pdfMakePromise = Promise.all([import('pdfmake/build/pdfmake'), import('pdfmake/build/vfs_fonts')]).then(([pm, vfs]) => {
      const pdfMake = pm.default || pm;
      const v = vfs.default || vfs;
      pdfMake.vfs = v.pdfMake ? v.pdfMake.vfs : v;
      return pdfMake;
    });
  }
  return pdfMakePromise;
}

const A4 = { w: 595.28, h: 841.89 };
const LINE = { hLineWidth: () => 0.75, vLineWidth: () => 0.75, hLineColor: () => '#000', vLineColor: () => '#000', paddingTop: () => 4, paddingBottom: () => 4, paddingLeft: () => 3, paddingRight: () => 3 };

export function buildDocDefinition(model) {
  const isFR = model.type === 'FR';
  const hasCover = model.sections[0]?.blocks[0]?.t === 'cover';
  const topMargin = isFR ? 100 : model.legend ? 178 : 110;
  const margins = [45, topMargin, 45, 55];
  const content = [];
  model.sections.forEach((sec, i) => {
    const avail = (sec.orientation === 'landscape' ? A4.h : A4.w) - margins[0] - margins[2];
    const nodes = sec.blocks.map((b) => block(b, avail, model, topMargin)).filter(Boolean);
    const node = { stack: nodes };
    if (i > 0) { node.pageBreak = 'before'; node.pageOrientation = sec.orientation; }
    content.push(node);
  });
  const firstOrientation = model.sections[0]?.orientation || 'portrait';
  return {
    pageSize: 'A4',
    pageOrientation: firstOrientation,
    pageMargins: margins,
    info: { title: `${model.headerTitle} ${model.reportNo || ''}`.trim(), subject: 'CUPS Inspection Report', creator: 'CUPS Inspection Report Studio' },
    defaultStyle: { font: 'Roboto', fontSize: 10, color: '#000' },
    watermark: model.draft ? { text: 'DRAFT', color: '#C00000', opacity: 0.07, bold: true } : undefined,
    header: (page, count, size) => {
      if (hasCover && page === 1) return null;
      return header(model, size.orientation === 'landscape' ? A4.h : A4.w);
    },
    footer: (page, count) => {
      if (hasCover && page === 1) return { canvas: [{ type: 'line', x1: 45, y1: 5, x2: A4.w - 45, y2: 5, lineWidth: 1.2 }] };
      return { columns: [{ text: model.draft ? 'DRAFT - not for issue' : '', fontSize: 8, color: '#C00000', margin: [45, 18, 0, 0] }, { text: [{ text: 'Page ' }, { text: String(page), bold: true }, { text: ' of ' }, { text: String(count), bold: true }], alignment: 'right', fontSize: 10, margin: [0, 18, 55, 0] }] };
    },
    content,
  };
}

function header(model, pageW) {
  const logo = (l) => (l ? { image: l.dataUrl, fit: [105, 42], alignment: 'center', margin: [0, 6, 0, 4] } : { text: '', margin: [0, 26, 0, 26] });
  const isFR = model.type === 'FR';
  const w = pageW - 60;
  const bar = {
    margin: [30, 25, 30, 0],
    table: { widths: [w * 0.22, w * 0.56 - 12, w * 0.22], body: [[logo(model.logos.client), { text: model.headerTitle, bold: true, fontSize: isFR ? 17 : 13, alignment: 'center', margin: [0, 16, 0, 0] }, logo(model.logos.contractor)]] },
    layout: { ...LINE, hLineWidth: () => 1, vLineWidth: (i) => (isFR || i === 0 || i === 3 ? 1 : 0) },
  };
  if (!model.legend) return bar;
  return { stack: [bar, { ...table(model.legend, pageW - 90), margin: [45, 14, 45, 0] }] };
}

function cellNode(c, size, align) {
  const n = { fontSize: c.size || size, alignment: c.align || align, bold: !!c.bold };
  if (c.pageRef) n.pageReference = c.pageRef;
  else if (c.runs) n.text = c.runs.map((r) => ({ text: r.text, color: r.color || c.color || '#000' }));
  else n.text = c.text ?? '';
  if (c.color) n.color = c.color;
  if (c.fill) n.fillColor = c.fill;
  if (c.colSpan) n.colSpan = c.colSpan;
  n.margin = [1, 3, 1, 3];
  return n;
}

function table(b, avail) {
  const total = b.fullWidth ? avail : Math.min(avail, b.maxWidth || avail);
  const sum = b.widths.reduce((a, x) => a + x, 0);
  const widths = b.widths.map((x) => (x / sum) * total - 6.75);
  const size = b.size || 9;
  const header = (b.header || []).map((r) => r.map((c) => cellNode(c, size, 'center')));
  const body = (b.body || []).map((r) => r.map((c) => cellNode(c, size, b.align || 'left')));
  return {
    table: { widths, headerRows: b.repeatHeader ? header.length : header.length ? header.length : 0, dontBreakRows: true, keepWithHeaderRows: 1, body: [...header, ...body], heights: b.rowHeight ? () => b.rowHeight : undefined },
    layout: LINE,
  };
}

function center(node, width, avail) {
  if (width >= avail - 1) return node;
  return { columns: [{ width: '*', text: '' }, { width, ...node }, { width: '*', text: '' }] };
}

function photoCell(it, w, h) {
  if (it.missing) return { stack: [{ text: 'PHOTO MISSING', bold: true, color: '#C00000', fontSize: 11 }, { text: `${it.caption} - Pending Verification`, color: '#C00000', fontSize: 8, margin: [0, 4, 0, 0] }], alignment: 'center', margin: [0, h / 2 - 14, 0, h / 2 - 14], fillColor: '#FFF4F4' };
  return { image: it.img.dataUrl, fit: [w - 14, h], alignment: 'center', margin: [0, 6, 0, 6] };
}

function block(b, avail, model, topMargin) {
  switch (b.t) {
    case 'cover': return cover(b, avail, topMargin);
    case 'heading': return { text: b.text, id: b.id, bold: true, fontSize: 11, decoration: b.underline ? 'underline' : undefined, alignment: b.center ? 'center' : 'left', margin: [b.center ? 0 : 8, 6, 0, 8] };
    case 'para': return { text: b.text, bold: !!b.bold, fontSize: b.size || 10, alignment: b.justify ? 'justify' : 'left', lineHeight: 1.35, margin: [8, 0, 0, 8] };
    case 'bullets': return { ul: b.items.map((t) => ({ text: t, margin: [0, 0, 0, 3] })), fontSize: 10, lineHeight: 1.35, alignment: 'justify', margin: [b.indent || 14, 0, 0, 10] };
    case 'spacer': return { text: '', margin: [0, b.h || 0, 0, 0] };
    case 'table': {
      const t = table(b, avail);
      const width = t.table.widths.reduce((a, x) => a + x + 6.75, 0);
      return center(t, width, avail);
    }
    case 'photos': {
      const out = [];
      for (const row of b.rows) {
        const two = row.length === 2;
        const cw = two ? avail * 0.48 : avail * 0.54;
        const h = two ? 195 : 225;
        const t = {
          table: { widths: row.map(() => cw - 6.75), body: [row.map((it) => photoCell(it, cw, h)), row.map((it) => ({ text: it.caption, alignment: 'center', fontSize: 10, margin: [0, 3, 0, 3] }))] },
          layout: { ...LINE, paddingTop: () => 0, paddingBottom: () => 0 },
        };
        out.push({ ...center(t, cw * row.length, avail), unbreakable: true, margin: [0, 0, 0, 14] });
      }
      return { stack: out };
    }
    case 'scan': {
      const title = { text: b.title, fontSize: 10, margin: [8, 0, 0, 14] };
      if (b.missing) return { stack: [title, center({ table: { widths: [avail * 0.8], body: [[{ stack: [{ text: 'CUPS SCAN IMAGE MISSING', bold: true, color: '#C00000', fontSize: 12 }, { text: 'Pending Verification - upload and assign the scan image for this inspection point', fontSize: 9, color: '#C00000', margin: [0, 6, 0, 0] }], alignment: 'center', margin: [0, 200, 0, 200], fillColor: '#FFF4F4' }]] }, layout: LINE }, avail * 0.8 + 6.75, avail)], unbreakable: true };
      return { stack: [title, { image: b.img.dataUrl, fit: [avail * 0.95, 590], alignment: 'center' }], unbreakable: true };
    }
    default: return null;
  }
}

function cover(b, avail, topMargin) {
  const logos = b.logos.map((l) => (l ? { image: l.dataUrl, fit: [210, 85], alignment: 'center', margin: [0, 0, 0, 22] } : { text: '[logo]', color: '#AAAAAA', alignment: 'center', margin: [0, 30, 0, 40] }));
  const s = b.signers;
  const sigCell = (x) => (x.img ? { image: x.img.dataUrl, fit: [95, 32], alignment: 'center' } : { text: '', margin: [0, 14, 0, 14] });
  const rows = [
    [{ text: '' }, { text: 'Prepared', bold: true }, { text: 'Reviewed', bold: true }, { text: 'Approved', bold: true }],
    [{ text: 'Name', bold: true }, { text: s.prepared.name }, { text: s.reviewed.name }, { text: s.approved.name }],
    [{ text: 'Position', bold: true }, { text: s.prepared.position }, { text: s.reviewed.position }, { text: s.approved.position }],
    [{ text: 'Date', bold: true }, { text: s.prepared.date }, { text: s.reviewed.date }, { text: s.approved.date }],
    [{ text: 'Sign', bold: true, margin: [0, 12, 0, 0] }, sigCell(s.prepared), sigCell(s.reviewed), sigCell(s.approved)],
  ].map((r) => r.map((c) => ({ alignment: 'center', fontSize: 10, ...c })));
  // Absolutely positioned so the cover layout is independent of the
  // header margin used by the other pages.
  return {
    absolutePosition: { x: 45, y: 80 },
    stack: [
      ...logos,
      { text: b.title.filter(Boolean).join('\n'), fontSize: 22, alignment: 'center', lineHeight: 1.1, margin: [0, 18, 0, 30] },
      { text: b.subtitle.slice(0, 3).join('\n\n'), fontSize: 13, alignment: 'center', lineHeight: 1.05, margin: [0, 0, 0, 14] },
      { text: b.subtitle[3], fontSize: 13, alignment: 'center', margin: [0, 0, 0, 30] },
      { text: b.reportNo, fontSize: 15, alignment: 'center', margin: [0, 0, 0, 16] },
      { text: b.dateLine, fontSize: 10.5, alignment: 'center', margin: [0, 0, 0, 30] },
      { table: { widths: [avail * 0.22 - 6.75, avail * 0.26 - 6.75, avail * 0.26 - 6.75, avail * 0.26 - 6.75], body: rows }, layout: { ...LINE, hLineWidth: (i) => 0.75, vLineWidth: (i) => 0.75, hLineColor: (i) => '#000', defaultBorder: true }, unbreakable: true },
    ],
  };
}

export async function renderPdf(model) {
  const pdfMake = await getPdfMake();
  const dd = buildDocDefinition(model);
  return new Promise((resolve, reject) => {
    try { pdfMake.createPdf(dd).getBlob((blob) => resolve(blob)); } catch (e) { reject(e); }
  });
}
