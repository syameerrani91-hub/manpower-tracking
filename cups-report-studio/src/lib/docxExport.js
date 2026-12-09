// Renders the report model to an editable Word document (.docx).
import {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, ImageRun, Header, Footer,
  AlignmentType, PageNumber, PageOrientation, BorderStyle, ShadingType, VerticalAlign, Bookmark, PageReference, UnderlineType,
} from 'docx';
import { dataUrlToBytes, fit } from './images.js';

const TW = 20; // twips per pt
const PX = 96 / 72; // docx image px per pt
const A4 = { w: 595.28, h: 841.89 };
const M = { l: 45, r: 45, b: 50 };
const FONT = 'Tahoma';
const hex = (c) => { if (!c) return undefined; let h = c.replace('#', '').toUpperCase(); if (h.length === 3) h = h.split('').map((x) => x + x).join(''); return h; };
const border = { style: BorderStyle.SINGLE, size: 6, color: '000000' };
const borders = { top: border, bottom: border, left: border, right: border };

const run = (text, o = {}) => new TextRun({ text: String(text ?? ''), font: FONT, size: Math.round((o.size || 10) * 2), bold: !!o.bold, color: hex(o.color), underline: o.underline ? { type: UnderlineType.SINGLE } : undefined });
const para = (children, o = {}) => new Paragraph({ children, alignment: o.align || AlignmentType.LEFT, spacing: { after: (o.after ?? 120), before: o.before || 0, line: o.line || 300 }, indent: o.indent ? { left: o.indent * TW } : undefined, bullet: o.bullet ? { level: 0 } : undefined, keepNext: !!o.keepNext });
const ALIGN = { center: AlignmentType.CENTER, left: AlignmentType.LEFT, right: AlignmentType.RIGHT, justify: AlignmentType.JUSTIFIED };

function img(i, maxWpt, maxHpt) {
  if (!i) return null;
  const f = fit(i.width, i.height, maxWpt * PX, maxHpt * PX);
  return new ImageRun({ type: i.type === 'png' ? 'png' : 'jpg', data: dataUrlToBytes(i.dataUrl), transformation: { width: f.width, height: f.height } });
}

function cellParas(c, size, align) {
  const a = ALIGN[c.align || align] || AlignmentType.CENTER;
  if (c.pageRef) return [new Paragraph({ alignment: a, children: [new PageReference(c.pageRef)] })];
  const lines = c.runs ? [c.runs] : String(c.text ?? '').split('\n').map((t) => [{ text: t }]);
  return lines.map((rs) => new Paragraph({ alignment: a, spacing: { after: 0, before: 0 }, children: rs.map((r) => run(r.text, { size: c.size || size, bold: c.bold, color: r.color || c.color })) }));
}

function table(b, avail) {
  const total = b.fullWidth ? avail : Math.min(avail, b.maxWidth || avail);
  const sum = b.widths.reduce((a, x) => a + x, 0);
  const widths = b.widths.map((x) => Math.round((x / sum) * total * TW));
  const size = b.size || 9;
  const mk = (row, isHeader) => {
    const cells = [];
    for (let i = 0; i < row.length; i++) {
      const c = row[i];
      const span = c.colSpan || 1;
      cells.push(new TableCell({
        children: cellParas(c, size, isHeader ? 'center' : b.align || 'left'),
        columnSpan: span > 1 ? span : undefined,
        width: { size: widths.slice(i, i + span).reduce((a, x) => a + x, 0), type: WidthType.DXA },
        shading: c.fill ? { fill: hex(c.fill), type: ShadingType.CLEAR, color: 'auto' } : undefined,
        verticalAlign: VerticalAlign.CENTER, borders,
        margins: { top: 60, bottom: 60, left: 60, right: 60 },
      }));
      i += span - 1;
    }
    return new TableRow({ children: cells, tableHeader: isHeader && b.repeatHeader !== false, cantSplit: true, height: b.rowHeight ? { value: b.rowHeight * TW, rule: 'atLeast' } : undefined });
  };
  return new Table({ width: { size: widths.reduce((a, x) => a + x, 0), type: WidthType.DXA }, columnWidths: widths, alignment: AlignmentType.CENTER, rows: [...(b.header || []).map((r) => mk(r, true)), ...(b.body || []).map((r) => mk(r, false))] });
}

function photoTable(row, avail) {
  const two = row.length === 2;
  const cw = two ? avail * 0.48 : avail * 0.54;
  const h = two ? 195 : 225;
  const cell = (children, fill) => new TableCell({ children, borders, width: { size: Math.round(cw * TW), type: WidthType.DXA }, verticalAlign: VerticalAlign.CENTER, shading: fill ? { fill, type: ShadingType.CLEAR, color: 'auto' } : undefined, margins: { top: 80, bottom: 80, left: 60, right: 60 } });
  const imgs = row.map((it) => it.missing
    ? cell([para([run('PHOTO MISSING', { bold: true, color: '#C00000', size: 11 })], { align: AlignmentType.CENTER, before: 1200, after: 60 }), para([run(`${it.caption} - Pending Verification`, { color: '#C00000', size: 8 })], { align: AlignmentType.CENTER, after: 1200 })], 'FFF4F4')
    : cell([new Paragraph({ alignment: AlignmentType.CENTER, children: [img(it.img, cw - 14, h)] })]));
  const caps = row.map((it) => cell([para([run(it.caption, { size: 10 })], { align: AlignmentType.CENTER, after: 0 })]));
  return new Table({ alignment: AlignmentType.CENTER, columnWidths: row.map(() => Math.round(cw * TW)), rows: [new TableRow({ children: imgs, cantSplit: true }), new TableRow({ children: caps, cantSplit: true })] });
}

function headerFor(model, pageW) {
  const w = pageW - 60;
  const logoCell = (l) => new TableCell({ borders, verticalAlign: VerticalAlign.CENTER, width: { size: Math.round(w * 0.22 * TW), type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: l ? [img(l, 105, 42)] : [] })] });
  const kids = [
    new Table({
      alignment: AlignmentType.CENTER, columnWidths: [w * 0.22, w * 0.56, w * 0.22].map((x) => Math.round(x * TW)),
      rows: [new TableRow({ children: [logoCell(model.logos.client), new TableCell({ borders, verticalAlign: VerticalAlign.CENTER, width: { size: Math.round(w * 0.56 * TW), type: WidthType.DXA }, children: [para([run(model.headerTitle, { bold: true, size: model.type === 'FR' ? 17 : 13 })], { align: AlignmentType.CENTER, after: 0 })] }), logoCell(model.logos.contractor)] })],
    }),
  ];
  if (model.legend) { kids.push(para([], { after: 120 })); kids.push(table(model.legend, pageW - 90)); }
  if (model.draft) kids.push(para([run('DRAFT - not for issue', { bold: true, color: '#C00000', size: 9 })], { align: AlignmentType.RIGHT, after: 0 }));
  return new Header({ children: kids });
}

const footer = (model) => new Footer({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ font: 'Arial', size: 20, children: ['Page ', PageNumber.CURRENT, ' of ', PageNumber.TOTAL_PAGES] })] })] });

function blocks(b, avail) {
  switch (b.t) {
    case 'heading': {
      const r = run(b.text, { bold: true, size: 11, underline: b.underline });
      return [para([b.id ? new Bookmark({ id: b.id, children: [r] }) : r], { align: b.center ? AlignmentType.CENTER : AlignmentType.LEFT, before: 120, after: 160, keepNext: true })];
    }
    case 'para': return [para([run(b.text, { bold: b.bold, size: b.size || 10 })], { align: b.justify ? AlignmentType.JUSTIFIED : AlignmentType.LEFT, line: 360 })];
    case 'bullets': return b.items.map((t) => para([run(t)], { bullet: true, align: AlignmentType.JUSTIFIED, line: 360, after: 60 }));
    case 'spacer': return [para([], { after: Math.round((b.h || 0) * TW) })];
    case 'table': return [table(b, avail), para([], { after: 60 })];
    case 'photos': return b.rows.flatMap((row) => [photoTable(row, avail), para([], { after: 200 })]);
    case 'scan': {
      const out = [para([run(b.title)], { after: 240, keepNext: true })];
      if (b.missing) out.push(para([run('CUPS SCAN IMAGE MISSING - Pending Verification', { bold: true, color: '#C00000', size: 12 })], { align: AlignmentType.CENTER, before: 2400, after: 2400 }));
      else out.push(new Paragraph({ alignment: AlignmentType.CENTER, children: [img(b.img, avail * 0.95, 560)] }));
      return out;
    }
    case 'cover': return cover(b, avail);
    default: return [];
  }
}

function cover(b, avail) {
  const out = [];
  for (const l of b.logos) out.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 360 }, children: l ? [img(l, 210, 85)] : [run('[logo]', { color: '#AAAAAA' })] }));
  out.push(para([run(b.title.filter(Boolean).join(' '), { size: 22 })], { align: AlignmentType.CENTER, before: 200, after: 500 }));
  b.subtitle.forEach((t, i) => out.push(para([run(t, { size: 13 })], { align: AlignmentType.CENTER, after: i === 3 ? 500 : 200 })));
  out.push(para([run(b.reportNo, { size: 15 })], { align: AlignmentType.CENTER, after: 300 }));
  out.push(para([run(b.dateLine, { size: 10.5 })], { align: AlignmentType.CENTER, after: 500 }));
  const s = b.signers;
  const sig = (x) => (x.img ? { image: x.img } : { text: '' });
  const rows = [
    [{ text: '' }, { text: 'Prepared', bold: true }, { text: 'Reviewed', bold: true }, { text: 'Approved', bold: true }],
    [{ text: 'Name', bold: true }, { text: s.prepared.name }, { text: s.reviewed.name }, { text: s.approved.name }],
    [{ text: 'Position', bold: true }, { text: s.prepared.position }, { text: s.reviewed.position }, { text: s.approved.position }],
    [{ text: 'Date', bold: true }, { text: s.prepared.date }, { text: s.reviewed.date }, { text: s.approved.date }],
    [{ text: 'Sign', bold: true }, sig(s.prepared), sig(s.reviewed), sig(s.approved)],
  ];
  const widths = [0.22, 0.26, 0.26, 0.26].map((x) => Math.round(x * avail * TW));
  out.push(new Table({
    alignment: AlignmentType.CENTER, columnWidths: widths,
    rows: rows.map((r, ri) => new TableRow({ cantSplit: true, height: { value: (ri === 4 ? 50 : 22) * TW, rule: 'atLeast' }, children: r.map((c, i) => new TableCell({ borders, verticalAlign: VerticalAlign.CENTER, margins: { top: 80, bottom: 80, left: 100, right: 100 }, width: { size: widths[i], type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 0 }, children: c.image ? [img(c.image, 95, 34)] : [run(c.text, { bold: c.bold })] })] })) })),
  }));
  return out;
}

export async function renderDocx(model) {
  const hasCover = model.sections[0]?.blocks[0]?.t === 'cover';
  const sections = model.sections.map((sec, i) => {
    const land = sec.orientation === 'landscape';
    const pageW = land ? A4.h : A4.w;
    const avail = pageW - M.l - M.r;
    const isCover = hasCover && i === 0;
    const top = isCover ? 60 : model.type === 'FR' ? 100 : model.legend ? 170 : 105;
    return {
      properties: {
        page: { size: { width: Math.round(A4.w * TW), height: Math.round(A4.h * TW), orientation: land ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT }, margin: { top: top * TW, bottom: M.b * TW, left: M.l * TW, right: M.r * TW, header: 25 * TW, footer: 20 * TW } },
      },
      headers: isCover ? { default: new Header({ children: [] }) } : { default: headerFor(model, pageW) },
      footers: isCover ? { default: new Footer({ children: [] }) } : { default: footer(model) },
      children: sec.blocks.flatMap((b) => blocks(b, avail)),
    };
  });
  const doc = new Document({ creator: 'CUPS Inspection Report Studio', title: `${model.headerTitle} ${model.reportNo || ''}`, features: { updateFields: true }, styles: { default: { document: { run: { font: FONT, size: 20 } } } }, sections });
  return Packer.toBlob(doc);
}
