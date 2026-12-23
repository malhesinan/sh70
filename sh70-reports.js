/* Shuwaikh 70 Ledger — PDF and Excel reports.
   Both files are built here in the browser from the ledger already on screen; nothing is sent anywhere.
   Excel: a hand-written .xlsx (5 right-to-left sheets, live formulas with their results stored, a native chart).
   PDF: A4 pages laid out in HTML, drawn with html2canvas (vendor/, loaded only when needed) and wrapped in a small PDF. */
(function () {
'use strict';
const VER = '1.2.0';
const MON = ['يناير', 'فبراير', 'مارس', 'أبريل', 'مايو', 'يونيو', 'يوليو', 'أغسطس', 'سبتمبر', 'أكتوبر', 'نوفمبر', 'ديسمبر'];
const CL = { KWD: 'د.ك', USD: '$', EUR: '€', GBP: '£', AED: 'د.إ', SAR: 'ر.س', QAR: 'ر.ق', BHD: 'د.ب', OMR: 'ر.ع' };
const CURN = { KWD: 'دينار كويتي', USD: 'دولار أمريكي', EUR: 'يورو', GBP: 'جنيه إسترليني', AED: 'درهم إماراتي', SAR: 'ريال سعودي', QAR: 'ريال قطري', BHD: 'دينار بحريني', OMR: 'ريال عماني' };
const CURD = { KWD: 'الدينار الكويتي', USD: 'الدولار الأمريكي', EUR: 'اليورو', GBP: 'الجنيه الإسترليني', AED: 'الدرهم الإماراتي', SAR: 'الريال السعودي', QAR: 'الريال القطري', BHD: 'الدينار البحريني', OMR: 'الريال العماني' };
const DEC = c => ({ KWD: 3, BHD: 3, OMR: 3 }[c] ?? 2);
const okD = d => /^\d{4}-\d{2}-\d{2}$/.test(d || '');
const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const xesc = v => String(v ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');
const dmy = d => okD(d) ? d.slice(8) + '/' + d.slice(5, 7) + '/' + d.slice(0, 4) : '';
const dLong = d => okD(d) ? +d.slice(8) + ' ' + MON[+d.slice(5, 7) - 1] + ' ' + d.slice(0, 4) : '—';
const pl = (n, one, two, few, many) => n === 1 ? one : n === 2 ? two : (n % 100 >= 3 && n % 100 <= 10) ? `${n} ${few}` : `${n} ${many}`;
const payN = n => pl(n, 'دفعة واحدة', 'دفعتان', 'دفعات', 'دفعة');
const catN = n => pl(n, 'فئة واحدة', 'فئتان', 'فئات', 'فئة');
const conN = n => pl(n, 'عقد واحد', 'عقدان', 'عقود', 'عقدًا');

/* ---------------- the numbers ---------------- */
function kuwaitNow(now) {
  const f = new Intl.DateTimeFormat('en-GB', { timeZone: 'Asia/Kuwait', year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', hourCycle: 'h23' });
  const p = {}; for (const x of f.formatToParts(now)) p[x.type] = x.value;
  return { iso: `${p.year}-${p.month}-${p.day}`, hm: `${p.hour}:${p.minute}` };
}

function model(inp) {
  const cur = inp.proj.cur || 'KWD', d = DEC(cur), F = 10 ** d;
  const fils = v => Math.round((+v || 0) * F);
  const amt = t => +(t / F).toFixed(d);
  const pcats = inp.proj.cats || [];
  const catMap = new Map(pcats.map((c, i) => [c.id, { id: c.id, name: c.name, color: c.color, i }]));
  const none = { id: '_none', name: 'بدون فئة', color: '#6b7280', i: 9999 };
  const catOf = id => catMap.get(id) || none;
  const o = inp.opt || {};
  const pick = o.cats ? new Set(o.cats) : null;
  const es = inp.entries.filter(e => {
    const cid = catMap.has(e.cat) ? e.cat : '_none';
    if (pick && !pick.has(cid)) return false;
    if (o.from || o.to) { if (!okD(e.date)) return false; if (o.from && e.date < o.from) return false; if (o.to && e.date > o.to) return false; }
    return true;
  }).map(e => ({ ...e, cid: catMap.has(e.cat) ? e.cat : '_none', f: fils(e.amount) }))
    .sort((a, b) => (a.date || '') < (b.date || '') ? -1 : (a.date || '') > (b.date || '') ? 1 : (a.at || '') < (b.at || '') ? -1 : (a.at || '') > (b.at || '') ? 1 : a.id < b.id ? -1 : 1);
  let total = 0; const by = new Map();
  for (const e of es) { total += e.f; const c = by.get(e.cid) || { ...catOf(e.cid), n: 0, t: 0, rows: [] }; c.n++; c.t += e.f; c.rows.push(e); by.set(e.cid, c); }
  const order = [...by.values()].sort((a, b) => b.t - a.t || a.i - b.i);
  const dated = es.filter(e => okD(e.date));
  const first = dated.length ? dated[0].date : '', last = dated.length ? dated[dated.length - 1].date : '';
  const months = [];
  if (first) {
    let y = +first.slice(0, 4), m = +first.slice(5, 7); const ly = +last.slice(0, 4), lm = +last.slice(5, 7);
    while (y < ly || (y === ly && m <= lm)) { months.push({ y, m, key: `${y}-${String(m).padStart(2, '0')}`, label: `${MON[m - 1]} ${y}`, t: 0, n: 0 }); if (++m === 13) { m = 1; y++ } }
    const mi = new Map(months.map(x => [x.key, x]));
    for (const e of dated) { const x = mi.get(e.date.slice(0, 7)); x.t += e.f; x.n++; }
    let c = 0; for (const x of months) { c += x.t; x.cum = c; }
  }
  const top = months.reduce((a, x) => !a || x.t > a.t ? x : a, null);
  const notes = (o.contracts ? inp.notes || [] : []).map(n => ({ title: n.title || '', text: String(n.text || '').replace(/^\s*[•\-–]\s*/, ''), f: n.amount === null || n.amount === undefined ? null : fils(n.amount) }))
    .sort((a, b) => (b.f ?? -1) - (a.f ?? -1));
  const owed = notes.reduce((s, n) => s + (n.f || 0), 0);
  const name = inp.proj.name || 'Shuwaikh 70';
  const rn = /^shuwaikh\s*70$/i.test(name.trim()) ? 'مشروع الشويخ 70' : name;
  const now = kuwaitNow(inp.now || new Date());
  const whole = !o.from && !o.to;
  return { cur, d, F, amt, unit: CL[cur] || cur, curName: CURN[cur] || cur, curDef: CURD[cur] || cur, es, total, order, months, top, first, last, notes, owed, withNotes: !!o.contracts && notes.length > 0, details: o.details !== false, rn, name, now, whole, picked: pick ? pick.size : null, allCats: pcats.length, lastEntry: dated.length ? dated[dated.length - 1] : null };
}

const fileBase = M => (M.name.replace(/[^\p{L}\p{N}]+/gu, '') || 'Ledger') + '-Report-' + M.now.iso;

/* ---------------- Excel ---------------- */
const INK = '111418', MUTE = '5B6470', RED = 'E6261F', BLUE = '0A5CFF', CARD = 'F4F6F8', LINE = 'E4E7EC', ZEBRA = 'F8F9FB', HEAD = '1F2630';
const colL = n => { let s = ''; while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = (n - r - 1) / 26 } return s; };
const serial = d => (Date.UTC(+d.slice(0, 4), +d.slice(5, 7) - 1, +d.slice(8, 10)) - Date.UTC(1899, 11, 30)) / 86400000;
const textOn = hex => { const h = hex.replace('#', ''); const r = parseInt(h.slice(0, 2), 16), g = parseInt(h.slice(2, 4), 16), b = parseInt(h.slice(4, 6), 16); return (0.299 * r + 0.587 * g + 0.114 * b) > 150 ? INK : 'FFFFFF'; };
const hx = c => String(c || '#6b7280').replace('#', '').toUpperCase();

function Styles() {
  const fonts = ['<font><sz val="10"/><color rgb="FF111418"/><name val="Arial"/><family val="2"/></font>'], fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>'],
    borders = ['<border><left/><right/><top/><bottom/><diagonal/></border>'], fmts = [], xfs = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'];
  const idx = (arr, x) => { let i = arr.indexOf(x); if (i < 0) { arr.push(x); i = arr.length - 1 } return i; };
  const cache = new Map();
  const side = (n, s) => s ? `<${n} style="${s[0]}"><color rgb="FF${s[1]}"/></${n}>` : `<${n}/>`;
  return {
    get(o = {}) {
      const k = JSON.stringify(o); if (cache.has(k)) return cache.get(k);
      const fo = idx(fonts, `<font>${o.b ? '<b/>' : ''}<sz val="${o.sz || 10}"/><color rgb="FF${o.c || INK}"/><name val="Arial"/><family val="2"/></font>`);
      const fi = o.fill ? idx(fills, `<fill><patternFill patternType="solid"><fgColor rgb="FF${o.fill}"/><bgColor indexed="64"/></patternFill></fill>`) : 0;
      const bo = (o.bt || o.bb) ? idx(borders, `<border><left/><right/>${side('top', o.bt)}${side('bottom', o.bb)}<diagonal/></border>`) : 0;
      let nf = 0; if (o.fmt) nf = 164 + idx(fmts, o.fmt);
      const al = `<alignment${o.h ? ` horizontal="${o.h}"` : ''} vertical="center"${o.ind ? ` indent="${o.ind}"` : ''}${o.wrap ? ' wrapText="1"' : ''}/>`;
      const i = xfs.push(`<xf numFmtId="${nf}" fontId="${fo}" fillId="${fi}" borderId="${bo}" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">${al}</xf>`) - 1;
      cache.set(k, i); return i;
    },
    xml() {
      return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">`
        + (fmts.length ? `<numFmts count="${fmts.length}">${fmts.map((f, i) => `<numFmt numFmtId="${164 + i}" formatCode="${xesc(f)}"/>`).join('')}</numFmts>` : '')
        + `<fonts count="${fonts.length}">${fonts.join('')}</fonts><fills count="${fills.length}">${fills.join('')}</fills><borders count="${borders.length}">${borders.join('')}</borders>`
        + `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${xfs.length}">${xfs.join('')}</cellXfs>`
        + `<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles><dxfs count="0"/><tableStyles count="0" defaultTableStyle="TableStyleMedium9" defaultPivotStyle="PivotStyleLight16"/></styleSheet>`;
    }
  };
}

function Sheet(name) { this.name = name; this.rows = new Map(); this.ht = {}; this.lvl = {}; this.merges = []; this.widths = []; this.freeze = 0; this.cf = []; this.chart = null; this.table = null; this.maxC = 1; }
Sheet.prototype.c = function (r, c, cell) { if (!this.rows.has(r)) this.rows.set(r, new Map()); this.rows.get(r).set(c, cell); if (c > this.maxC) this.maxC = c; return cell; };
Sheet.prototype.xml = function (first, rels) {
  const rs = [...this.rows.keys()].sort((a, b) => a - b), maxR = rs.length ? rs[rs.length - 1] : 1;
  let x = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">`
    + `<sheetPr><outlinePr summaryBelow="1" summaryRight="1"/><pageSetUpPr fitToPage="1"/></sheetPr><dimension ref="A1:${colL(this.maxC)}${maxR}"/>`
    + `<sheetViews><sheetView showGridLines="0" rightToLeft="1" zoomScale="110" zoomScaleNormal="110"${first ? ' tabSelected="1"' : ''} workbookViewId="0">`
    + (this.freeze ? `<pane ySplit="${this.freeze}" topLeftCell="A${this.freeze + 1}" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A${this.freeze + 1}" sqref="A${this.freeze + 1}"/>` : '')
    + `</sheetView></sheetViews><sheetFormatPr baseColWidth="8" defaultRowHeight="15"${Object.keys(this.lvl).length ? ' outlineLevelRow="1"' : ''}/>`
    + `<cols>${this.widths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('')}</cols><sheetData>`;
  for (const r of rs) {
    const cells = [...this.rows.get(r).entries()].sort((a, b) => a[0] - b[0]);
    x += `<row r="${r}"${this.ht[r] ? ` ht="${this.ht[r]}" customHeight="1"` : ''}${this.lvl[r] ? ` outlineLevel="${this.lvl[r]}"` : ''}>`;
    for (const [c, v] of cells) {
      const ref = colL(c) + r, s = v.s ? ` s="${v.s}"` : '';
      if (v.f !== undefined) {
        if (typeof v.v === 'string') x += `<c r="${ref}"${s} t="str"><f>${xesc(v.f)}</f><v>${xesc(v.v)}</v></c>`;
        else x += `<c r="${ref}"${s}><f>${xesc(v.f)}</f>${v.v === null || v.v === undefined ? '' : `<v>${v.v}</v>`}</c>`;
      } else if (typeof v.v === 'string') x += `<c r="${ref}"${s} t="inlineStr"><is><t xml:space="preserve">${xesc(v.v)}</t></is></c>`;
      else if (typeof v.v === 'number') x += `<c r="${ref}"${s}><v>${v.v}</v></c>`;
      else x += `<c r="${ref}"${s}/>`;
    }
    x += '</row>';
  }
  x += '</sheetData>';
  if (this.merges.length) x += `<mergeCells count="${this.merges.length}">${this.merges.map(m => `<mergeCell ref="${m}"/>`).join('')}</mergeCells>`;
  for (const [i, cf] of this.cf.entries()) x += `<conditionalFormatting sqref="${cf.ref}"><cfRule type="dataBar" priority="${i + 1}"><dataBar><cfvo type="num" val="0"/><cfvo type="max"/><color rgb="FF${cf.color}"/></dataBar></cfRule></conditionalFormatting>`;
  x += `<printOptions horizontalCentered="1"/><pageMargins left="0.5" right="0.5" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="portrait" fitToWidth="1" fitToHeight="0"/>`;
  if (rels.drawing) x += `<drawing r:id="${rels.drawing}"/>`;
  if (rels.table) x += `<tableParts count="1"><tablePart r:id="${rels.table}"/></tableParts>`;
  return x + '</worksheet>';
};

function chartXml(ch) {
  const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
  const ln = (c, w) => `<a:ln ${A}${w ? ` w="${w}"` : ''}>${c ? `<a:solidFill><a:srgbClr val="${c}"/></a:solidFill>` : '<a:noFill/>'}<a:prstDash val="solid"/></a:ln>`;
  const n = ch.cats.length;
  const cat = `<cat><strRef><f>${xesc(ch.catRef)}</f><strCache><ptCount val="${n}"/>${ch.cats.map((v, i) => `<pt idx="${i}"><v>${xesc(v)}</v></pt>`).join('')}</strCache></strRef></cat>`;
  const val = `<val><numRef><f>${xesc(ch.valRef)}</f><numCache><formatCode>General</formatCode><ptCount val="${n}"/>${ch.vals.map((v, i) => `<pt idx="${i}"><v>${v}</v></pt>`).join('')}</numCache></numRef></val>`;
  const tx = `<tx><strRef><f>${xesc(ch.nameRef)}</f><strCache><ptCount val="1"/><pt idx="0"><v>${xesc(ch.name)}</v></pt></strCache></strRef></tx>`;
  const ser = ch.type === 'bar'
    ? `<barChart><barDir val="col"/><grouping val="clustered"/><varyColors val="0"/><ser><idx val="0"/><order val="0"/>${tx}<spPr><a:solidFill ${A}><a:srgbClr val="${BLUE}"/></a:solidFill>${ln(null)}</spPr><invertIfNegative val="0"/>${cat}${val}</ser><gapWidth val="55"/><axId val="10"/><axId val="100"/></barChart>`
    : `<lineChart><grouping val="standard"/><varyColors val="0"/><ser><idx val="0"/><order val="0"/>${tx}<spPr>${ln(RED, 28575)}</spPr><marker><symbol val="none"/></marker>${cat}${val}<smooth val="0"/></ser><marker val="1"/><axId val="10"/><axId val="100"/></lineChart>`;
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">`
    + chartBody(ser, ch.title, ln, A) + '</c:chartSpace>';
}
function chartBody(ser, title, ln, A) {
  /* written with a default namespace inside c: elements for readability, then prefixed */
  const body = `<roundedCorners val="0"/><chart><title><tx><rich><a:bodyPr ${A}/><a:p ${A}><a:pPr><a:defRPr sz="1400" b="1"/></a:pPr><a:r><a:rPr lang="ar-KW" sz="1400" b="1"/><a:t>${xesc(title)}</a:t></a:r></a:p></rich></tx><overlay val="0"/></title><autoTitleDeleted val="0"/><plotArea><layout/>${ser}`
    + `<catAx><axId val="10"/><scaling><orientation val="minMax"/></scaling><delete val="0"/><axPos val="b"/><numFmt formatCode="General" sourceLinked="0"/><majorTickMark val="none"/><minorTickMark val="none"/><tickLblPos val="nextTo"/><spPr>${ln('8A929C')}</spPr><crossAx val="100"/><crosses val="autoZero"/><auto val="1"/><lblAlgn val="ctr"/><lblOffset val="100"/><noMultiLvlLbl val="0"/></catAx>`
    + `<valAx><axId val="100"/><scaling><orientation val="minMax"/></scaling><delete val="0"/><axPos val="l"/><majorGridlines><spPr>${ln(LINE)}</spPr></majorGridlines><numFmt formatCode="#,##0" sourceLinked="0"/><majorTickMark val="none"/><minorTickMark val="none"/><tickLblPos val="nextTo"/><spPr>${ln(null)}</spPr><crossAx val="10"/><crosses val="autoZero"/><crossBetween val="between"/></valAx>`
    + `</plotArea><plotVisOnly val="1"/><dispBlanksAs val="gap"/></chart>`;
  return body.replace(/<(\/?)(?!a:)([a-zA-Z]+)/g, '<$1c:$2');
}
const drawingXml = (col, row, cx, cy) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:oneCellAnchor><xdr:from><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="${cx}" cy="${cy}"/><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>`;
const rel = (id, type, target) => `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${target}"/>`;
const rels = list => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.join('')}</Relationships>`;

function buildXlsx(M) {
  const st = Styles(), U = M.unit, fmtM = M.d === 3 ? '#,##0.000;(#,##0.000);"-"' : '#,##0.00;(#,##0.00);"-"', fmtD = 'dd/mm/yyyy';
  const thin = ['thin', LINE], mid = ['medium', INK];
  const PQ = "'الدفعات'!";
  const sheets = [];
  const setup = (sh, widths, title, sub) => {
    sh.widths = widths; const n = widths.length, L = colL(n);
    sh.merges.push(`A1:${L}1`, `A3:${L}3`); sh.ht[1] = 34; sh.ht[2] = 4; sh.ht[3] = 20;
    for (let i = 1; i <= n; i++) { sh.c(1, i, { s: st.get({ sz: 16, b: 1, c: 'FFFFFF', fill: INK, h: 'right', ind: 1 }) }); sh.c(2, i, { s: st.get({ fill: RED }) }); sh.c(3, i, { s: st.get({ c: MUTE, h: 'right', ind: 1 }) }); }
    sh.rows.get(1).get(1).v = title; sh.rows.get(3).get(1).v = sub;
  };
  const header = (sh, r, labels, al) => { sh.ht[r] = 24; labels.forEach((l, i) => sh.c(r, i + 1, { v: l, s: st.get({ b: 1, c: 'FFFFFF', fill: HEAD, h: al[i], ind: al[i] === 'center' ? 0 : 1 }) })); };
  const plF = ref => `IF(${ref}=1,"دفعة واحدة",IF(${ref}=2,"دفعتان",IF(AND(MOD(${ref},100)>=3,MOD(${ref},100)<=10),${ref}&" دفعات",${ref}&" دفعة")))`;
  const period = M.first ? `${dmy(M.first)} – ${dmy(M.last)}` : '';

  /* الدفعات */
  const P = new Sheet('الدفعات');
  setup(P, [6, 13, 22, 58, 16], `الدفعات — ${M.rn}`, `${M.whole && !M.picked ? 'كل الدفعات المسجلة' : 'الدفعات المشمولة في التقرير'} (${M.es.length}) مرتبة بالتاريخ · المبالغ بالأزرق قابلة للتعديل وكل الأوراق والرسوم تتحدث تلقائياً`);
  const PAL = ['center', 'center', 'right', 'right', 'left'];
  header(P, 5, ['#', 'التاريخ', 'الفئة', 'الوصف', `المبلغ (${U})`], PAL);
  const prow = new Map();
  M.es.forEach((e, i) => {
    const r = 6 + i; prow.set(e.id, r);
    const s = j => st.get({ c: j === 5 ? BLUE : j === 1 ? MUTE : INK, bb: thin, h: PAL[j - 1], ind: j < 3 ? 0 : 1, fmt: j === 2 ? fmtD : j === 5 ? fmtM : null });
    P.c(r, 1, { v: i + 1, s: s(1) }); P.c(r, 2, okD(e.date) ? { v: serial(e.date), s: s(2) } : { s: s(2) });
    P.c(r, 3, { v: e.cid === '_none' ? 'بدون فئة' : e.catName, s: s(3) }); P.c(r, 4, { v: e.desc || '', s: s(4) }); P.c(r, 5, { v: M.amt(e.f), s: s(5) });
  });
  const PL = 5 + M.es.length, PT = PL + 1;
  P.table = { ref: `A5:E${PL}`, cols: ['#', 'التاريخ', 'الفئة', 'الوصف', `المبلغ (${U})`] };
  P.freeze = 5; P.ht[PT] = 24;
  for (let j = 1; j <= 5; j++) P.c(PT, j, { s: st.get({ fill: CARD, bt: mid }) });
  P.c(PT, 3, { v: 'الإجمالي', s: st.get({ sz: 11, b: 1, fill: CARD, bt: mid, h: 'right', ind: 1 }) });
  P.c(PT, 5, { f: `SUBTOTAL(109,E6:E${PL})`, v: M.amt(M.total), s: st.get({ sz: 11, b: 1, fill: CARD, bt: mid, h: 'left', ind: 1, fmt: fmtM }) });

  /* شهري */
  const Mo = new Sheet('شهري');
  setup(Mo, [18, 17, 17, 12], `الصرف الشهري — ${M.rn}`, `يُحسب من ورقة «الدفعات» · المبالغ ب${M.curDef}`);
  const MAL = ['right', 'left', 'left', 'center'];
  header(Mo, 5, ['الشهر', `المبلغ (${U})`, `التراكمي (${U})`, 'الدفعات'], MAL);
  M.months.forEach((x, i) => {
    const r = 6 + i, z = i % 2 ? ZEBRA : null;
    const s = j => st.get({ bb: thin, fill: z, h: MAL[j - 1], ind: j < 4 ? 1 : 0, fmt: j === 2 || j === 3 ? fmtM : null });
    const ny = x.m === 12 ? x.y + 1 : x.y, nm = x.m === 12 ? 1 : x.m + 1;
    const cond = `${PQ}$B:$B,">="&DATE(${x.y},${x.m},1),${PQ}$B:$B,"<"&DATE(${ny},${nm},1)`;
    Mo.c(r, 1, { v: x.label, s: s(1) });
    Mo.c(r, 2, { f: `SUMIFS(${PQ}$E:$E,${cond})`, v: M.amt(x.t), s: s(2) });
    Mo.c(r, 3, { f: i === 0 ? `B${r}` : `C${r - 1}+B${r}`, v: M.amt(x.cum), s: s(3) });
    Mo.c(r, 4, { f: `COUNTIFS(${cond})`, v: x.n, s: s(4) });
  });
  const M0 = 6, ML = 5 + M.months.length, MT = ML + 1;
  if (M.months.length) {
    const tr = (r, dark) => { for (let j = 1; j <= 4; j++) Mo.c(r, j, { s: st.get({ sz: dark ? 11 : 10, b: 1, c: dark ? 'FFFFFF' : INK, fill: dark ? INK : CARD, h: ['right', 'left', 'right', 'center'][j - 1], ind: j < 4 ? 1 : 0, fmt: j === 2 ? fmtM : null }) }); Mo.ht[r] = 22; };
    tr(MT, 1); tr(MT + 1, 0); tr(MT + 2, 0);
    const g = (r, c) => Mo.rows.get(r).get(c);
    Object.assign(g(MT, 1), { v: 'الإجمالي' }); Object.assign(g(MT, 2), { f: `SUM(B${M0}:B${ML})`, v: M.amt(M.total) }); Object.assign(g(MT, 4), { f: `SUM(D${M0}:D${ML})`, v: M.months.reduce((s, x) => s + x.n, 0) });
    Object.assign(g(MT + 1, 1), { v: 'متوسط الشهر' }); Object.assign(g(MT + 1, 2), { f: `AVERAGE(B${M0}:B${ML})`, v: +(M.total / M.F / M.months.length).toFixed(6) });
    Object.assign(g(MT + 2, 1), { v: 'أعلى شهر' }); Object.assign(g(MT + 2, 2), { f: `MAX(B${M0}:B${ML})`, v: M.amt(M.top.t) });
    Object.assign(g(MT + 2, 3), { f: `INDEX(A${M0}:A${ML},MATCH(B${MT + 2},B${M0}:B${ML},0))`, v: M.top.label });
    Mo.chart = { type: 'line', col: 6, row: 4, cx: 6120000, cy: 3240000, title: `الصرف التراكمي (${U})`, nameRef: "'شهري'!$C$5", name: `التراكمي (${U})`, catRef: `'شهري'!$A$${M0}:$A$${ML}`, valRef: `'شهري'!$C$${M0}:$C$${ML}`, cats: M.months.map(x => x.label), vals: M.months.map(x => M.amt(x.cum)) };
  }
  Mo.freeze = 5;

  /* العقود */
  let C = null, CT = 0;
  if (M.withNotes) {
    C = new Sheet('العقود');
    setup(C, [6, 24, 58, 18], `المتبقي على العقود — ${M.rn}`, 'من تبويب الملاحظات في التطبيق · مبالغ لم تُدفع بعد · المبالغ بالأزرق قابلة للتعديل');
    const CA = ['center', 'right', 'right', 'left'];
    header(C, 5, ['#', 'العقد', 'الملاحظة', `المتبقي (${U})`], CA);
    M.notes.forEach((n, i) => {
      const r = 6 + i, s = (j, o = {}) => st.get({ c: j === 4 ? BLUE : j === 1 ? MUTE : INK, b: j === 2 ? 1 : 0, bb: thin, h: CA[j - 1], ind: j === 1 ? 0 : 1, wrap: j === 3, fmt: j === 4 ? fmtM : null, ...o });
      C.c(r, 1, { v: i + 1, s: s(1) }); C.c(r, 2, { v: n.title, s: s(2) }); C.c(r, 3, { v: n.text, s: s(3) }); C.c(r, 4, n.f === null ? { s: s(4) } : { v: M.amt(n.f), s: s(4) });
      const lines = Math.max(1, ...n.text.split('\n').map(l => Math.ceil(l.length / 62) || 1).concat([n.text.split('\n').length]));
      C.ht[r] = Math.max(22, 15 * lines + 6);
    });
    CT = 6 + M.notes.length;
    for (let j = 1; j <= 4; j++) C.c(CT, j, { s: st.get({ sz: 11, b: 1, c: 'FFFFFF', fill: INK, h: j === 4 ? 'left' : 'right', ind: 1, fmt: j === 4 ? fmtM : null }) });
    C.rows.get(CT).get(2).v = 'إجمالي المتبقي'; Object.assign(C.rows.get(CT).get(4), { f: `SUM(D6:D${CT - 1})`, v: M.amt(M.owed) }); C.ht[CT] = 24;
  }
  const CREF = `'العقود'!$D$${CT}`;

  /* التفصيل */
  let B = null;
  if (M.details) {
    B = new Sheet('التفصيل');
    setup(B, [6, 13, 22, 58, 17], `التفصيل حسب الفئة — ${M.rn}`, 'كل دفعة تحت فئتها، والفئات من الأعلى إلى الأقل كما في الملخص، مع إجمالي كل فئة ثم الإجمالي العام · استخدم أزرار 1 و 2 على الجانب لطي التفاصيل');
    header(B, 5, ['#', 'التاريخ', 'الفئة', 'الوصف', `المبلغ (${U})`], PAL);
    let r = 6;
    for (const c of M.order) {
      const s0 = r;
      c.rows.forEach((e, k) => {
        const pr = prow.get(e.id), s = j => st.get({ c: j === 1 ? MUTE : INK, bb: thin, h: PAL[j - 1], ind: j < 3 ? 0 : 1, fmt: j === 2 ? fmtD : j === 5 ? fmtM : null });
        B.c(r, 1, { v: k + 1, s: s(1) });
        B.c(r, 2, { f: `${PQ}B${pr}`, v: okD(e.date) ? serial(e.date) : 0, s: s(2) });
        B.c(r, 3, { f: `${PQ}C${pr}`, v: c.name, s: s(3) });
        B.c(r, 4, { f: `${PQ}D${pr}`, v: e.desc || '', s: s(4) });
        B.c(r, 5, { f: `${PQ}E${pr}`, v: M.amt(e.f), s: s(5) });
        B.lvl[r] = 1; r++;
      });
      const s1 = r - 1, col = hx(c.color), bt = ['thin', col];
      B.c(r, 1, { s: st.get({ fill: col, bt, bb: thin }) });
      B.c(r, 2, { s: st.get({ fill: CARD, bt, bb: thin }) });
      B.c(r, 3, { v: `إجمالي ${c.name}`, s: st.get({ sz: 11, b: 1, fill: CARD, bt, bb: thin, h: 'right', ind: 1 }) });
      B.c(r, 4, { f: plF(`COUNT(A${s0}:A${s1})`), v: payN(c.n), s: st.get({ c: MUTE, fill: CARD, bt, bb: thin, h: 'right', ind: 1 }) });
      B.c(r, 5, { f: `SUBTOTAL(9,E${s0}:E${s1})`, v: M.amt(c.t), s: st.get({ sz: 11, b: 1, fill: CARD, bt, bb: thin, h: 'left', ind: 1, fmt: fmtM }) });
      B.ht[r] = 22; r++;
    }
    const BL = r - 1, dk = o => st.get({ sz: 12, b: 1, c: 'FFFFFF', fill: INK, h: 'right', ind: 1, ...o });
    for (let j = 1; j <= 5; j++) B.c(r, j, { s: dk() });
    B.c(r, 3, { v: 'الإجمالي العام', s: dk() });
    B.c(r, 4, { f: `${plF(`COUNT(A6:A${BL})`)}&" · ${catN(M.order.length)}"`, v: `${payN(M.es.length)} · ${catN(M.order.length)}`, s: dk({ sz: 10, b: 0, c: 'C9CED6' }) });
    B.c(r, 5, { f: `SUBTOTAL(9,E6:E${BL})`, v: M.amt(M.total), s: dk({ h: 'left', fmt: fmtM }) });
    B.ht[r] = 28; B.freeze = 5;
  }

  /* الملخص */
  const S = new Sheet('الملخص');
  setup(S, [6, 26, 13, 22, 14, 3], `${M.rn} — تقرير المصروفات`, `تاريخ التقرير ${dmy(M.now.iso)}${period ? ' · الفترة ' + period : ''} · المبالغ ب${M.curDef} · الأرقام تُحسب من ورقة «الدفعات»`);
  S.merges.length = 0; S.merges.push('A1:E1', 'A3:E3');
  for (const r of [1, 2, 3]) S.rows.get(r).delete(6);
  const k = M.order.length, R0 = 9, RL = 8 + k, T = RL + 1;
  const kp = [['A', 'B', `إجمالي المصروف (${U})`, `D${T}`, M.amt(M.total), fmtM, true],
    ['C', 'C', 'عدد الدفعات', `C${T}`, M.es.length, '0', false],
    M.withNotes ? ['D', 'D', `المتبقي على العقود (${U})`, CREF, M.amt(M.owed), fmtM, false] : ['D', 'D', 'عدد الفئات', `COUNTA(B${R0}:B${RL})`, k, '0', false],
    ['E', 'E', `متوسط الشهر (${U})`, M.months.length ? `'شهري'!B${MT + 1}` : '0', M.months.length ? +(M.total / M.F / M.months.length).toFixed(6) : 0, '#,##0', false]];
  S.ht[5] = 20; S.ht[6] = 30;
  for (const [a, b, lab, f, v, fmt, dark] of kp) {
    const ca = a.charCodeAt(0) - 64, cb = b.charCodeAt(0) - 64;
    if (a !== b) S.merges.push(`${a}5:${b}5`, `${a}6:${b}6`);
    for (let c = ca; c <= cb; c++) {
      S.c(5, c, { s: st.get({ sz: 9, c: dark ? 'C9CED6' : MUTE, fill: dark ? INK : CARD, h: 'right', ind: 1 }) });
      S.c(6, c, { s: st.get({ sz: 16, b: 1, c: dark ? 'FFFFFF' : INK, fill: dark ? INK : CARD, h: 'right', ind: 1, fmt, bb: ['medium', dark ? RED : 'FFFFFF'] }) });
    }
    S.rows.get(5).get(ca).v = lab; Object.assign(S.rows.get(6).get(ca), { f, v });
  }
  const SAL = ['center', 'right', 'center', 'left', 'left'];
  header(S, 8, ['#', 'الفئة', 'الدفعات', `المبلغ (${U})`, 'النسبة'], SAL);
  M.order.forEach((c, i) => {
    const r = R0 + i, z = (i + 1) % 2 === 0 ? ZEBRA : null, q = `${PQ}$C:$C,$B${r}`;
    const s = (j, o = {}) => st.get({ b: j === 4 ? 1 : 0, bb: thin, fill: z, h: SAL[j - 1], ind: [2, 4, 5].includes(j) ? 1 : 0, ...o });
    const col = hx(c.color);
    S.c(r, 1, { v: i + 1, s: st.get({ b: 1, c: textOn(col), fill: col, bb: thin, h: 'center' }) });
    S.c(r, 2, { v: c.name, s: s(2) });
    S.c(r, 3, { f: `COUNTIFS(${q})`, v: c.n, s: s(3) });
    S.c(r, 4, { f: `SUMIFS(${PQ}$E:$E,${q})`, v: M.amt(c.t), s: s(4, { fmt: fmtM }) });
    S.c(r, 5, { f: `IF($D$${T}=0,0,D${r}/$D$${T})`, v: M.total ? c.t / M.total : 0, s: s(5, { fmt: '0.0%' }) });
    S.ht[r] = 19;
  });
  S.cf.push({ ref: `E${R0}:E${RL}`, color: '9DB8F8' });
  const ts = j => st.get({ sz: 11, b: 1, c: 'FFFFFF', fill: INK, h: SAL[j - 1], ind: [2, 4, 5].includes(j) ? 1 : 0, fmt: j === 4 ? fmtM : j === 5 ? '0.0%' : null });
  S.c(T, 1, { s: ts(1) }); S.c(T, 2, { v: 'الإجمالي العام', s: ts(2) });
  S.c(T, 3, { f: `SUM(C${R0}:C${RL})`, v: M.es.length, s: ts(3) });
  S.c(T, 4, { f: `SUM(D${R0}:D${RL})`, v: M.amt(M.total), s: ts(4) });
  S.c(T, 5, { f: `SUM(E${R0}:E${RL})`, v: M.total ? 1 : 0, s: ts(5) });
  S.ht[T] = 26;
  if (M.withNotes) {
    const rec = [['المصروف حتى الآن', `D${T}`, M.amt(M.total)], ['+ المتبقي على العقود', CREF, M.amt(M.owed)], ['التكلفة شاملة المتبقي', `D${T + 2}+D${T + 3}`, M.amt(M.total + M.owed)]];
    rec.forEach(([lab, f, v], i) => {
      const r = T + 2 + i, lastR = i === 2, bd = lastR ? { bt: mid } : { bb: thin };
      S.merges.push(`B${r}:C${r}`); S.ht[r] = 20;
      S.c(r, 2, { v: lab, s: st.get({ sz: lastR ? 11 : 10, b: lastR ? 1 : 0, c: lastR ? INK : MUTE, h: 'right', ind: 1, ...bd }) });
      S.c(r, 3, { s: st.get(bd) });
      S.c(r, 4, { f, v, s: st.get({ sz: lastR ? 11 : 10, b: lastR ? 1 : 0, h: 'left', ind: 1, fmt: fmtM, ...bd }) });
    });
  }
  S.freeze = 8;
  if (M.months.length) S.chart = { type: 'bar', col: 6, row: 9, cx: 6480000, cy: 3240000, title: `الصرف الشهري (${U})`, nameRef: "'شهري'!$B$5", name: `المبلغ (${U})`, catRef: `'شهري'!$A$${M0}:$A$${ML}`, valRef: `'شهري'!$B$${M0}:$B$${ML}`, cats: M.months.map(x => x.label), vals: M.months.map(x => M.amt(x.t)) };

  sheets.push(S); if (B) sheets.push(B); sheets.push(P, Mo); if (C) sheets.push(C);

  /* package */
  const files = [], ct = [];
  let nChart = 0, nDraw = 0;
  sheets.forEach((sh, i) => {
    const n = i + 1, rl = [], r = {};
    if (sh.chart) {
      nChart++; nDraw++;
      r.drawing = 'rId' + (rl.length + 1); rl.push(rel(r.drawing, 'drawing', `../drawings/drawing${nDraw}.xml`));
      files.push([`xl/drawings/drawing${nDraw}.xml`, drawingXml(sh.chart.col, sh.chart.row, sh.chart.cx, sh.chart.cy)]);
      files.push([`xl/drawings/_rels/drawing${nDraw}.xml.rels`, rels([rel('rId1', 'chart', `../charts/chart${nChart}.xml`)])]);
      files.push([`xl/charts/chart${nChart}.xml`, chartXml(sh.chart)]);
      ct.push(`<Override PartName="/xl/drawings/drawing${nDraw}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`, `<Override PartName="/xl/charts/chart${nChart}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`);
    }
    if (sh.table && M.es.length) {
      r.table = 'rId' + (rl.length + 1); rl.push(rel(r.table, 'table', '../tables/table1.xml'));
      files.push(['xl/tables/table1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Payments" displayName="Payments" ref="${sh.table.ref}" headerRowCount="1" totalsRowShown="0"><autoFilter ref="${sh.table.ref}"/><tableColumns count="${sh.table.cols.length}">${sh.table.cols.map((c, j) => `<tableColumn id="${j + 1}" name="${xesc(c)}"/>`).join('')}</tableColumns><tableStyleInfo name="TableStyleLight1" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>`]);
      ct.push('<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>');
    }
    files.push([`xl/worksheets/sheet${n}.xml`, sh.xml(i === 0, r)]);
    if (rl.length) files.push([`xl/worksheets/_rels/sheet${n}.xml.rels`, rels(rl)]);
    ct.push(`<Override PartName="/xl/worksheets/sheet${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`);
  });
  files.push(['xl/workbook.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><workbookPr/><bookViews><workbookView activeTab="0" firstSheet="0"/></bookViews><sheets>${sheets.map((s, i) => `<sheet name="${xesc(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>`]);
  files.push(['xl/_rels/workbook.xml.rels', rels([...sheets.map((s, i) => rel(`rId${i + 1}`, 'worksheet', `worksheets/sheet${i + 1}.xml`)), rel(`rId${sheets.length + 1}`, 'styles', 'styles.xml')])]);
  files.push(['xl/styles.xml', st.xml()]);
  const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
  files.push(['docProps/core.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>${xesc(M.rn)} — تقرير المصروفات</dc:title><dc:creator>Shuwaikh 70 Ledger ${VER}</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified></cp:coreProperties>`]);
  files.push(['docProps/app.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Shuwaikh 70 Ledger</Application></Properties>`]);
  files.push(['_rels/.rels', rels([rel('rId1', 'officeDocument', 'xl/workbook.xml'), '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>', rel('rId3', 'extended-properties', 'docProps/app.xml')])]);
  files.unshift(['[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>${ct.join('')}</Types>`]);
  return new Blob([zip(files)], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}

/* a small zip writer (stored entries) — enough for .xlsx */
const CRC = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0 } return t; })();
const crc32 = b => { let c = 0xFFFFFFFF; for (let i = 0; i < b.length; i++) c = CRC[(c ^ b[i]) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; };
function zip(files) {
  const enc = new TextEncoder(), parts = [], cen = []; let off = 0;
  const d = new Date(), dt = ((d.getFullYear() - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate(), tm = (d.getHours() << 11) | (d.getMinutes() << 5) | (d.getSeconds() >> 1);
  for (const [name, text] of files) {
    const nb = enc.encode(name), data = enc.encode(text), crc = crc32(data);
    const h = new DataView(new ArrayBuffer(30));
    h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0x0800, true); h.setUint16(8, 0, true); h.setUint16(10, tm, true); h.setUint16(12, dt, true);
    h.setUint32(14, crc, true); h.setUint32(18, data.length, true); h.setUint32(22, data.length, true); h.setUint16(26, nb.length, true); h.setUint16(28, 0, true);
    parts.push(new Uint8Array(h.buffer), nb, data);
    const c = new DataView(new ArrayBuffer(46));
    c.setUint32(0, 0x02014b50, true); c.setUint16(4, 20, true); c.setUint16(6, 20, true); c.setUint16(8, 0x0800, true); c.setUint16(10, 0, true); c.setUint16(12, tm, true); c.setUint16(14, dt, true);
    c.setUint32(16, crc, true); c.setUint32(20, data.length, true); c.setUint32(24, data.length, true); c.setUint16(28, nb.length, true); c.setUint32(42, off, true);
    cen.push(new Uint8Array(c.buffer), nb);
    off += 30 + nb.length + data.length;
  }
  const cs = cen.reduce((s, x) => s + x.length, 0), e = new DataView(new ArrayBuffer(22));
  e.setUint32(0, 0x06054b50, true); e.setUint16(8, files.length, true); e.setUint16(10, files.length, true); e.setUint32(12, cs, true); e.setUint32(16, off, true);
  return new Blob([...parts, ...cen, new Uint8Array(e.buffer)]);
}

/* ---------------- PDF ---------------- */
const CSS = `
#rp{position:absolute;top:0;left:0;z-index:0;color-scheme:light;direction:rtl}
#rp *{box-sizing:border-box;letter-spacing:0}
#rp .pg{width:794px;height:1123px;padding:40px 48px 32px;background:#fff;color:#111418;font:12px/1.6 Cairo,Tahoma,sans-serif;display:flex;flex-direction:column;gap:16px;position:relative;overflow:hidden}
#rp .pg+.pg{margin-top:20px}
#rp .bar6{position:absolute;top:0;left:0;right:0;height:6px;background:#e6261f}
#rp .bd{flex:1 1 auto;min-height:0;overflow:hidden;display:flex;flex-direction:column;gap:18px}
#rp .ft{display:flex;justify-content:space-between;gap:16px;border-top:1px solid #e4e7ec;padding-top:10px;font-size:12px;color:#5b6470}
#rp .hd{display:flex;justify-content:space-between;align-items:center;padding-bottom:10px;border-bottom:1px solid #e4e7ec}
#rp .hd b{font-size:13px;font-weight:700;display:flex;align-items:center;gap:10px}
#rp .mute{color:#5b6470}#rp .n{font-variant-numeric:tabular-nums;white-space:nowrap}
#rp h1{margin:0;font-size:22px;font-weight:800;line-height:1.3}#rp h2{margin:0;font-size:16px;font-weight:700;line-height:1.4}
#rp .cap{margin:0;font-size:12px;color:#5b6470}
#rp .kp{display:grid;grid-template-columns:1.4fr 1fr 1fr 1fr;gap:12px}
#rp .kp>div{background:#f4f6f8;border-radius:12px;padding:14px 16px;display:flex;flex-direction:column;gap:2px}
#rp .kp>div:first-child{background:#111418;color:#fff}#rp .kp>div:first-child span{color:#c9ced6}
#rp .kp span{font-size:12px;color:#5b6470}#rp .kp b{font-size:21px;font-weight:800;line-height:1.45}#rp .kp>div:first-child b{font-size:25px;line-height:1.3}
#rp .sh{display:flex;justify-content:space-between;align-items:baseline;margin-bottom:6px}
#rp .ch{position:relative;direction:ltr;font-size:12px;color:#5b6470}
#rp .ch i{position:absolute;display:block;font-style:normal}
#rp .ring{display:inline-block;width:10px;height:10px;border:2px solid;border-radius:50%;flex:none;vertical-align:middle}
#rp .tb{display:flex;flex-direction:column;font-size:12px}
#rp .tb>div{display:grid;grid-template-columns:118px minmax(0,1fr) 54px;gap:8px;align-items:center;height:26px}
#rp .tb>div>span:first-child{display:flex;align-items:center;gap:6px;white-space:nowrap;overflow:hidden}
#rp .tb em{display:block;height:12px;background:#0a5cff;border-radius:4px 0 0 4px}
#rp .two{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:28px}
#rp .hl{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:12px}
#rp .hl>div{border:1px solid #e4e7ec;border-radius:10px;padding:10px 14px;font-size:12px;line-height:1.5}#rp .hl b{display:block;font-size:13px}
#rp table{width:698px;border-collapse:separate;border-spacing:0}
#rp th,#rp td{border-bottom:1px solid #e4e7ec;padding:3px 8px;font-size:12px;font-weight:400;text-align:right;vertical-align:middle;line-height:1.45}
#rp thead th{font-weight:700;color:#5b6470;border-bottom:1px solid #c9ced6;padding-top:5px;padding-bottom:5px}
#rp .t2 thead th{border-bottom:2px solid #111418}
#rp tfoot th,#rp tfoot td{border-bottom:0;background:#f4f6f8;font-weight:800;font-size:13px;padding-top:6px;padding-bottom:6px}
#rp .t2 tfoot th,#rp .t2 tfoot td{background:#111418;color:#fff;padding-top:9px;padding-bottom:9px}
#rp td.l,#rp th.l{text-align:left}#rp td.c,#rp th.c{text-align:center}#rp td.m{color:#5b6470}
#rp .shr{display:flex;align-items:center;justify-content:space-between;border-bottom:3px solid;padding-bottom:4px}
#rp .shr h2{font-size:15px;font-weight:800;display:flex;align-items:center;gap:8px}
#rp .pb{display:flex;align-items:center;gap:8px}#rp .pt{display:block;width:56px;height:8px;background:#eef1f4;border-radius:4px;flex:none}#rp .pf{display:block;height:8px;background:#0a5cff;border-radius:4px}
#rp .gt{background:#111418;color:#fff;border-radius:14px;padding:20px 24px 24px;display:flex;justify-content:space-between;align-items:center;gap:24px;position:relative;overflow:hidden}
#rp .gt .r4{position:absolute;bottom:0;left:0;right:0;height:4px;background:#e6261f}
#rp .gt h2{font-size:20px;font-weight:800}#rp .gt .mute{color:#c9ced6}
#rp .rc{display:flex;justify-content:flex-end}#rp .rc table{width:420px;border:1px solid #e4e7ec;border-radius:12px;overflow:hidden}
#rp .rc th,#rp .rc td{padding:6px 12px;font-size:13px}#rp .rc tfoot th,#rp .rc tfoot td{background:#fff;color:#111418;border-top:2px solid #111418;font-weight:800}
#rp .end{display:flex;align-items:center;justify-content:center;gap:8px;font-size:12px;color:#5b6470}
#rp-busy{position:fixed;inset:0;z-index:60;background:var(--bg,#fff);color:var(--ink,#111418);display:grid;place-items:center;text-align:center;padding:24px;font-family:Cairo,system-ui,sans-serif}
#rp-busy b{display:block;font-size:20px;font-weight:800}#rp-busy span{color:var(--mute,#5b6470)}
`;
const MARK = (w, h, ink = '#111418') => `<svg width="${w}" height="${h}" viewBox="0 0 338 375" aria-hidden="true"><path d="M0 225L90 171V321L0 375Z" fill="${ink}"/><path d="M124 140L214 86V321L124 375Z" fill="${ink}"/><path d="M248 60L338 6V291L248 345Z" fill="#e6261f"/></svg>`;

function nice(max, n = 4) {
  if (!(max > 0)) return { step: 1, top: n };
  const raw = max / n, p = 10 ** Math.floor(Math.log10(raw)), f = raw / p;
  const step = (f <= 1 ? 1 : f <= 2 ? 2 : f <= 2.5 ? 2.5 : f <= 5 ? 5 : 10) * p;
  return { step, top: step * Math.ceil(max / step) };
}

function pdfPages(M) {
  const U = M.unit, fm = t => (t / M.F).toLocaleString('en-US', { minimumFractionDigits: M.d, maximumFractionDigits: M.d });
  const f0 = v => Math.round(v).toLocaleString('en-US');
  const pc = (a, b) => b ? (a / b * 100).toFixed(1) + '%' : '0%';
  const period = M.first ? `${dLong(M.first)} – ${dLong(M.last)}` : '—';
  const nCat = M.order.length;
  const root = document.createElement('div'); root.id = 'rp'; root.setAttribute('dir', 'rtl'); root.setAttribute('aria-hidden', 'true');
  document.body.append(root);
  const pages = [];
  const foot = `<div class="ft"><span>${esc(M.rn)} · تقرير المصروفات</span><span>أُعدّ في ${dmy(M.now.iso)} الساعة ${M.now.hm} بتوقيت الكويت · sh70.meshari.app</span><span class="pn"></span></div>`;
  const compact = `<div class="hd"><b>${MARK(22, 24)}${esc(M.rn)} · تقرير المصروفات</b><span class="mute" style="font-size:12px">${M.last ? 'حتى ' + esc(dLong(M.last)) : ''}</span></div>`;
  const newPage = (head = compact) => { const p = document.createElement('div'); p.className = 'pg'; p.innerHTML = `<div class="bar6"></div>${head}<div class="bd"></div>${foot}`; root.append(p); pages.push(p); cur = p.querySelector('.bd'); return p; };
  let cur = null;
  const fits = () => cur.scrollHeight <= cur.clientHeight + 1;
  const el = h => { const t = document.createElement('div'); t.innerHTML = h.trim(); return t.firstElementChild; };
  const place = node => { cur.append(node); if (!fits() && cur.children.length > 1) { node.remove(); newPage(); cur.append(node); } return node; };

  /* page 1 — summary */
  const big = `<div style="display:flex;justify-content:space-between;align-items:flex-end;gap:24px"><div style="display:flex;align-items:center;gap:14px">${MARK(38, 42)}<div><div style="font-size:12px;font-weight:700;color:#c81e18">تقرير المصروفات</div><h1 style="font-size:30px;line-height:1.15">${esc(M.rn)}</h1><div style="font-size:13px;color:#5b6470">ملخص الصرف · ${catN(nCat)} · ${payN(M.es.length)}${M.picked ? ` · ${M.picked} من ${M.allCats} فئة` : ''}</div></div></div>`
    + `<div style="display:grid;grid-template-columns:auto auto;column-gap:14px;font-size:12px;line-height:1.6"><span class="mute">تاريخ التقرير</span><b style="font-weight:600">${dLong(M.now.iso)}</b><span class="mute">الفترة</span><b style="font-weight:600">${esc(period)}</b><span class="mute">العملة</span><b style="font-weight:600">${esc(M.curName)} (${esc(U)})</b></div></div>`;
  newPage(big);
  const avg = M.months.length ? M.total / M.months.length : 0;
  cur.insertAdjacentHTML('beforeend', `<div class="kp"><div><span>إجمالي المصروف</span><b class="n">${fm(M.total)}</b><span>${esc(U)}${M.last ? ' · حتى ' + esc(dLong(M.last)) : ''}</span></div>`
    + `<div><span>عدد الدفعات</span><b class="n">${M.es.length}</b><span>على ${catN(nCat)}</span></div>`
    + `<div><span>متوسط الصرف الشهري</span><b class="n">${fm(avg)}</b><span>${esc(U)} · على ${pl(M.months.length, 'شهر واحد', 'شهرين', 'أشهر', 'شهراً')}</span></div>`
    + (M.withNotes ? `<div><span>المتبقي على العقود</span><b class="n">${fm(M.owed)}</b><span>${esc(U)} · ${conN(M.notes.filter(n => n.f !== null).length)}</span></div>` : `<div><span>عدد الفئات</span><b class="n">${nCat}</b><span>${M.picked ? `من ${M.allCats}` : 'فئات بها دفعات'}</span></div>`) + '</div>');

  /* monthly columns */
  if (M.months.length) {
    const W = 698, H = 212, x0 = 40, x1 = 694, yt = 16, yb = 176, n = M.months.length, slot = (x1 - x0) / n, bw = Math.max(4, Math.min(18, slot * 0.64));
    const mx = Math.max(...M.months.map(x => x.t)) / M.F, ax = nice(mx), Y = v => yb - v / ax.top * (yb - yt);
    let h = `<section><div class="sh"><h2>الصرف الشهري</h2><span class="cap">${esc(U)} · ${esc(M.months[0].label)} – ${esc(M.months[n - 1].label)}</span></div><div class="ch" style="width:${W}px;height:${H}px">`;
    for (let v = 0; v <= ax.top + 1e-9; v += ax.step) { const y = Y(v); h += `<i style="left:${x0}px;width:${x1 - x0}px;top:${y.toFixed(1)}px;height:1px;background:${v === 0 ? '#8a929c' : '#e4e7ec'}"></i><i style="left:0;width:${x0 - 6}px;top:${(y - 9).toFixed(1)}px;text-align:right;line-height:18px">${f0(v)}</i>`; }
    M.months.forEach((x, i) => { if (!x.t) return; const v = x.t / M.F, cx = x0 + slot * i + slot / 2, top = Y(Math.max(0, v)); h += `<i style="left:${(cx - bw / 2).toFixed(1)}px;width:${bw.toFixed(1)}px;top:${top.toFixed(1)}px;height:${Math.max(1, yb - top).toFixed(1)}px;background:#0a5cff;border-radius:${Math.min(4, bw / 2)}px ${Math.min(4, bw / 2)}px 0 0"></i>`; });
    const ay = Y(avg / M.F);
    h += `<i style="left:${x0}px;width:${x1 - x0}px;top:${ay.toFixed(1)}px;height:0;border-top:1px dashed #111418"></i><i style="left:${x0 + 4}px;top:${(ay - 20).toFixed(1)}px;color:#111418;line-height:18px;direction:rtl;white-space:nowrap">المتوسط <b class="n" style="font-weight:700">${f0(avg / M.F)}</b></i>`;
    const ti = M.months.indexOf(M.top), tcx = x0 + slot * ti + slot / 2;
    h += `<i style="left:${(tcx - 40).toFixed(1)}px;width:80px;top:${(Y(M.top.t / M.F) - 20).toFixed(1)}px;text-align:center;color:#111418;font-weight:700;line-height:18px">${f0(M.top.t / M.F)}</i>`;
    const gap = Math.max(1, Math.ceil(44 / slot)), lab = [];
    M.months.forEach((x, i) => { if (!(n <= 12 || (x.m - 1) % 3 === 0 || i === 0 || i === n - 1)) return; if (!lab.length || i - lab[lab.length - 1] >= gap) lab.push(i); else if (i === n - 1) { lab.pop(); lab.push(i); } });
    for (const i of lab) { const cx = x0 + slot * i + slot / 2; h += `<i style="left:${(cx - 0.5).toFixed(1)}px;top:177px;width:1px;height:4px;background:#8a929c"></i><i style="left:${(cx - 30).toFixed(1)}px;width:60px;top:182px;text-align:center;line-height:16px">${MON[M.months[i].m - 1]}</i>`; }
    const years = []; M.months.forEach((x, i) => { const y = years[years.length - 1]; if (!y || y.y !== x.y) years.push({ y: x.y, a: i, b: i }); else y.b = i; });
    years.forEach((y, k) => { const a = x0 + slot * y.a, b = x0 + slot * (y.b + 1); if (k) h += `<i style="left:${a.toFixed(1)}px;top:198px;width:1px;height:14px;background:#c9ced6"></i>`; h += `<i style="left:${a.toFixed(1)}px;width:${(b - a).toFixed(1)}px;top:197px;text-align:center;color:#111418;font-weight:700;line-height:16px">${y.y}</i>`; });
    cur.insertAdjacentHTML('beforeend', h + '</div></section>');
  }

  /* top categories + cumulative */
  const t10 = M.order.slice(0, 10), rest = M.order.slice(10), tmax = t10.length ? t10[0].t : 1, BW = 146;
  let tb = `<section><div class="sh"><h2>${t10.length < 10 ? 'الصرف حسب الفئة' : 'أكبر 10 فئات'}</h2><span class="cap">${esc(U)}${rest.length ? ' · ' + Math.round(t10.reduce((s, c) => s + c.t, 0) / (M.total || 1) * 100) + '% من الإجمالي' : ''}</span></div><div class="tb">`;
  for (const c of t10) tb += `<div><span><span class="ring" style="border-color:${esc(c.color)}"></span>${esc(c.name)}</span><span><em style="width:${Math.max(2, c.t / tmax * BW).toFixed(1)}px"></em></span><span class="n" style="text-align:left;font-weight:600">${f0(c.t / M.F)}</span></div>`;
  tb += '</div>';
  if (rest.length) { const rt = rest.reduce((s, c) => s + c.t, 0); tb += `<div style="margin-top:8px;padding-top:8px;border-top:1px solid #e4e7ec;font-size:12px;color:#5b6470">باقي الفئات (${rest.length}): <b class="n" style="color:#111418">${f0(rt / M.F)}</b> ${esc(U)} · ${Math.round(rt / (M.total || 1) * 100)}%</div>`; }
  tb += '</section>';
  let cu = '';
  if (M.months.length) {
    const W = 335, H = 190, x0 = 62, x1 = 326, yt = 14, yb = 150, n = M.months.length;
    const ax = nice(M.total / M.F, 3), Y = v => yb - v / ax.top * (yb - yt), X = i => n === 1 ? (x0 + x1) / 2 : x0 + (x1 - x0) * i / (n - 1);
    const pts = M.months.map((x, i) => [X(i), Y(x.cum / M.F)]);
    const path = 'M' + pts.map(p => p[0].toFixed(1) + ' ' + p[1].toFixed(1)).join(' L');
    let h = `<section><div class="sh"><h2>الصرف التراكمي</h2><span class="cap">${esc(U)}</span></div><div class="ch" style="width:${W}px;height:${H}px">`;
    for (let v = 0; v <= ax.top + 1e-9; v += ax.step) { const y = Y(v); h += `<i style="left:${x0}px;width:${x1 + 4 - x0}px;top:${y.toFixed(1)}px;height:1px;background:${v === 0 ? '#8a929c' : '#e4e7ec'}"></i><i style="left:0;width:${x0 - 6}px;top:${(y - 9).toFixed(1)}px;text-align:right;line-height:18px">${f0(v)}</i>`; }
    h += `<svg width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" style="position:absolute;left:0;top:0"><path d="${path} L${pts[n - 1][0].toFixed(1)} ${yb} L${pts[0][0].toFixed(1)} ${yb}Z" fill="#e6261f" fill-opacity="0.08"/><path d="${path}" fill="none" stroke="#e6261f" stroke-width="2" stroke-linejoin="round"/>`;
    const jan = M.months.findIndex((x, i) => i > 0 && x.m === 1);
    for (const i of [0, jan].filter(i => i >= 0 && i < n - 1)) h += `<circle cx="${pts[i][0].toFixed(1)}" cy="${pts[i][1].toFixed(1)}" r="4" fill="#fff" stroke="#e6261f" stroke-width="2"/>`;
    h += `<circle cx="${pts[n - 1][0].toFixed(1)}" cy="${pts[n - 1][1].toFixed(1)}" r="5" fill="#e6261f" stroke="#fff" stroke-width="2"/></svg>`;
    h += `<i style="left:${(pts[n - 1][0] - 110).toFixed(1)}px;width:100px;top:${Math.max(0, pts[n - 1][1] - 22).toFixed(1)}px;text-align:right;color:#111418;font-weight:700;line-height:18px">${f0(M.total / M.F)}</i>`;
    const xl = (i, end) => { const x = pts[i][0], m = M.months[i], L = end ? W - 70 : Math.max(20, x - 35); return `<i style="left:${L.toFixed(1)}px;width:70px;top:158px;text-align:${end ? 'right' : 'center'};line-height:16px">${MON[m.m - 1]}<br><b style="color:#111418;font-weight:700">${m.y}</b></i>`; };
    h += xl(0, false);
    if (jan > 0 && jan < n - 1 && pts[n - 1][0] - pts[jan][0] > 75 && pts[jan][0] - pts[0][0] > 70) h += xl(jan, false);
    if (n > 1) h += xl(n - 1, true);
    cu = h + '</div></section>';
  }
  cur.insertAdjacentHTML('beforeend', `<div class="two">${tb}${cu}</div>`);
  const lc = M.order[0], le = M.lastEntry;
  cur.insertAdjacentHTML('beforeend', `<div class="hl"><div><span class="mute">أعلى شهر صرفاً</span><b>${M.top ? `${esc(M.top.label)} · <span class="n">${fm(M.top.t)}</span> ${esc(U)}` : '—'}</b></div><div><span class="mute">أكبر فئة</span><b>${lc ? `${esc(lc.name)} · ${pc(lc.t, M.total)}` : '—'}</b></div><div><span class="mute">آخر دفعة مسجلة</span><b>${le ? `${esc(dLong(le.date))} · ${esc(le.catName)}` : '—'}</b></div></div>`);

  /* tables that flow across pages */
  function flowTable(heading, contHeading, cls, cols, rows, footHtml) {
    const mk = hd => el(`<section>${hd}<table class="${cls}"><colgroup>${cols.map(c => `<col style="width:${c[0]}">`).join('')}</colgroup><thead><tr>${cols.map(c => `<th class="${c[1] || ''}">${c[2]}</th>`).join('')}</tr></thead><tbody></tbody></table></section>`);
    const addFoot = sec => { if (footHtml) sec.querySelector('table').insertAdjacentHTML('beforeend', `<tfoot>${footHtml}</tfoot>`); };
    const fresh = () => { if (cur.children.length) newPage(); };
    /* whole section first; a short one (8 rows or fewer) is never split */
    let sec = mk(heading), tbd = sec.querySelector('tbody');
    tbd.innerHTML = rows.join(''); addFoot(sec); cur.append(sec);
    if (fits()) return;
    if (rows.length <= 8) { sec.remove(); fresh(); cur.append(sec); return; }
    /* a long one: at least 3 rows under its heading, and at least 2 rows carried over with the total */
    tbd.innerHTML = ''; if (sec.querySelector('tfoot')) sec.querySelector('tfoot').remove();
    tbd.innerHTML = rows.slice(0, 3).join('');
    if (!fits()) { sec.remove(); fresh(); cur.append(sec); }
    tbd.innerHTML = '';
    rows.forEach((r, i) => {
      tbd.insertAdjacentHTML('beforeend', r); const tr = tbd.lastElementChild;
      if (!fits()) {
        tr.remove(); const carry = [tr];
        if (rows.length - i < 2 && tbd.children.length > 3) { carry.unshift(tbd.lastElementChild); tbd.lastElementChild.remove(); }
        newPage(); sec = mk(contHeading); cur.append(sec); tbd = sec.querySelector('tbody'); tbd.append(...carry);
      }
    });
    addFoot(sec);
    if (!fits()) {
      sec.querySelector('tfoot').remove();
      const carry = []; for (let k = 0; k < 2 && tbd.children.length > 1; k++) carry.unshift(tbd.lastElementChild), tbd.lastElementChild.remove();
      newPage(); const s2 = mk(contHeading); cur.append(s2); s2.querySelector('tbody').append(...carry); addFoot(s2);
    }
  }

  /* page 2 — totals by category */
  newPage();
  cur.insertAdjacentHTML('beforeend', `<div><h1>الإجمالي حسب الفئة</h1><p class="cap">${catN(nCat)} مرتبة من الأعلى إلى الأقل · النسبة من إجمالي المصروف · المبالغ ب${esc(M.curDef)}</p></div>`);
  const pmax = M.order.length ? M.order[0].t : 1;
  flowTable('', '<div class="mute" style="font-weight:700;margin-bottom:6px">الإجمالي حسب الفئة (تابع)</div>', 't2',
    [['7%', '', '#'], ['42%', '', 'الفئة'], ['13%', 'c', 'الدفعات'], ['20%', 'l', `المبلغ (${esc(U)})`], ['18%', 'l', 'النسبة']],
    M.order.map((c, i) => `<tr><td class="m n">${i + 1}</td><th><span class="ring" style="border-color:${esc(c.color)};margin-left:8px"></span>${esc(c.name)}</th><td class="c n">${c.n}</td><td class="l n" style="font-weight:700">${fm(c.t)}</td><td class="l"><span class="pb"><i class="pt"><i class="pf" style="width:${Math.max(2, c.t / pmax * 56).toFixed(1)}px"></i></i><span class="n">${pc(c.t, M.total)}</span></span></td></tr>`),
    `<tr><td><br></td><th>الإجمالي العام</th><td class="c n">${M.es.length}</td><td class="l n">${fm(M.total)}</td><td class="l n">100%</td></tr>`);

  /* breakdown */
  if (M.details && M.order.length) {
    newPage();
    cur.insertAdjacentHTML('beforeend', `<div><h1>التفصيل حسب الفئة</h1><p class="cap">كل دفعة بتاريخها ووصفها، والفئات من الأعلى إلى الأقل، مع إجمالي كل فئة · المبالغ ب${esc(M.curDef)}</p></div>`);
    for (const c of M.order) {
      const hd = cont => `<div class="shr" style="border-bottom-color:${esc(c.color)}"><h2><span class="ring" style="border-color:${esc(c.color)};border-width:3px"></span>${esc(c.name)}${cont ? ' <span class="mute" style="font-weight:600;font-size:13px">(تابع)</span>' : ''}</h2><span class="cap">${payN(c.n)} · ${pc(c.t, M.total)} من الإجمالي</span></div>`;
      flowTable(hd(false), hd(true), '', [['6%', '', '#'], ['15%', '', 'التاريخ'], ['57%', '', 'الوصف'], ['22%', 'l', `المبلغ (${esc(U)})`]],
        c.rows.map((e, k) => `<tr><td class="m n">${k + 1}</td><td class="n">${dmy(e.date) || '—'}</td><td>${esc(e.desc || 'بدون وصف')}</td><td class="l n">${fm(e.f)}</td></tr>`),
        `<tr><td><br></td><td><br></td><th>إجمالي ${esc(c.name)}</th><td class="l n">${fm(c.t)}</td></tr>`);
    }
  }

  /* grand total, contracts, reconciliation */
  place(el(`<section class="gt"><div class="r4"></div><div><h2>الإجمالي العام</h2><div class="mute" style="font-size:13px">${catN(nCat)} · ${payN(M.es.length)}</div><div class="mute">${M.first ? `من ${esc(dLong(M.first))} إلى ${esc(dLong(M.last))}` : ''}</div></div><div style="text-align:left"><div class="n" style="font-size:36px;font-weight:800;line-height:1.2">${fm(M.total)}</div><div class="mute">${esc(M.curName)}</div></div></section>`));
  if (M.withNotes && M.notes.length) {
    const hd = `<div class="shr" style="border-bottom-color:#111418;align-items:baseline"><h2>المتبقي على العقود</h2><span class="cap">من تبويب الملاحظات · مبالغ لم تُدفع بعد</span></div>`;
    flowTable(hd, hd, '', [['6%', '', '#'], ['24%', '', 'العقد'], ['48%', '', 'الملاحظة'], ['22%', 'l', `المتبقي (${esc(U)})`]],
      M.notes.map((n, i) => `<tr><td class="m n">${i + 1}</td><th style="font-weight:700">${esc(n.title || '—')}</th><td style="white-space:pre-wrap">${esc(n.text)}</td><td class="l n">${n.f === null ? '—' : fm(n.f)}</td></tr>`),
      `<tr><td><br></td><td><br></td><th>إجمالي المتبقي</th><td class="l n">${fm(M.owed)}</td></tr>`);
    place(el(`<section class="rc"><table><tbody><tr><th class="mute" style="width:62%">المصروف حتى الآن</th><td class="l n">${fm(M.total)}</td></tr><tr><th class="mute">+ المتبقي على العقود</th><td class="l n">${fm(M.owed)}</td></tr></tbody><tfoot><tr><th>التكلفة شاملة المتبقي</th><td class="l n">${fm(M.total + M.owed)}</td></tr></tfoot></table></section>`));
  }
  const endMark = el(`<div class="end">${MARK(14, 16, '#8a929c')}<span>نهاية التقرير</span></div>`); cur.append(endMark); if (!fits()) endMark.remove();
  pages.forEach((p, i) => { p.querySelector('.pn').textContent = `صفحة ${i + 1} من ${pages.length}`; });
  return { root, pages };
}

function loadScript(src) {
  return new Promise((ok, no) => { const s = document.createElement('script'); s.src = src; s.onload = ok; s.onerror = () => no(new Error('load ' + src)); document.head.append(s); });
}
async function fontsReady() {
  const sample = 'مشروع الشويخ 70 تقرير 0123456789';
  try { await Promise.all(['400', '600', '700', '800'].map(w => document.fonts.load(`${w} 16px Cairo`, sample))); await document.fonts.ready; } catch (e) { }
}

async function buildPdf(M, progress) {
  if (!window.html2canvas) await loadScript('vendor/html2canvas.min.js?v=' + VER);
  if (!document.getElementById('rp-css')) { const s = document.createElement('style'); s.id = 'rp-css'; s.textContent = CSS; document.head.append(s); }
  await fontsReady();
  const sy = window.scrollY; window.scrollTo(0, 0);
  const { root, pages } = pdfPages(M);
  try {
    const jpgs = [];
    for (let i = 0; i < pages.length; i++) {
      progress && progress(i + 1, pages.length);
      const cv = await window.html2canvas(pages[i], { scale: 2, backgroundColor: '#ffffff', logging: false, onclone: d => { d.documentElement.style.overflow = 'visible'; d.body.style.overflow = 'visible'; } });
      const w = cv.width, h = cv.height, url = cv.toDataURL('image/jpeg', 0.9); cv.width = cv.height = 0;
      const bin = atob(url.slice(url.indexOf(',') + 1)), b = new Uint8Array(bin.length); for (let k = 0; k < bin.length; k++) b[k] = bin.charCodeAt(k);
      jpgs.push({ b, w, h });
    }
    return new Blob([pdfFromJpegs(jpgs, `${M.rn} — تقرير المصروفات`)], { type: 'application/pdf' });
  } finally { root.remove(); window.scrollTo(0, sy); }
}

/* a minimal PDF: one full-page JPEG per A4 page */
function pdfFromJpegs(imgs, title) {
  const enc = new TextEncoder(), chunks = [], offs = []; let len = 0;
  const put = x => { const b = typeof x === 'string' ? enc.encode(x) : x; chunks.push(b); len += b.length; };
  const obj = (n, body) => { offs[n] = len; put(`${n} 0 obj\n`); for (const b of [].concat(body)) put(b); put('\nendobj\n'); };
  const hexUtf16 = s => { let h = 'FEFF'; for (const ch of s) { const c = ch.codePointAt(0); if (c > 0xFFFF) { const v = c - 0x10000; h += (0xD800 + (v >> 10)).toString(16).padStart(4, '0') + (0xDC00 + (v & 0x3FF)).toString(16).padStart(4, '0'); } else h += c.toString(16).padStart(4, '0'); } return `<${h.toUpperCase()}>`; };
  put('%PDF-1.4\n'); put(new Uint8Array([0x25, 0xE2, 0xE3, 0xCF, 0xD3, 0x0A]));
  const n = imgs.length, kids = imgs.map((_, i) => `${3 + i * 3} 0 R`).join(' ');
  obj(1, `<< /Type /Catalog /Pages 2 0 R >>`);
  obj(2, `<< /Type /Pages /Kids [${kids}] /Count ${n} >>`);
  imgs.forEach((im, i) => {
    const p = 3 + i * 3, img = p + 1, cs = p + 2, content = `q 595.28 0 0 841.89 0 0 cm /Im0 Do Q`;
    obj(p, `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595.28 841.89] /Resources << /XObject << /Im0 ${img} 0 R >> /ProcSet [/PDF /ImageC] >> /Contents ${cs} 0 R >>`);
    obj(img, [`<< /Type /XObject /Subtype /Image /Width ${im.w} /Height ${im.h} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${im.b.length} >>\nstream\n`, im.b, '\nendstream']);
    obj(cs, `<< /Length ${content.length} >>\nstream\n${content}\nendstream`);
  });
  const info = 3 + n * 3;
  obj(info, `<< /Title ${hexUtf16(title)} /Creator ${hexUtf16('Shuwaikh 70 Ledger ' + VER)} >>`);
  const xref = len;
  let x = `xref\n0 ${info + 1}\n0000000000 65535 f \n`;
  for (let i = 1; i <= info; i++) x += String(offs[i]).padStart(10, '0') + ' 00000 n \n';
  put(x + `trailer\n<< /Size ${info + 1} /Root 1 0 R /Info ${info} 0 R >>\nstartxref\n${xref}\n%%EOF\n`);
  return new Blob(chunks);
}

/* ---------------- entry points ---------------- */
function prep(inp) {
  const M = model(inp);
  for (const e of M.es) { const c = (inp.proj.cats || []).find(x => x.id === e.cat); e.catName = c ? c.name : 'بدون فئة'; }
  for (const c of M.order) for (const e of c.rows) e.catName = c.name;
  return M;
}
window.SH70Reports = {
  version: VER,
  preview: inp => { const M = prep(inp); return { count: M.es.length, total: M.total / M.F, cats: M.order.length, file: fileBase(M) }; },
  async excel(inp) { const M = prep(inp); return { blob: buildXlsx(M), name: fileBase(M) + '.xlsx' }; },
  async pdf(inp, progress) { const M = prep(inp); return { blob: await buildPdf(M, progress), name: fileBase(M) + '.pdf' }; }
};
})();
