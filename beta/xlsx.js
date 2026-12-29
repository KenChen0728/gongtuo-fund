// 不靠外部套件的 Excel（.xlsx）讀寫：只做本程式需要的部分
// 寫：儲存格值、公式（附算好的值）、字型、底色、框線、數字格式、合併、欄寬列高、A4 橫式一頁
// 讀：找指定名稱的工作表，回傳 { 'D3': 值 }（公式取 Excel 存下來的結果）

/* ===== zip ===== */
const CRC = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0 } return t })();
const crc32 = b => { let c = 0xFFFFFFFF; for (let i = 0; i < b.length; i++) c = CRC[(c ^ b[i]) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0 };
function zip(files) {            // files: [{name, data: string}]，不壓縮（STORE）
  const enc = new TextEncoder(), parts = [], cen = []; let off = 0;
  for (const f of files) {
    const name = enc.encode(f.name), data = enc.encode(f.data), crc = crc32(data);
    const h = new DataView(new ArrayBuffer(30));
    h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0x0800, true); h.setUint16(8, 0, true);
    h.setUint32(14, crc, true); h.setUint32(18, data.length, true); h.setUint32(22, data.length, true); h.setUint16(26, name.length, true);
    parts.push(new Uint8Array(h.buffer), name, data);
    const c = new DataView(new ArrayBuffer(46));
    c.setUint32(0, 0x02014b50, true); c.setUint16(4, 20, true); c.setUint16(6, 20, true); c.setUint16(8, 0x0800, true);
    c.setUint32(16, crc, true); c.setUint32(20, data.length, true); c.setUint32(24, data.length, true); c.setUint16(28, name.length, true); c.setUint32(42, off, true);
    cen.push(new Uint8Array(c.buffer), name);
    off += 30 + name.length + data.length;
  }
  const cenSize = cen.reduce((a, b) => a + b.length, 0), e = new DataView(new ArrayBuffer(22));
  e.setUint32(0, 0x06054b50, true); e.setUint16(8, files.length, true); e.setUint16(10, files.length, true); e.setUint32(12, cenSize, true); e.setUint32(16, off, true);
  return new Blob([...parts, ...cen, new Uint8Array(e.buffer)], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}
async function unzip(buf) {      // 回傳 { 檔名: 文字 }
  const u8 = new Uint8Array(buf), dv = new DataView(buf); let eo = -1;
  for (let i = u8.length - 22; i >= Math.max(0, u8.length - 66000); i--) if (dv.getUint32(i, true) === 0x06054b50) { eo = i; break }
  if (eo < 0) throw new Error('notzip');
  const n = dv.getUint16(eo + 10, true); let p = dv.getUint32(eo + 16, true); const out = {}, dec = new TextDecoder();
  for (let i = 0; i < n; i++) {
    const method = dv.getUint16(p + 10, true), csize = dv.getUint32(p + 20, true), nl = dv.getUint16(p + 28, true), el = dv.getUint16(p + 30, true), cl = dv.getUint16(p + 32, true), lo = dv.getUint32(p + 42, true);
    const name = dec.decode(u8.subarray(p + 46, p + 46 + nl)); p += 46 + nl + el + cl;
    if (!/\.(xml|rels)$/.test(name)) continue;
    const start = lo + 30 + dv.getUint16(lo + 26, true) + dv.getUint16(lo + 28, true), raw = u8.subarray(start, start + csize);
    let data = raw;
    if (method === 8) data = new Uint8Array(await new Response(new Blob([raw]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).arrayBuffer());
    else if (method !== 0) continue;
    out[name] = dec.decode(data);
  }
  return out;
}

/* ===== 寫 ===== */
const xe = s => String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
export const colName = i => { let s = ''; i++; while (i) { const r = (i - 1) % 26; s = String.fromCharCode(65 + r) + s; i = Math.floor((i - 1) / 26) } return s };
// sheet: { name, cols:[寬], rows:{列號:高}, cells:{ 'A1': {v, f, s:{fill, fmt, bold, color, align, wrap, border, sz}} }, merges:['A1:Q1'], landscape }
// 選用：nofit:true（不縮成一頁）、colBreaks:[9,18]（在第幾欄後分頁）、freeze:'E7'（凍結窗格）、filter:'A6:AF30'（篩選）、paper:8（A3；預設 9＝A4）、tall:true（寬度一頁、高度不限）、titles:'$1:$6'（每頁重複的列）
// sheet 可以是一張，或好幾張的陣列（例如四間公托各一張）
export function writeXlsx(sheetOrList) {
  const list = Array.isArray(sheetOrList) ? sheetOrList : [sheetOrList];
  const fonts = [], fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>'], xfs = [], fmts = [], keyOf = {};
  const fontId = (bold, color, sz) => { const k = `<font>${bold ? '<b/>' : ''}<sz val="${sz || 12}"/>${color ? `<color rgb="FF${color}"/>` : ''}<name val="標楷體"/><family val="3"/><charset val="136"/></font>`; let i = fonts.indexOf(k); if (i < 0) { fonts.push(k); i = fonts.length - 1 } return i };
  fontId(false, '');
  const fillId = c => { if (!c) return 0; const k = `<fill><patternFill patternType="solid"><fgColor rgb="FF${c}"/><bgColor indexed="64"/></patternFill></fill>`; let i = fills.indexOf(k); if (i < 0) { fills.push(k); i = fills.length - 1 } return i };
  const fmtId = f => { if (!f) return 0; if (f === '0%') return 9; let i = fmts.indexOf(f); if (i < 0) { fmts.push(f); i = fmts.length - 1 } return 164 + i };
  const xf = s => {
    s = s || {}; const k = JSON.stringify([s.fill, s.fmt, s.bold, s.color, s.align, s.wrap, s.border, s.sz]);
    if (keyOf[k] != null) return keyOf[k];
    const a = `<alignment horizontal="${s.align || 'center'}" vertical="center"${s.wrap ? ' wrapText="1"' : ''}/>`;
    xfs.push(`<xf numFmtId="${fmtId(s.fmt)}" fontId="${fontId(s.bold, s.color, s.sz)}" fillId="${fillId(s.fill)}" borderId="${s.border === false ? 0 : 1}" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">${a}</xf>`);
    return keyOf[k] = xfs.length - 1;
  };
  xf({ border: false });          // 第 0 個：沒有框線的預設
  const sheetXml = sheet => {
  const byRow = {};
  for (const [ref, c] of Object.entries(sheet.cells)) { const m = /^([A-Z]+)(\d+)$/.exec(ref); (byRow[+m[2]] ||= []).push([m[1], c, ref]) }
  const colIdx = l => [...l].reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0);
  let rowsXml = '';
  for (const r of Object.keys({ ...byRow, ...(sheet.rows || {}) }).map(Number).sort((a, b) => a - b)) {
    const cs = (byRow[r] || []).sort((a, b) => colIdx(a[0]) - colIdx(b[0]));
    const ht = (sheet.rows || {})[r];
    rowsXml += `<row r="${r}"${ht ? ` ht="${ht}" customHeight="1"` : ''}>` + cs.map(([, c, ref]) => {
      const s = xf(c.s);
      if (c.f) return `<c r="${ref}" s="${s}"><f>${xe(c.f)}</f>${typeof c.v === 'number' ? `<v>${c.v}</v>` : ''}</c>`;
      if (typeof c.v === 'number') return `<c r="${ref}" s="${s}"><v>${c.v}</v></c>`;
      if (c.v == null || c.v === '') return `<c r="${ref}" s="${s}"/>`;
      return `<c r="${ref}" s="${s}" t="inlineStr"><is><t xml:space="preserve">${xe(c.v)}</t></is></c>`;
    }).join('') + '</row>';
  }
  const cols = (sheet.cols || []).map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('');
  const ws = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetPr>${sheet.nofit ? '' : '<pageSetUpPr fitToPage="1"/>'}</sheetPr>${sheet.freeze ? (() => { const m = /^([A-Z]+)(\d+)$/.exec(sheet.freeze), xs = colIdx(m[1]) - 1, ys = +m[2] - 1; return `<sheetViews><sheetView workbookViewId="0"><pane${xs ? ` xSplit="${xs}"` : ''}${ys ? ` ySplit="${ys}"` : ''} topLeftCell="${sheet.freeze}" activePane="${xs && ys ? 'bottomRight' : xs ? 'topRight' : 'bottomLeft'}" state="frozen"/></sheetView></sheetViews>` })() : ''}<sheetFormatPr defaultRowHeight="16.5"/>${cols ? `<cols>${cols}</cols>` : ''}<sheetData>${rowsXml}</sheetData>${sheet.filter ? `<autoFilter ref="${sheet.filter}"/>` : ''}${(sheet.merges || []).length ? `<mergeCells count="${sheet.merges.length}">${sheet.merges.map(m => `<mergeCell ref="${m}"/>`).join('')}</mergeCells>` : ''}<printOptions horizontalCentered="1"/><pageMargins left="0.3" right="0.3" top="0.4" bottom="0.4" header="0.2" footer="0.2"/><pageSetup paperSize="${sheet.paper || 9}" orientation="${sheet.landscape ? 'landscape' : 'portrait'}" ${sheet.nofit ? '' : `fitToWidth="1" fitToHeight="${sheet.tall ? 0 : 1}"`}/>${(sheet.colBreaks || []).length ? `<colBreaks count="${sheet.colBreaks.length}" manualBreakCount="${sheet.colBreaks.length}">${sheet.colBreaks.map(c => `<brk id="${c}" max="1048575" man="1"/>`).join('')}</colBreaks>` : ''}</worksheet>`;
  return ws;
  };
  const wss = list.map(sheetXml);
  const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${fmts.length ? `<numFmts count="${fmts.length}">${fmts.map((f, i) => `<numFmt numFmtId="${164 + i}" formatCode="${xe(f)}"/>`).join('')}</numFmts>` : ''}<fonts count="${fonts.length}">${fonts.join('')}</fonts><fills count="${fills.length}">${fills.join('')}</fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color auto="1"/></left><right style="thin"><color auto="1"/></right><top style="thin"><color auto="1"/></top><bottom style="thin"><color auto="1"/></bottom><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${xfs.length}">${xfs.join('')}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;
  return zip([
    { name: '[Content_Types].xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>${wss.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>` },
    { name: '_rels/.rels', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>' },
    { name: 'xl/workbook.xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>${list.map((sh, i) => `<sheet name="${xe(sh.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets>${(() => { const dn = list.flatMap((sh, i) => [sh.filter ? `<definedName name="_xlnm._FilterDatabase" localSheetId="${i}" hidden="1">'${xe(sh.name)}'!${sh.filter.replace(/([A-Z]+)(\d+)/g, '$$$1$$$2')}</definedName>` : '', sh.titles ? `<definedName name="_xlnm.Print_Titles" localSheetId="${i}">'${xe(sh.name)}'!${sh.titles}</definedName>` : '']).join(''); return dn ? `<definedNames>${dn}</definedNames>` : '' })()}<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>` },
    { name: 'xl/_rels/workbook.xml.rels', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${wss.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')}<Relationship Id="rId${wss.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>` },
    { name: 'xl/styles.xml', data: styles },
    ...wss.map((ws, i) => ({ name: `xl/worksheets/sheet${i + 1}.xml`, data: ws })),
  ]);
}

/* ===== Word（.docx）：標題＋三欄表格＋表格下方小字（成果報告用收支表） ===== */
// o: { title, head:[3], widths:[3]（twips）, rows:[{group, first, label, value, sum}], notes:[] }
// 或 { parts:[{ title, head:[2], rows:[[名稱, 金額]] }] }：期間的收入、經費支出兩張表
export function writeDocx(o) {
  const run = (t, sz, b) => `<w:r><w:rPr><w:rFonts w:ascii="標楷體" w:hAnsi="標楷體" w:eastAsia="標楷體" w:cs="標楷體" w:hint="eastAsia"/>${b ? '<w:b/>' : ''}<w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/></w:rPr><w:t xml:space="preserve">${xe(t)}</w:t></w:r>`;
  const par = (t, sz, al, b, sp = '') => `<w:p><w:pPr><w:spacing w:before="0" w:after="0" ${sp}/><w:jc w:val="${al}"/></w:pPr>${t == null ? '' : run(t, sz, b)}</w:p>`;
  const cell = (i, t, al, { b, fill, merge } = {}) => `<w:tc><w:tcPr><w:tcW w:w="${o.widths[i]}" w:type="dxa"/>${merge ? `<w:vMerge${merge === 1 ? ' w:val="restart"' : ''}/>` : ''}${fill ? '<w:shd w:val="clear" w:color="auto" w:fill="F2F2F2"/>' : ''}<w:vAlign w:val="center"/></w:tcPr>${par(t, 24, al, b)}</w:tc>`;
  const tr = c => `<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="440" w:hRule="atLeast"/></w:trPr>${c}</w:tr>`, bd = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(k => `<w:${k} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`).join('');
  const W2 = [4800, 4272], cell2 = (i, t, al) => `<w:tc><w:tcPr><w:tcW w:w="${W2[i]}" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>${par(t, 28, al)}</w:tc>`;
  const tbl = (ws, rows) => `<w:tbl><w:tblPr><w:tblW w:w="${ws.reduce((a, b) => a + b, 0)}" w:type="dxa"/><w:jc w:val="center"/><w:tblBorders>${bd}</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="180" w:type="dxa"/><w:right w:w="180" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>${ws.map(w => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>${rows}</w:tbl>`;
  const body = o.parts ? o.parts.map((p, i) => par(p.title, 32, 'left').replace('w:before="0" w:after="0"', `w:before="${i ? 480 : 0}" w:after="160"`)
      + tbl(W2, (p.head ? tr(p.head.map((h, k) => cell2(k, h, 'center')).join('')) : '') + p.rows.map(r => tr(cell2(0, r[0], 'center') + cell2(1, r[1], 'right'))).join(''))).join('') + par(null, 20, 'left')
    : par(o.title, 32, 'center', true).replace('w:after="0"', 'w:after="120"')
    + `<w:tbl><w:tblPr><w:tblW w:w="${o.widths.reduce((a, b) => a + b, 0)}" w:type="dxa"/><w:jc w:val="center"/><w:tblBorders>${bd}</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="120" w:type="dxa"/><w:right w:w="120" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>${o.widths.map(w => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>`
    + tr(o.head.map((h, i) => cell(i, h, 'center', { b: 1, fill: 1 })).join(''))
    + o.rows.map(r => tr(cell(0, r.first ? r.group : null, 'center', { merge: r.first ? 1 : 2 }) + cell(1, r.label, 'left', { b: r.sum, fill: r.sum }) + cell(2, r.value, 'right', { b: r.sum, fill: r.sum }))).join('') + '</w:tbl>'
    + o.notes.map((n, i) => par(n, 20, 'left', false).replace('w:before="0"', `w:before="${i ? 0 : 80}"`)).join('');
  return new Blob([zip([
    { name: '[Content_Types].xml', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>' },
    { name: '_rels/.rels', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>' },
    { name: 'word/document.xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1417" w:bottom="1134" w:left="1417" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>` },
  ])], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
}

/* ===== 讀 ===== */
export async function readXlsx(buf, prefer) {
  const z = await unzip(buf), P = new DOMParser();
  const doc = n => z[n] ? P.parseFromString(z[n], 'application/xml') : null;
  const wb = doc('xl/workbook.xml'); if (!wb) throw new Error('notxlsx');
  const rels = doc('xl/_rels/workbook.xml.rels'), relMap = {};
  for (const r of rels.getElementsByTagName('Relationship')) relMap[r.getAttribute('Id')] = r.getAttribute('Target');
  const sheets = [...wb.getElementsByTagName('sheet')].map(s => ({ name: s.getAttribute('name'), rid: s.getAttribute('r:id') || s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id') }));
  const pick = sheets.find(s => s.name === prefer) || sheets[0];
  let target = relMap[pick.rid] || ''; target = target.startsWith('/') ? target.slice(1) : 'xl/' + target.replace(/^\.\//, '');
  const ss = doc('xl/sharedStrings.xml'), strs = ss ? [...ss.getElementsByTagName('si')].map(si => [...si.getElementsByTagName('t')].map(t => t.textContent).join('')) : [];
  const sh = doc(target), cells = {};
  for (const c of sh.getElementsByTagName('c')) {
    const t = c.getAttribute('t'), vEl = c.getElementsByTagName('v')[0], v = vEl ? vEl.textContent : null;
    let val = null;
    if (t === 's') val = v == null ? null : strs[+v];
    else if (t === 'inlineStr') val = [...c.getElementsByTagName('t')].map(x => x.textContent).join('');
    else if (t === 'str' || t === 'e') val = v;
    else if (t === 'b') val = v === '1';
    else if (v != null && v !== '') val = Number(v);
    if (val !== null && val !== '') cells[c.getAttribute('r')] = val;
  }
  return { sheet: pick.name, sheets: sheets.map(s => s.name), cells };
}
