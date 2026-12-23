/* 견적을 엑셀(.xlsx) 파일로 만듭니다. 외부 라이브러리 없이 필요한 파일을 묶습니다. */
function makeXlsx({head, body, total}, n) {
  const esc = v => String(v).replace(/[&<>"]/g, c => ({'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;'}[c]));
  const text = (ref, v, s) => `<c r="${ref}" s="${s}" t="inlineStr"><is><t>${esc(v)}</t></is></c>`;
  const num = (ref, v, s, f) => `<c r="${ref}" s="${s}">${f ? `<f>${f}</f>` : ''}<v>${v}</v></c>`;
  const blank = (ref, s) => `<c r="${ref}" s="${s}"/>`;
  const L = 'ABCDEF', last = body.length + 3;
  const row = (i, cells, h) => `<row r="${i}" ht="${h}" customHeight="1">${cells}</row>`;
  // 서식: 1 제목, 2 머리글, 3 글자, 4 가운데, 5 숫자, 6 합계 글자, 7 합계 숫자
  const data = [
    row(1, text('A1', `학생 책쓰기 견적 (참여 학생 ${n}명)`, 1) + [...'BCDEF'].map(c => blank(c + 1, 1)).join(''), 30),
    row(2, head.map((v, k) => text(L[k] + 2, v, 2)).join(''), 24),
    ...body.map((x, k) => {
      const i = k + 3;
      return row(i, text('A' + i, x[0], 3) + text('B' + i, x[1], 3) + num('C' + i, x[2], 5) + text('D' + i, x[3], 4) + num('E' + i, x[4], 5) + num('F' + i, x[5], 5, `C${i}*E${i}`), 24);
    }),
    row(last, text('A' + last, '합계 (부가세 포함)', 6) + [...'BCDE'].map(c => blank(c + last, 6)).join('') + num('F' + last, total, 7, `SUM(F3:F${last - 1})`), 26),
  ].join('');
  const X = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n', M = 'http://schemas.openxmlformats.org/', S = M + 'spreadsheetml/2006/main', R = M + 'officeDocument/2006/relationships', P = M + 'package/2006/';
  const side = t => `<${t} style="thin"><color auto="1"/></${t}>`;
  const xf = (font, fill, fmt, h) => `<xf numFmtId="${fmt}" fontId="${font}" fillId="${fill}" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="${h}" vertical="center"/></xf>`;
  return zip({
    '[Content_Types].xml': `${X}<Types xmlns="${P}content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`,
    '_rels/.rels': `${X}<Relationships xmlns="${P}relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml': `${X}<workbook xmlns="${S}" xmlns:r="${R}"><sheets><sheet name="견적" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': `${X}<Relationships xmlns="${P}relationships"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${R}/styles" Target="styles.xml"/></Relationships>`,
    'xl/styles.xml': `${X}<styleSheet xmlns="${S}"><fonts count="3"><font><sz val="11"/><name val="맑은 고딕"/></font><font><b/><sz val="14"/><name val="맑은 고딕"/></font><font><b/><sz val="11"/><name val="맑은 고딕"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFE6F1CB"/></patternFill></fill></fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border>${['left', 'right', 'top', 'bottom'].map(side).join('')}<diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="8"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>${xf(1, 0, 0, 'center')}${xf(2, 2, 0, 'center')}${xf(0, 0, 0, 'left')}${xf(0, 0, 0, 'center')}${xf(0, 0, 3, 'right')}${xf(2, 2, 0, 'center')}${xf(2, 2, 3, 'right')}</cellXfs></styleSheet>`,
    'xl/worksheets/sheet1.xml': `${X}<worksheet xmlns="${S}"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><cols><col min="1" max="1" width="22" customWidth="1"/><col min="2" max="2" width="56" customWidth="1"/><col min="3" max="4" width="8" customWidth="1"/><col min="5" max="6" width="15" customWidth="1"/></cols><sheetData>${data}</sheetData><mergeCells count="2"><mergeCell ref="A1:F1"/><mergeCell ref="A${last}:E${last}"/></mergeCells><pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/></worksheet>`,
  });
}

/* 압축하지 않는 zip 묶음 */
function zip(files) {
  const T = Array.from({length: 256}, (_, i) => { for (let k = 0; k < 8; k++) i = i & 1 ? i >>> 1 ^ 0xEDB88320 : i >>> 1; return i >>> 0; });
  const crc = b => { let c = -1; for (const x of b) c = c >>> 8 ^ T[(c ^ x) & 255]; return (c ^ -1) >>> 0; };
  const le = (...a) => new Uint8Array(a.flatMap(([v, n]) => Array.from({length: n}, (_, i) => v >>> 8 * i & 255)));
  const enc = new TextEncoder(), out = [], dir = [];
  let at = 0, size = 0;
  for (const [name, str] of Object.entries(files)) {
    const f = enc.encode(name), d = enc.encode(str);
    const info = [[20, 2], [0x800, 2], [0, 2], [0, 2], [33, 2], [crc(d), 4], [d.length, 4], [d.length, 4], [f.length, 2], [0, 2]];
    const h = le([0x04034b50, 4], ...info);
    const c = le([0x02014b50, 4], [20, 2], ...info, [0, 2], [0, 2], [0, 2], [0, 4], [at, 4]);
    out.push(h, f, d); dir.push(c, f);
    at += h.length + f.length + d.length; size += c.length + f.length;
  }
  const k = dir.length / 2;
  return new Blob([...out, ...dir, le([0x06054b50, 4], [0, 2], [0, 2], [k, 2], [k, 2], [size, 4], [at, 4], [0, 2])], {type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
}
