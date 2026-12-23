// Gör en enkel Excel-fil (.xlsx) direkt i telefonen, utan hjälpbibliotek.
// En xlsx-fil är en zip med några xml-filer i. Här packas de utan komprimering.
"use strict";
const Excel = (() => {
  const utf8 = s => new TextEncoder().encode(s);
  const xml = s => String(s)
    .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, "")
    .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const PACK = "http://schemas.openxmlformats.org/package/2006";
  const TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml";

  const crcTable = Array.from({ length: 256 }, (_, n) => {
    for (let k = 0; k < 8; k++) n = n & 1 ? 0xedb88320 ^ (n >>> 1) : n >>> 1;
    return n >>> 0;
  });
  function crc(bytes) {
    let c = 0xffffffff;
    for (const b of bytes) c = crcTable[(c ^ b) & 255] ^ (c >>> 8);
    return (c ^ 0xffffffff) >>> 0;
  }
  function zip(files) {
    const parts = [], index = [];
    let offset = 0;
    for (const [name, text] of files) {
      const n = utf8(name), data = utf8(text);
      const info = new DataView(new ArrayBuffer(26));      // samma fält i båda huvudena
      info.setUint16(0, 20, true);                         // version
      info.setUint16(6, 0, true); info.setUint16(8, 0x21, true);   // tid och datum: 1980-01-01
      info.setUint32(10, crc(data), true);
      info.setUint32(14, data.length, true); info.setUint32(18, data.length, true);
      info.setUint16(22, n.length, true);
      const common = new Uint8Array(info.buffer);
      parts.push(new Uint8Array([0x50, 0x4b, 3, 4]), common, n, data);
      const tail = new DataView(new ArrayBuffer(14));
      tail.setUint32(10, offset, true);
      index.push(new Uint8Array([0x50, 0x4b, 1, 2, 20, 0]), common, new Uint8Array(tail.buffer), n);
      offset += 30 + n.length + data.length;
    }
    const size = index.reduce((s, p) => s + p.length, 0);
    const end = new DataView(new ArrayBuffer(22));
    end.setUint32(0, 0x06054b50, true);
    end.setUint16(8, files.length, true); end.setUint16(10, files.length, true);
    end.setUint32(12, size, true); end.setUint32(16, offset, true);
    return [...parts, ...index, new Uint8Array(end.buffer)];
  }

  // rows: [[datum "2026-12-23", projekt, timmar, km, kommentar], ...]
  function make(rows) {
    const text = (ref, v, style) => v === "" ? "" : `<c r="${ref}" t="inlineStr"${style ? ` s="${style}"` : ""}><is><t xml:space="preserve">${xml(v)}</t></is></c>`;
    const number = (ref, v, style) => v === "" ? "" : `<c r="${ref}"${style ? ` s="${style}"` : ""}><v>${v}</v></c>`;
    const day = iso => Date.parse(iso + "T00:00:00Z") / 864e5 + 25569;    // Excels datumnummer
    const lines = rows.map(([date, project, hours, km, comment], i) => {
      const n = i + 2;
      return `<row r="${n}">` + number("A" + n, day(date), 2) + text("B" + n, project) + number("C" + n, hours) + number("D" + n, km) + text("E" + n, comment) + "</row>";
    });
    const head = ["Datum", "Projekt", "Timmar", "Km", "Kommentar"].map((h, i) => text("ABCDE"[i] + 1, h, 1)).join("");
    const cols = [13, 28, 10, 10, 60].map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join("");
    const parts = zip([
      ["[Content_Types].xml", `${HEAD}<Types xmlns="${PACK}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${TYPE}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${TYPE}.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="${TYPE}.styles+xml"/></Types>`],
      ["_rels/.rels", `${HEAD}<Relationships xmlns="${PACK}/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
      ["xl/workbook.xml", `${HEAD}<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets><sheet name="Tid" sheetId="1" r:id="rId1"/></sheets></workbook>`],
      ["xl/_rels/workbook.xml.rels", `${HEAD}<Relationships xmlns="${PACK}/relationships"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${REL}/styles" Target="styles.xml"/></Relationships>`],
      ["xl/styles.xml", `${HEAD}<styleSheet xmlns="${MAIN}"><numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy\\-mm\\-dd"/></numFmts><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`],
      ["xl/worksheets/sheet1.xml", `${HEAD}<worksheet xmlns="${MAIN}"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>${cols}</cols><sheetData><row r="1">${head}</row>${lines.join("")}</sheetData></worksheet>`]
    ]);
    return new Blob(parts, { type: TYPE + ".sheet" });
  }
  return { make };
})();
