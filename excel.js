// Skriver och läser enkla Excel-filer (.xlsx) direkt i telefonen, utan hjälpbibliotek.
// En xlsx-fil är en zip med några xml-filer i. När appen skriver packas de utan komprimering.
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
  const CREATOR = "Tidrapport";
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

  // columns: [[rubrik, bredd], ...]   rows: [[värde, ...], ...]
  // Första kolumnen är datum ("2026-12-23"). Tal blir tal i Excel, allt annat blir text.
  // info: { title, keywords } sparas som filens egenskaper, tillsammans med när den skapades.
  // Excel behåller dem när filen sparas om, så Återställ kan se vilken export som är nyast.
  function make(columns, rows, info) {
    const letter = i => String.fromCharCode(65 + i);
    const text = (ref, v, style) => v === "" ? "" : `<c r="${ref}" t="inlineStr"${style ? ` s="${style}"` : ""}><is><t xml:space="preserve">${xml(v)}</t></is></c>`;
    const number = (ref, v, style) => `<c r="${ref}"${style ? ` s="${style}"` : ""}><v>${v}</v></c>`;
    const day = iso => Date.parse(iso + "T00:00:00Z") / 864e5 + 25569;    // Excels datumnummer
    const lines = rows.map((row, r) => `<row r="${r + 2}">` + row.map((v, i) => {
      const ref = letter(i) + (r + 2);
      return i === 0 ? number(ref, day(v), 2) : typeof v === "number" ? number(ref, v) : text(ref, v);
    }).join("") + "</row>");
    const head = columns.map(([name], i) => text(letter(i) + 1, name, 1)).join("");
    const cols = columns.map(([, width], i) => `<col min="${i + 1}" max="${i + 1}" width="${width}" customWidth="1"/>`).join("");
    const parts = zip([
      ["[Content_Types].xml", `${HEAD}<Types xmlns="${PACK}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${TYPE}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${TYPE}.worksheet+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/xl/styles.xml" ContentType="${TYPE}.styles+xml"/></Types>`],
      ["_rels/.rels", `${HEAD}<Relationships xmlns="${PACK}/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="${PACK}/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>`],
      ["docProps/core.xml", `${HEAD}<cp:coreProperties xmlns:cp="${PACK}/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>${xml(info.title)}</dc:title><dc:creator>${CREATOR}</dc:creator><cp:keywords>${xml(info.keywords)}</cp:keywords><dcterms:created xsi:type="dcterms:W3CDTF">${new Date().toISOString().slice(0, 19)}Z</dcterms:created></cp:coreProperties>`],
      ["xl/workbook.xml", `${HEAD}<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets><sheet name="Tid" sheetId="1" r:id="rId1"/></sheets></workbook>`],
      ["xl/_rels/workbook.xml.rels", `${HEAD}<Relationships xmlns="${PACK}/relationships"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${REL}/styles" Target="styles.xml"/></Relationships>`],
      ["xl/styles.xml", `${HEAD}<styleSheet xmlns="${MAIN}"><numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy\\-mm\\-dd"/></numFmts><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`],
      ["xl/worksheets/sheet1.xml", `${HEAD}<worksheet xmlns="${MAIN}"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>${cols}</cols><sheetData><row r="1">${head}</row>${lines.join("")}</sheetData></worksheet>`]
    ]);
    return new Blob(parts, { type: TYPE + ".sheet" });
  }

  // ---------- Läsa ----------
  async function unzip(buffer) {
    const v = new DataView(buffer), bytes = new Uint8Array(buffer);
    let end = buffer.byteLength - 22;
    while (end >= 0 && v.getUint32(end, true) !== 0x06054b50) end--;
    if (end < 0) throw new Error("Inte en xlsx-fil");
    const files = {};
    let at = v.getUint32(end + 16, true);
    for (let i = v.getUint16(end + 10, true); i > 0; i--) {
      const packed = v.getUint16(at + 10, true), size = v.getUint32(at + 20, true), start = v.getUint32(at + 42, true);
      const nameLength = v.getUint16(at + 28, true);
      const name = new TextDecoder().decode(bytes.subarray(at + 46, at + 46 + nameLength));
      files[name] = async () => {
        const from = start + 30 + v.getUint16(start + 26, true) + v.getUint16(start + 28, true);
        const part = new Blob([bytes.subarray(from, from + size)]);
        const text = await new Response(packed ? part.stream().pipeThrough(new DecompressionStream("deflate-raw")) : part).text();
        const doc = new DOMParser().parseFromString(text, "application/xml");
        if (doc.getElementsByTagName("parsererror").length) throw new Error("Trasig xml: " + name);
        return doc;
      };
      at += 46 + nameLength + v.getUint16(at + 30, true) + v.getUint16(at + 32, true);
    }
    return files;
  }
  const all = (node, tag) => [...node.getElementsByTagNameNS("*", tag)];
  // All text i en cell, även när Excel delat upp den i bitar. Uttalshjälp (rPh) räknas inte.
  const textOf = node => all(node, "t").filter(t => t.parentNode.localName !== "rPh").map(t => t.textContent).join("").replace(/\r\n?/g, "\n");

  // Ger bladets rader som listor med text och tal, samt filens egenskaper om appen har skapat den.
  async function read(file, sheetName) {
    const files = await unzip(await file.arrayBuffer());
    const book = await files["xl/workbook.xml"]();
    const sheet = all(book, "sheet").find(s => s.getAttribute("name") === sheetName);
    if (!sheet) throw new Error("Bladet saknas: " + sheetName);
    const link = [...sheet.attributes].find(a => a.localName === "id" && a.name !== "id").value;
    const target = all(await files["xl/_rels/workbook.xml.rels"](), "Relationship").find(r => r.getAttribute("Id") === link).getAttribute("Target");
    const doc = await files[target.startsWith("/") ? target.slice(1) : "xl/" + target]();
    const shared = files["xl/sharedStrings.xml"] ? all(await files["xl/sharedStrings.xml"](), "si").map(textOf) : [];
    const rows = all(doc, "row").map(row => {
      const cells = [];
      for (const c of all(row, "c")) {
        const ref = (c.getAttribute("r") || "").replace(/\d/g, ""), type = c.getAttribute("t");
        const i = ref ? [...ref].reduce((n, l) => n * 26 + l.charCodeAt(0) - 64, 0) - 1 : cells.length;
        const value = all(c, "v")[0]?.textContent ?? "";
        cells[i] = type === "inlineStr" ? textOf(c) : type === "s" ? shared[value] ?? "" : type === "e" ? "" : type === "str" || value === "" ? value : Number(value);
      }
      return Array.from(cells, x => x ?? "");
    });
    const core = files["docProps/core.xml"] && await files["docProps/core.xml"]();
    const prop = tag => core && all(core, tag)[0]?.textContent || "";
    const ours = prop("creator") === CREATOR;
    return { rows, title: ours ? prop("title") : "", keywords: ours ? prop("keywords") : "", created: ours ? Date.parse(prop("created")) || 0 : 0 };
  }
  return { make, read };
})();
