// Skriver och läser enkla Excel-filer (.xlsx) direkt i telefonen, utan hjälpbibliotek.
// En xlsx-fil är en zip med några xml-filer i. När appen skriver packas de utan komprimering.
// Den här filen behöver du normalt inte ändra. Vad som står på bladen bestäms i sheets.js.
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
      const n = utf8(name), data = typeof text === "string" ? utf8(text) : text;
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

  // ---------- Skriva ----------
  const letter = i => (i >= 26 ? String.fromCharCode(64 + Math.floor(i / 26)) : "") + String.fromCharCode(65 + i % 26);   // 0 är A
  const day = iso => Date.parse(iso + "T00:00:00Z") / 864e5 + 25569;    // Excels datumnummer

  // Ett blad som fylls cell för cell. Kolumner räknas från 0 (A), rader från 1 som i Excel.
  // Stil: { b: fet, size, color, fill, format, h: justering i sidled, v: i höjdled, wrap, top, bottom: tunn linje }
  function sheet(name, widths) {
    const rows = new Map();
    const s = {
      name, widths, rows, merges: [], heights: {}, freeze: 0, print: null, repeat: null,
      image: null,                                   // { bytes, type: "png" eller "jpeg", width, height } i bildpunkter
      // value: text, tal, "" för en tom cell med stil, eller { f: formel, v: uträknat värde }
      set(col, row, value, style = {}) {
        if (!rows.has(row)) rows.set(row, new Map());
        rows.get(row).set(col, [value, style]);
        return s;
      }
    };
    return s;
  }

  // Samlar stilarna från alla blad i en gemensam lista, som Excel vill ha dem.
  function styleBook() {
    const list = first => { const items = [first]; return { items, add: x => { let i = items.indexOf(x); if (i < 0) i = items.push(x) - 1; return i; } }; };
    const fonts = list('<font><sz val="11"/><name val="Calibri"/></font>');
    const fills = list('<fill><patternFill patternType="none"/></fill>'); fills.add('<fill><patternFill patternType="gray125"/></fill>');
    const borders = list("<border><left/><right/><top/><bottom/><diagonal/></border>");
    const formats = list("General");
    const xfs = list('<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>');
    const line = (side, on) => on ? `<${side} style="thin"><color auto="1"/></${side}>` : `<${side}/>`;
    return {
      add(s) {
        const font = fonts.add(`<font>${s.b ? "<b/>" : ""}<sz val="${s.size || 11}"/>${s.color ? `<color rgb="FF${s.color}"/>` : ""}<name val="Calibri"/></font>`);
        const fill = s.fill ? fills.add(`<fill><patternFill patternType="solid"><fgColor rgb="FF${s.fill}"/><bgColor indexed="64"/></patternFill></fill>`) : 0;
        const border = borders.add(`<border><left/><right/>${line("top", s.top)}${line("bottom", s.bottom)}<diagonal/></border>`);
        const format = s.format ? 163 + formats.add(s.format) : 0;
        const align = s.h || s.v || s.wrap ? `<alignment${s.h ? ` horizontal="${s.h}"` : ""}${s.v ? ` vertical="${s.v}"` : ""}${s.wrap ? ' wrapText="1"' : ""}/>` : "";
        return xfs.add(`<xf numFmtId="${format}" fontId="${font}" fillId="${fill}" borderId="${border}" xfId="0"${format ? ' applyNumberFormat="1"' : ""}${font ? ' applyFont="1"' : ""}${fill ? ' applyFill="1"' : ""}${border ? ' applyBorder="1"' : ""}${align ? ` applyAlignment="1">${align}</xf>` : "/>"}`);
      },
      xml() {
        const own = formats.items.slice(1).map((f, i) => `<numFmt numFmtId="${164 + i}" formatCode="${xml(f)}"/>`);
        const group = (tag, l) => `<${tag} count="${l.items.length}">${l.items.join("")}</${tag}>`;
        return `${HEAD}<styleSheet xmlns="${MAIN}">${own.length ? `<numFmts count="${own.length}">${own.join("")}</numFmts>` : ""}${group("fonts", fonts)}${group("fills", fills)}${group("borders", borders)}<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>${group("cellXfs", xfs)}<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;
      }
    };
  }

  function cell(ref, value, s) {
    const open = `<c r="${ref}"${s ? ` s="${s}"` : ""}`;
    if (value === "") return s ? open + "/>" : "";
    if (typeof value === "number") return `${open}><v>${value}</v></c>`;
    // Uträknat värde skrivs med, så att siffrorna syns även i förhandsvisningen på telefonen.
    if (typeof value === "object") return `${open}${typeof value.v === "string" ? ' t="str"' : ""}><f>${xml(value.f)}</f><v>${xml(value.v)}</v></c>`;
    return `${open} t="inlineStr"><is><t xml:space="preserve">${xml(value)}</t></is></c>`;
  }
  // Bilden läggs överst till höger, i linje med sista kolumnens högerkant.
  function drawingXml(s) {
    const { width, height } = s.image, emu = px => Math.round(px * 9525);
    const pixels = s.widths.map(w => Math.trunc(w * 7));
    let left = Math.max(0, pixels.reduce((a, b) => a + b) - width - 2), col = 0;
    while (left >= pixels[col]) left -= pixels[col++];
    const DRAW = "http://schemas.openxmlformats.org/drawingml/2006";
    return `${HEAD}<xdr:wsDr xmlns:xdr="${DRAW}/spreadsheetDrawing" xmlns:a="${DRAW}/main"><xdr:oneCellAnchor><xdr:from><xdr:col>${col}</xdr:col><xdr:colOff>${emu(left)}</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="${emu(width)}" cy="${emu(height)}"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Logga" descr="Logga"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:r="${REL}" r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(width)}" cy="${emu(height)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>`;
  }
  function sheetXml(s, first, styles) {
    const sorted = map => [...map].sort((a, b) => a[0] - b[0]);
    const cols = s.widths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join("");
    const rows = sorted(s.rows).map(([n, cells]) => `<row r="${n}"${s.heights[n] ? ` ht="${s.heights[n]}"` : ""}>${sorted(cells).map(([c, [value, style]]) => cell(letter(c) + n, value, styles.add(style))).join("")}</row>`).join("");
    const pane = s.freeze ? `<pane ySplit="${s.freeze}" topLeftCell="A${s.freeze + 1}" activePane="bottomLeft" state="frozen"/>` : "";
    return `${HEAD}<worksheet xmlns="${MAIN}"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView${first ? ' tabSelected="1"' : ""} workbookViewId="0">${pane}</sheetView></sheetViews><cols>${cols}</cols><sheetData>${rows}</sheetData>${s.merges.length ? `<mergeCells count="${s.merges.length}">${s.merges.map(m => `<mergeCell ref="${m}"/>`).join("")}</mergeCells>` : ""}<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="portrait" fitToHeight="0"/>${s.image ? `<drawing xmlns:r="${REL}" r:id="rId1"/>` : ""}</worksheet>`;
  }

  // Bladnamn i Excel: högst 31 tecken, vissa tecken är förbjudna och två blad får inte heta lika.
  function sheetName(name, ending, taken) {
    const clean = name.replace(/[\u0000-\u001f:\\\/?*\[\]]/g, " ").replace(/\s+/g, " ").replace(/^['\s]+|['\s]+$/g, "") || "Kund";
    for (let n = 1; ; n++) {
      const tail = (n > 1 ? " " + n : "") + ending;
      const full = clean.slice(0, 31 - tail.length).trim() + tail;
      if (!taken.some(t => t.toLowerCase() === full.toLowerCase())) return full;
    }
  }

  // info: { title, keywords } sparas som filens egenskaper, tillsammans med när den skapades.
  // Excel behåller dem när filen sparas om, så Återställ kan se vilken export som är nyast.
  function make(sheets, info) {
    const styles = styleBook();
    const pages = sheets.map((s, i) => [`xl/worksheets/sheet${i + 1}.xml`, sheetXml(s, i === 0, styles)]);
    // Samma bild på flera blad sparas bara en gång i filen.
    const images = [...new Set(sheets.map(s => s.image?.bytes).filter(Boolean))], pictures = [], extra = [];
    const relation = (type, target) => `${HEAD}<Relationships xmlns="${PACK}/relationships"><Relationship Id="rId1" Type="${REL}/${type}" Target="${target}"/></Relationships>`;
    const imageName = s => `image${images.indexOf(s.image.bytes) + 1}.${s.image.type}`;
    sheets.forEach((s, i) => {
      if (!s.image) return;
      const path = `xl/media/${imageName(s)}`;
      if (!pictures.some(([p]) => p === path)) pictures.push([path, s.image.bytes]);
      extra.push(
        [`xl/worksheets/_rels/sheet${i + 1}.xml.rels`, relation("drawing", `../drawings/drawing${i + 1}.xml`)],
        [`xl/drawings/drawing${i + 1}.xml`, drawingXml(s)],
        [`xl/drawings/_rels/drawing${i + 1}.xml.rels`, relation("image", `../media/${imageName(s)}`)]);
    });
    const drawings = extra.map(([path]) => path).filter(path => /drawing\d+\.xml$/.test(path));
    const quoted = s => "'" + s.name.replace(/'/g, "''") + "'!";
    const names = sheets.flatMap((s, i) => [
      s.print && `<definedName name="_xlnm.Print_Area" localSheetId="${i}">${xml(quoted(s) + s.print)}</definedName>`,
      s.repeat && `<definedName name="_xlnm.Print_Titles" localSheetId="${i}">${xml(quoted(s) + s.repeat)}</definedName>`
    ]).filter(Boolean).join("");
    const parts = zip([
      ["[Content_Types].xml", `${HEAD}<Types xmlns="${PACK}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${images.length ? '<Default Extension="png" ContentType="image/png"/><Default Extension="jpeg" ContentType="image/jpeg"/>' : ""}<Override PartName="/xl/workbook.xml" ContentType="${TYPE}.sheet.main+xml"/>${pages.map(([path]) => `<Override PartName="/${path}" ContentType="${TYPE}.worksheet+xml"/>`).join("")}${drawings.map(path => `<Override PartName="/${path}" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`).join("")}<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/xl/styles.xml" ContentType="${TYPE}.styles+xml"/></Types>`],
      ["_rels/.rels", `${HEAD}<Relationships xmlns="${PACK}/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="${PACK}/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>`],
      ["docProps/core.xml", `${HEAD}<cp:coreProperties xmlns:cp="${PACK}/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>${xml(info.title)}</dc:title><dc:creator>${CREATOR}</dc:creator><cp:keywords>${xml(info.keywords)}</cp:keywords><dcterms:created xsi:type="dcterms:W3CDTF">${new Date().toISOString().slice(0, 19)}Z</dcterms:created></cp:coreProperties>`],
      ["xl/workbook.xml", `${HEAD}<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets>${sheets.map((s, i) => `<sheet name="${xml(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join("")}</sheets>${names ? `<definedNames>${names}</definedNames>` : ""}<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>`],
      ["xl/_rels/workbook.xml.rels", `${HEAD}<Relationships xmlns="${PACK}/relationships">${sheets.map((s, i) => `<Relationship Id="rId${i + 1}" Type="${REL}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join("")}<Relationship Id="rId${sheets.length + 1}" Type="${REL}/styles" Target="styles.xml"/></Relationships>`],
      ["xl/styles.xml", styles.xml()],
      ...pages, ...extra, ...pictures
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
  return { make, read, sheet, sheetName, letter, day };
})();
