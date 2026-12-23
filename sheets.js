// Bladen i den exporterade Excel-filen: rådata, fakturaunderlag och dagböcker.
// Alla får månadens poster i datumordning: [{ date, project, hours, km, comment, details }]
//
// Här ändrar du vad som står i Excel-filen. Exempel finns i GUIDE.md.
//   raw()        fliken Tid
//   invoice()    fliken Fakturaunderlag
//   letterhead() dina uppgifter och loggan överst i dagboken
//   diaries()    resten av dagboken
//
// Så skrivs en cell: s.set(kolumn, rad, värde, utseende). Kolumn 0 är A, 1 är B och 2 är C. Rader börjar på 1.
// Utseende: { b: true } fet, size textstorlek, color textfärg, fill bakgrund, h: "center" eller "right",
// top och bottom linje, wrap radbryt, format till exempel "0.0#" för 7,5.
// En formel skrivs { f: formeln, v: det uträknade värdet }. Ändrar du den ena måste du ändra den andra.
"use strict";
const Sheets = (() => {
  const KM_PRICE = 7.5;              // förifyllt kilometerpris, ändras per rad i Excel
  const WEEKDAYS = ["Söndag", "Måndag", "Tisdag", "Onsdag", "Torsdag", "Fredag", "Lördag"];
  const MONTHS = ["Januari", "Februari", "Mars", "April", "Maj", "Juni", "Juli", "Augusti", "September", "Oktober", "November", "December"];
  // round: högst två decimaler. total: summan av timmar eller km. weekday: 0 är söndag och 6 är lördag.
  const round = n => Math.round(n * 100) / 100;
  const total = (list, key) => round(list.reduce((t, e) => t + (Number(e[key]) || 0), 0));
  const weekday = iso => new Date(iso + "T12:00:00").getDay();
  // Veckonummer enligt svensk standard (ISO): veckan hör till det år där dess torsdag ligger.
  function week(iso) {
    const d = new Date(iso + "T00:00:00Z");
    d.setUTCDate(d.getUTCDate() + 4 - (d.getUTCDay() || 7));
    return Math.ceil(((d - Date.UTC(d.getUTCFullYear(), 0, 1)) / 864e5 + 1) / 7);
  }
  // Grupperar i bokstavsordning, oberoende av stora och små bokstäver. Tomt namn hamnar sist.
  function group(list, nameOf) {
    const groups = new Map();
    for (const e of list) {
      const name = nameOf(e), key = name.toLowerCase();
      if (!groups.has(key)) groups.set(key, { name, list: [] });
      groups.get(key).list.push(e);
    }
    return [...groups.values()].sort((a, b) => !a.name - !b.name || a.name.localeCompare(b.name, "sv"));
  }

  // ---------- Rådata ----------
  // Faktureringsfilen och Återställ läser bladet Tid efter kolumnernas namn.
  // Byt inte namn på bladet eller kolumnerna, och lägg nya kolumner sist.
  function raw(entries, details) {
    const columns = [["Datum", 13], ["Projektnamn", 28], ["Timmar", 10], ["Km", 10], ["Kommentar", 60], ...details.map(([, label]) => [label, 24])];
    const s = Excel.sheet("Tid", columns.map(c => c[1]));
    s.freeze = 1;
    columns.forEach(([name], i) => s.set(i, 1, name, { b: true }));
    entries.forEach((e, r) => {
      s.set(0, r + 2, Excel.day(e.date), { format: "yyyy\\-mm\\-dd" });
      [e.project, e.hours, e.km, e.comment, ...details.map(([key, , type]) => type === "number" && e.details[key] ? Number(e.details[key]) : e.details[key])].forEach((v, i) => s.set(i + 1, r + 2, v));
    });
    return s;
  }

  // ---------- Fakturaunderlag ----------
  // Samma uppställning som den egna mallen: A till Q skrivs ut, timmar per dag ligger till höger.
  function invoice(entries, month) {
    // Bokstäverna är kolumnerna i Excel. AX och AY ligger till höger om dagarna och skrivs inte ut.
    const B = 1, D = 3, F = 5, H = 7, J = 9, K = 10, L = 11, N = 13, P = 15, R = 17, S = 18, AW = 48, AX = 49, AY = 50;
    const KR = '#,##0\\ "kr"', HOURS = "0.0#";
    const days = new Date(Number(month.slice(0, 4)), Number(month.slice(5)), 0).getDate();
    const s = Excel.sheet("Fakturaunderlag", [1.6, 38.6, 2.6, 16.6, 2.6, 14.6, 2.6, 7.6, 2.6, 9.4, 6.6, 8.4, 2.6, 9.6, 2.6, 11.6, 1.6, 6.6, ...Array(31).fill(5.1), 10.6, 12]);
    const line = (row, style) => { for (let c = B; c <= P; c++) s.set(c, row, "", style); for (let c = R; c <= AY; c++) s.set(c, row, "", style); };
    const mid = { h: "center" };
    s.freeze = 7;
    s.set(B, 2, "Faktureringsunderlag", { b: true, size: 12, h: "left", v: "center" });
    s.set(F, 2, Number(month.slice(0, 4)), { b: true, size: 36, h: "center", v: "center" }); s.merges.push("F2:H4");
    s.set(J, 2, MONTHS[Number(month.slice(5)) - 1], { b: true, size: 36, h: "center", v: "center" }); s.merges.push("J2:P4");
    s.heights[2] = 18; s.heights[3] = 16; s.heights[4] = 16;
    line(6, { top: true });
    const head = [[B, "Kund", ""], [D, "Referens", ""], [F, "Projekt", "Nummer"], [H, "Timmar", ""], [J, "Km", ""], [K, "Pris", "kr/km"], [L, "Tidigare", "Faktura"], [N, "Intern", "Nummer"], [P, "Debitering", ""], [AX, "Intern", "Nummer"]];
    for (const [c, one, two] of head) { s.set(c, 6, one, { top: true, h: c === B ? "left" : "center" }); if (two) s.set(c, 7, two, mid); }
    for (let d = 1; d <= days; d++) {
      const w = weekday(`${month}-${String(d).padStart(2, "0")}`);
      s.set(S + d - 1, 4, WEEKDAYS[w].slice(0, 3), { h: "center", fill: w % 6 ? "" : "FF0000" });
      s.set(S + d - 1, 6, d, { top: true, h: "center" });
    }

    const first = 9;
    let row = 8, money = 0;
    for (const customer of group(entries, e => e.details.customer)) {
      line(row, { top: true });
      s.set(B, row++, customer.name || "Utan kund", { b: true, top: true });
      for (const { name, list } of group(customer.list, e => e.project)) {
        const p = list[0].details, hours = total(list, "hours"), km = total(list, "km"), rate = Number(p.rate) || 0;
        money += hours * rate;
        s.set(B, row, name).set(D, row, p.reference, mid).set(F, row, p.customerNumber, mid);
        s.set(H, row, { f: `IF(R${row}=0,"",SUM(S${row}:AW${row}))`, v: hours || "" }, { format: HOURS, h: "center" });
        s.set(J, row, km || "", mid).set(K, row, KM_PRICE, { format: "0.0#", h: "center" }).set(L, row, "", mid).set(N, row, p.number, mid);
        s.set(P, row, rate || "", { format: rate % 1 ? '#,##0.00\\ "kr"' : KR });
        s.set(R, row, { f: `SUM(S${row}:AW${row})`, v: hours }, { format: HOURS });
        for (let d = 1; d <= days; d++) {
          const sum = total(list.filter(e => Number(e.date.slice(8)) === d), "hours");
          s.set(S + d - 1, row, sum || "", { format: HOURS });
        }
        s.set(AX, row, { f: `IF(N${row}="","",N${row})`, v: p.number });
        s.set(AY, row, { f: `IF(R${row},(H${row}*P${row}),"")`, v: hours ? hours * rate : "" }, { format: KR });
        row++;
      }
      row++;                                         // luft före nästa kund
    }
    const last = row - 1, sum = c => `SUM(${c}${first}:${c}${last})`;
    const hours = total(entries, "hours"), km = total(entries, "km"), kmMoney = km * KM_PRICE;
    line(row, { top: true });
    s.set(H, row, "Timmar", { top: true, h: "center" }).set(J, row, "Kilometer", { top: true, h: "center" }).set(P, row, "Summa", { top: true, h: "right" });
    s.set(R, row, { f: `SUM(S${row}:AW${row})`, v: hours }, { top: true, format: HOURS });
    for (let d = 1; d <= days; d++) {
      const c = Excel.letter(S + d - 1);
      s.set(S + d - 1, row, { f: sum(c), v: total(entries.filter(e => Number(e.date.slice(8)) === d), "hours") }, { top: true, format: HOURS });
    }
    s.set(AY, row, { f: sum("AY"), v: money }, { top: true, format: KR });
    const t = row + 1;
    s.set(F, t, "Summa", mid).set(H, t, { f: sum("H"), v: hours }, { format: HOURS, h: "center" }).set(I(H), t, "h");
    s.set(J, t, { f: sum("J"), v: km }, { format: "#,##0.##", h: "center" }).set(I(J), t, "km");
    s.set(L, t, "Arbete").set(P, t, { f: `AY${row}`, v: money }, { b: true, format: KR });
    s.set(L, t + 1, "Km").set(P, t + 1, { f: `SUMPRODUCT(J${first}:J${last},K${first}:K${last})`, v: kmMoney }, { b: true, format: KR });
    s.set(L, t + 2, "Summa", { b: true }).set(P, t + 2, { f: `P${t}+P${t + 1}`, v: money + kmMoney }, { b: true, format: KR });
    s.print = `$A$1:$Q$${t + 3}`;
    s.repeat = "$6:$7";
    return s;
  }
  const I = c => c + 1;              // kolumnen till höger, för enheten

  // ---------- Dagbok ----------
  // Rubrik till vänster och uppgift i tredje kolumnen. Tomma uppgifter hoppas över. Ger nästa rad.
  function labels(s, row, list) {
    for (const [label, text] of list) if (text) s.set(0, row, label + ":", { color: "666666" }).set(2, row++, text);
    return row;
  }
  // Den som skickar dagboken: uppgifterna till vänster och loggan till höger. Ger nästa lediga rad.
  // Största storleken på loggan är 220 gånger 100 bildpunkter.
  function letterhead(s, user) {
    let row = 1;
    if (user.company) s.set(0, row++, user.company, { b: true });
    row = labels(s, row, [
      ["Medarbetare", [user.first, user.last].filter(Boolean).join(" ")],
      ["Adress", user.address],
      ["Telefonnummer", user.phone],
      ["Email", user.mail],
      ["Ekonomiavdelning", user.mail2]
    ]);
    if (user.logo) {
      const [, type, data] = user.logo.image.match(/^data:image\/(png|jpeg);base64,(.+)$/);
      const scale = Math.min(220 / user.logo.width, 100 / user.logo.height);
      s.image = { type, bytes: imageBytes(data), width: Math.round(user.logo.width * scale), height: Math.round(user.logo.height * scale) };
    }
    const rows = Math.max(row - 1, s.image ? Math.ceil(s.image.height / 20) : 0);   // en rad är 20 bildpunkter hög
    return rows ? rows + 2 : 1;
  }
  let last = { data: "", bytes: null };              // samma logga på alla blad ger en enda bild i filen
  function imageBytes(data) {
    if (last.data !== data) last = { data, bytes: Uint8Array.from(atob(data), c => c.charCodeAt(0)) };
    return last.bytes;
  }
  // Ett blad per projekt där kunden kräver dagbok. Bladet heter som projektet, kundens namn står överst.
  function diaries(entries, month, taken, user) {
    return group(entries.filter(e => e.details.diary), e => e.project).map(({ name, list }) => {
      const s = Excel.sheet(Excel.sheetName(name, " Dagbok", taken), [13, 11, 76, 9]);
      taken.push(s.name);
      const p = list[0].details;
      let row = letterhead(s, user);
      s.heights[row] = 21; s.set(0, row++, `Dagbok ${MONTHS[Number(month.slice(5)) - 1].toLowerCase()} ${month.slice(0, 4)}`, { size: 14 });
      s.heights[row] = 28;
      if (p.customer) s.set(0, row, "Kund:", { color: "666666" });
      s.set(p.customer ? 2 : 0, row++, p.customer || name, { b: true, size: 20 });
      row = labels(s, row, [
        ["Projektnamn", name],
        ["Internt projektnummer", p.number],
        ["Kundens projektnummer", p.customerNumber],
        ["Kundens referens", p.reference],
        ["Kundens ordernummer", p.order]
      ]);
      row++;
      ["Datum", "Dag", "Utfört arbete", "Timmar"].forEach((h, i) => s.set(i, row, h, { b: true, top: true, bottom: true, h: i === 3 ? "right" : "left" }));
      s.repeat = `$${row}:$${row}`;
      const from = ++row;
      let current = null, before = null;
      for (const e of list) {
        if (week(e.date) !== current) {
          current = week(e.date);
          for (let i = 0; i < 4; i++) s.set(i, row, i ? "" : "Vecka " + current, { b: true, fill: "EDEDED" });
          row++;
        }
        const again = e.date === before, top = { v: "top", top: !again };       // datumet skrivs en gång per dag
        s.set(0, row, again ? "" : Excel.day(e.date), { ...top, format: "yyyy\\-mm\\-dd", h: "left" });
        s.set(1, row, again ? "" : WEEKDAYS[weekday(e.date)], top);
        s.set(2, row, e.comment, { ...top, wrap: true });
        s.set(3, row, e.hours, { ...top, format: "0.0#" });
        const lines = e.comment.split("\n").reduce((n, t) => n + Math.max(1, Math.ceil(t.length / 70)), 0);
        s.heights[row] = 15.5 * lines + 3;
        before = e.date; row++;
      }
      for (let i = 0; i < 3; i++) s.set(i, row, i ? "" : "Summa timmar", { b: true, top: true });
      s.set(3, row, { f: `SUM(D${from}:D${row - 1})`, v: total(list, "hours") }, { b: true, top: true, format: "0.0#" });
      s.print = `$A$1:$D$${row}`;
      return s;
    });
  }

  // Alla flikar i den ordning de hamnar i filen. Tid ska alltid vara först.
  function all(entries, month, details, user = {}) {
    const sheets = [raw(entries, details), invoice(entries, month)];
    return [...sheets, ...diaries(entries, month, sheets.map(s => s.name), user)];
  }
  return { all, week };
})();
