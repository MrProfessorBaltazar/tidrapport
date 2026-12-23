// Tidrapport: sparar tider i telefonen och gör en Excel-fil per månad.
// Allt ligger i localStorage under en enda nyckel:
//   entries   [{ id, date, project, hours, km, comment }]
//   projects  ["Namn", ...]
//   changed   { "2026-12": tid }  månader med ändringar som inte är exporterade
"use strict";
{
const $ = id => document.getElementById(id);
const KEY = "tidrapport", DRAFT = "tidrapport-utkast";
const SHOWN = 20;                    // antal poster i listan "Senaste"
const REMIND_AFTER = 7 * 864e5;      // påminn överst efter sju dagar
let data;
let editing = null;                  // Id för posten som ändras, annars null
let dateTouched = false;

// ---------- Hjälp ----------
const pad = n => String(n).padStart(2, "0");
const today = () => { const d = new Date(); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; };
const toNumber = s => { s = s.trim().replace(/\s/g, "").replace(",", "."); return s === "" ? "" : /^\d*\.?\d+$|^\d+\.$/.test(s) ? Number(s) : NaN; };
const show = n => String(n).replace(".", ",");
const big = s => s[0].toUpperCase() + s.slice(1);
const monthOf = date => date.slice(0, 7);
const monthName = m => new Date(m + "-15T12:00:00").toLocaleDateString("sv-SE", { month: "long", year: "numeric" });
const dayName = iso => iso === today() ? "I dag" : big(new Date(iso + "T12:00:00").toLocaleDateString("sv-SE", { weekday: "long", day: "numeric", month: "long" }));

// ---------- Spara i telefonen ----------
function load() {
  const saved = localStorage.getItem(KEY);
  data = saved ? JSON.parse(saved) : { entries: [], projects: [], changed: {} };
}
// Ändrar en färsk kopia och sparar den. Går det inte att spara ändras ingenting.
function update(change) {
  load();
  change(data);
  try { localStorage.setItem(KEY, JSON.stringify(data)); }
  catch (e) { load(); throw e; }
}
function touch(d, date) { d.changed[monthOf(date)] ??= Date.now(); }

// ---------- Formuläret ----------
function say(text, bad) { $("msg").textContent = text; $("msg").classList.toggle("bad", !!bad); }
function setProject(name) {
  if (name && ![...$("project").options].some(o => o.value === name)) $("project").add(new Option(name, name));
  $("project").value = name || "";
}
function fill(e) {
  setProject(e.project);
  $("hours").value = show(e.hours); $("km").value = show(e.km);
  $("date").value = e.date; $("comment").value = e.comment;
}
function mode(id) {
  editing = id;
  $("title").textContent = id ? "Ändra post" : "Tidrapport";
  $("save").textContent = id ? "Spara ändring" : "Spara";
  $("cancel").hidden = $("remove").hidden = !id;
}
function clearForm() {
  mode(null); dateTouched = false;
  const last = data.entries.at(-1)?.project;
  fill({ project: data.projects.includes(last) ? last : "", hours: "", km: "", date: today(), comment: "" });
  try { localStorage.removeItem(DRAFT); } catch {}
}
function keepDraft() {
  const draft = { editing, dateTouched };
  for (const f of ["project", "hours", "km", "date", "comment"]) draft[f] = $(f).value;
  try { localStorage.setItem(DRAFT, JSON.stringify(draft)); } catch {}
}
function restoreDraft() {
  let d = null;
  try { d = JSON.parse(localStorage.getItem(DRAFT)); } catch {}
  if (!d || (d.editing && !data.entries.some(e => e.id === d.editing))) return;
  mode(d.editing); dateTouched = d.dateTouched;
  fill({ ...d, date: d.dateTouched ? d.date : today() });
}

$("form").onsubmit = ev => {
  ev.preventDefault();
  const hours = toNumber($("hours").value), km = toNumber($("km").value);
  const stop = (field, text) => { say(text, true); $(field).focus(); };
  if (!data.projects.length && !$("project").value) return stop("projects", "Lägg till ett projekt först.");
  if (!$("project").value) return stop("project", "Välj ett projekt.");
  if (Number.isNaN(hours) || hours > 24) return stop("hours", "Skriv timmar som 7,5. Högst 24.");
  if (Number.isNaN(km)) return stop("km", "Skriv km som en siffra.");
  if (!hours && !km) return stop("hours", "Fyll i timmar.");
  if (!$("date").value) return stop("date", "Välj ett datum.");
  const entry = {
    id: editing || Date.now().toString(36) + Math.random().toString(36).slice(2, 7),
    date: $("date").value, project: $("project").value, hours, km, comment: $("comment").value.trim()
  };
  const done = editing ? "Ändringen är sparad." : "Sparat.";
  try {
    update(d => {
      const i = d.entries.findIndex(e => e.id === entry.id);
      if (i < 0) d.entries.push(entry);
      else { touch(d, d.entries[i].date); d.entries[i] = entry; }   // även månaden den flyttas från
      touch(d, entry.date);
    });
  } catch (e) { console.error(e); return say("Kunde inte spara i telefonen. Det du skrev är kvar här.", true); }
  clearForm(); draw(); say(done);
  document.activeElement?.blur();
};
$("cancel").onclick = () => { clearForm(); say(""); };
$("remove").onclick = () => {
  const e = data.entries.find(x => x.id === editing);
  if (!e) return;
  $("askText").textContent = `Ta bort ${e.project}, ${dayName(e.date).toLowerCase()}?`;
  $("ask").showModal();
};
$("no").onclick = () => $("ask").close();
$("yes").onclick = () => {
  $("ask").close();
  try {
    update(d => {
      const i = d.entries.findIndex(e => e.id === editing);
      if (i >= 0) { touch(d, d.entries[i].date); d.entries.splice(i, 1); }
    });
    clearForm(); draw(); say("Borttagen.");
  } catch (e) { console.error(e); say("Kunde inte ta bort posten.", true); }
};
$("form").addEventListener("input", e => { if (e.target.id === "date") dateTouched = true; say(""); keepDraft(); });

// ---------- Projekt ----------
function drawProjects() {
  const chosen = $("project").value;
  $("project").replaceChildren(new Option("Välj projekt", ""), ...data.projects.map(p => new Option(p, p)));
  setProject(editing || data.projects.includes(chosen) ? chosen : "");
  $("names").replaceChildren(...data.projects.map(p => {
    const li = document.createElement("li"), name = document.createElement("span"), b = document.createElement("button");
    name.textContent = p; b.textContent = "Ta bort"; b.type = "button"; b.setAttribute("aria-label", "Ta bort " + p);
    b.onclick = () => changeProjects(d => { d.projects = d.projects.filter(x => x !== p); });
    li.append(name, b);
    return li;
  }));
}
function changeProjects(change) {
  try { update(change); $("nameMsg").textContent = ""; drawProjects(); return true; }
  catch (e) { console.error(e); $("nameMsg").textContent = "Kunde inte spara i telefonen."; return false; }
}
$("projects").onclick = () => { $("name").value = ""; $("nameMsg").textContent = ""; $("edit").showModal(); };
$("done").onclick = () => $("edit").close();
$("add").onsubmit = ev => {
  ev.preventDefault();
  const name = $("name").value.trim().replace(/\s+/g, " ");
  if (!name) return;
  if (data.projects.some(p => p.toLowerCase() === name.toLowerCase())) { $("nameMsg").textContent = "Projektet finns redan."; return; }
  if (changeProjects(d => { d.projects.push(name); d.projects.sort((a, b) => a.localeCompare(b, "sv")); })) {
    setProject(name); keepDraft(); say(""); $("edit").close();
  }
};

// ---------- Till Excel ----------
function drawExport() {
  // En månad där allt tagits bort finns kvar tills den exporterats, så att den gamla filen kan ersättas.
  const months = [...new Set([...data.entries.map(e => monthOf(e.date)), ...Object.keys(data.changed)])].sort().reverse();
  const chosen = $("month").value;
  $("export").hidden = !months.length;
  $("month").replaceChildren(...months.map(m => new Option(big(monthName(m)), m)));
  $("month").value = months.includes(chosen) ? chosen : months.includes(monthOf(today())) ? monthOf(today()) : months[0] || "";
  const waiting = Object.keys(data.changed).sort();
  $("state").textContent = waiting.length
    ? "Inte exporterat: " + waiting.map(monthName).join(", ") + "."
    : "Allt är exporterat.";
  const old = waiting.filter(m => Date.now() - data.changed[m] > REMIND_AFTER);
  $("remind").hidden = !old.length;
  $("remind").textContent = "Kom ihåg att exportera " + old.map(monthName).join(", ") + ".";
}
$("send").onclick = async () => {
  const month = $("month").value;
  const rows = data.entries.filter(e => monthOf(e.date) === month)
    .sort((a, b) => a.date.localeCompare(b.date))
    .map(e => [e.date, e.project, e.hours, e.km, e.comment]);
  const before = data.changed[month];
  const name = `Tidrapport ${month}.xlsx`;           // samma namn varje gång, så att den nya ersätter den gamla
  const file = new File([Excel.make(rows)], name, { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
  try {
    if (navigator.canShare?.({ files: [file] })) await navigator.share({ files: [file] });
    else {
      const a = document.createElement("a");
      a.href = URL.createObjectURL(file); a.download = name; a.click();
      setTimeout(() => URL.revokeObjectURL(a.href), 60000);
    }
    update(d => { if (d.changed[month] === before) delete d.changed[month]; });
  } catch (e) {
    if (e.name !== "AbortError") { console.error(e); $("state").textContent = "Exporten gick inte. Försök igen."; }
    return;                                          // avbruten: månaden räknas fortfarande som inte exporterad
  }
  drawExport();
};

// ---------- Listan ----------
function draw() {
  drawProjects(); drawExport();
  const list = $("list"); list.replaceChildren();
  if (!data.entries.length) { list.textContent = "Här visas det du sparar."; return; }
  // Nyast datum först. Samma dag: senast inlagd först.
  const sorted = data.entries.map((e, i) => [e, i]).sort((a, b) => b[0].date.localeCompare(a[0].date) || b[1] - a[1]).map(x => x[0]);
  let shown = SHOWN;
  const render = () => {
    list.replaceChildren();
    let day, ul;
    for (const e of sorted.slice(0, shown)) {
      if (e.date !== day) {
        day = e.date;
        const h = document.createElement("h3"); h.textContent = dayName(day);
        ul = document.createElement("ul"); list.append(h, ul);
      }
      const li = document.createElement("li"), b = document.createElement("button");
      const cell = (tag, cls, text) => { const x = document.createElement(tag); x.className = cls; x.textContent = text; b.append(x); };
      cell("b", "", e.project);
      cell("span", "n", e.hours === "" ? "" : show(e.hours) + " tim");
      cell("span", "c", e.comment);
      cell("span", "c n", e.km === "" ? "" : show(e.km) + " km");
      b.type = "button";
      b.onclick = () => { mode(e.id); dateTouched = true; fill(e); say(""); keepDraft(); scrollTo(0, 0); };
      li.append(b); ul.append(li);
    }
    if (sorted.length > shown) {
      const more = document.createElement("button");
      more.className = "more"; more.type = "button"; more.textContent = "Visa fler";
      more.onclick = () => { shown += SHOWN; render(); };
      list.append(more);
    }
  };
  render();
}

// Appen kan ligga öppen i flera dagar: rätta datum och påminnelse när den visas igen.
document.addEventListener("visibilitychange", () => {
  if (document.hidden || !data) return;
  if (!editing && !dateTouched) $("date").value = today();
  drawExport();
});

// ---------- Start ----------
// På iPhone har Safari och hemskärmsappen var sitt minne, och Safari kan rensa sitt.
const inSafari = navigator.standalone === false && /iPhone|iPad|iPod|Macintosh/.test(navigator.userAgent) && navigator.maxTouchPoints > 1;
if (inSafari) $("install").hidden = false;
else {
  $("app").hidden = false;
  try {
    load(); draw(); clearFormFirst();
    navigator.storage?.persist?.().catch(() => {});
  } catch (e) {
    // Rör inte det som finns sparat om det inte går att läsa.
    console.error(e); data = null;
    $("app").replaceChildren("Det gick inte att läsa tiderna i telefonen. Inget har tagits bort.");
  }
}
function clearFormFirst() {
  const draft = localStorage.getItem(DRAFT);
  clearForm();
  if (draft) { localStorage.setItem(DRAFT, draft); restoreDraft(); }
}
}
