// Tidrapport: sparar tider i telefonen och gör en Excel-fil per månad.
// Allt ligger i localStorage under en enda nyckel:
//   entries   [{ id, date, project, hours, km, comment }]
//   projects  [{ name, customer, number, customerNumber, order, reference, diary, rate, status }]
//   user      { first, last, company, mail, mail2, phone, address, logo: { image, width, height } }  skrivs överst i dagböckerna
//   phone     slumpat namn på den här telefonen, skrivs i exporterna
//   restored  { "2026-12": true }  månader som hämtats från en Excel-fil
//   exported  { "2026-12": tid }  när månaden senast exporterades från den här telefonen
//   files     [{ name, month, count, at }]  filer som återställts, nyast först
//   changed   { "2026-12": tid }  månader med ändringar som inte är exporterade
//
// Vill du ändra något? Börja i GUIDE.md. Inställningarna du oftast vill ändra står direkt här nedanför.
//
// Filen är uppdelad så här, sök på rubriken för att hitta rätt:
//   Hjälp             små funktioner för datum, siffror och text
//   Spara i telefonen läser och skriver allt som är sparat
//   Sidor             menyn och bytet mellan sidor
//   Formuläret        sidan Ny tid
//   Projekt           sidan Projekt
//   Användare         sidan Användare och loggan
//   Till Excel        gör filerna och delar dem
//   Återställ         läser tillbaka exporterade filer
//   Listan            Senaste och Dag för dag
//   Månadsöversikt    kalendern och summorna
//   Start             det som händer när appen öppnas
//
// $("hours") betyder elementet med id="hours" i index.html.
"use strict";
{
// ---------- Inställningar ----------
const $ = id => document.getElementById(id);
// Ändra aldrig KEY. Då hittar appen inte det som redan är sparat i telefonerna.
const KEY = "tidrapport", DRAFT = "tidrapport-utkast";
const SHOWN = 20;                    // antal poster i listan "Senaste"
const DAY = 8;                       // en hel arbetsdag: grön i kalendern, varning om det blir mer
const MAX_COMMENT = 100;             // tecken, äldre längre kommentarer lämnas orörda
const REMIND_AFTER = 7 * 864e5;      // påminn överst efter sju dagar
// Varje rad är [namn i koden, text på skärmen och rubrik i Excel, sort].
// Namnet i koden får aldrig ändras. Byter du texten måste den gamla in i OLD_NAMES här nedanför.
// Uppgifter om ett projekt. Alla är frivilliga och följer med i Excel, sist på varje rad.
// En ny rad här räcker för att lägga till en uppgift. Lägg den sist.
const DETAILS = [
  ["customer", "Kund"],
  ["number", "Internt projektnummer"],
  ["customerNumber", "Kundens projektnummer"],
  ["order", "Kundens ordernummer"],
  ["reference", "Kundens referens"],
  ["diary", "Kräver dagbok", "check"],            // kryssruta: "Ja" eller tomt
  ["rate", "Debitering per timme", "number"]      // kronor, sparas som text med punkt: "650.5"
];
// Rubriker som har bytt namn i Excel. Filer från tidigare versioner ska gå att återställa.
const OLD_NAMES = { "Projektnamn": "Projekt", "Internt projektnummer": "Projektnummer" };
// Uppgifter om den som använder appen. Det sista är vad telefonen får föreslå i fältet.
const USER = [
  ["first", "Förnamn", "given-name"],
  ["last", "Efternamn", "family-name"],
  ["company", "Företag", "organization"],
  ["mail", "Email", "email"],
  ["mail2", "Ekonomiavdelning", "email"],
  ["phone", "Telefonnummer", "tel"],
  ["address", "Adress", "street-address"]
];
// Loggans storlek i själva dagboken ändras i letterhead() i sheets.js.
const LOGO = { width: 660, height: 300 };            // största storlek som sparas, tre gånger den i dagboken
const ONGOING = "Pågående", ENDED = "Avslutat";
const STATUSES = [ONGOING, ENDED];

// ---------- Det appen kommer ihåg medan den är öppen ----------
let data;
let editing = null;                  // Id för posten som ändras, annars null
let dateTouched = false;
let openProject = null;              // namnet på projektet som ändras, null för ett nytt
let fromMonth = false;               // formuläret öppnades från månadsöversikten
let pickedDay = null;                // dagen som är vald i kalendern, null för hela månaden
let fromEntry = false;               // projektsidan öppnades med knappen på sidan Ny tid

// ---------- Hjälp ----------
// pad: 7 blir "07". today: dagens datum som "2026-12-23". show: 7.5 blir "7,5".
// toNumber: "7,5" blir 7.5, tomt blir "" och annat än siffror blir NaN.
const pad = n => String(n).padStart(2, "0");
const today = () => { const d = new Date(); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; };
const toNumber = s => { s = s.trim().replace(/\s/g, "").replace(",", "."); return s === "" ? "" : /^\d*\.?\d+$|^\d+\.$/.test(s) ? Number(s) : NaN; };
const show = n => String(n).replace(".", ",");
const sum = (list, key) => Math.round(list.reduce((t, e) => t + (Number(e[key]) || 0), 0) * 100) / 100;
const newId = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
const big = s => s[0].toUpperCase() + s.slice(1);
const monthOf = date => date.slice(0, 7);
const monthName = m => new Date(m + "-15T12:00:00").toLocaleDateString("sv-SE", { month: "long", year: "numeric" });
const when = t => new Date(t).toLocaleString("sv-SE", { day: "numeric", month: "long", hour: "2-digit", minute: "2-digit" });
const dayName = iso => iso === today() ? "I dag" : big(new Date(iso + "T12:00:00").toLocaleDateString("sv-SE", { weekday: "long", day: "numeric", month: "long" }));

// ---------- Spara i telefonen ----------
function load() {
  const saved = localStorage.getItem(KEY);
  data = saved ? JSON.parse(saved) : { entries: [], projects: [], changed: {} };
  // Första versionen sparade bara projektens namn.
  data.projects = data.projects.map(p => typeof p === "string" ? { name: p, status: ONGOING } : p);
  data.restored ??= {}; data.exported ??= {}; data.files ??= []; data.user ??= {};
}
// Ändrar en färsk kopia och sparar den. Går det inte att spara ändras ingenting.
function update(change) {
  load();
  change(data);
  try { localStorage.setItem(KEY, JSON.stringify(data)); }
  catch (e) { load(); throw e; }
}
// byName: projektet med ett visst namn. ongoing: namnen på projekt som inte är avslutade.
// touch: märker månaden som ändrad, så att appen påminner om att exportera den.
const byName = name => data.projects.find(p => p.name === name);
const needsDiary = name => !!byName(name)?.diary;
const ongoing = () => data.projects.filter(p => p.status !== ENDED).map(p => p.name);
function touch(d, date) { d.changed[monthOf(date)] ??= Date.now(); }

// ---------- Sidor ----------
// go("month") visar månadsöversikten. Namnen är desamma som i id="page-..." och data-page="..." i index.html.
let page = "entry";
function go(name) {
  page = name;
  for (const p of ["entry", "month", "projects", "files", "user"]) $("page-" + p).hidden = p !== name;
  for (const b of document.querySelectorAll("#drawer nav button")) b.dataset.page === name ? b.setAttribute("aria-current", "page") : b.removeAttribute("aria-current");
  if (name !== "entry") fromMonth = false;
  if (name === "month") { $("monthMsg").textContent = ""; drawOverview(); }
  if (name === "projects") showNames();
  if (name === "files") { resetFiles(); drawMonths(true); }
  if (name === "user") showUser();
  setTitle();
  scrollTo(0, 0);
}
// Rubriken i det gula fältet.
function setTitle() {
  $("title").textContent = page === "files" ? "Excel-filer" : page === "month" ? "Översikt" : page === "user" ? "Användare"
    : page === "projects" ? ($("add").hidden ? "Projekt" : openProject === null ? "Nytt projekt" : "Ändra projekt")
    : editing ? "Ändra post" : "Tidrapport";
}
$("menu").onclick = () => $("drawer").showModal();
$("close").onclick = () => $("drawer").close();
$("drawer").onclick = ev => {
  const target = ev.target.closest("[data-page]");
  if (target) { $("drawer").close(); pickedDay = null; fromEntry = fromMonth = false; go(target.dataset.page); }
  else if (ev.target === $("drawer") && ev.clientX < $("drawer").getBoundingClientRect().left) $("drawer").close();
};

// ---------- Formuläret ----------
// Meddelandet under kommentaren. bad ger röd text och warn orange.
function say(text, bad, warn) { $("msg").textContent = text; $("msg").classList.toggle("bad", !!bad); $("msg").classList.toggle("warn", !!warn); }
// Text om dagen har fler än åtta timmar, annars "". extra är timmar som inte är sparade än.
function longDay(date, start, extra = 0, without = null) {
  const total = sum([...data.entries.filter(e => e.date === date && e.id !== without), { hours: extra }], "hours");
  return total > DAY ? `${start} ${show(total)} timmar, mer än ${DAY}.` : "";
}
// Visas medan man skriver. Det går alltid att spara ändå.
function warnLongDay() {
  const hours = toNumber($("hours").value), date = $("date").value;
  const text = hours > 0 && hours <= 24 && date ? longDay(date, "Dagen får", hours, editing) : "";
  say(text, false, true);
}
// Väljer ett projekt i listan, även ett avslutat om en gammal post öppnas.
function setProject(name) {
  if (name && ![...$("project").options].some(o => o.value === name)) $("project").add(new Option(name, name));
  $("project").value = name || "";
  showChosen();
}
// Kund och nummer under listan, så att man ser att det är rätt projekt.
function showChosen() {
  const p = byName($("project").value);
  $("chosen").textContent = [p?.customer && "Kund: " + p.customer, p?.number && "Internt projektnummer: " + p.number].filter(Boolean).join("\n");
  $("comment").placeholder = p?.diary ? "Krävs, kunden vill ha dagbok" : "";
}
// Räknaren syns först när det börjar bli fullt.
function countComment() {
  const n = $("comment").value.length;
  $("count").textContent = n >= MAX_COMMENT * 0.8 ? `${n} av ${MAX_COMMENT} tecken` : "";
}
$("comment").maxLength = MAX_COMMENT;
// Fyller formuläret med en post.
function fill(e) {
  setProject(e.project);
  $("hours").value = show(e.hours); $("km").value = show(e.km);
  $("date").value = e.date; $("comment").value = e.comment;
  countComment();
}
// Växlar mellan ny post (null) och ändring av en post som redan finns.
function mode(id) {
  editing = id;
  setTitle();
  $("save").textContent = id ? "Spara ändring" : "Spara";
  $("cancel").hidden = $("remove").hidden = !id;
  $("clear").hidden = !!id;                          // vid ändring finns Avbryt i stället
}
function clearForm() {
  mode(null); dateTouched = false;
  const last = data.entries.at(-1)?.project;
  fill({ project: ongoing().includes(last) ? last : "", hours: "", km: "", date: today(), comment: "" });
  try { localStorage.removeItem(DRAFT); } catch {}
}
// Det halvskrivna sparas hela tiden, så att det finns kvar om appen stängs.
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

// Knappen Spara: kontrollerar fälten uppifrån och ner, sparar och tömmer formuläret.
$("form").onsubmit = ev => {
  ev.preventDefault();
  const hours = toNumber($("hours").value), km = toNumber($("km").value);
  const stop = (field, text) => { say(text, true); $(field).focus(); };
  if (!ongoing().length && !$("project").value) return stop("projects", "Lägg till ett projekt först.");
  if (!$("project").value) return stop("project", "Välj ett projekt.");
  if (Number.isNaN(hours) || hours > 24) return stop("hours", "Skriv timmar som 7,5. Högst 24.");
  if (Number.isNaN(km)) return stop("km", "Skriv km som en siffra.");
  if (!hours && !km) return stop("hours", "Fyll i timmar.");
  if (!$("date").value) return stop("date", "Välj ett datum.");
  if (needsDiary($("project").value) && !$("comment").value.trim()) return stop("comment", "Kunden kräver dagbok. Skriv en kommentar.");
  const comment = $("comment").value.trim();
  if (comment.length > MAX_COMMENT && comment !== data.entries.find(e => e.id === editing)?.comment)
    return stop("comment", `Kommentaren får ha högst ${MAX_COMMENT} tecken.`);
  const entry = {
    id: editing || newId(),
    date: $("date").value, project: $("project").value, hours, km, comment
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
  clearForm(); draw();
  const long = longDay(entry.date, dayName(entry.date) + " har");
  finish(long ? done + " " + long : done, !!long);
  document.activeElement?.blur();
};
// Tillbaka till månadsöversikten om posten öppnades därifrån.
function finish(text, warn) {
  if (fromMonth) { go("month"); $("monthMsg").textContent = text; }
  else say(text, false, warn);
}
// Tömmer bara formuläret. Sparade tider rörs aldrig.
$("clear").onclick = () => { clearForm(); setProject(""); say(""); };
$("cancel").onclick = () => { clearForm(); say(""); finish(""); };
// Ta bort frågar alltid först.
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
    clearForm(); draw(); finish("Borttagen.");
  } catch (e) { console.error(e); say("Kunde inte ta bort posten.", true); }
};
$("form").addEventListener("input", e => { if (e.target.id === "date") dateTouched = true; showChosen(); countComment(); warnLongDay(); keepDraft(); });

// ---------- Projekt ----------
// Ritar om listan i formuläret och listan på sidan Projekt.
function drawProjects() {
  const chosen = $("project").value;
  $("project").replaceChildren(new Option("Välj projekt", ""), ...ongoing().map(p => new Option(p, p)));
  setProject(editing || ongoing().includes(chosen) ? chosen : "");
  // Pågående först, sedan avslutade.
  const sorted = STATUSES.flatMap(s => data.projects.filter(p => p.status === s));
  $("names").replaceChildren(...sorted.map(p => {
    const li = document.createElement("li"), b = document.createElement("button");
    const name = document.createElement("b"), info = document.createElement("span");
    name.textContent = p.name;
    info.textContent = [p.customer, p.number, p.status, p.diary && "dagbok"].filter(Boolean).join(", ");
    b.type = "button"; b.append(name, info);
    b.onclick = () => showProject(p);
    li.append(b);
    return li;
  }));
}
function showNames() {
  $("nameList").hidden = false; $("add").hidden = true;
  setTitle();
}
// Öppnar formuläret för ett projekt, eller ett tomt för ett nytt.
function showProject(p) {
  openProject = p ? p.name : null;
  $("nameList").hidden = true; $("add").hidden = false;
  $("name").value = p ? p.name : "";
  for (const [key, , type] of DETAILS) {
    if (type === "check") $("p-" + key).checked = !!p?.[key];
    else $("p-" + key).value = type === "number" ? show(p?.[key] || "") : p?.[key] || "";
  }
  $("status").value = p ? p.status : ONGOING;
  $("nameMsg").textContent = "";
  $("drop").hidden = !p || data.entries.some(e => e.project === p.name);   // projekt med tider avslutas i stället
  setTitle(); scrollTo(0, 0);
}
function changeProjects(change) {
  try { update(change); return true; }
  catch (e) { console.error(e); $("nameMsg").textContent = "Kunde inte spara i telefonen."; return false; }
}
// tidy tar bort onödiga mellanslag. Fälten i formuläret skapas av listan DETAILS överst.
const tidy = s => s.trim().replace(/\s+/g, " ");
$("details").replaceChildren(...DETAILS.map(([key, label, type]) => {
  const l = document.createElement("label"), i = document.createElement("input");
  i.id = "p-" + key;
  if (type === "number") i.inputMode = "decimal";
  if (type === "check") { i.type = "checkbox"; l.className = "check"; l.append(i, label); }
  else l.append(label, i);
  return l;
}));
$("status").replaceChildren(...STATUSES.map(s => new Option(s, s)));
$("projects").onclick = () => { go("projects"); fromEntry = true; if (!data.projects.length) showProject(null); };
$("new").onclick = () => showProject(null);
$("back").onclick = () => { data.projects.length ? showNames() : go("entry"); scrollTo(0, 0); };
// Knappen Spara projekt.
$("add").onsubmit = ev => {
  ev.preventDefault();
  const p = { name: tidy($("name").value), status: $("status").value };
  for (const [key, label, type] of DETAILS) {
    const field = $("p-" + key);
    p[key] = type === "check" ? (field.checked ? "Ja" : "") : type === "number" ? String(toNumber(field.value)) : tidy(field.value);
    if (p[key] === "NaN") { $("nameMsg").textContent = label + " ska vara en siffra, till exempel 650."; field.focus(); return; }
  }
  if (!p.name) { $("nameMsg").textContent = "Skriv ett namn."; $("name").focus(); return; }
  if (data.projects.some(x => x.name !== openProject && x.name.toLowerCase() === p.name.toLowerCase())) {
    $("nameMsg").textContent = "Projektet finns redan."; return;
  }
  const old = openProject && byName(openProject), was = $("project").value;
  const differs = p.name !== (old?.name ?? p.name) || DETAILS.some(([key]) => p[key] !== (old?.[key] || ""));
  if (!changeProjects(d => {
    d.projects = d.projects.filter(x => x.name !== openProject).concat({ ...old, ...p });
    d.projects.sort((a, b) => a.name.localeCompare(b.name, "sv"));
    // Tiderna följer med till ett nytt namn, och månader där projektet finns behöver exporteras igen.
    for (const e of d.entries) if (e.project === (openProject ?? p.name)) {
      e.project = p.name;
      if (differs) touch(d, e.date);
    }
  })) return;
  draw();
  if (openProject === null) {
    if (p.status !== ENDED && !editing) setProject(p.name);
    fromEntry ? go("entry") : showNames();
  } else {
    if (was === openProject && (editing || p.status !== ENDED)) setProject(p.name);
    showNames();
  }
  keepDraft(); say(""); scrollTo(0, 0);
};
$("drop").onclick = () => {
  if (data.entries.some(e => e.project === openProject)) return;
  if (changeProjects(d => { d.projects = d.projects.filter(x => x.name !== openProject); })) { drawProjects(); keepDraft(); showNames(); }
};

// ---------- Användare ----------
// Fälten skapas av listan USER överst i filen.
$("userFields").replaceChildren(...USER.map(([key, label, hint]) => {
  const l = document.createElement("label"), i = document.createElement("input");
  i.id = "u-" + key; i.name = key; i.autocomplete = hint;
  if (hint === "email" || hint === "tel") i.type = hint;
  l.append(label, i);
  return l;
}));
function sayUser(text, bad) { $("userMsg").textContent = text; $("userMsg").classList.toggle("bad", !!bad); }
function showUser() {
  for (const [key] of USER) $("u-" + key).value = data.user[key] || "";
  sayUser(""); drawLogo();
}
function drawLogo() {
  const logo = data.user.logo;
  $("logo").hidden = $("dropLogo").hidden = !logo;
  if (logo) $("logo").src = logo.image; else $("logo").removeAttribute("src");
  $("pickLogo").textContent = logo ? "Byt logga" : "Välj logga";
}
$("user").onsubmit = ev => {
  ev.preventDefault();
  try {
    update(d => { for (const [key] of USER) d.user[key] = tidy($("u-" + key).value); });
    sayUser("Sparat. Det kommer med nästa gång du exporterar.");
    document.activeElement?.blur();
  } catch (e) { console.error(e); sayUser("Kunde inte spara i telefonen.", true); }
};
// Loggan sparas direkt när den väljs, förminskad och på vit botten som pappret.
$("pickLogo").onclick = () => $("logoFile").click();
$("logoFile").onchange = async () => {
  const file = $("logoFile").files[0];
  $("logoFile").value = "";
  if (!file) return;
  const url = URL.createObjectURL(file);
  let logo;
  try {
    const img = new Image();
    img.src = url;
    await img.decode();
    const scale = Math.min(LOGO.width / img.naturalWidth, LOGO.height / img.naturalHeight, 1);
    const c = document.createElement("canvas");
    c.width = Math.max(1, Math.round(img.naturalWidth * scale)); c.height = Math.max(1, Math.round(img.naturalHeight * scale));
    const g = c.getContext("2d");
    g.fillStyle = "#fff"; g.fillRect(0, 0, c.width, c.height);
    g.drawImage(img, 0, 0, c.width, c.height);
    let image = c.toDataURL("image/png");
    if (image.length > 3e5) image = c.toDataURL("image/jpeg", 0.9);      // foton blir för stora som png
    logo = { image, width: c.width, height: c.height };
  } catch (e) { console.error(e); return sayUser("Bilden gick inte att läsa. Välj en PNG eller JPG.", true); }
  finally { URL.revokeObjectURL(url); }
  try { update(d => { d.user.logo = logo; }); drawLogo(); sayUser("Loggan är sparad. Den kommer med nästa gång du exporterar."); }
  catch (e) { console.error(e); sayUser("Loggan fick inte plats i telefonen.", true); }
};
$("dropLogo").onclick = () => {
  try { update(d => { delete d.user.logo; }); drawLogo(); sayUser("Loggan är borttagen."); }
  catch (e) { console.error(e); sayUser("Kunde inte spara i telefonen.", true); }
};

// ---------- Till Excel ----------
// En månad där allt tagits bort finns kvar tills den exporterats, så att den gamla filen kan ersättas.
const allMonths = () => [...new Set([...data.entries.map(e => monthOf(e.date)), ...Object.keys(data.changed)])].sort().reverse();
// Rutan Till Excel på sidan Ny tid, och påminnelsen överst.
function drawExport() {
  const months = allMonths();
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
// Samlar månadens poster och låter sheets.js och excel.js göra filen.
function makeFile(month) {
  const entries = data.entries.filter(e => monthOf(e.date) === month)
    .sort((a, b) => a.date.localeCompare(b.date))
    .map(e => ({ ...e, details: Object.fromEntries(DETAILS.map(([key]) => [key, byName(e.project)?.[key] || ""])) }));
  const name = `Tidrapport ${month}.xlsx`;           // samma namn varje gång, så att den nya ersätter den gamla
  const info = { title: "Tidrapport " + month, keywords: data.phone || "" };
  return new File([Excel.make(Sheets.all(entries, month, DETAILS, data.user), info)], name, { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
}
// En fil per månad, alla på en gång. Ger en text att visa, eller "" om användaren avbröt.
async function exportMonths(months) {
  try {
    load();
    if (!data.phone) update(d => { d.phone = newId(); });
    const before = { ...data.changed };
    const files = months.map(makeFile);
    if (navigator.canShare?.({ files })) await navigator.share({ files });
    else if (files.length > 1 && navigator.canShare?.({ files: [files[0]] })) return "Telefonen kan bara dela en fil åt gången. Välj en månad.";
    else for (const file of files) {
      const a = document.createElement("a");
      a.href = URL.createObjectURL(file); a.download = file.name; a.click();
      setTimeout(() => URL.revokeObjectURL(a.href), 60000);
      if (files.length > 1) await new Promise(ok => setTimeout(ok, 300));
    }
    update(d => {
      for (const m of months) {
        if (d.changed[m] === before[m]) delete d.changed[m];
        d.exported[m] = Date.now();
      }
    });
  } catch (e) {
    if (e.name === "AbortError") return "";          // avbruten: månaderna räknas fortfarande som inte exporterade
    console.error(e); return "Exporten gick inte. Försök igen.";
  }
  drawExport(); drawMonths();
  const silent = data.entries.filter(e => months.includes(monthOf(e.date)) && needsDiary(e.project) && !e.comment).length;
  return (months.length === 1 ? "Exporterat." : `${months.length} månader exporterade.`)
    + (silent ? ` ${silent} ${silent === 1 ? "tid" : "tider"} saknar kommentar till dagboken.` : "");
}
$("send").onclick = async () => {
  const text = await exportMonths([$("month").value]);
  if (text && text !== "Exporterat.") $("state").textContent = text;
};

// Sidan Excel-filer: kryssa för en eller flera månader.
const ticked = () => [...document.querySelectorAll("#months input:checked")].map(i => i.value).sort();
function drawMonths(fresh) {
  const months = allMonths(), keep = ticked();
  $("pickText").textContent = months.length ? "Välj en eller flera månader. Du får en fil för varje månad." : "Det finns inget att exportera än.";
  $("sendMany").hidden = !months.length;
  $("months").replaceChildren(...months.map(m => {
    const l = document.createElement("label"), i = document.createElement("input"), t = document.createElement("span"), s = document.createElement("span");
    i.type = "checkbox"; i.value = m; i.id = "m-" + m;
    i.checked = fresh ? m in data.changed : keep.includes(m);
    const last = data.exported[m] ? "Exporterad " + when(data.exported[m]) : "";
    s.textContent = m in data.changed ? (last ? "Ändrad sedan senaste exporten " + when(data.exported[m]) : "Inte exporterad") : last || (data.restored[m] ? "Återställd från fil" : "Exporterad");
    t.append(big(monthName(m)), s); l.append(i, t);
    return l;
  }));
  $("restored").replaceChildren(...data.files.map(f => {
    const li = document.createElement("li"), s = document.createElement("span");
    s.textContent = `${f.count} ${f.count === 1 ? "post" : "poster"}, ${when(f.at)}`;
    li.append(f.name, s);
    return li;
  }));
  if (!data.files.length) $("restored").textContent = "Inga filer har återställts på den här telefonen.";
  countTicked();
}
function countTicked() {
  const n = ticked().length;
  $("sendMany").disabled = !n;
  $("sendMany").textContent = n > 1 ? `Exportera ${n} månader` : "Exportera";
}
$("months").onchange = () => { $("sendMsg").textContent = ""; countTicked(); };
$("sendMany").onclick = async () => { $("sendMsg").textContent = await exportMonths(ticked()); };

// ---------- Återställ ----------
// Läser en exporterad fil. Kolumnerna hittas på namn, så äldre filer med färre kolumner fungerar.
async function readExport(file) {
  const { rows, title, keywords, created } = await Excel.read(file, "Tid");
  const top = rows.findIndex(r => r.includes("Datum") && r.includes("Timmar") && (r.includes("Projektnamn") || r.includes("Projekt")));
  if (top < 0) throw new Error("Rubrikerna saknas");
  const column = name => rows[top].indexOf(rows[top].includes(name) ? name : OLD_NAMES[name]);
  const month = (title + " " + file.name).match(/\d{4}-\d{2}/)?.[0];
  if (!month) throw new Error("Månaden saknas i filnamnet");
  const entries = [];
  let skipped = 0;
  for (const r of rows.slice(top + 1)) {
    const get = name => r[column(name)] ?? "";
    const text = name => String(get(name)).trim();
    const amount = name => { const v = get(name); return typeof v === "number" ? Math.round(v * 1e6) / 1e6 : toNumber(v); };
    if (r.every(v => v === "")) continue;
    const d = get("Datum");
    const date = typeof d === "number" ? new Date(Math.round((d - 25569) * 864e5)).toISOString().slice(0, 10) : d.trim();
    const e = { date, project: tidy(text("Projektnamn")), hours: amount("Timmar"), km: amount("Km"), comment: text("Kommentar"), details: {} };
    for (const [key, label, type] of DETAILS) {
      const value = type === "number" ? amount(label) : tidy(text(label));
      e.details[key] = Number.isNaN(value) ? "" : String(value);
    }
    if (monthOf(date) !== month || !/^\d{4}-\d{2}-\d{2}$/.test(date) || !e.project || Number.isNaN(e.hours) || Number.isNaN(e.km) || (!e.hours && !e.km)) skipped++;
    else entries.push(e);
  }
  return { name: file.name, month, phone: keywords, created, entries, skipped };
}
// Lägger in filerna i d och berättar vad som hände. Det som redan finns i telefonen ändras aldrig.
function restore(d, files) {
  const notes = [];
  let added = 0;
  const months = [...new Set(files.map(f => f.month))].sort().reverse();   // nyast först, så att de senaste uppgifterna gäller
  for (const month of months) {
    const here = d.entries.filter(e => monthOf(e.date) === month);
    // Från den här telefonen, redan återställd eller utan avsändare: då kan tiderna redan finnas här, kanske ändrade.
    let picked = files.filter(f => f.month === month && !(here.length && (!f.phone || f.phone === d.phone || d.restored[month])));
    if (!picked.length) { notes.push(`${big(monthName(month))}: finns redan i telefonen och ändras inte.`); continue; }
    const newest = Math.max(...picked.map(f => f.created));
    picked = picked.filter(f => f.created === newest);
    if (new Set(picked.map(f => JSON.stringify(f.entries))).size > 1)
      throw { text: `Det går inte att se vilken fil för ${monthName(month)} som är nyast. Välj bara den senaste.` };
    const file = picked[0];
    const same = e => JSON.stringify([e.date, e.project.toLowerCase(), e.hours, e.km, e.comment]);
    const left = here.map(same);
    let count = 0, differs = here.length > 0;
    for (const { details, ...e } of file.entries) {
      let p = d.projects.find(x => x.name.toLowerCase() === e.project.toLowerCase());
      if (!p) d.projects.push(p = { name: e.project, status: ONGOING, ...details });
      if (DETAILS.some(([key]) => (p[key] || "") !== details[key])) differs = true;
      e.project = p.name;
      const i = left.indexOf(same(e));
      if (i >= 0) { left.splice(i, 1); continue; }        // exakt samma post finns redan
      d.entries.push({ id: newId(), ...e });
      count++;
    }
    d.restored[month] = true;
    d.files.unshift({ name: file.name, month, count, at: Date.now() });
    if (differs) d.changed[month] ??= Date.now();         // filen och telefonen är inte lika, så exportera igen
    added += count;
    notes.push(`${big(monthName(month))}: ${count} ${count === 1 ? "post" : "poster"} läggs till.` + (file.skipped ? ` ${file.skipped} ${file.skipped === 1 ? "rad" : "rader"} går inte att läsa och hoppas över.` : ""));
  }
  d.projects.sort((a, b) => a.name.localeCompare(b.name, "sv"));
  return { notes, added };
}

let picked = null;                   // inlästa filer som väntar på Återställ
function tell(lines, bad) {
  $("found").replaceChildren(...lines.map(t => { const p = document.createElement("p"); p.textContent = t; return p; }));
  $("found").classList.toggle("bad", !!bad);
}
function resetFiles() {
  picked = null; $("files").value = "";
  $("restore").hidden = $("stop").hidden = true; $("pick").hidden = false;
  tell([]); $("sendMsg").textContent = "";
}
$("stop").onclick = () => resetFiles();
$("pick").onclick = () => $("files").click();
// Filerna läses och provas först. Ingenting sparas förrän man trycker på Återställ.
$("files").onchange = async () => {
  const chosen = [...$("files").files];
  if (!chosen.length) return;
  picked = null; $("restore").hidden = true; tell(["Läser filerna …"]);
  const read = [];
  for (const file of chosen) {
    try { read.push(await readExport(file)); }
    catch (e) { console.error(e); resetFiles(); return tell([`Kunde inte läsa ${file.name}. Välj filer som är exporterade från Tidrapport.`, "Inget har ändrats."], true); }
  }
  $("files").value = "";
  try {
    load();
    const { notes, added } = restore(structuredClone(data), read);   // provkörning på en kopia
    tell(notes);
    if (added) { picked = read; $("restore").hidden = $("stop").hidden = false; $("pick").hidden = true; }
  } catch (e) { console.error(e); tell([e.text || "Något gick fel.", "Inget har ändrats."], true); }
};
$("restore").onclick = () => {
  if (!picked) return;
  let added;
  try { update(d => { added = restore(d, picked).added; }); }
  catch (e) { console.error(e); return tell(["Kunde inte spara i telefonen. Inget har ändrats."], true); }
  draw(); resetFiles(); drawMonths(true);
  tell([`Klart. ${added} ${added === 1 ? "post är tillbaka" : "poster är tillbaka"}.`, "Alla projekt som hämtats står som pågående. Avsluta dem som är klara på sidan Projekt."]);
};

// ---------- Listan ----------
const make = (tag, text, cls = "") => { const x = document.createElement(tag); x.textContent = text; x.className = cls; return x; };
const hoursText = v => v === "" ? "" : show(v) + " tim";
const kmText = v => v === "" ? "" : show(v) + " km";
// Skriver poster dag för dag. Ett tryck öppnar posten i formuläret.
function drawEntries(box, entries, heading, open) {
  let day, ul;
  for (const e of entries) {
    if (e.date !== day) {
      day = e.date;
      ul = document.createElement("ul"); box.append(heading(day), ul);
    }
    const li = document.createElement("li"), b = document.createElement("button");
    b.type = "button";
    b.append(make("b", e.project), make("span", hoursText(e.hours), "n"), make("span", e.comment, "c"), make("span", kmText(e.km), "c n"));
    b.onclick = () => open(e);
    li.append(b); ul.append(li);
  }
}
function openEntry(e) { mode(e.id); dateTouched = true; fill(e); say(""); keepDraft(); scrollTo(0, 0); }
// Ritar om sidorna efter att något har ändrats.
function draw() {
  drawProjects(); drawExport();
  if (page === "month") drawOverview();
  const list = $("list"); list.replaceChildren();
  if (!data.entries.length) { list.textContent = "Här visas det du sparar. Har du bytt telefon? Tryck på Meny, välj Excel-filer och återställ först."; return; }
  // Nyast datum först. Samma dag: senast inlagd först.
  const sorted = data.entries.map((e, i) => [e, i]).sort((a, b) => b[0].date.localeCompare(a[0].date) || b[1] - a[1]).map(x => x[0]);
  let shown = SHOWN;
  const render = () => {
    list.replaceChildren();
    drawEntries(list, sorted.slice(0, shown), day => make("h3", dayName(day)), e => { fromMonth = false; openEntry(e); });
    if (sorted.length > shown) {
      const more = make("button", "Visa fler", "more");
      more.type = "button";
      more.onclick = () => { shown += SHOWN; render(); };
      list.append(more);
    }
  };
  render();
}

// ---------- Månadsöversikt ----------
// Summor per projekt, kalendern och alla poster i den valda månaden.
function drawOverview() {
  const now = monthOf(today()), months = [...new Set([now, ...data.entries.map(e => monthOf(e.date))])].sort().reverse();
  const chosen = $("which").value;
  $("which").replaceChildren(...months.map(m => new Option(big(monthName(m)), m)));
  $("which").value = months.includes(chosen) ? chosen : now;
  const month = $("which").value;
  const entries = data.entries.filter(e => monthOf(e.date) === month).sort((a, b) => a.date.localeCompare(b.date));
  const names = [...new Set(entries.map(e => e.project))].sort((a, b) => a.localeCompare(b, "sv"));
  const row = (name, list) => {
    const li = document.createElement("li");
    li.append(make("span", name), make("span", show(sum(list, "hours")) + " tim", "n"), make("span", show(sum(list, "km")) + " km", "n"));
    return li;
  };
  $("totals").replaceChildren(...names.map(n => row(n, entries.filter(e => e.project === n))), row("Totalt", entries));
  if (pickedDay && monthOf(pickedDay) !== month) pickedDay = null;
  drawCalendar(month, entries);
  const shown = pickedDay ? entries.filter(e => e.date === pickedDay) : entries;
  $("totals").hidden = !!pickedDay;
  $("dayButtons").hidden = !pickedDay;
  $("daysTitle").textContent = pickedDay ? dayName(pickedDay) : "Dag för dag";
  $("days").replaceChildren();
  if (!shown.length) $("days").textContent = pickedDay ? "Inga tider den här dagen." : "Inga tider den här månaden.";
  drawEntries($("days"), shown, day => {
    const total = sum(entries.filter(e => e.date === day), "hours");
    const h = make("h3", pickedDay ? "Totalt" : dayName(day), "total");
    h.append(make("span", show(total) + " tim", total > DAY ? "warn" : ""));
    return h;
  }, e => { go("entry"); fromMonth = true; openEntry(e); });
}
// Grön: 8 timmar. Gul: mer. Röd: en vardag som har varit och har mindre.
// Helger med mindre än 8 timmar, dagens datum och kommande dagar får ingen röd färg.
function drawCalendar(month, entries) {
  const cells = ["v.", "må", "ti", "on", "to", "fr", "lö", "sö"].map(d => make("span", d));
  const d = new Date(month + "-01T12:00:00");
  cells.push(make("span", Sheets.week(month + "-01"), "week"));
  for (let i = (d.getDay() + 6) % 7; i > 0; i--) cells.push(make("span", ""));   // veckan börjar på måndag
  for (; d.getMonth() + 1 === Number(month.slice(5)); d.setDate(d.getDate() + 1)) {
    const iso = `${month}-${pad(d.getDate())}`, list = entries.filter(e => e.date === iso), hours = sum(list, "hours");
    if (d.getDay() === 1 && d.getDate() > 1) cells.push(make("span", Sheets.week(iso), "week"));
    const weekday = d.getDay() % 6 !== 0;
    const color = hours === DAY ? "green" : hours > DAY ? "yellow" : weekday && iso < today() ? "red" : "";
    const b = make("button", "", color);
    b.type = "button";
    b.append(make("b", d.getDate()), make("small", hours ? show(hours) : list.length ? "km" : ""));
    b.setAttribute("aria-label", `${dayName(iso)}, ${show(hours)} timmar`);
    b.setAttribute("aria-pressed", iso === pickedDay);
    if (iso === today()) b.setAttribute("aria-current", "date");
    b.onclick = () => { pickedDay = pickedDay === iso ? null : iso; $("monthMsg").textContent = ""; drawOverview(); };
    cells.push(b);
  }
  $("calendar").replaceChildren(...cells);
}
$("whole").onclick = () => { pickedDay = null; $("monthMsg").textContent = ""; drawOverview(); };
$("addDay").onclick = () => {
  const day = pickedDay;
  if (editing) clearForm();
  go("entry"); fromMonth = true;
  $("date").value = day; dateTouched = true;
  warnLongDay(); keepDraft();
};
$("which").onchange = () => { pickedDay = null; $("monthMsg").textContent = ""; drawOverview(); };

// Appen kan ligga öppen i flera dagar: rätta datum och påminnelse när den visas igen.
document.addEventListener("visibilitychange", () => {
  if (document.hidden || !data) return;
  if (!editing && !dateTouched) $("date").value = today();
  drawExport();
  if (page === "month") drawOverview();
  if (page === "files" && !picked) drawMonths();
});

// ---------- Start ----------
// På iPhone har Safari och hemskärmsappen var sitt minne, och Safari kan rensa sitt.
const inSafari = navigator.standalone === false && /iPhone|iPad|iPod|Macintosh/.test(navigator.userAgent) && navigator.maxTouchPoints > 1;
if (inSafari) $("install").hidden = false;
else {
  $("app").hidden = false; $("menu").hidden = false;
  try {
    load(); draw(); clearFormFirst(); go("entry");
    navigator.storage?.persist?.().catch(() => {});
  } catch (e) {
    // Rör inte det som finns sparat om det inte går att läsa.
    console.error(e); data = null; $("menu").hidden = true;
    $("app").replaceChildren("Det gick inte att läsa tiderna i telefonen. Inget har tagits bort.");
  }
}
// Börjar med ett tomt formulär men tar tillbaka det som var halvskrivet.
function clearFormFirst() {
  const draft = localStorage.getItem(DRAFT);
  clearForm();
  if (draft) { localStorage.setItem(DRAFT, draft); restoreDraft(); }
}
}
