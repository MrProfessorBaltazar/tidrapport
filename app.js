// Tidrapport: ett formulär som sparar rader i en tabell i en Excel-fil på OneDrive.
// Excel-filen är den enda lagringen. Den har två tabeller:
//   Tid      Datum | Projekt | Timmar | Km | Kommentar | Id
//   Projekt  Projekt
"use strict";
{
const $ = id => document.getElementById(id);
const demo = !CONFIG.clientId;
const SHOWN = 20;          // antal poster i listan "Senaste"
let entries = [];
let editing = false;       // true när en gammal post är öppen i formuläret
let id = newId();          // postens Id, samma tills den verkligen är sparad
let dateTouched = false;
let last = 0;              // när listan senast hämtades

// ---------- Hjälp ----------
function newId() { return "id-" + Date.now().toString(36) + Math.random().toString(36).slice(2, 7); }
const pad = n => String(n).padStart(2, "0");
const today = () => { const d = new Date(); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; };
const toSerial = iso => Date.parse(iso + "T00:00:00Z") / 864e5 + 25569;   // Excels datumnummer
const fromSerial = v => typeof v === "number" ? new Date(Math.round((v - 25569) * 864e5)).toISOString().slice(0, 10) : String(v);
const toNumber = s => { s = s.trim().replace(/\s/g, "").replace(",", "."); return s === "" ? "" : /^\d*\.?\d+$|^\d+\.$/.test(s) ? Number(s) : NaN; };
const show = n => String(n).replace(".", ",");
// En apostrof hindrar Excel från att tolka text som formel, tal eller datum.
const asText = s => /^[=+\-@'\d]/.test(s) ? "'" + s : s;
const remember = (key, value) => { try { value == null ? localStorage.removeItem(key) : localStorage.setItem(key, value); } catch {} };
const recall = key => { try { return localStorage.getItem(key); } catch { return null; } };

// ---------- Inloggning ----------
let client;
async function startLogin() {
  await new Promise((ok, fail) => {
    const s = document.createElement("script");
    s.src = "msal-browser.min.js"; s.onload = ok; s.onerror = fail;
    document.head.append(s);
  });
  client = new msal.PublicClientApplication({
    auth: {
      clientId: CONFIG.clientId,
      authority: "https://login.microsoftonline.com/" + CONFIG.tenantId,
      redirectUri: location.origin + location.pathname
    },
    cache: { cacheLocation: "localStorage" }
  });
  await client.initialize();
  const back = await client.handleRedirectPromise();
  if (back) { client.setActiveAccount(back.account); remember("user", back.account.username); }
  else if (client.getAllAccounts()[0]) client.setActiveAccount(client.getAllAccounts()[0]);
}
async function token() {
  const scopes = ["Files.ReadWrite"], account = client.getActiveAccount();
  if (account) {
    try {
      return (await client.acquireTokenSilent({
        scopes, account, cacheLookupPolicy: msal.CacheLookupPolicy.AccessTokenAndRefreshToken
      })).accessToken;
    } catch (e) {
      if (!navigator.onLine || /network|timeout/i.test(e.errorCode || "")) throw { status: 0 };
    }
  }
  // Formuläret ligger kvar i telefonen medan inloggningen visas.
  await client.acquireTokenRedirect({ scopes, loginHint: recall("user") || undefined });
  return new Promise(() => {});
}

// ---------- Excel ----------
async function graph(method, path, body) {
  const file = CONFIG.excelFile.split("/").map(encodeURIComponent).join("/");
  const bearer = await token();
  let r;
  try {
    r = await fetch(`https://graph.microsoft.com/v1.0/me/drive/root:/${file}:/workbook/tables/${path}`, {
      method,
      headers: { Authorization: "Bearer " + bearer, "Content-Type": "application/json" },
      body: body && JSON.stringify(body)
    });
  } catch { throw { status: 0 }; }
  if (!r.ok) throw { status: r.status, detail: await r.text() };
  return r.status === 204 ? null : r.json();
}
const excel = {
  rows: async table => (await graph("GET", table + "/dataBodyRange?$select=values")).values,
  add: row => graph("POST", "Tid/rows", { values: [row] }),
  change: (i, row) => graph("PATCH", "Tid/rows/" + i, { values: [row] }),
  remove: i => graph("DELETE", "Tid/rows/" + i)
};

// ---------- Testläge ----------
const sample = () => {
  const d = n => toSerial(today()) - n;
  return [
    [d(5), "Villa Ekbacken", 8, 42, "Rivning av gammalt kök", "id-a"],
    [d(2), "Brf Solsidan", 6.5, 18, "Bytte två fönster", "id-b"],
    [d(1), "Villa Ekbacken", 7.5, 42, "Satte stommar i köket", "id-c"],
    [d(1), "Lagret i Hamnen", 1, "", "Möte om offert", "id-d"]
  ];
};
let fake = null;
const plain = row => row.map(v => typeof v === "string" ? v.replace(/^'/, "") : v);
const pretend = {
  rows: async table => {
    if (table === "Projekt") return [["Villa Ekbacken"], ["Brf Solsidan"], ["Lagret i Hamnen"]];
    if (!fake) { try { fake = JSON.parse(recall("demo")); } catch {} fake = fake || sample(); }
    return fake;
  },
  add: async row => { fake.push(plain(row)); remember("demo", JSON.stringify(fake)); },
  change: async (i, row) => { fake[i] = plain(row); remember("demo", JSON.stringify(fake)); },
  remove: async i => { fake.splice(i, 1); remember("demo", JSON.stringify(fake)); }
};
const book = demo ? pretend : excel;

// ---------- Läsa och spara ----------
const isEmpty = row => row.every(v => v === "" || v == null);
function setEntries(rows) {
  entries = rows.filter(r => !isEmpty(r) && r[5] !== "").map(r => ({
    date: fromSerial(r[0]), project: String(r[1]), hours: r[2], km: r[3], comment: String(r[4]), id: String(r[5])
  }));
  // Nyast datum först. Samma dag: senast inlagd först.
  entries = entries.map((e, i) => [e, i]).sort((a, b) => b[0].date.localeCompare(a[0].date) || b[1] - a[1]).map(x => x[0]);
  draw();
}
// Raden letas alltid upp på nytt, så det gör inget om han sorterat om i Excel.
// Samma Id skrivs aldrig två gånger, även om svaret försvann på vägen förra gången.
async function store(row) {
  const rows = await book.rows("Tid");
  let i = rows.findIndex(r => String(r[5]) === row[5]);
  if (i < 0 && editing) throw { status: "gone" };
  if (i < 0) i = rows.findIndex(isEmpty);       // en ny tabell börjar med en tom rad
  await (i < 0 ? book.add(row) : book.change(i, row));
}
async function erase(which) {
  const i = (await book.rows("Tid")).findIndex(r => String(r[5]) === which);
  if (i >= 0) await book.remove(i);
}

// ---------- Skärmen ----------
function say(text, bad) { $("msg").textContent = text; $("msg").classList.toggle("bad", !!bad); }
function explain(e) {
  console.error(e);
  const s = e && e.status;
  if (s === 0) return "Ingen kontakt med internet.";
  if (s === "gone") return "Posten finns inte längre i Excel-filen.";
  if (s === 404) return `Hittar inte ${CONFIG.excelFile} i OneDrive, eller så saknas en tabell i den.`;
  if (s === 409 || s === 423) return "Excel-filen är låst. Stäng den på datorn och försök igen.";
  if (s === 401 || s === 403) return "Du har inte behörighet till Excel-filen.";
  if (s === 429 || s >= 500) return "Excel svarar inte just nu. Försök igen om en stund.";
  return "Något gick fel. Försök igen.";
}
function busy(on) { for (const b of document.querySelectorAll("button")) b.disabled = on; }

function setProject(name) {
  if (name && ![...$("project").options].some(o => o.value === name)) $("project").add(new Option(name, name));
  $("project").value = name || "";
}
function fill(e) {
  setProject(e.project);
  $("hours").value = show(e.hours); $("km").value = show(e.km);
  $("date").value = e.date; $("comment").value = e.comment;
}
function mode(on) {
  editing = on;
  $("title").textContent = on ? "Ändra post" : "Tidrapport";
  $("save").textContent = on ? "Spara ändring" : "Spara";
  $("cancel").hidden = $("remove").hidden = !on;
}
function clearForm() {
  mode(false); id = newId(); dateTouched = false;
  fill({ project: recall("project"), hours: "", km: "", date: today(), comment: "" });
  remember("draft", null);
}
function keepDraft() {
  remember("draft", JSON.stringify({
    id, editing, dateTouched, project: $("project").value, hours: $("hours").value,
    km: $("km").value, date: $("date").value, comment: $("comment").value
  }));
}
function dayName(iso) {
  if (iso === today()) return "I dag";
  const d = new Date(iso + "T12:00:00");
  if (isNaN(d)) return iso;
  const s = d.toLocaleDateString("sv-SE", { weekday: "long", day: "numeric", month: "long" });
  return s[0].toUpperCase() + s.slice(1);
}
function draw() {
  const list = $("list"); list.replaceChildren();
  if (!entries.length) { list.textContent = "Här visas det du sparar."; return; }
  let day, ul;
  for (const e of entries.slice(0, SHOWN)) {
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
    b.onclick = () => { id = e.id; dateTouched = true; fill(e); mode(true); say(""); keepDraft(); scrollTo(0, 0); };
    li.append(b); ul.append(li);
  }
}

async function refresh() {
  const projects = (await book.rows("Projekt")).map(r => String(r[0]).trim()).filter(Boolean);
  const chosen = $("project").value;
  $("project").replaceChildren(new Option("Välj projekt", ""), ...projects.map(p => new Option(p, p)));
  setProject(editing || projects.includes(chosen) ? chosen : "");
  setEntries(await book.rows("Tid"));
  last = Date.now();
}

$("form").onsubmit = async ev => {
  ev.preventDefault();
  const hours = toNumber($("hours").value), km = toNumber($("km").value);
  const stop = (field, text) => { say(text, true); $(field).focus(); };
  if (!$("project").value) return stop("project", "Välj ett projekt.");
  if (Number.isNaN(hours) || hours > 24) return stop("hours", "Skriv timmar som 7,5. Högst 24.");
  if (Number.isNaN(km)) return stop("km", "Skriv km som en siffra.");
  if (!hours && !km) return stop("hours", "Fyll i timmar.");
  if (!$("date").value) return stop("date", "Välj ett datum.");
  const project = $("project").value, changed = editing;
  const row = [toSerial($("date").value), asText(project), hours, km, asText($("comment").value.trim()), id];
  keepDraft(); busy(true); say("Sparar …");
  try {
    await store(row);
    remember("project", project);
    clearForm();
    say(changed ? "Ändringen är sparad." : "Sparat.");
    $("hours").blur();
  } catch (e) { say(explain(e) + " Det du skrev är kvar här.", true); busy(false); return; }
  try { setEntries(await book.rows("Tid")); }
  catch (e) { console.error(e); say("Sparat, men listan kunde inte uppdateras."); }
  busy(false);
};
$("cancel").onclick = () => { clearForm(); say(""); };
$("remove").onclick = () => {
  $("askText").textContent = `Ta bort ${$("project").value}, ${dayName($("date").value).toLowerCase()}?`;
  $("ask").showModal();
};
$("no").onclick = () => $("ask").close();
$("yes").onclick = async () => {
  $("ask").close(); busy(true); say("Tar bort …");
  try { await erase(id); clearForm(); setEntries(await book.rows("Tid")); say("Borttagen."); }
  catch (e) { say(explain(e), true); }
  busy(false);
};
$("form").addEventListener("input", e => { if (e.target.id === "date") dateTouched = true; say(""); keepDraft(); });

// Appen kan ligga öppen i flera dagar: rätta datumet och hämta nytt när den visas igen.
document.addEventListener("visibilitychange", () => {
  if (document.hidden) return;
  if (!editing && !dateTouched) $("date").value = today();
  if (Date.now() - last > 60000 && !$("save").disabled) refresh().catch(e => say(explain(e), true));
});

(async () => {
  $("demo").hidden = !demo;
  clearFormKeepingDraft();
  busy(true); say("Hämtar …");
  try { if (!demo) await startLogin(); await refresh(); say(""); }
  catch (e) { say(explain(e), true); }
  busy(false);
})();
function clearFormKeepingDraft() {
  let d = null;
  try { d = JSON.parse(recall("draft")); } catch {}
  clearForm();
  if (!d) return;
  id = d.id; dateTouched = d.dateTouched; mode(d.editing);
  fill({ ...d, date: d.dateTouched ? d.date : today() });
  keepDraft();
}
}
