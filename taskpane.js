/* Send to Wunderbuild: Outlook task pane. Uses the Wunderbuild public API (beta). */
const APP_VERSION = "1.140"; // bump with every change sent to GitHub; must match data-v in taskpane.html
const DEFAULT_BASE = "https://wb-proxy.tallwood.workers.dev/api";
// The Worker moved from wb-proxy.jason-984.workers.dev to wb-proxy.tallwood.workers.dev (2026-11-04). A saved address that still
// uses the old one is switched over (this computer and the Outlook roaming copy that the automatic handler reads).
const OLD_WORKER_HOST = "wb-proxy.jason-984.workers.dev", NEW_WORKER_HOST = "wb-proxy.tallwood.workers.dev";
const moveWorkerHost = (u) => String(u || "").split(OLD_WORKER_HOST).join(NEW_WORKER_HOST);
const missingEls = {}; // a page kept from an older version may lack newer controls: they get a harmless stand-in instead of crashing the panel
const $ = (id) => document.getElementById(id) || (missingEls[id] || (missingEls[id] = document.createElement("div")));
const store = {
  get: (k) => { try { return localStorage.getItem(k); } catch { return null; } },
  set: (k, v) => { try { localStorage.setItem(k, v); } catch { /* storage unavailable */ } },
  remove: (k) => { try { localStorage.removeItem(k); } catch { /* storage unavailable */ } },
  keys: () => { try { return Object.keys(localStorage); } catch { return []; } },
};
// Removes every saved item whose name matches the test.
const purge = (test) => store.keys().filter(test).forEach((k) => store.remove(k));
// A short record of what the add-in did and what went wrong, for the troubleshooting report (never holds the key).
const DIAG_KEY = "wb_diag_log", DIAG_MAX = 120;
let diagLog = [];
try { diagLog = JSON.parse(store.get(DIAG_KEY) || "[]").slice(-DIAG_MAX); } catch { diagLog = []; }
function diag(kind, msg) {
  try {
    diagLog.push({ t: Date.now(), k: kind, m: String(msg).replace(/\s+/g, " ").slice(0, 300) });
    if (diagLog.length > DIAG_MAX) diagLog = diagLog.slice(-DIAG_MAX);
    store.set(DIAG_KEY, JSON.stringify(diagLog));
  } catch { /* logging must never get in the way */ }
}
try {
  window.addEventListener("error", (e) => diag("script error", `${e.message} (${(e.filename || "").split("/").pop()}:${e.lineno})`));
  window.addEventListener("unhandledrejection", (e) => diag("script error", `unhandled: ${e.reason && e.reason.message ? e.reason.message : e.reason}`));
} catch { /* not a browser page */ }
let job = null; // { _id, name }

function setStatus(msg, kind = "") { const s = $("status"); s.textContent = msg; s.className = kind; if (kind === "err" && msg) diag("problem", msg); }
function base() { return ($("base").value.trim() || DEFAULT_BASE).replace(/\/+$/, ""); }
// Finds a folder by name in a list of options: an exact top-level match first, otherwise one nested inside another folder.
function findNamedOption(options, name) {
  const list = [...options], want = name.toLowerCase();
  return list.find((o) => o.text.trim().toLowerCase() === want) || list.find((o) => new RegExp(`(^|/ )${name}$`, "i").test(o.text.trim()));
}
const isPdfDoc = (d) => /\.pdf$/i.test((d && d.name) || ""), isEmlDoc = (d) => /\.eml$/i.test((d && d.name) || "");
let repliedOnly = false; // filed because a reply to it was saved
let foldersFailed = false, foldersPending = false; // the job's folder list could not be loaded
let savedBy = ""; // who filed it, when Wunderbuild says (or this PC remembers saving it itself)
let resaveNext = false; // set by "Resave Email": the next save replaces the copy already in Wunderbuild
let dupFound = false, savedAt = null, attOpen = false; // savedAt: when the email was filed; attOpen: "Save Attachments Only" pressed
function docSavedBy(d) { // Wunderbuild may name the creator under a few different fields; a name is shown only if one is there
  for (const k of ["createdBy", "uploadedBy", "creator", "user", "owner", "author"]) {
    const v = d && d[k];
    if (typeof v === "string" && v && !/^[0-9a-f]{24}$/i.test(v)) return v.slice(0, 40);
    if (v && typeof v === "object") { const n = v.name || v.fullName || [v.firstName, v.lastName].filter(Boolean).join(" ") || v.displayName; if (n) return String(n).slice(0, 40); }
  }
  return "";
}
const fmtSaved = (d) => d.toLocaleString("en-AU", { weekday: "short", day: "numeric", month: "short", year: "numeric", hour: "numeric", minute: "2-digit" });
// Wunderbuild documents do not report a creation time here, but their ids (MongoDB ObjectIds) start with one.
function docSavedAt(d) {
  const t = d.createdAt || d.dateCreated || d.uploadedAt;
  if (t && !isNaN(new Date(t))) return new Date(t);
  const m = /^[0-9a-f]{24}$/i.exec(d._id || "");
  return m ? new Date(parseInt(d._id.slice(0, 8), 16) * 1000) : null;
}
const canSendFromAddin = () => { const it = Office.context.mailbox.item; return !!it && typeof it.sendAsync === "function"; }; // classic Outlook cannot
function refreshSend() {
  const ready = !!(job && $("name").value.trim()) && !foldersFailed && !foldersPending;
  const compose = isCompose();
  const attOn = !compose && selectedAttachments().length > 0;
  const btn = $("send");
  if (dupFound && !compose && !(attOn && ready)) { btn.textContent = "Sent to Wunderbuild"; btn.className = "done"; btn.disabled = true; }
  else {
    btn.className = "";
    btn.textContent = dupFound && !compose ? "Save Attachments" : compose ? (canSendFromAddin() ? "Save and Send" : "Save to Wunderbuild") : "Send to Wunderbuild";
    btn.disabled = !ready || sending; // not while an attachment is being added or a save is running
  }
  $("pcBtn").disabled = sending; $("browseBtn").disabled = !job || sending;
  // Already filed: hide the saving settings; "Save Attachments Only" brings back the attachment ones.
  const filed = dupFound && !compose;
  $("main").className = filed ? (attOpen ? "filed attopen" : "filed") : "";
  $("savedNote").textContent = filed ? (savedAt ? `${repliedOnly ? "Reply saved" : "Saved"} to Wunderbuild on ${fmtSaved(savedAt)}${savedBy ? ` by ${savedBy}` : ""}` : "Already saved to Wunderbuild") : "";
  $("attOnlyBtn").hidden = !(filed && !attOpen && currentAtts.length > 0);
  $("resaveBtn").hidden = !(filed && !!job); $("resaveBtn").disabled = sending;
  $("openWbBtn").hidden = !(filed && !!job);
}

// Wunderbuild limits how fast requests can be made, so at most 4 run at once, and a "429 Too Many Requests" reply
// is retried (twice at most) after at least 5 seconds (nothing has been done by the server when it says that, so retrying is safe).
// Background work (listing every folder of a job, indexing file names) goes in the "low" line, so what the person is
// waiting for (checking whether an email is saved, picking a folder, saving) is never held up behind it.
// Background work runs at most 2 at a time, and everything in the background line stops for 60 seconds after any
// "429 Too Many Requests", so a long folder walk can no longer use up Wunderbuild's limit for the person's own save.
let apiActive = 0, apiLowActive = 0, apiLowPause = 0, apiPumpTimer = null; const apiQueue = [], apiLowQueue = [];
let apiLast = { wait: 0, took: 0 }; // timing of the latest call, for the Troubleshooter
function apiPump() {
  while (apiActive < 4) {
    let next = apiQueue.shift();
    if (!next) {
      if (apiLowActive >= 2 || !apiLowQueue.length) break;
      const left = apiLowPause - Date.now();
      if (left > 0) { clearTimeout(apiPumpTimer); apiPumpTimer = setTimeout(apiPump, left + 25); break; }
      next = apiLowQueue.shift();
    }
    next();
  }
}
const apiSlot = (low) => new Promise((go) => { (low ? apiLowQueue : apiQueue).push(() => { apiActive++; if (low) apiLowActive++; go(); }); apiPump(); });
const apiFree = (low) => { apiActive--; if (low) apiLowActive--; apiPump(); };
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const plainError = (t) => String(t || "").replace(/<[^>]*>/g, " ").replace(/\s+/g, " ").trim().slice(0, 200);
const API_TIMEOUT_MS = 50000; // the Worker gives up on Wunderbuild at 40 s and says so; this is the add-in's own last limit
async function api(path, opts = {}) {
  const low = !!opts.low; if (low) { opts = { ...opts }; delete opts.low; }
  const key = $("key").value.trim();
  if (!key) { $("settings").open = true; throw new Error("Add your Wunderbuild API key under API settings."); }
  if (!/^https:\/\//i.test(base())) throw new Error("The API base URL must start with https:// (the key is never sent over an unprotected link).");
  for (let attempt = 0; ; attempt++) {
    let res;
    const queuedAt = Date.now();
    await apiSlot(low);
    const began = Date.now(), waited = began - queuedAt;
    try {
      res = await fetch(base() + path, {
        signal: AbortSignal.timeout(API_TIMEOUT_MS), // never wait for ever: a stuck request would freeze the panel
        ...opts,
        headers: { "x-api-key": key, "Content-Type": "application/json", ...(opts.headers || {}) },
      });
    } catch (err) {
      if (err && (err.name === "TimeoutError" || err.name === "AbortError")) {
        diag("network", `${opts.method || "GET"} ${path.split("?")[0]} gave no answer in ${Math.round((Date.now() - began) / 1000)} s`);
        throw new Error(`Wunderbuild did not answer in ${Math.round(API_TIMEOUT_MS / 1000)} seconds (it may be busy). Nothing was lost: wait a minute and try again.`);
      }
      diag("network", `${opts.method || "GET"} ${path.split("?")[0]} failed after ${Date.now() - began} ms (${err && err.message})`);
      throw new Error(`Request to ${base()}${path.split("?")[0]} was blocked or failed (${err && err.message}). Check the API base URL and the proxy settings.`);
    } finally { apiFree(low); }
    apiLast = { wait: waited, took: Date.now() - began };
    if (waited > 1500 || apiLast.took > 2500) diag("slow", `${opts.method || "GET"} ${path.split("?")[0]}: waited ${waited} ms in line, answered in ${apiLast.took} ms`);
    if (!res.ok) diag("api", `${opts.method || "GET"} ${path.split("?")[0]} -> ${res.status} after ${Date.now() - began} ms${attempt ? ` (try ${attempt + 1})` : ""}`);
    if (res.status === 429) {
      apiLowPause = Math.max(apiLowPause, Date.now() + 60000); // background work waits a minute
      if (attempt < 2) { // at most two more tries, never sooner than 5 seconds
        const ra = Number(res.headers && res.headers.get && res.headers.get("retry-after"));
        await sleep(Math.min(30000, Math.max(5000, ra > 0 ? ra * 1000 : 0) + Math.random() * 400));
        continue;
      }
    }
    if (res.status === 502 || res.status === 504) throw new Error(plainError(await res.text()) || "Wunderbuild did not answer in time. Wait a minute and try again.");
    if (res.status === 403) { // a key that lacks a permission, or a token with no Wunderbuild key behind it: say so in plain words
      const t = plainError(await res.text());
      if (/does not have .*access/i.test(t)) throw new Error(`Wunderbuild says this API key is missing a permission ("${t}"). Ask Jason to add it for your key (Wunderbuild, Settings, Integrations, API).`);
      if (/isn't linked to a Wunderbuild key|could not be read/i.test(t)) throw new Error(t);
      throw new Error(`Wunderbuild returned 403: ${t}`);
    }
    if (!res.ok) throw new Error(res.status === 429 ? "Wunderbuild is busy (too many requests). Wait a few seconds and try again." : `Wunderbuild returned ${res.status}: ${plainError(await res.text())}`);
    return res.status === 204 ? null : res.json();
  }
}

/* ---------- conversation record ---------- */
const CONV_PREFIX = "wb_conv_", CONV_MAX_AGE = 90 * 864e5, CONV_MAX_COUNT = 500;

function saveConvRecord(convId, j) {
  if (!convId || !j) return;
  store.set(CONV_PREFIX + convId, JSON.stringify({ at: Date.now(), j: { _id: j._id, name: j.name, jobNumber: j.jobNumber } }));
}
// Remembers that a reply in this conversation was saved, so the email that was replied to shows as saved too.
function saveReplyRecord(convId, j) {
  if (convId && j) store.set(CONV_PREFIX + "reply_" + convId, JSON.stringify({ at: Date.now(), jobId: j._id }));
}
function getReplyRecord(convId) {
  if (!convId) return null;
  try { const r = JSON.parse(store.get(CONV_PREFIX + "reply_" + convId) || "null"); if (r && r.jobId && Date.now() - r.at < CONV_MAX_AGE) return r; } catch { /* ignore */ }
  return null;
}
function getConvRecord(convId) {
  if (!convId) return null;
  try {
    const r = JSON.parse(store.get(CONV_PREFIX + convId) || "null");
    if (r && r.j && r.j._id && Date.now() - r.at < CONV_MAX_AGE) return r;
  } catch { /* ignore bad record */ }
  return null;
}
// Drops conversation records older than 90 days, and the oldest ones beyond 500.
function pruneConv() {
  const recs = [];
  for (const k of store.keys().filter((k) => k.startsWith("wb_sent_") || k.startsWith(SAVED_PREFIX))) { // sent-copy memory: same 90 days
    try { const r = JSON.parse(store.get(k)); if (!(r && r.at && Date.now() - r.at < CONV_MAX_AGE)) store.remove(k); } catch { store.remove(k); }
  }
  for (const k of store.keys().filter((k) => k.startsWith(CONV_PREFIX))) {
    try {
      const r = JSON.parse(store.get(k));
      if (r && r.at && Date.now() - r.at < CONV_MAX_AGE) recs.push({ k, at: r.at }); else store.remove(k);
    } catch { store.remove(k); }
  }
  recs.sort((a, b) => b.at - a.at).slice(CONV_MAX_COUNT).forEach((r) => store.remove(r.k));
}
const fmtDate = (t) => new Date(t).toLocaleDateString("en-AU", { day: "numeric", month: "short", year: "numeric" });

/* ---------- the open email (read mode) or draft (compose mode) ---------- */
const isCompose = () => { const it = Office.context.mailbox.item; return !!it && typeof it.subject === "object"; };
let cur = null; // snapshot of the email the panel is showing
const asyncVal = (fn) => new Promise((resolve) => { try { fn((r) => resolve(r.status === Office.AsyncResultStatus.Succeeded ? r.value : undefined)); } catch { resolve(undefined); } });
const newId = () => {
  const a = new Uint8Array(5);
  try { crypto.getRandomValues(a); } catch { for (let i = 0; i < a.length; i++) a[i] = Math.floor(Math.random() * 256); }
  return [...a].map((b) => b.toString(16).padStart(2, "0")).join("");
};
function readSnapshot() { // an email being read: all details are available straight away
  const it = Office.context.mailbox.item;
  if (!it) return null;
  return { compose: false, subject: it.subject || "", from: it.from, to: it.to || [], cc: it.cc || [], bcc: [],
    date: it.dateTimeCreated ? new Date(it.dateTimeCreated) : new Date(), attachments: it.attachments || [],
    conversationId: it.conversationId, internetMessageId: it.internetMessageId, wbId: null, props: null };
}
async function loadDraftSnapshot() { // an email being written: details are read from Outlook one by one
  const it = Office.context.mailbox.item;
  if (!it) return null;
  const [subject, from, to, cc, bcc, atts, props] = await Promise.all([
    asyncVal((cb) => it.subject.getAsync(cb)), asyncVal((cb) => it.from.getAsync(cb)),
    asyncVal((cb) => it.to.getAsync(cb)), asyncVal((cb) => it.cc.getAsync(cb)), asyncVal((cb) => it.bcc.getAsync(cb)),
    asyncVal((cb) => it.getAttachmentsAsync(cb)), asyncVal((cb) => it.loadCustomPropertiesAsync(cb)),
  ]);
  let wbId = props ? props.get("wbId") : null; // a draft's own reference, kept on the draft so saving twice is recognised
  if (!wbId) { wbId = newId(); if (props) { props.set("wbId", wbId); props.saveAsync(() => {}); } }
  const me = Office.context.mailbox.userProfile;
  return { compose: true, subject: subject || "", from: from || (me ? { displayName: me.displayName, emailAddress: me.emailAddress } : null),
    to: to || [], cc: cc || [], bcc: bcc || [], date: new Date(), attachments: atts || [],
    conversationId: it.conversationId || undefined, internetMessageId: undefined, wbId, props,
    savedBefore: !!(props && props.get("wbSaved")) }; // false for a brand new draft: nothing of it can be in Wunderbuild yet
}

// Runs whenever an email is opened: fills in the job from an earlier email in the same
// conversation (saved on this computer), or else from the subject.
let fillRun = 0;
async function smartFill() {
  const run = ++fillRun;
  if (!cur) return;
  const rec = job ? null : getConvRecord(cur.conversationId);
  if (rec) {
    await chooseJob(rec.j);
    if (run !== fillRun) return; // another email was selected meanwhile
    $("convFound").hidden = false; $("convFound").title = `Job filled in from an earlier email in this conversation, saved ${fmtDate(rec.at)}. Check it is correct.`;
    return;
  }
  // Not saved from this computer: someone else may have saved this thread (the Worker's shared thread list).
  const shared = job ? null : await threadJobFromWorker();
  if (run !== fillRun || job) return;
  if (shared) {
    let jobs = null; try { jobs = await loadAllJobs(); } catch { /* the job list is needed to show the job */ }
    if (run !== fillRun || job) return;
    const j = (jobs || []).find((x) => x._id === shared.job);
    if (j) {
      await chooseJob(j);
      if (run !== fillRun) return;
      $("convFound").hidden = false; $("convFound").title = `Job filled in because an email in this thread was saved to it (by you or a colleague) on ${fmtDate(shared.at)}. Check it is correct.`;
      return;
    }
  }
  await autoMatch();
}

/* ---------- job search ---------- */
let timer;
$("chosen").addEventListener("click", () => { if ($("chosen").disabled) return; clearJob(); $("q").focus(); });
$("q").addEventListener("input", () => { clearTimeout(timer); timer = setTimeout(searchJobs, 300); });

// The full job number as Wunderbuild shows it, e.g. J-01053
const fullJobNo = (j) => (j && j.jobNumber ? "J-" + String(j.jobNumber).replace(/\D/g, "").padStart(5, "0") : "");
function renderJobList(jobs, keepOrder) { // keepOrder: suggestions already in order of likelihood (recent jobs, people)
  const list = $("jobs");
  list.textContent = "";
  const byName = (a, b) => String(a.name || "").localeCompare(String(b.name || ""), undefined, { numeric: true, sensitivity: "base" });
  for (const j of keepOrder ? jobs : [...jobs].sort(byName)) {
    const li = document.createElement("li");
    const b = document.createElement("button");
    b.type = "button";
    b.textContent = `${fullJobNo(j) ? fullJobNo(j) + " " : ""}${j.name || "Untitled job"}`;
    if (j.address) { const s = document.createElement("small"); s.textContent = j.address; b.appendChild(s); }
    b.addEventListener("click", () => { jobAuto = false; chooseJob(j); });
    li.appendChild(b); list.appendChild(li);
  }
}

/* ---------- job details in the subject (emails being written only) ---------- */
let appliedPrefix = ""; // the text this add-in last put at the start of the subject
function subjectPrefixOn() { return isCompose() && $("subjPrefix").checked; }
// Which job details go in the subject (Settings): kept on this computer.
function subjOpts() { return { num: store.get("wb_sj_num") !== "0", name: store.get("wb_sj_name") !== "0", addr: store.get("wb_sj_addr") === "1" }; }
const subjectJobName = (j) => String((j && j.name) || "").replace(/\s*[-–]\s*D\s*$/i, "").trim(); // the job name as used in subjects: drops a trailing "- D"
// The address as written in subjects: a "#" in front of the house number (Jason, 18 Dec 2026): "#162 Geographe Bay Road", "#3/12 Smith St".
// An address that does not start with a number ("Lot 100 ...") or already has the "#" is left as it is.
const subjectAddress = (j) => String((j && j.address) || "").replace(/\s+/g, " ").trim().replace(/^(\d)/, "#$1");
function buildPrefix(j) { // e.g. "[J-01067 - Smith - #12 Example Street]": square brackets, hyphens between the chosen details
  const o = subjOpts();
  const name = subjectJobName(j);
  const parts = [o.num && fullJobNo(j), o.name && name, o.addr && subjectAddress(j)].filter(Boolean);
  return parts.length ? `[${parts.join(" - ")}]` : "";
}
const PREFIX_GAP = "  "; // two spaces between the closing bracket and the person's own words (Jason, 18 Dec 2026)
// Does the subject (after any Re:/Fwd:) already start with this job's number, in any layout?
// "J-01041 - Hann - …", "J-01041 Hann - …" and older ones with an address all count, so nothing is ever added twice.
function hasJobPrefix(subject, j) {
  const want = j && j.jobNumber ? parseInt(String(j.jobNumber).replace(/\D/g, ""), 10) : NaN;
  const t = String(subject || "").replace(LEAD_RE, "").trim();
  const m = /^J-?\s?0*(\d+)(?!\d)/i.exec(t);
  if (m && !isNaN(want) && parseInt(m[1], 10) === want) return true;
  const b = BRACKET_LEAD.exec(t); // "[J-01041 - Name] ..." (also with the number switched off: "[Name - Address] ...")
  if (!b || !j) return false;
  const bn = b[1].match(/J-?\s?0*(\d+)(?!\d)/i);
  if (bn) return !isNaN(want) && parseInt(bn[1], 10) === want;
  // the name is compared as written in subjects (without a trailing "- D"), so "[Zoller - 162 Geographe Bay Road]" matches the job "Zoller - D"
  const inner = norm(b[1]), nm = norm(subjectJobName(j)), nmFull = norm(j.name), ad = norm(j.address);
  return !!inner && ((!!nm && inner.includes(nm)) || (!!nmFull && inner.includes(nmFull)) || (!!ad && inner.includes(ad)));
}
const BRACKET_LEAD = /^\[([^\]]*)\]\s*/;
const JOB_LEAD = /^J-?\d{4,}(?:\s*[-–]\s*|\s+)((?:(?!\s[-–]\s).)*?)(?:\s+[-–]\s+|\s*$)/i; // keep in step with JOB_LEAD in thread.js
const LEAD_RE = /^(\s*(?:(?:re|fw|fwd|aw|sv|vs)\s*:\s*)+)/i; // "Re: ", "Fwd: " etc. put in front by replying or forwarding
function splitSubject(subject) { // { lead: "Re: ", rest: the subject without that lead or the job details }
  let t = subject || "", lead = "";
  const l = LEAD_RE.exec(t);
  if (l) { lead = l[1]; t = t.slice(lead.length); }
  // Take off EVERY copy of job details at the front (an email replied to more than once, or one already doubled, can carry two):
  // what this add-in put there; "[J-01041 - Name] " (since v1.70) or a bracket naming this job, also from an email being
  // replied to or forwarded; and older layouts "J-01067 - Name (#12 Street, SUBURB) - ".
  for (let i = 0; i < 5; i++) {
    let next = t;
    const b = BRACKET_LEAD.exec(t);
    if (appliedPrefix && t.startsWith(appliedPrefix)) next = t.slice(appliedPrefix.length).replace(/^[\s:\-–]+/, "");
    else if (b && (/J-?\s?0*\d{4,}/i.test(b[1]) || (job && hasJobPrefix(t, job)))) next = t.slice(b[0].length);
    else { const m = JOB_LEAD.exec(t); if (m) next = t.slice(m[0].length); }
    if (next === t) break;
    t = next;
  }
  return { lead, rest: t };
}
function stripPrefix(subject) { const p = splitSubject(subject); return p.lead + p.rest; } // keeps any "Re: " in front
let subjRun = 0, subjBusy = false;
async function applySubjectPrefix(remove, force) {
  if (!isCompose() || !cur) return;
  const run = ++subjRun;
  $("subjNote").textContent = "";
  try {
    const it = Office.context.mailbox.item;
    const now = await asyncVal((cb) => it.subject.getAsync(cb));
    if (run !== subjRun || now == null) return;
    // Job details already in the subject (a reply or forward, or added earlier) are always rewritten to match the
    // Settings switches, and never doubled: every copy at the front is taken off and one is put back.
    const { lead, rest } = splitSubject(now); // a "Re: " / "Fwd: " in front is kept; another job's details are replaced, never doubled
    const prefix = remove || !job ? "" : buildPrefix(job);
    const next = prefix ? `${lead}${prefix}${PREFIX_GAP}${rest}` : lead + rest; // e.g. "[J-01041 - Hann]  " then the person's own words
    appliedPrefix = prefix;
    if (!remove && job && !prefix) $("subjNote").textContent = "No job details are selected for the subject. Turn some on in Settings.";
    if (next.trimEnd() === now.trimEnd()) return; // Outlook may trim the trailing space
    cur.subject = next; subjBusy = true; // so the live watcher does not treat this as the person typing
    await new Promise((resolve, reject) => it.subject.setAsync(next, (r) => (r.status === Office.AsyncResultStatus.Succeeded ? resolve() : reject(new Error((r.error && r.error.message) || "Outlook refused")))));
    if (!nameEdited) { $("name").value = suggestName(); refreshSend(); }
  } catch (e) { $("subjNote").textContent = `Could not change the subject: ${e && e.message ? e.message : e}`; }
  finally { if (run === subjRun) subjBusy = false; }
}

let searchRun = 0;
// Typing in the search box answers from the job list saved on this PC at once (job details only; no folders, no waiting
// for Wunderbuild). Wunderbuild is asked only when nothing saved matches, or when no list is saved yet.
function localJobMatches(q) {
  const words = wordsOf(q);
  if (!words.length || !jobsCache) return null;
  const digits = q.replace(/\D/g, "").replace(/^0+/, "");
  // A search word must be the START of a word (so "han" finds Hann, not Chang or Shannon). Job number: any 3+ digit part.
  const starts = (hay, w) => hay.some((x) => x.startsWith(w));
  const fit = (j, fields) => {
    const hay = wordsOf(fields(j).filter(Boolean).join(" "));
    return words.every((w) => starts(hay, w) || (digits.length >= 3 && w === q.replace(/\D/g, "").replace(/^0+/, "") && String(j.jobNumber || "").replace(/\D/g, "").replace(/^0+/, "").includes(digits)));
  };
  // What the list shows (job number, name, address) comes first; client and city only if nothing shown matches.
  const shown = jobsCache.filter((j) => fit(j, (x) => [fullJobNo(x), x.jobNumber, x.name, x.address]));
  if (shown.length) return shown.slice(0, 15);
  return jobsCache.filter((j) => fit(j, (x) => { const c = x.client || {}; return [x.city, c.firstName, c.lastName, c.businessName]; })).slice(0, 15);
}
async function searchJobs() {
  const run = ++searchRun, q = $("q").value.trim();
  $("jobs").textContent = "";
  if (!q) { setStatus(""); return; }
  try {
    if (!jobsCache) { try { await loadAllJobsQuick(); } catch { /* no saved list yet: ask Wunderbuild below */ } }
    if (run !== searchRun) return;
    const local = localJobMatches(q);
    if (local && local.length) { setStatus(""); renderJobList(local); loadAllJobs().catch(() => {}); return; } // quiet refresh if the list is old
    setStatus(local ? "Not in the saved list. Checking Wunderbuild…" : "Searching…", "busy");
    const data = await api(`/jobs?page=1&limit=15&search=${encodeURIComponent(q)}`);
    if (run !== searchRun) return; // a newer search is running
    setStatus(data.result.length ? "" : "No jobs found.");
    renderJobList(data.result);
  } catch (e) { if (run === searchRun) setStatus(e.message, "err"); }
}
// Reads the saved job list from this PC without calling Wunderbuild.
async function loadAllJobsQuick() {
  try {
    const c = JSON.parse(store.get(JOBS_KEY) || "null");
    if (c && Array.isArray(c.jobs) && Date.now() - c.at < 864e5) { jobsCache = c.jobs; jobsAt = c.at; }
  } catch { /* ignore bad saved copy */ }
}

/* ---------- match the email subject to a job ---------- */
const STOP = new Set(["the","and","for","job","site","residence","house","home","lot","unit","street","st","road","rd","avenue","ave","drive","dr","court","ct","place","pl","lane","ln","way","close","cl","crescent","cres","new","build","project","extension","renovation","stage","re","fw","fwd"]);
const norm = (s) => (s || "").toLowerCase().normalize("NFKD").replace(/[\u0300-\u036f]/g, "").replace(/&/g, " and ").replace(/[^a-z0-9]+/g, " ").trim();
const wordsOf = (s) => norm(s).split(" ").filter(Boolean);
let jobsCache = null, jobsAt = 0, refreshing = null;
const JOBS_KEY = "wb_jobs_v2";
// Keep only what matching needs (job number, address, client). Folders are never read here.
const slim = (j) => ({ _id: j._id, jobNumber: j.jobNumber, name: j.name, address: j.address, city: j.city,
  client: j.client ? { firstName: j.client.firstName, lastName: j.client.lastName, businessName: j.client.businessName } : null });

async function fetchAllJobs() {
  const first = await api("/jobs?page=1&limit=100");
  let all = first.result || [];
  const pages = Math.min((first.pagination && first.pagination.totalPages) || 1, 20);
  if (pages > 1) {
    const rest = await Promise.all(Array.from({ length: pages - 1 }, (_, i) => api(`/jobs?page=${i + 2}&limit=100`)));
    for (const d of rest) all = all.concat(d.result || []);
  }
  return all.filter((j) => !j.isDeleted).map(slim);
}

// Uses the saved copy straight away and refreshes it in the background when older than 10 minutes.
async function loadAllJobs() {
  if (!jobsCache) {
    try {
      const c = JSON.parse(store.get(JOBS_KEY) || "null");
      if (c && Array.isArray(c.jobs) && Date.now() - c.at < 864e5) { jobsCache = c.jobs; jobsAt = c.at; }
    } catch { /* ignore bad saved copy */ }
  }
  if (!jobsCache || Date.now() - jobsAt >= 10 * 60 * 1000) {
    refreshing = refreshing || fetchAllJobs()
      .then((jobs) => { jobsCache = jobs; jobsAt = Date.now(); store.set(JOBS_KEY, JSON.stringify({ at: jobsAt, jobs })); return jobs; })
      .finally(() => { refreshing = null; });
    if (!jobsCache) return refreshing;
    refreshing.catch(() => {});
  }
  return jobsCache;
}

function scoreJob(S, j) {
  let best = 0;
  const has = (phrase) => phrase.length > 0 && (" " + S.norm + " ").includes(" " + phrase + " ");
  const up = (n) => { if (n > best) best = n; };
  // Job number: "Job 1042", "#1042" (strong) or a bare 3+ digit number (medium).
  const n = String(j.jobNumber == null ? "" : j.jobNumber).replace(/\D/g, "").replace(/^0+(?=\d)/, "");
  if (n) {
    if (new RegExp(`(?:job|project|ref|no\\.?|number)\\s*#?\\s*0*${n}(?![0-9])`).test(S.raw)) up(100);
    else if (n.length >= 3 && new RegExp(`#\\s*0*${n}(?![0-9])`).test(S.raw)) up(95);
    else if (n.length >= 3 && new RegExp(`(^|[^0-9])0*${n}(?![0-9])`).test(S.raw)) up(78);
  }
  // Address: written out in full, or house number + street name ("45 Banksia Rd" matches "45 Banksia Road").
  const addr = norm(j.address);
  if (addr.length >= 6 && has(addr)) up(90);
  const aw = wordsOf(j.address);
  const house = aw.find((w) => /^\d+[a-z]?$/.test(w));
  const street = aw.filter((w) => !/^\d/.test(w) && w.length >= 3 && !STOP.has(w));
  if (house && street.length && S.words.has(house) && street.every((w) => S.words.has(w))) up(80);
  // Client name or business name.
  const c = j.client;
  if (c) {
    const full = norm(`${c.firstName || ""} ${c.lastName || ""}`), biz = norm(c.businessName), last = norm(c.lastName);
    if ((full.length >= 5 && has(full)) || (biz.length >= 4 && has(biz))) up(70);
    else if (last.length >= 4 && S.words.has(last)) up(55);
  }
  return best;
}

function matchJobs(subject, jobs) {
  const raw = (subject || "").replace(/^\s*((re|fw|fwd)\s*:\s*)+/i, "").toLowerCase();
  const S = { raw, norm: norm(raw), words: new Set(wordsOf(raw)) };
  return jobs.map((j) => ({ j, s: scoreJob(S, j) })).filter((x) => x.s >= 50).sort((a, b) => b.s - a.s);
}

// Jobs are also suggested from the people on an email: each save remembers, on this computer only, which job went with each outside address
// (never your own company's addresses). The suggestions are offered for you to pick; they are never chosen automatically.
const ADDR_KEY = "wb_addr_jobs";
function outsideAddrs(snap) {
  let mine = ""; try { mine = String(Office.context.mailbox.userProfile.emailAddress || "").toLowerCase().split("@")[1] || ""; } catch { /* unknown */ }
  const out = new Set();
  for (const p of [snap && snap.from, ...((snap && snap.to) || []), ...((snap && snap.cc) || [])]) {
    const a = String((p && p.emailAddress) || "").toLowerCase().trim();
    if (/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(a) && (!mine || a.split("@")[1] !== mine)) out.add(a);
  }
  return [...out];
}
function readAddrJobs() { try { return JSON.parse(store.get(ADDR_KEY) || "{}") || {}; } catch { return {}; } }
function rememberAddrJob(snap, jobId) {
  try {
    const m = readAddrJobs();
    for (const a of outsideAddrs(snap)) { const e = m[a] || { at: 0, j: {} }; e.j[jobId] = (e.j[jobId] || 0) + 1; e.at = Date.now(); m[a] = e; }
    const keep = Object.keys(m).sort((x, y) => m[y].at - m[x].at).slice(0, 400), out = {}; for (const k of keep) out[k] = m[k];
    store.set(ADDR_KEY, JSON.stringify(out));
  } catch { /* a convenience only */ }
}
function suggestJobsByPeople(snap, jobs) {
  const m = readAddrJobs(), score = new Map();
  for (const a of outsideAddrs(snap)) { const e = m[a]; if (e) for (const [j, n] of Object.entries(e.j)) score.set(j, (score.get(j) || 0) + n); }
  const byId = new Map((jobs || []).map((j) => [j._id, j]));
  return [...score.entries()].sort((x, y) => y[1] - x[1]).map(([j]) => byId.get(j)).filter(Boolean).slice(0, 3);
}
// The last five jobs saved to from this computer, offered as one-click choices when the subject matches nothing.
const RECENT_KEY = "wb_recent_jobs";
function rememberRecentJob(j) {
  try {
    const prev = JSON.parse(store.get(RECENT_KEY) || "[]").filter((x) => x && x._id !== j._id);
    store.set(RECENT_KEY, JSON.stringify([{ _id: j._id, name: j.name, jobNumber: j.jobNumber, address: j.address, at: Date.now() }, ...prev].slice(0, 5)));
  } catch { /* a convenience only */ }
}
function recentJobs(jobs) { // newest first; the current details from the job list where it has them
  try {
    const byId = new Map((jobs || []).map((j) => [j._id, j]));
    return JSON.parse(store.get(RECENT_KEY) || "[]").map((x) => byId.get(x._id) || (jobs && jobs.length ? null : x)).filter(Boolean);
  } catch { return []; }
}
function renderJobListAsIs(jobs) { renderJobList(jobs, true); }
let matchRun = 0;
let jobAuto = false; // true while the chosen job was filled in from the subject (so a changed subject may replace it)
async function autoMatch() {
  const run = ++matchRun, note = $("matchNote");
  note.textContent = "";
  const item = cur;
  note.className = "";
  if (!$("key").value.trim() || !item || !item.subject) return;
  try {
    note.className = "busy"; note.textContent = "Matching the subject to your jobs…";
    const jobs = await loadAllJobs();
    if (run !== matchRun) return; // a newer email was selected meanwhile
    note.className = ""; note.textContent = "";
    const m = matchJobs(item.subject, jobs);
    if (!m.length) {
      const people = suggestJobsByPeople(item, jobs);
      const recent = recentJobs(jobs).filter((j) => !people.some((p) => p._id === j._id));
      if (people.length) { renderJobListAsIs([...people, ...recent].slice(0, 6)); note.textContent = `No job matched the subject. Jobs you saved before for the people on this email${recent.length ? ", then your recent jobs" : ""} (pick one):`; }
      else if (recent.length) { renderJobListAsIs(recent); note.textContent = "No job matched this subject. Your recent jobs (pick one), or search above:"; }
      else note.textContent = "No job matched this subject. Search for the job above.";
      return;
    }
    const [top, second] = m;
    if (top.s >= 75 && (!second || top.s - second.s >= 15)) {
      if (!job || job._id !== top.j._id) await chooseJob(top.j);
      jobAuto = true;
      $("autoNote").textContent = "Job filled in from the email subject. Check it is correct.";
    } else {
      renderJobList(m.slice(0, 3).map((x) => x.j));
      note.textContent = "Possible jobs from the subject. Pick one:";
    }
  } catch (e) { if (run === matchRun) { note.className = ""; note.textContent = `Could not match jobs: ${e.message}`; } }
}

// Forgets the selected job (and its folders) so one email's job never carries over to the next.
function clearJob() {
  job = null; jobAuto = false; foldersFailed = false; foldersPending = false; $("subjNote").textContent = "";
  folderRun++; searchRun++;
  $("chosen").hidden = true; $("chosenText").textContent = ""; $("convFound").hidden = true; $("q").hidden = false;
  $("matchNote").className = ""; $("matchNote").textContent = "";
  $("autoNote").textContent = "";
  $("corrNote").hidden = true;
  resetDup();
  $("jobs").textContent = "";
  $("q").value = "";
  for (const id of ["folder", "attFolder"]) {
    const sel = $(id);
    sel.innerHTML = "";
    sel.add(new Option("Choose a job first", ""));
    sel.disabled = true;
  }
  fillAttRowSelects();
  refreshSend();
}

async function chooseJob(j) {
  job = j;
  subjExample();
  resetPicker(); // files listed for a previous job must not be attached for this one
  matchRun++; // cancel any matching still running for this email
  $("matchNote").className = ""; $("matchNote").textContent = "";
  $("autoNote").textContent = "";
  $("jobs").textContent = "";
  $("q").value = "";
  $("chosenText").textContent = `${fullJobNo(j) ? fullJobNo(j) + " " : ""}${j.name}`; $("chosen").hidden = false; $("q").hidden = true; $("convFound").hidden = true;
  refreshSend();
  await loadFolders();
  untickSavedAttachments(); // quietly, in the background
  if (subjectPrefixOn()) await applySubjectPrefix(); // after the folders, so a problem message is not wiped by them
}

/* ---------- folders ---------- */
let folderRun = 0;
let corrMissing = false;
// Creates the job's Correspondence folder (used when saving) and selects it.
async function createCorrespondence(forJob) {
  await api(`/documents/job/${forJob._id}/folders`, { method: "POST", body: JSON.stringify({ name: "Correspondence" }) });
  const root = await api(`/documents/job/${forJob._id}/folders`);
  const f = (root.subFolders || []).find((x) => /^correspondence$/i.test((x.name || "").trim()));
  if (!f) throw new Error("The Correspondence folder could not be created.");
  const sel = $("folder"), o = new Option(f.name, f._id);
  sel.add(o); sel.value = f._id;
  corrMissing = false; $("corrNote").hidden = true; dropTree(forJob && forJob._id);
}
async function loadFolders() {
  const run = ++folderRun;
  const sel = $("folder"), af = $("attFolder");
  sel.disabled = true; af.disabled = true; $("send").disabled = true;
  sel.innerHTML = ""; af.innerHTML = "";
  $("attPick").textContent = "Loading folders…"; $("attPick").disabled = true;
  sel.add(new Option("Loading folders…", ""));
  setStatus("Loading folders…", "busy");
  $("corrNote").hidden = true;
  let tree = null, failed = null;
  foldersFailed = false; foldersPending = false;
  const trees = folderTrees(job._id);
  try { tree = await trees.root; } catch (e) { failed = e; } // the quick list first, so the panel is usable straight away
  if (run !== folderRun) return; // another job was picked meanwhile
  const fill = (list, keepSel, keepAf) => {
    sel.innerHTML = ""; af.innerHTML = "";
    sel.add(new Option("Job documents (top level)", ""));
    for (const f of list || []) if (f.id) sel.add(new Option(f.path, f.id));
    // Emails default to Correspondence (also matched when nested, e.g. "Admin / Correspondence").
    const corr = findNamedOption(sel.options, "Correspondence");
    if (keepSel !== null && [...sel.options].some((o) => o.value === keepSel)) sel.value = keepSel; else if (corr) sel.value = corr.value;
    for (const o of sel.options) af.add(new Option(o.text, o.value));
    addExtraFolders(af, job._id); // folders picked or made in the pop-up that the cached list may not hold yet
    // Attachments default to "Working Documents"; otherwise the email's folder.
    const work = findNamedOption(af.options, "Working Documents");
    if (keepAf !== null && [...af.options].some((o) => o.value === keepAf)) af.value = keepAf; else af.value = work ? work.value : sel.value;
    fillAttRowSelects();
    return corr;
  };
  fillFolderLists = (list) => { if (run === folderRun) fill(list, sel.value, af.value); };
  const corr = fill(tree, null, null);
  corrMissing = false; $("corrNote").hidden = true; // "no Correspondence folder" is only claimed once the whole list is known (below)
  foldersPending = !failed && !corr; // a nested Correspondence folder may still turn up: saving waits for the whole list
  sel.disabled = false; af.disabled = false;
  // The complete list (every nested folder) arrives a moment later and is swapped in without changing the choices made.
  if (!failed) trees.promise.then((full) => {
    if (run !== folderRun || !full) return;
    const c = fill(full, sel.value, af.value);
    sel.disabled = sending || !job; af.disabled = sending || !job;
    const wasPending = foldersPending;
    corrMissing = !c; $("corrNote").hidden = !corrMissing; foldersPending = false;
    refreshSend();
    if (wasPending && !sending) checkDuplicate(); // the Correspondence folder was only just found
  }, () => { if (run === folderRun) { corrMissing = !corr; $("corrNote").hidden = !corrMissing; foldersPending = false; refreshSend(); } });
  foldersFailed = !!failed; // saving stays off: otherwise the files would land in the job's top level
  if (failed) setStatus(`${failed.message} Pick the job again to retry.`, "err"); else setStatus("");
  refreshSend();
  if (!failed && !foldersPending) checkDuplicate(); // otherwise it runs once the whole list is in
}

/* ---------- email -> .eml ---------- */
function getEml() {
  return new Promise((resolve, reject) => {
    const item = Office.context.mailbox.item;
    if (!item || typeof item.getAsFileAsync !== "function")
      return reject(new Error("This version of Outlook cannot export emails to a file (needs Mailbox 1.14)."));
    item.getAsFileAsync((r) =>
      r.status === Office.AsyncResultStatus.Succeeded ? resolve(r.value) : reject(new Error(r.error.message)));
  });
}
function b64ToBytes(b64) {
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}
// Removes characters that make file names unsafe or misleading: control characters, invisible text-direction marks
// (which can disguise a file type), and half-finished emoji pairs. Cuts by whole characters, not halves of an emoji.
const cleanName = (t, max) => {
  const c = String(t == null ? "" : t).replace(/[\u0000-\u001F\u007F\u200B-\u200F\u202A-\u202E\u2066-\u2069\uFEFF]/g, "")
    .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "");
  return max ? Array.from(c).slice(0, max).join("") : c;
};
function suggestName(forItem) {
  const item = forItem || cur;
  if (!item) return "";
  const d = item.date;
  const day = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`; // local date, not UTC
  const noReply = (t) => t.replace(/^\s*((re|fw|fwd|aw|sv|vs)\s*:\s*)+/i, ""); // "RE:", "FW:" etc. do not belong in a file name
  const subject = (noReply(stripPrefix(noReply(item.subject || ""))).replace(/\s+/g, " ").trim() || "No subject").replace(/[\\/:*?"<>|\r\n]+/g, " ").trim();
  return `${day} - ${cleanName(subject, 100).trim()}`;
}

/* ---------- email details for the PDF ---------- */
function getBodyText() {
  return new Promise((resolve, reject) =>
    Office.context.mailbox.item.body.getAsync(Office.CoercionType.Text, (r) =>
      r.status === Office.AsyncResultStatus.Succeeded ? resolve(r.value) : reject(new Error(r.error.message))));
}
const fmtAddr = (a) => (a ? (a.displayName && a.displayName !== a.emailAddress ? `${a.displayName} <${a.emailAddress}>` : a.emailAddress) : "");
const fmtList = (l) => (Array.isArray(l) ? l.map(fmtAddr).filter(Boolean).join("; ") : "");
function emailMeta(item = cur) {
  const atts = (item.attachments || []).filter((a) => !a.isInline).map((a) => `${a.name} (${Math.max(1, Math.round(a.size / 1024))} KB)`);
  return [
    ["From:", fmtAddr(item.from)],
    ["To:", fmtList(item.to)],
    ["Cc:", fmtList(item.cc)],
    ["Date:", item.date ? item.date.toLocaleString("en-AU") : ""],
    ["Attach:", atts.join("; ")],
  ];
}

/* ---------- formatted PDF (rendered by the Cloudflare Worker) ---------- */
function getBodyHtml() {
  return new Promise((resolve, reject) =>
    Office.context.mailbox.item.body.getAsync(Office.CoercionType.Html, (r) =>
      r.status === Office.AsyncResultStatus.Succeeded ? resolve(r.value) : reject(new Error(r.error.message))));
}
function bytesToB64(bytes) {
  let s = "";
  for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
  return btoa(s);
}
const escHtml = (t) => String(t == null ? "" : t).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));

// Very large pictures are scaled down (longest side 1600 px, JPEG) so the PDF stays a sensible size; the saved attachments themselves are never changed.
async function shrinkImage(f) {
  try {
    if (!/^image\/(png|jpe?g|bmp|webp)$/i.test(f.type) || f.bytes.length < 400 * 1024 || typeof Image === "undefined" || typeof URL === "undefined" || !URL.createObjectURL) return f;
    const url = URL.createObjectURL(new Blob([f.bytes], { type: f.type }));
    const img = await new Promise((ok, no) => { const i = new Image(); i.onload = () => ok(i); i.onerror = () => no(new Error("unreadable picture")); i.src = url; });
    URL.revokeObjectURL(url);
    const w0 = img.naturalWidth || img.width, h0 = img.naturalHeight || img.height;
    if (!w0 || !h0) return f;
    const k = Math.min(1, 1600 / Math.max(w0, h0)), c = document.createElement("canvas");
    c.width = Math.max(1, Math.round(w0 * k)); c.height = Math.max(1, Math.round(h0 * k));
    const cx = c.getContext("2d"); cx.fillStyle = "#fff"; cx.fillRect(0, 0, c.width, c.height); cx.drawImage(img, 0, 0, c.width, c.height);
    const blob = await new Promise((ok) => c.toBlob(ok, "image/jpeg", 0.78));
    if (!blob) return f;
    const bytes = new Uint8Array(await blob.arrayBuffer());
    return bytes.length < f.bytes.length ? Object.assign({}, f, { type: "image/jpeg", bytes }) : f;
  } catch { return f; }
}
// Matches each cid: reference in the email to an inline image. Outlook does not give a draft's images their
// content IDs, so images are matched by name first (the id is usually "name.png@code"), then in order of appearance
// (several pasted images are all called "image.png").
// In a long conversation many pictures share one name ("image001.png" in every signature), and Outlook lists the
// attachments in a different order from the order the pictures appear in the email, so name and order alone can
// put a picture in the wrong place. Where more than one picture could fit, the shape (width : height) of the
// picture tag in the email is compared with the shape of each candidate file, and the closest one is used.
function imageSize(b) { // [width, height] from the file header (PNG, JPEG, GIF), or null
  try {
    if (b.length > 24 && b[0] === 0x89 && b[1] === 0x50) return [((b[16] << 24) | (b[17] << 16) | (b[18] << 8) | b[19]) >>> 0, ((b[20] << 24) | (b[21] << 16) | (b[22] << 8) | b[23]) >>> 0];
    if (b.length > 10 && b[0] === 0x47 && b[1] === 0x49) return [b[6] | (b[7] << 8), b[8] | (b[9] << 8)];
    if (b.length > 4 && b[0] === 0xff && b[1] === 0xd8) {
      let i = 2;
      while (i + 9 < b.length) {
        if (b[i] !== 0xff) { i++; continue; }
        const m = b[i + 1];
        if (m >= 0xc0 && m <= 0xcf && m !== 0xc4 && m !== 0xc8 && m !== 0xcc) return [(b[i + 7] << 8) | b[i + 8], (b[i + 5] << 8) | b[i + 6]];
        i += 2 + ((b[i + 2] << 8) | b[i + 3]);
      }
    }
  } catch { /* unknown shape */ }
  return null;
}
function tagShape(html, id) { // width / height of the first <img> that points at this cid, or 0 when the tag does not say
  const re = /<img\b[^>]*>/gi; let m;
  while ((m = re.exec(html))) {
    const t = m[0]; if (t.toLowerCase().indexOf("cid:" + id) < 0) continue;
    const dim = (n) => { const a = new RegExp("\\b" + n + "\\s*=\\s*[\"']?(\\d+(?:\\.\\d+)?)", "i").exec(t) || new RegExp("[;\"'\\s]" + n + "\\s*:\\s*(\\d+(?:\\.\\d+)?)\\s*px", "i").exec(t); return a ? Number(a[1]) : 0; };
    const w = dim("width"), h = dim("height");
    return w > 0 && h > 0 ? w / h : 0;
  }
  return 0;
}
let picLog = []; // what the last PDF did with each picture, for the Troubleshooter
function assignPictures(html, inl, note, skip) { // Map(cid -> { a, f } the image file that belongs to it)
  const items = (inl || []).filter((r) => r && r.f), used = new Set(), got = new Map();
  picLog = items.map((r, i) => `file ${i + 1}: ${r.a.name || "(no name)"}, ${Math.round(r.f.bytes.length / 1024)} KB, shape ${(() => { const d = imageSize(r.f.bytes); return d ? d[0] + "x" + d[1] : "unknown"; })()}`);
  const text = String(html || "");
  const ids = [...new Set([...text.matchAll(/cid:([^"'\s)>]+)/gi)].map((m) => m[1].toLowerCase()))].filter((id) => !(skip && skip.has(id)));
  const shapeOf = new Map(); const fileShape = (r) => { if (!shapeOf.has(r)) { const d = imageSize(r.f.bytes); shapeOf.set(r, d && d[0] && d[1] ? d[0] / d[1] : 0); } return shapeOf.get(r); };
  const pick = (id, cands) => { // the candidate whose shape best fits the picture tag; the first one when nothing can tell them apart
    if (cands.length < 2) return { r: cands[0], how: "only one" };
    const want = tagShape(text, id);
    if (want) {
      let best = null, bestGap = Infinity, second = Infinity;
      for (const r of cands) { const fs = fileShape(r); if (!fs) continue; const gap = Math.abs(Math.log(fs / want)); if (gap < bestGap) { second = bestGap; bestGap = gap; best = r; } else if (gap < second) second = gap; }
      if (best && bestGap < 0.06 && second - bestGap > 0.02) return { r: best, how: "shape" };
    }
    return { r: cands[0], how: "order" };
  };
  const left = [], guessed = [];
  for (const id of ids) {
    const base = id.split("@")[0];
    const named = items.filter((x) => !used.has(x) && (x.a.name || "").toLowerCase() === base);
    if (named.length) { const p = pick(id, named); used.add(p.r); got.set(id, p.r); picLog.push(`picture ${id.slice(0, 40)} (tag shape ${tagShape(text, id).toFixed(2)}) -> file ${items.indexOf(p.r) + 1} by name, ${p.how}`); if (named.length > 1 && p.how === "order") guessed.push(id); } else left.push(id);
  }
  for (const id of left) { const c = items.filter((x) => !used.has(x)); if (!c.length) { picLog.push(`picture ${id.slice(0, 40)} -> no file left, shown as "picture not included"`); continue; } const p = pick(id, c); used.add(p.r); got.set(id, p.r); picLog.push(`picture ${id.slice(0, 40)} (tag shape ${tagShape(text, id).toFixed(2)}) -> file ${items.indexOf(p.r) + 1}, ${p.how}`); if (p.how === "order") guessed.push(id); }
  if (note) note(`${ids.length} picture(s) in the email, ${items.length} image file(s) found, ${guessed.length} placed by list order only${guessed.length ? " (may be in the wrong place)" : ""}`);
  return got;
}
// Reads the exported email file for the pictures' own content IDs: the exact link between a place in the email and a picture.
async function exactPictures(emlBytes, html) { // Map(cid in the html -> { type, bytes }), or an empty map
  const out = new Map();
  try {
    const ids = [...new Set([...String(html || "").matchAll(/cid:([^"'\s)>]+)/gi)].map((m) => m[1].toLowerCase()))];
    if (!ids.length || !emlBytes) return out;
    await loadTool("mime.js", () => haveWin("WBMime"));
    const found = window.WBMime.pictures(emlBytes), byCid = found.byCid;
    const byBase = new Map(); for (const [k, v] of byCid) { const b = k.split("@")[0]; byBase.set(b, byBase.has(b) ? null : v); } // a short name counts only when it is unique
    for (const id of ids) {
      const hit = byCid.get(id) || byBase.get(id.split("@")[0]) || null;
      if (hit) out.set(id, await shrinkImage(Object.assign({ name: id }, hit)));
    }
    diag("pictures", `email file: ${found.count} picture part(s) with a content ID; ${ids.length} picture(s) in the email, ${out.size} matched exactly`);
  } catch (e) { diag("pictures", `could not read pictures from the email file (${e && e.message})`); }
  return out;
}
function buildCidMap(html, inl, note, exact) { // exact: Map(cid -> { type, bytes }) read from the exported email file, used first
  const items = (inl || []).filter((r) => r && r.f), map = new Map();
  const uri = (r) => `data:${r.f.type};base64,${bytesToB64(r.f.bytes)}`;
  const skip = new Set();
  if (exact) for (const [id, f] of exact) { map.set(id, `data:${f.type};base64,${bytesToB64(f.bytes)}`); skip.add(id); }
  for (const [id, r] of assignPictures(html, items, note, skip)) map.set(id, uri(r));
  if (exact && exact.size) picLog.unshift(`${exact.size} picture(s) matched exactly from the email file (the rest by name, shape or order)`);
  const nameCount = new Map(); for (const r of items) { const k = (r.a.name || "").toLowerCase(); nameCount.set(k, (nameCount.get(k) || 0) + 1); }
  for (const r of items) { const k = (r.a.name || "").toLowerCase(); if (k && nameCount.get(k) === 1 && !map.has(k)) map.set(k, uri(r)); } // a name shared by several pictures never stands in for one of them
  for (const r of items) if (r.a.id) map.set("id:" + r.a.id, uri(r)); // Outlook on the web names a picture's attachment inside the picture tag
  return map;
}

/* ---------- attach files from Wunderbuild (emails being written only) ---------- */
const MAX_ATTACH = 20 * 1024 * 1024; // keeps clear of Outlook's own attachment limits
const sizeText = (n) => (n >= 1048576 ? `${(n / 1048576).toFixed(1)} MB` : `${Math.max(1, Math.round((n || 0) / 1024))} KB`);

// Every folder of the job, however deeply nested, as a flat list of { id, path }. The folder list Wunderbuild
// returns only goes a couple of levels down, so folders without sub-folders listed are asked about one by one.
// Folders with names like Archive, Archived or Superseded are left out, so old versions are not attached by mistake.
const isArchiveName = (n) => /archiv|supersed|supercede|obsolete/i.test(String(n || ""));
let treeCache = null; // { jobId, root, promise }
const TREE_KEY = (id) => "wb_ftree_" + id, TREE_FRESH = 60 * 60 * 1000, TREE_MAX_AGE = 30 * 864e5; // used at once for 30 days; refreshed quietly in the background when older than an hour (a folder made from the add-in is added straight away)
const dropTree = (jobId) => { treeCache = null; if (jobId) store.remove(TREE_KEY(jobId)); };
function readSavedTree(jobId) { // the full folder list from earlier, kept on this computer ({ list, stale })
  try { const r = JSON.parse(store.get(TREE_KEY(jobId)) || "null"); if (r && Date.now() - r.at < TREE_MAX_AGE && Array.isArray(r.list)) return { list: r.list, stale: Date.now() - r.at >= TREE_FRESH }; } catch { /* ignore */ }
  return null;
}
const flattenTree = (root) => {
  const out = [{ id: "", path: "Job documents (top level)" }];
  const walk = (fs, prefix) => { for (const f of fs || []) { if (isArchiveName(f.name)) continue; out.push({ id: f._id, path: prefix + f.name }); walk(f.subFolders, prefix + f.name + " / "); } };
  walk(root.subFolders, "");
  return out;
};
// Asks Wunderbuild for the folders: the quick top-level list first (t.root), then every level below (t.promise).
// Each answer from Wunderbuild shows the folder's children AND their children (two levels). So a child listed with no
// sub-folders really has none, and only the grand-children, whose own children are cut off, need a request of their own.
// That is only relied on once an answer has actually shown grand-children (proof that this is how Wunderbuild answers);
// until then every folder shown without sub-folders is asked about, as before.
function startWalk(jobId, low) {
  const t = {}; let rootData = null, twoLevels = false;
  const hasGrand = (r) => (r.subFolders || []).some((c) => (c.subFolders || []).length);
  t.root = api(`/documents/job/${jobId}/folders`, low ? { low: true } : {}).then((r) => { rootData = r; twoLevels = hasGrand(r); return flattenTree(r); });
  t.promise = t.root.then(async () => {
    let calls = 0, skipped = 0; const walkStart = Date.now();
    // k = how far below the latest answer this folder sits (1 = a child, 2 = a grand-child, whose children are not shown)
    const expand = async (f, k, depth) => {
      if (isArchiveName(f.name)) return; // no need to look inside
      let subs = f.subFolders || [];
      if (!subs.length && depth < 8 && calls < 300) {
        if (k === 1 && twoLevels) skipped++; // a child listed without sub-folders has none
        else {
          calls++;
          try { const r = await api(`/documents/job/${jobId}/folders/${f._id}`, { low: true }); subs = r.subFolders || []; if (hasGrand(r)) twoLevels = true; k = 0; } catch { /* leave it as a last-level folder */ }
        }
      }
      f.subFolders = subs;
      await Promise.all(subs.map((x) => expand(x, k + 1, depth + 1)));
    };
    await Promise.all((rootData.subFolders || []).map((f) => expand(f, 1, 1)));
    const out = flattenTree(rootData);
    diag("folders", `listed ${out.length - 1} folders using ${calls} request(s), ${skipped} not needed, in ${Date.now() - walkStart} ms (${low ? "quiet refresh" : "background"})`);
    store.set(TREE_KEY(jobId), JSON.stringify({ at: Date.now(), list: out }));
    t.full = out;
    return out;
  });
  return t;
}
// root = the quick list (one request, or the saved list); promise = the complete list, however deeply nested.
// A saved list is used straight away, however old. It is refreshed (see refreshFolders) when the folder lists are actually used.
function folderTrees(jobId) {
  if (treeCache && treeCache.jobId === jobId) return treeCache;
  const saved = readSavedTree(jobId);
  let t;
  if (saved) {
    t = { jobId, root: Promise.resolve(saved.list), full: saved.list }; t.promise = t.root; // a saved list is never refreshed just because a job was opened: see refreshFolders
  } else t = { jobId, ...startWalk(jobId, false) };
  treeCache = t;
  const fail = () => { if (treeCache === t) treeCache = null; };
  t.root.catch(fail); t.promise.catch(fail);
  return t;
}
const folderTree = (jobId) => folderTrees(jobId).promise;
// Brings a saved folder list up to date, but only when it is older than 15 minutes AND the person is using the folder lists
// (opens a folder box, or the attach / browse views): opening an email no longer costs a whole folder read.
let folderRefresh = null, fillFolderLists = null;
function refreshFolders(why) {
  if (!job || !job._id || folderRefresh) return;
  const jobId = job._id, saved = readSavedTree(jobId);
  if (!saved || !saved.stale) return; // fresh enough (a missing list is read by loadFolders itself)
  diag("folders", `refreshing the saved folder list (${why})`);
  const q = startWalk(jobId, true);
  folderRefresh = q.promise.then((full) => {
    if (!job || job._id !== jobId) return;
    const prev = (saved.list || []).map((f) => f.id + "|" + f.path).join("\n"), now = (full || []).map((f) => f.id + "|" + f.path).join("\n");
    treeCache = { jobId, root: Promise.resolve(full), full, promise: Promise.resolve(full) };
    if (prev !== now && fillFolderLists) fillFolderLists(full); // only redrawn when something changed, so an open box is not closed under the person
  }).catch(() => {}).finally(() => { folderRefresh = null; });
}
function resetPicker() { closeBrowse(); }

const byName = (a, b) => String(a.name).localeCompare(String(b.name), undefined, { numeric: true, sensitivity: "base" });
// Which file-storage sites Wunderbuild's signed links point at (host names only, never the link or the file), so the Worker's
// allowed list (ALLOWED_STORAGE_HOSTS) can be set exactly and a change of storage is easy to see. Kept on this computer.
const STORAGE_KEY = "wb_storage_hosts";
function noteStorageHost(url, via) {
  try {
    const h = new URL(url).hostname.toLowerCase();
    const m = JSON.parse(store.get(STORAGE_KEY) || "{}");
    const e = m[h] || { n: 0 };
    m[h] = { n: e.n + 1, at: Date.now(), via };
    const keys = Object.keys(m).sort((a, b) => m[b].at - m[a].at).slice(0, 12);
    const keep = {}; for (const k of keys) keep[k] = m[k];
    store.set(STORAGE_KEY, JSON.stringify(keep));
  } catch { /* the note is only for the report */ }
}
// The Worker refuses a file link whose storage site is not on its allowed list and says so in plain words. Turn that into a short
// message for the person, naming the site, so it is clear what to do (it is not a fault in the email or the add-in).
async function proxyFileError(res, what, fallback) {
  let text = ""; try { text = await res.text(); } catch { /* no body */ }
  const m = /storage site (\S+) is not on/.exec(text);
  if (res.status === 403 && m && /ALLOWED_STORAGE_HOSTS/.test(text)) {
    diag("storage", `${what} stopped: ${m[1]} is not on the Worker's allowed list`);
    return new Error(`${what} stopped: Wunderbuild now keeps files on ${m[1]}, which is not on the Worker's allowed list. Your email is fine. Send the Troubleshooter report to Jason: he adds ${m[1]} to ALLOWED_STORAGE_HOSTS in Cloudflare (Worker > Settings > Variables and Secrets), then try again.`);
  }
  return new Error(fallback(res.status));
}
// Downloads a file from a signed link, through the proxy when the storage site refuses the browser (CORS).
// A storage site that has refused the browser once is not tried directly again for a week (as for uploads): one wasted request less per download.
async function fetchBytes(url) {
  let res;
  let via = "direct";
  const host = hostOf(url);
  if (host && !directRefused(host)) { try { res = await fetch(url); } catch { markDirectRefused(host); } }
  if (!res) { via = "Worker"; res = await fetch(base().replace(/\/api$/, "") + "/download", { headers: { "x-api-key": $("key").value.trim(), "x-download-url": url } }); }
  noteStorageHost(url, via);
  if (!res.ok) throw via === "Worker" ? await proxyFileError(res, "Downloading a file", (st) => `download failed (${st})`) : new Error(`download failed (${res.status})`);
  return new Uint8Array(await res.arrayBuffer());
}
function addAttachment(b64, name) {
  return new Promise((resolve, reject) => {
    const it = Office.context.mailbox.item;
    if (!it || typeof it.addFileAttachmentFromBase64Async !== "function") return reject(new Error("this version of Outlook cannot attach files from the add-in"));
    it.addFileAttachmentFromBase64Async(b64, name, { isInline: false }, (r) => (r.status === Office.AsyncResultStatus.Succeeded ? resolve() : reject(new Error((r.error && r.error.message) || "Outlook refused"))));
  });
}
// Attaches Wunderbuild files to the email being written, one at a time. items: [{ d, ok() }]. Returns { done, failed }.
async function attachDocs(forJob, items, say) {
  const failed = []; let done = 0, next = 0, shown = 0;
  // Three files are fetched at a time; Outlook is asked to attach them one at a time, as they arrive.
  let outlookTurn = Promise.resolve();
  const worker = async () => {
    while (next < items.length) {
      const x = items[next++];
      say(`Attaching ${++shown} of ${items.length}: ${x.d.name}…`);
      try {
        if ((x.d.size || 0) > MAX_ATTACH) throw new Error(`too large (${sizeText(x.d.size)}; the limit is ${sizeText(MAX_ATTACH)})`);
        const info = await api(`/documents/job/${forJob._id}/${x.d._id}/download-url`);
        const bytes = await fetchBytes(info.url);
        if (bytes.length > MAX_ATTACH) throw new Error(`too large (${sizeText(bytes.length)})`);
        const turn = outlookTurn.then(() => addAttachment(bytesToB64(bytes), info.name || x.d.name));
        outlookTurn = turn.catch(() => {});
        await turn;
        done++; x.ok();
      } catch (e) { failed.push(`${x.d.name}: ${e.message}`); }
    }
  };
  await Promise.all(Array.from({ length: Math.min(3, items.length) }, worker));
  return { done, failed };
}
const attachSummary = (r) => `${r.done ? `Attached ${r.done} file${r.done === 1 ? "" : "s"} to your email. ` : ""}${r.failed.length ? `Not attached: ${r.failed.join("; ")}` : ""}`;

/* ---------- "Browse files…": a pop-up over the panel to walk through the job's folders ---------- */
// The same pop-up also picks a folder ("pick" mode, used for "Save Attachments to"): it lists folders only, can make a new folder, and hands the choice back.
let brRun = 0, brStack = [], brPicked = new Map(), brDone = new Set(), brMode = "attach", brPickCb = null, brSubs = [];
const brLabel = () => brStack.map((f) => f.name).join(" / ");
// The folder being viewed, shortened to ".../ 4. Structural" (the job's top level shows the job name).
const brShort = () => (brStack.length < 2 ? (brStack[0] ? brStack[0].name : "") : `.../ ${brStack[brStack.length - 1].name}`);
// Opens a job folder in the Wunderbuild web app (new browser window).
function openInWB(folderId) {
  if (!job) return;
  const url = `https://preview.wunderbuild.com/jobs/${encodeURIComponent(job._id)}/documents${folderId ? `/${encodeURIComponent(folderId)}` : ""}`;
  try { if (!window.open(url, "_blank", "noopener")) throw new Error("blocked"); }
  catch (e) { brSay("Could not open Wunderbuild from here. Open the job in Wunderbuild and look for this folder.", "err"); }
}
function brSay(msg, cls) { $("brStatus").textContent = msg || ""; $("brStatus").className = cls || ""; }
function brUpdate() {
  const n = brPicked.size, pick = brMode === "pick";
  $("brGo").disabled = sending || (!pick && !n);
  $("brGo").textContent = pick ? "Use This Folder" : n ? `Attach selected (${n})` : "Attach selected";
  $("brBack").disabled = brStack.length < 2 || sending;
  $("brNew").hidden = !pick || !$("brNewRow").hidden; $("brNew").disabled = sending;
}
function closeBrowse() { brRun++; $("browse").hidden = true; brPicked = new Map(); brDone = new Set(); brStack = []; brMode = "attach"; brPickCb = null; $("brNewRow").hidden = true; $("brNewName").value = ""; $("brTitle").textContent = "Browse Files"; $("brNew").hidden = true; }
async function browseLoad() {
  const run = ++brRun, forJob = job, top = brStack[brStack.length - 1];
  if (!forJob) return closeBrowse();
  const bp = $("brPath"); const pk = brMode === "pick"; bp.textContent = pk ? "" : brShort(); bp.title = brLabel(); $("brCur").hidden = !pk; $("brCur").textContent = `📁 ${brShort()}`; $("brCur").title = brLabel(); $("brFolders").textContent = ""; $("brFiles").textContent = ""; brUpdate();
  brSay("Loading…", "busy");
  try {
    const [detail, docs] = await Promise.all([
      api(top.id ? `/documents/job/${forJob._id}/folders/${top.id}` : `/documents/job/${forJob._id}/folders`),
      brMode === "pick" ? Promise.resolve([]) : listDocs(forJob._id, top.id),
    ]);
    if (run !== brRun || job !== forJob) return;
    const subs = (detail.subFolders || []).slice().sort(byName);
    brSubs = subs;
    docs.sort(byName);
    for (const f of subs) {
      const b = document.createElement("button"); b.type = "button"; b.className = "brFolder"; b.textContent = `📁 ${f.name}`;
      b.addEventListener("click", () => { if (!sending) { brStack.push({ id: f._id, name: f.name }); browseLoad(); } });
      const wrap = document.createElement("div"); wrap.className = "brRow"; wrap.appendChild(b);
      const op = document.createElement("button"); op.type = "button"; op.className = "sec brOpen"; op.textContent = "Open";
      op.setAttribute("aria-label", `Open ${f.name} in Wunderbuild`); op.title = "Open this folder in Wunderbuild";
      op.addEventListener("click", (e) => { e.stopPropagation(); openInWB(f._id); });
      wrap.appendChild(op); $("brFolders").appendChild(wrap);
    }
    for (const d of docs) {
      const row = document.createElement("div"); row.className = "att";
      const cb = document.createElement("input"); cb.type = "checkbox"; cb.setAttribute("aria-label", `Attach ${d.name}`);
      const attached = brDone.has(d._id);
      cb.checked = brPicked.has(d._id); cb.disabled = attached;
      cb.addEventListener("change", () => { if (cb.checked) brPicked.set(d._id, d); else brPicked.delete(d._id); brUpdate(); });
      const nm = document.createElement("span"); nm.textContent = attached ? `${d.name} (attached)` : d.name;
      const sz = document.createElement("small"); sz.textContent = sizeText(d.size);
      row.appendChild(cb); row.appendChild(nm); row.appendChild(sz); $("brFiles").appendChild(row);
    }
    brSay(subs.length || docs.length ? "" : brMode === "pick" ? "No folders inside this one." : "This folder is empty.");
    brUpdate();
  } catch (e) { if (run === brRun) brSay(e.message, "err"); }
}
function openBrowse() {
  if (!job || sending) return;
  brPicked = new Map(); brDone = new Set(); brStack = [{ id: "", name: job.name ? String(job.name).slice(0, 40) : "Job documents" }];
  $("browse").hidden = false; brSay(""); browseLoad();
}
async function attachBrowsed() {
  const forJob = job;
  if (!forJob || sending || !brPicked.size) return;
  const items = [...brPicked.values()].map((d) => ({ d, ok: () => { brPicked.delete(d._id); brDone.add(d._id); } }));
  sending = true; lockUI(true); brUpdate();
  let r = { done: 0, failed: [] };
  try { r = await attachDocs(forJob, items, (m) => brSay(m, "busy")); }
  finally {
    sending = false; lockUI(false); refreshSend();
    if (pendingRefresh) { pendingRefresh = false; refreshForItem(true); }
  }
  brSay(attachSummary(r), r.failed.length ? "err" : "ok");
  if (!$("browse").hidden) browseLoad().then(() => brSay(attachSummary(r), r.failed.length ? "err" : "ok"));
}
$("browseBtn").addEventListener("click", () => { refreshFolders("browse opened"); openBrowse(); });
$("brClose").addEventListener("click", () => { if (!sending) { const done = brDone.size; closeBrowse(); if (done) setStatus(`Attached ${done} file${done === 1 ? "" : "s"} to your email.`, "ok"); } });
$("brBack").addEventListener("click", () => { if (!sending && brStack.length > 1) { brStack.pop(); browseLoad(); } });
$("brGo").addEventListener("click", () => (brMode === "pick" ? finishPick() : attachBrowsed()));

// Folders picked or made in the pop-up can be newer than the job's cached folder list, so they are remembered and added to the attachment folder choices.
const extraFolders = new Map(); // job id -> Map(folder id -> path)
function rememberFolderChoice(id, path) { if (!id || !job) return; if (!extraFolders.has(job._id)) extraFolders.set(job._id, new Map()); extraFolders.get(job._id).set(id, path); }
function addExtraFolders(sel, jobId) { for (const [id, p] of extraFolders.get(jobId) || []) if (![...sel.options].some((o) => o.value === id)) sel.add(new Option(p, id)); }
// Opens the pop-up to choose a folder; done(id, path) is called with the choice ("" for the job's top level).
function openPick(done) {
  if (!job || sending) return;
  brMode = "pick"; brPickCb = done; brPicked = new Map(); brDone = new Set();
  brStack = [{ id: "", name: job.name ? String(job.name).slice(0, 40) : "Job documents" }];
  $("brTitle").textContent = "Choose a Folder"; $("browse").hidden = false; brSay(""); browseLoad();
}
function finishPick() {
  if (sending || brMode !== "pick" || !brStack.length) return;
  const top = brStack[brStack.length - 1], path = brStack.slice(1).map((f) => f.name).join(" / "), cb = brPickCb;
  rememberFolderChoice(top.id, path);
  closeBrowse();
  if (cb) cb(top.id, path);
}
async function createFolderHere() {
  const name = cleanName($("brNewName").value).trim().replace(/[\\/:*?"<>|]+/g, "_");
  if (!name || sending || !job || !brStack.length) return;
  const forJob = job, top = brStack[brStack.length - 1], same = brSubs.find((f) => String(f.name || "").trim().toLowerCase() === name.toLowerCase());
  let id = same ? same._id : "";
  if (!id) {
    sending = true; lockUI(true); brSay(`Creating "${name}"…`, "busy");
    try {
      const made = await api(`/documents/job/${forJob._id}/folders`, { method: "POST", body: JSON.stringify({ name, ...(top.id ? { parentId: top.id } : {}) }) });
      id = made && made._id;
      if (!id) { // the answer did not carry the new folder: look for it by name
        const d = await api(top.id ? `/documents/job/${forJob._id}/folders/${top.id}` : `/documents/job/${forJob._id}/folders`);
        const f = (d.subFolders || []).find((x) => String(x.name || "").trim().toLowerCase() === name.toLowerCase());
        id = f && f._id;
      }
      if (!id) throw new Error("The folder was created but could not be found. Close this and open it again.");
      dropTree(forJob._id); // the cached folder list is out of date now
      diag("folders", `created folder "${name}" from the folder pop-up`);
    } catch (e) { brSay(e.message, "err"); }
    finally { sending = false; lockUI(false); refreshSend(); }
  }
  if (!id || job !== forJob || $("browse").hidden) { brUpdate(); return; }
  $("brNewRow").hidden = true; $("brNewName").value = "";
  brStack.push({ id, name }); // go into the new (or existing) folder, ready to be chosen
  await browseLoad();
}
$("brNew").addEventListener("click", () => { if (sending) return; $("brNewRow").hidden = false; $("brNew").hidden = true; $("brNewName").focus(); });
$("brNewGo").addEventListener("click", createFolderHere);
$("brNewName").addEventListener("keydown", (e) => { if (e.key === "Enter") { e.preventDefault(); createFolderHere(); } });

// The "Save Attachments to" button shows the chosen folder; the hidden list below it keeps the choice.
// Shows the end of a long folder path (the part that tells folders apart): leading folders are dropped for ".../" until it fits.
function fitPickBtn(b, path) {
  b.dataset.path = path; b.title = path;
  const segs = path.split(" / "); let i = 0;
  const set = () => { b.textContent = `📁 ${i ? ".../ " : ""}${segs.slice(i).join(" / ")}`; };
  set();
  if (!b.offsetWidth) return; // hidden: refitted when shown
  while (i < segs.length - 1 && b.scrollWidth > b.clientWidth) { i++; set(); }
}
function refitPicks() { for (const b of document.querySelectorAll("#attPick,.fpick")) if (b.dataset.path && b.offsetWidth) fitPickBtn(b, b.dataset.path); }
window.addEventListener("resize", refitPicks);
function pickLabel(sel) { const o = sel.selectedOptions && sel.selectedOptions[0]; return o ? o.text : "Job documents (top level)"; }
function syncAttPick() {
  const af = $("attFolder"), b = $("attPick");
  b.disabled = af.disabled || !job;
  if (!job) b.textContent = "Choose a job first";
  else if (af.options.length === 0) b.textContent = "Loading folders…";
  else fitPickBtn(b, pickLabel(af));
}
function setFolderChoice(sel, id, path) {
  const af = $("attFolder");
  if (id && ![...af.options].some((o) => o.value === id)) af.add(new Option(path, id)); // the row lists are copies of this list
  if (sel === af) { af.value = id; af.dispatchEvent(new Event("change")); } // un-ticks attachments already in that folder
  else { fillAttRowSelects(); sel.value = id; sel.dataset.touched = "1"; }
  fillAttRowSelects();
}
$("attPick").addEventListener("click", () => { if (!sending && job) openPick((id, path) => setFolderChoice($("attFolder"), id, path)); });

// Email header block + the email's own HTML. Scripts are removed, and inline (cid:) images are embedded.
// A tag that is never closed ("<p" or "<img" with no ">" before the next "<") is turned into plain text. Without this, the pattern matching below
// has to look to the end of the email from every such tag, which takes seconds on a large badly formed email (time grows with the square of its size).
const tidyTagSoup = (html) => String(html || "").replace(/<[^<>]*(?=<|$)/g, (m) => "&lt;" + m.slice(1));
// Removes <script>…</script> blocks in one pass (an unclosed script runs to the end, as a browser reads it).
function dropScripts(html) {
  const lower = html.toLowerCase();
  let out = "", pos = 0;
  for (;;) {
    const i = lower.indexOf("<script", pos);
    if (i < 0) break;
    out += html.slice(pos, i);
    const j = lower.indexOf("</script", i + 7);
    if (j < 0) { pos = html.length; break; }
    const k = html.indexOf(">", j);
    pos = k < 0 ? html.length : k + 1;
  }
  return out + html.slice(pos);
}
function prepBody(bodyHtml, cid, noStyle) { // the email's own HTML made ready for a PDF
  let body = tidyTagSoup(dropScripts(String(bodyHtml || "")));
  body = body.replace(/cid:([^"'\s)>]+)/gi, (m, id) => (cid && (cid.get(id.toLowerCase()) || cid.get(id.split("@")[0].toLowerCase()))) || m);
  // Outlook on the web puts a 1-pixel placeholder in src and keeps the real picture in originalsrc (or names its attachment in data-custom).
  // Each picture is given its real source; one that cannot be found becomes a short note, because a placeholder stretched to the
  // picture's size would leave a large blank gap.
  const NOTE = '<span style="color:#888;font-size:11px">[picture not included]</span>';
  const attr = (tag, name) => { const m = new RegExp("\\s" + name + "\\s*=\\s*(\"([^\"]*)\"|'([^']*)')", "i").exec(tag); return m ? (m[2] != null ? m[2] : m[3]) : null; };
  const noAttr = (tag, name) => tag.replace(new RegExp("\\s" + name + "\\s*=\\s*(\"[^\"]*\"|'[^']*')", "ig"), "");
  const kinds = {};
  const kind = (k) => { kinds[k] = (kinds[k] || 0) + 1; };
  body = body.replace(/<img\b[^>]*>/gi, (tag) => {
    const src = attr(tag, "src") || "", orig = attr(tag, "originalsrc") || "", dc = attr(tag, "data-custom");
    kind(/^data:/i.test(src) ? (/^data:image\/gif;base64,[A-Za-z0-9+\/=]{0,200}$/i.test(src) ? "src placeholder" : "src data picture") : /^https?:/i.test(src) ? "src web address" : /^cid:/i.test(src) ? "src cid" : "src other" ); if (orig) kind("has originalsrc"); if (dc) kind("has data-custom");
    let use = /^data:image\/(?!gif;base64,[A-Za-z0-9+\/=]{0,200}$)/i.test(src) ? src : ""; // a real picture is already there
    if (!use && /^data:image\//i.test(orig)) use = orig;
    if (!use && dc && cid) { let id = dc; try { id = decodeURIComponent(dc); } catch { /* use as is */ } use = cid.get("id:" + id) || cid.get("id:" + dc) || ""; }
    if (!use && /^https?:/i.test(src)) return tag; // an ordinary web picture
    if (!use) return NOTE; // placeholder, unresolved cid:, or nothing usable
    return noAttr(noAttr(noAttr(noAttr(tag, "src"), "originalsrc"), "data-custom"), "srcset").replace(/<img\b/i, `<img src="${use}"`);
  });
  try { if (Object.keys(kinds).length) picLog.push("picture tags in the email: " + Object.entries(kinds).map(([k, v]) => `${v} x ${k}`).join(", ")); } catch { /* log only */ }
  // Pictures set as backgrounds or left without a source cannot be shown either
  body = body.replace(/<img\b[^>]*\bsrc\s*=\s*["']?cid:[^>]*>/gi, NOTE);
  // Runs of empty lines and paragraphs make big blank spaces: keep one.
  body = body.replace(/(<br\s*\/?>\s*){3,}/gi, "<br><br>").replace(/(<p\b[^>]*>(?:\s|&nbsp;|<br\s*\/?>|<o:p>\s*<\/o:p>)*<\/p>\s*){2,}/gi, "<p>&nbsp;</p>");
  // no scripts, forms, frames, event handlers or page-wide settings from the email itself
  try { if (window.WBThread && window.WBThread.sanitize) body = window.WBThread.sanitize(body, { keepStyle: true }); } catch { /* the page's own security policy still applies */ }
  // earlier emails quoted inside this one get the same grey header bar as every other message
  try {
    if (window.WBThread && window.WBThread.restyleHeaders) {
      const prof = (Office.context.mailbox && Office.context.mailbox.userProfile) || {};
      body = window.WBThread.restyleHeaders(body, { me: [prof.emailAddress, prof.displayName] });
    }
  } catch { /* the original header text stays */ }
  return body;
}
function buildEmailHtml({ subject, meta, bodyHtml, cid }) {
  const body = prepBody(bodyHtml, cid);
  const rows = meta.filter(([, v]) => v).map(([k, v]) =>
    `<tr><td style="padding:1px 10px 1px 0;font-weight:bold;vertical-align:top;white-space:nowrap">${escHtml(k)}</td><td style="padding:1px 0">${escHtml(v)}</td></tr>`).join("");
  return `<!doctype html><html><head><meta charset="utf-8">` +
    `<meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src data: https:; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'">` +
    `<style>img{max-width:100%!important;height:auto!important}*{break-inside:auto!important;page-break-inside:auto!important;min-height:0!important}div:empty,p:empty{display:none!important}p[class*=MsoNormal],li[class*=MsoNormal]{margin:0}</style></head><body style="margin:0">` + // keeps pictures in proportion
    `<div style="font:13px Arial,Helvetica,sans-serif;color:#000;border-bottom:1px solid #999;padding-bottom:10px;margin-bottom:14px">` +
    `<div style="font-size:18px;font-weight:bold;margin-bottom:8px">${escHtml(subject || "(No subject)")}</div><table style="border-collapse:collapse">${rows}</table></div>` +
    `<div>${body}</div></body></html>`;
}

/* ---------- one PDF per email conversation (optional setting) ---------- */
const WB_WEB = "https://preview.wunderbuild.com"; // the Wunderbuild web address used for the links inside the conversation PDF
const wbLink = (jobId, folderId) => `${WB_WEB}/jobs/${encodeURIComponent(jobId)}/documents${folderId ? "/" + encodeURIComponent(folderId) : ""}`;
// The PDF and conversation tools are only loaded when they are needed, so the panel opens quicker.
const toolLoads = {};
function loadTool(file, ready) {
  if (ready()) return Promise.resolve();
  if (!toolLoads[file]) {
    toolLoads[file] = new Promise((ok, no) => {
      const sc = document.createElement("script");
      sc.src = `${file}?v=${APP_VERSION}`; sc.onload = () => (ready() ? ok() : no(new Error(`${file} did not start`))); sc.onerror = () => no(new Error(`${file} did not load`));
      document.head.appendChild(sc);
    });
    toolLoads[file].catch(() => { delete toolLoads[file]; });
  }
  return toolLoads[file];
}
const haveWin = (k) => typeof window !== "undefined" && !!window[k];
const loadThreadTool = () => loadTool("thread.js", () => haveWin("WBThread"));
const loadConvTools = () => Promise.all([loadThreadTool(), loadTool("pdf-lib.min.js", () => haveWin("PDFLib") && !!window.PDFLib.PDFDocument)]);
const parseMsgIds = (s) => String(s || "").match(/<[^>]+>/g) || [];
// Message-ID, In-Reply-To and References of the open email. Outlook only gives these through item.internetHeaders for an email being written,
// so for a received email they are read from the exported .eml the add-in already has in hand (emlBytes). Records where they came from.
async function readThreadHeaders(emlBytes) {
  let h = await readThreadHeadersFromOutlook(), from = "Outlook";
  if (!(h.inReplyTo || (h.refs && h.refs.length)) && emlBytes) { try { await loadTool("mime.js", () => haveWin("WBMime")); } catch { /* tried below */ } }
  if (!(h.inReplyTo || (h.refs && h.refs.length)) && emlBytes && window.WBMime && window.WBMime.headers) {
    try { const e = window.WBMime.headers(emlBytes); const mine = { msgId: parseMsgIds(e.msgId)[0] || "", inReplyTo: parseMsgIds(e.inReplyTo)[0] || "", refs: parseMsgIds(e.references) }; if (mine.msgId || mine.inReplyTo || mine.refs.length) { h = mine; from = "the exported email"; } else from = ""; } catch { from = ""; }
  } else if (!(h.msgId || h.inReplyTo || (h.refs && h.refs.length))) from = "";
  diag("save", from ? `conversation links read from ${from}: reply-to ${h.inReplyTo ? "yes" : "no"}, references ${h.refs && h.refs.length ? h.refs.length : 0}` : "conversation links: none could be read (only the quoted text can join this email to its conversation)");
  return h;
}
function readThreadHeadersFromOutlook() {
  return new Promise((resolve) => {
    const it = Office.context.mailbox.item;
    if (!it || !it.internetHeaders || typeof it.internetHeaders.getAsync !== "function") return resolve({});
    const timer = setTimeout(() => resolve({}), 2500);
    try {
      it.internetHeaders.getAsync(["in-reply-to", "references", "message-id"], (r) => {
        clearTimeout(timer);
        const v = r.status === Office.AsyncResultStatus.Succeeded ? (r.value || {}) : {};
        const get = (k) => { const key = Object.keys(v).find((x) => x.toLowerCase() === k); return key ? v[key] : ""; };
        resolve({ msgId: parseMsgIds(get("message-id"))[0] || "", inReplyTo: parseMsgIds(get("in-reply-to"))[0] || "", refs: parseMsgIds(get("references")) });
      });
    } catch { clearTimeout(timer); resolve({}); }
  });
}
// A conversation is recognised by the messages in it (who answered whom, and what is quoted), never by the subject alone.
// The subject in the file name only narrows down which PDFs to look at; a record kept on this computer also finds a PDF when the subject was changed.
const CPDF_PREFIX = "wb_cpdf_";
function rememberConvPdf(keys, jobId, docId) {
  for (const k of keys) store.set(CPDF_PREFIX + hash40(k), JSON.stringify({ j: jobId, d: docId, at: Date.now() }));
  const all = []; for (const k of Object.keys(localStorage)) { if (k.startsWith(CPDF_PREFIX)) { try { all.push({ k, at: JSON.parse(localStorage.getItem(k)).at || 0 }); } catch { all.push({ k, at: 0 }); } } }
  all.sort((a, b) => b.at - a.at).slice(400).forEach((r) => store.remove(r.k));
}
// A short lock held on the Worker while one person updates a conversation PDF, so two people cannot overwrite each other.
// If the Worker has no lock service (older Worker), saving carries on without one.
async function lockCall(path, body) {
  const res = await fetch(base().replace(/\/api$/, "") + path, { method: "POST", headers: { "x-api-key": $("key").value.trim(), "Content-Type": "application/json" }, body: JSON.stringify(body) });
  if (!res.ok) throw new Error(`lock service status ${res.status}`);
  return res.json();
}
const myFirstName = () => { try { return String(Office.context.mailbox.userProfile.displayName || "").trim().split(/[\s,]+/)[0].slice(0, 30); } catch (e) { return ""; } }; // shown to a colleague who has to wait
const LOCK_WAIT_MS = 90000, LOCK_RENEW_MS = 15000; // a save can take a minute when Wunderbuild is slow: wait that long, and keep the lock alive while saving
async function acquireConvLock(key, what = "this email conversation's PDF") { // { key, owner }, or null when there is no lock service; throws if someone else keeps it for too long
  if (/\/\/api\.wunderbuild\.com/i.test(base())) return null;
  const owner = newId(), t0 = Date.now(), name = myFirstName();
  for (;;) {
    let r;
    try { r = await lockCall("/lock", { key, owner, name }); } catch (e) { diag("save", `no lock: ${e.message}`); return null; }
    if (r && r.ok) { const lock = { key, owner, timer: setInterval(() => { lockCall("/lock", { key, owner, name }).catch(() => {}); }, LOCK_RENEW_MS) }; return lock; } // the Worker lock ends by itself after 45 s, so it is renewed while this save runs
    const waited = Math.round((Date.now() - t0) / 1000);
    if (Date.now() - t0 > LOCK_WAIT_MS) throw new Error(`Someone else has been updating ${what} for over ${Math.round(LOCK_WAIT_MS / 1000)} seconds, so nothing was saved. Please wait a minute and try again.`);
    setStatus(`${r && r.name ? r.name : "Someone else"} is saving ${what}: waiting for them to finish (about ${Math.max(1, Number(r && r.seconds) || 1)} s left on their hold; ${waited} s waited, up to ${Math.round(LOCK_WAIT_MS / 1000)} s)…`, "busy");
    await sleep(1500);
  }
}
function releaseConvLock(lock) { if (lock) { clearInterval(lock.timer); lockCall("/lock/release", { key: lock.key, owner: lock.owner }).catch(() => {}); } }

// Adds this email to its conversation PDF (if there is one in the job) and draws the whole thing again.
// Returns { bytes, old } where `old` is the earlier PDF to be replaced. Throws if anything is unusual: the caller then saves a normal PDF.
async function buildConversationPdf({ snap, subject, bodyHtml, inl, id, jobId, docs, outlookFolderId, emlName, topLink, exactPics, emlBytes }) {
  const T = window.WBThread, L = window.PDFLib;
  if (!T || !L || !L.PDFDocument) throw new Error("the conversation tools did not load");
  const hdr = snap.compose ? {} : await readThreadHeaders(emlBytes);
  const me = String((Office.context.mailbox.userProfile && Office.context.mailbox.userProfile.emailAddress) || "").toLowerCase();
  const fromAddr = (snap.from && snap.from.emailAddress) || "";
  const list = (a) => (a || []).map((x) => x.displayName || x.emailAddress).join(", ").slice(0, 300);
  const cid = buildCidMap(bodyHtml, inl, (m) => diag("pictures", m), exactPics);
  const mkEntry = (t) => { // this email as an entry of the record
    let html = T.sanitize(prepBody(t.html, cid, true), { scope: "m" + hash40(id).slice(0, 8) }); // the email's own styles apply only inside its own block, so they cannot change the rest of the PDF
    if (html.length > 2500000) html = html.replace(/<img\b[^>]*\bsrc\s*=\s*["']?data:[^>]*>/gi, '<span style="color:#888;font-size:11px">[picture not included]</span>');
    return {
      id, at: (snap.date || new Date()).toISOString(),
      dir: snap.compose || (fromAddr && fromAddr.toLowerCase() === me) ? "sent" : "received",
      from: (snap.from && (snap.from.displayName || snap.from.emailAddress)) || "Unknown", fromAddr, to: list(snap.to), cc: list(snap.cc),
      atts: (snap.attachments || []).filter((a) => !a.isInline).map((a) => a.name), html,
      hashes: T.hashesOf(t.full), pairs: T.pairsOf(t.full), quote: t.quote, quoteCount: t.quoteCount, quoteRatio: t.quoteRatio,
      convId: String(snap.conversationId || "").slice(0, 200),
      msgId: hdr.msgId || String(snap.internetMessageId || "").trim(), inReplyTo: hdr.inReplyTo || "", refs: hdr.refs || [],
      link: outlookFolderId ? wbLink(jobId, outlookFolderId) : "", emlName: emlName || "",
    };
  };
  // which PDFs to look at: the one this computer remembers for the thread, then PDFs named for this subject
  const cands = [], seen = new Set();
  const add = (d) => { if (d && d._id && !seen.has(d._id) && !d.isDeleted) { seen.add(d._id); cands.push(d); } };
  const probe = mkEntry(T.trim(bodyHtml, null));
  const remembered = [...new Set([...T.threadKeys(probe), ...(probe.convId ? ["conv:" + probe.convId] : [])].map((k) => { try { const r = JSON.parse(store.get(CPDF_PREFIX + hash40(k)) || "null"); return r && r.j === jobId && r.d ? r.d : ""; } catch { return ""; } }).filter(Boolean))];
  // A remembered PDF is asked for its download address straight away (no separate look-up first: one Wunderbuild wait saved). Its name comes with that answer.
  const forget = (d) => { for (const k of Object.keys(localStorage)) { if (k.startsWith(CPDF_PREFIX)) { try { if (JSON.parse(localStorage.getItem(k)).d === d) localStorage.removeItem(k); } catch { /* ignore */ } } } };
  remembered.forEach((d) => add({ _id: d, name: "", remembered: true }));
  const tail = cleanName(T.normSubject(subject)).trim().toLowerCase();
  (docs || []).filter((d) => isPdfDoc(d))
    .map((d) => ({ d, m: /^\d{4}-\d{2}-\d{2} - (.*?)(?: \(\d+\))?\.pdf$/i.exec(d.name || "") }))
    .filter((x) => x.m && x.m[1].trim().toLowerCase() === tail)
    .map((x) => x.d).sort((a, b) => String(b.name).localeCompare(String(a.name))).slice(0, 12).forEach(add); // up to 12 same-subject PDFs, so the real conversation PDF is not lost among many
  // An email with no quoted earlier message and no conversation id cannot belong to an older PDF, so the (slow) look at recent PDFs is skipped for it.
  if (!cands.length && ((probe.quoteCount || 0) > 0 || probe.convId)) { // a new subject (or a changed one) with nothing remembered: the newest recent PDFs of this folder are also looked at; the email joins one only if its messages really belong to it
    const cutoff = Date.now() - 30 * 86400000;
    (docs || []).filter((d) => isPdfDoc(d) && !d.isDeleted).map((d) => ({ d, m: /^(\d{4}-\d{2}-\d{2}) - /.exec(d.name || "") }))
      .filter((x) => x.m && new Date(x.m[1]).getTime() >= cutoff)
      .sort((p, q) => String(q.d.name).localeCompare(String(p.d.name))).slice(0, 3).forEach((x) => add(x.d));
    if (cands.length) diag("save", `no PDF for this subject: ${cands.length} recent PDF(s) checked in case the subject was changed`);
  }
  let meta = null, old = null, entry = null, oldBytes = null;
  // Every candidate is read at the same time; the first one (in order) that this email belongs to is used. A PDF this computer saved last
  // (same document, same size in the folder listing) is read from the copy kept here, with no download (A4).
  const listed = new Map((docs || []).map((d) => [d._id, d]));
  let fromCopy = 0;
  const reads = await Promise.all(cands.slice(0, 8).map(async (d) => {
    try {
      const ls = listed.get(d._id), c = ls && ls.size != null ? await convCacheGet(d._id) : null;
      if (c && Array.isArray(c.sizes) && c.sizes.includes(Number(ls.size))) {
        if (!d.name) d.name = ls.name || c.name || "";
        fromCopy++;
        return { d, m: JSON.parse(c.meta), bytes: c.bytes };
      }
      const info = await api(`/documents/job/${jobId}/${d._id}/download-url`);
      if (!d.name) d.name = info.name || "";
      const bytes = await fetchBytes(info.url);
      const m = await T.unpackMeta(bytes, L);
      return m ? { d, m, bytes } : null;
    } catch (e) { // not readable: the others are tried (a remembered PDF that is gone is forgotten, so it is not asked about again)
      if (d.remembered && /returned (400|404)\b/.test(String(e && e.message))) forget(d._id);
      return null;
    }
  }));
  if (fromCopy) diag("save", `${fromCopy} conversation PDF(s) read from the copy kept on this computer (no download)`);
  for (const r of reads) {
    if (!r) continue;
    const e = mkEntry(T.trim(bodyHtml, T.knownHashes(r.m, id), undefined, T.knownPairs(r.m, id)));
    if (T.belongs(r.m, e)) { meta = r.m; old = r.d; entry = e; oldBytes = r.bytes; break; }
  }
  if (!entry) entry = probe; // a new conversation
  const oldSnap = meta ? Object.assign({}, meta, { entries: meta.entries.slice() }) : null; // as it was, to decide whether this email can simply go on top
  meta = T.addEntry(meta, subject, entry);
  // The Worker accepts a page up to 8 MB. As a conversation grows, the pictures of the OLDEST emails are dropped from the PDF first (their original
  // .eml files still have them); if even that is not enough, this email starts a fresh PDF for the conversation instead of failing.
  const PAGE_LIMIT = 7400000, META_LIMIT = 7000000, GONE = '<span style="color:#888;font-size:11px">[picture not kept: this conversation PDF became too large. The original email file has it]</span>';
  const tooBig = (m) => T.pageHtml(m, { topLink }).length > PAGE_LIMIT || JSON.stringify(m).length > META_LIMIT;
  let dropped = 0, continued = false;
  if (tooBig(meta)) {
    for (const e of meta.entries.filter((x) => x.id !== entry.id).sort((x, y) => String(x.at).localeCompare(String(y.at)))) {
      if (!/<img\b[^>]*\bsrc\s*=\s*["']?data:/i.test(e.html || "")) continue;
      e.html = e.html.replace(/<img\b[^>]*\bsrc\s*=\s*["']?data:[^>]*>/gi, GONE); dropped++;
      if (!tooBig(meta)) break;
    }
    if (tooBig(meta)) { meta = T.addEntry(null, subject, entry); old = null; continued = true; } // start a new PDF; it keeps the conversation going
    if (tooBig(meta)) throw new Error("the email is too large to keep in a conversation PDF");
    diag("save", continued ? "conversation PDF was full: this email starts a new PDF for the conversation" : `conversation PDF was getting too large: pictures of ${dropped} older email(s) were left out of it`);
  }
  const keys = [...meta.entries.flatMap(T.threadKeys), ...meta.entries.map((x) => x.convId ? "conv:" + x.convId : "").filter(Boolean)];
  // A cover (header and list of messages) plus the messages, joined and numbered here. When this email is simply the next reply at the end
  // of a straight thread, only it is drawn and its pages go on top of the pages already drawn (A5); otherwise everything is drawn again.
  if (T.joinAndNumber && !layout2Off) {
    try {
      const add = !!(oldSnap && oldBytes && old && !continued && !dropped && oldBytes.length < 25 * 1048576 && T.canAddOnTop(oldSnap, meta, entry.id));
      // ONE request to the PDF service: the cover (always exactly page 1) and the messages, or the cover and only this email
      const bk = await renderPart(T.bookHtml(meta, { topLink }, add ? entry : null));
      if (!bk.off) { layout2Off = true; throw new Error("the PDF service on the Worker does not leave page numbers out yet"); }
      meta.layout = 2; meta.coverPages = 1; meta.inc = add ? (oldSnap.inc || 0) + 1 : 0;
      const parts = [{ bytes: bk.bytes }];
      if (add) parts.push({ bytes: oldBytes, skip: oldSnap.coverPages });
      const bytes = await T.packMeta(await T.joinAndNumber(parts, L), meta, L);
      diag("save", add ? `conversation PDF: only the new email was drawn and put on top (${meta.inc} in a row)` : "conversation PDF: drawn in full (cover and messages)");
      return { bytes, old, count: meta.entries.length, keys, continued, meta };
    } catch (e) {
      if (renderBusy()) throw e; // the PDF service is at its limit: drawing again now would only be refused too
      diag("save", `conversation PDF in parts not used: ${e && e.message}; drawn as one page instead`);
    }
  }
  delete meta.layout; delete meta.coverPages; delete meta.inc; // the older single-page layout: the next save draws it afresh
  const page = T.pageHtml(meta, { topLink });
  return { bytes: await T.packMeta(await renderPdf(page), meta, L), old, count: meta.entries.length, keys, continued, meta };
}
let layout2Off = false; // the Worker did not confirm it left the page numbers out (an older Worker): until the panel reopens, the one-page layout is used
// Cloudflare's free plan draws one PDF every 10 seconds for the whole account (the Worker waits that out and tries again). When the
// Worker still reports the limit, this panel asks for no more PDFs for a minute, so one save does not use up the next few tries
// with fallbacks that would be refused too (it saves a basic text PDF instead).
let renderBlockedUntil = 0;
const renderBusy = () => Date.now() < renderBlockedUntil;
function noteRenderLimit(text) {
  if (/\b429\b|rate limit|time limit/i.test(String(text || ""))) {
    renderBlockedUntil = Date.now() + 60000;
    diag("pdf", `the PDF service is at Cloudflare's limit${/daily|for today|per day/i.test(text) ? " for today (10 minutes of drawing a day on the free plan)" : ""}; no PDFs asked for during the next minute`);
  }
}
const renderBusyError = () => new Error("the PDF service is at Cloudflare's limit just now (try again in a minute)");
// One conversation PDF, drawn by the Worker without page numbers ({footer:false}); off = the Worker confirmed it.
async function renderPart(html) {
  const b = base();
  if (/\/\/api\.wunderbuild\.com/i.test(b)) throw new Error("no Worker proxy in the API base URL");
  if (renderBusy()) throw renderBusyError();
  const res = await fetch(b.replace(/\/api$/, "") + "/pdf", { method: "POST", signal: AbortSignal.timeout(75000),
    headers: { "x-api-key": $("key").value.trim(), "Content-Type": "application/json" }, body: JSON.stringify({ html, footer: false }) });
  if (!res.ok) { const t = await res.text(); noteRenderLimit(t); throw new Error(t.slice(0, 160) || `status ${res.status}`); }
  const bytes = new Uint8Array(await res.arrayBuffer());
  if (String.fromCharCode(...bytes.slice(0, 4)) !== "%PDF") throw new Error("the reply was not a PDF");
  return { bytes, off: res.headers.get("x-wb-footer") === "off" };
}

// A4: the last conversation PDFs this computer saved (bytes and record), kept in the browser's IndexedDB so the next email in the thread
// needs no download. Keyed by the Wunderbuild document id; used only when the folder listing shows the same document with the same size.
const CC_IDS = "wb_cc_ids", CC_MAX = 20;
let ccDb = null;
function ccOpen() {
  if (!ccDb) ccDb = new Promise((ok, no) => { try { const r = indexedDB.open("wb_conv_cache", 1); r.onupgradeneeded = () => r.result.createObjectStore("pdf"); r.onsuccess = () => ok(r.result); r.onerror = () => no(r.error); } catch (e) { no(e); } });
  ccDb.catch(() => { ccDb = null; });
  return ccDb;
}
async function convCacheGet(id) {
  try { const db = await ccOpen(); return await new Promise((ok) => { const q = db.transaction("pdf").objectStore("pdf").get(id); q.onsuccess = () => ok(q.result || null); q.onerror = () => ok(null); }); }
  catch { return null; }
}
async function convCachePut(id, value) {
  try {
    const db = await ccOpen();
    let ids = []; try { ids = JSON.parse(store.get(CC_IDS) || "[]"); } catch { ids = []; }
    ids = [id, ...ids.filter((x) => x !== id)];
    const drop = ids.slice(CC_MAX); ids = ids.slice(0, CC_MAX);
    await new Promise((ok) => { const tx = db.transaction("pdf", "readwrite"), st = tx.objectStore("pdf"); st.put(value, id); for (const x of drop) st.delete(x); tx.oncomplete = ok; tx.onerror = ok; tx.onabort = ok; });
    store.set(CC_IDS, JSON.stringify(ids));
  } catch { /* only a head start for the next save */ }
}

async function renderPdf(html) {
  const b = base();
  if (/\/\/api\.wunderbuild\.com/i.test(b)) throw new Error("no Worker proxy in the API base URL");
  if (renderBusy()) throw renderBusyError();
  const ctl = new AbortController(), timer = setTimeout(() => ctl.abort(), 75000); // the Worker may wait out Cloudflare's limit (up to about 21 s)
  try {
    let res;
    try {
      res = await fetch(b.replace(/\/api$/, "") + "/pdf", {
        method: "POST", signal: ctl.signal,
        headers: { "x-api-key": $("key").value.trim(), "Content-Type": "application/json" },
        body: JSON.stringify({ html }),
      });
    } catch (e) { throw new Error(e.name === "AbortError" ? "timed out" : "could not reach the Worker"); }
    if (!res.ok) { const t = await res.text(); noteRenderLimit(t); throw new Error(t.slice(0, 160) || `status ${res.status}`); }
    const bytes = new Uint8Array(await res.arrayBuffer());
    if (String.fromCharCode(...bytes.slice(0, 4)) !== "%PDF") throw new Error("the reply was not a PDF");
    return bytes;
  } finally { clearTimeout(timer); }
}

/* ---------- unique reference ID and duplicate check ---------- */
// A short ID derived from the email's own message ID, so the same email gets the same ID for everyone.
// Small non-cryptographic hash (cyrb53 style): gives the same result in every browser, with no extra libraries.
function hash40(str) {
  let h1 = 0xdeadbeef, h2 = 0x41c6ce57;
  for (let i = 0; i < str.length; i++) {
    const ch = str.charCodeAt(i);
    h1 = Math.imul(h1 ^ ch, 2654435761);
    h2 = Math.imul(h2 ^ ch, 1597334677);
  }
  h1 = Math.imul(h1 ^ (h1 >>> 16), 2246822507) ^ Math.imul(h2 ^ (h2 >>> 13), 3266489909);
  h2 = Math.imul(h2 ^ (h2 >>> 16), 2246822507) ^ Math.imul(h1 ^ (h1 >>> 13), 3266489909);
  return ((h2 >>> 0).toString(16).padStart(8, "0") + (h1 >>> 0).toString(16).padStart(8, "0")).slice(0, 10);
}
async function emailId(item) {
  // Runs straight away (no waiting), so it reads the email that is open right now.
  return hash40((item.wbId ? String(item.wbId) // a reply saved while being written: same reference as the draft had
    : item.internetMessageId ? String(item.internetMessageId).trim()
    : [fmtAddr(item.from), item.date ? item.date.toISOString() : "", item.subject || ""].join("|")
  ).toLowerCase());
}

async function listDocs(jobId, folderId, low) {
  const o = low ? { low: true } : {};
  const url = (page) => `/documents/job/${jobId}?page=${page}&limit=100${folderId ? `&folderId=${folderId}` : ""}`;
  const first = await api(url(1), o);
  let out = (first.result || []).filter((x) => !x.isDeleted);
  const p = first.pagination || {};
  if (p.totalPages > 1) { // the remaining pages are asked for together
    const rest = await Promise.all(Array.from({ length: Math.min(p.totalPages, 30) - 1 }, (_, i) => api(url(i + 2), o)));
    for (const d of rest) out = out.concat((d.result || []).filter((x) => !x.isDeleted));
  } else if (p.hasNextPage) { // no page count given: go one page at a time
    for (let page = 2; page <= 30; page++) {
      const d = await api(url(page), o);
      out = out.concat((d.result || []).filter((x) => !x.isDeleted));
      if (!d.pagination || !d.pagination.hasNextPage) break;
    }
  }
  return out;
}

// One call for a whole folder when the dev test on this computer showed Wunderbuild's folder detail to be complete; otherwise the normal paged listing.
async function listFolderDocs(jobId, folderId, low) {
  if (folderId && store.get("wb_folderdocs") !== "0") { // on for everyone since the 19 Nov test (108 of 108 files returned, past the 100 page size); a failed test on a PC turns it off there
    try { const d = await api(`/documents/job/${jobId}/folders/${folderId}`, low ? { low: true } : {}); if (Array.isArray(d.documents)) return d.documents.filter((x) => !x.isDeleted); } catch { /* the normal listing follows */ }
  }
  return listDocs(jobId, folderId, low);
}
// Looks in the folder the email will be saved to, and in Correspondence, plus each one's "Outlook Files" folder.
async function findExisting(forJob, destFolderId, id, corrOnly) {
  const corr = findNamedOption($("folder").options, "Correspondence");
  // The "already saved" check looks only in Correspondence / Outlook Files (where the saved .eml, which carries the reference, goes).
  const folders = corrOnly ? [corr ? corr.value : destFolderId] : [...new Set([destFolderId, corr ? corr.value : destFolderId])];
  const lists = await Promise.all(folders.map(async (f) => {
    const outlookId = await findOutlookFolderId(f, forJob._id);
    if (corrOnly) return outlookId ? listFolderDocs(forJob._id, outlookId) : [];
    const [docs, inOutlook] = await Promise.all([listDocs(forJob._id, f), outlookId ? listFolderDocs(forJob._id, outlookId) : []]); // both folders at the same time
    return [...docs, ...inOutlook];
  }));
  const all = lists.flat(), hits = all.filter((d) => (d.name || "").includes(`[${id}]`));
  hits.all = all; // every file seen, used to keep new PDF names from clashing
  return hits;
}

// Remembers on this computer which emails are already saved, so opening one again shows it at once (confirmed quietly afterwards).
// "Not saved" answers are only kept for this session (10 minutes), since someone else could save the email meanwhile.
const SAVED_PREFIX = "wb_saved_", notSavedAt = new Map();
const savedMarkKey = (id, jobId) => SAVED_PREFIX + id + "_" + jobId;
const EML_PREFIX = "wb_emlids_"; // per job: { at, ids: { reference: savedMs } } read from the job's Outlook Files folder by the set-up button
function readEmlIndex(jobId) { try { const r = JSON.parse(store.get(EML_PREFIX + jobId) || "null"); return r && r.ids ? r : null; } catch { return null; } }
function readSavedMark(id, jobId) {
  try { const r = JSON.parse(store.get(savedMarkKey(id, jobId)) || "null"); if (r && r.at && Date.now() - r.at < CONV_MAX_AGE) return r; } catch { /* ignore */ }
  const ix = readEmlIndex(jobId); // saved by anyone, found by the set-up scan
  if (ix && Object.prototype.hasOwnProperty.call(ix.ids, id)) return { at: ix.at, saved: ix.ids[id] };
  return null;
}
// Reads the saved .eml names in the job's Correspondence / Outlook Files folder and keeps their references.
async function indexJobEmails(jobId) {
  const list = readSavedTree(jobId); const tree = list && list.list;
  if (!tree) throw new Error("no folder list");
  const out = tree.find((f) => f.path.toLowerCase() === "correspondence / outlook files");
  const ids = {};
  const docs = out ? await listDocs(jobId, out.id, true) : [];
  for (const d of docs) {
    const m = isEmlDoc(d) && /\[([^\[\]]+)\]\.eml$/i.exec(d.name || "");
    if (m) { const t = docSavedAt(d); ids[m[1].toLowerCase()] = t ? t.getTime() : 0; }
  }
  backfillSaved(jobId, docs); // the shared list learns them too
  store.set(EML_PREFIX + jobId, JSON.stringify({ at: Date.now(), ids }));
  return Object.keys(ids).length;
}
function rememberSaved(id, jobId, savedMs) { notSavedAt.delete(id + "_" + jobId); store.set(savedMarkKey(id, jobId), JSON.stringify({ at: Date.now(), saved: savedMs || Date.now() })); }
// The Worker (when it has its D1 database) keeps a shared list of saved emails, so an email a colleague saved shows as saved straight away.
// Only the job id and the add-in's own random reference are sent. Any problem (older Worker, no database, offline) is ignored: Wunderbuild stays the truth.
const workerRoot = () => base().replace(/\/api\/?$/, "");
let sharedListOff = false; // the Worker has no database (501): not asked again until the panel is reopened
// { ok: the Worker answered, at: when the email was saved (ms) or 0, filled: when this job's whole saved list was last sent to the Worker (0 = never) }
async function workerSaved(jobId, id) {
  const none = { ok: false, at: 0, filled: 0 };
  if (sharedListOff || /\/\/api\.wunderbuild\.com/i.test(base())) return none;
  try {
    const r = await fetch(workerRoot() + "/saved/check", { method: "POST", headers: { "x-api-key": $("key").value.trim(), "Content-Type": "application/json" }, body: JSON.stringify({ job: jobId, refs: [id] }), signal: AbortSignal.timeout(3000) });
    if (r.status === 501) sharedListOff = true;
    if (!r.ok) return none;
    const d = await r.json();
    return { ok: true, at: (d && d.saved && Number(d.saved[id])) || 0, filled: Number(d && d.filled) || 0 };
  } catch { return none; }
}
// Sends every saved-email reference found in a job's Correspondence / Outlook Files listing to the Worker, once per job, so afterwards
// "not in the shared list" can be trusted and opening an email needs no Wunderbuild listing at all. Only references and the job id are sent.
const backfilled = new Set();
function backfillSaved(jobId, docs) {
  if (sharedListOff || backfilled.has(jobId) || /\/\/api\.wunderbuild\.com/i.test(base())) return;
  const refs = [...new Set((docs || []).map((d) => { const m = isEmlDoc(d) && /\[([^\[\]]+)\]\.eml$/i.exec(d.name || ""); return m ? m[1].toLowerCase() : ""; }).filter((r) => /^[a-z0-9_-]{4,64}$/.test(r)))];
  if (refs.length > 2000) return; // a list this long is left to the normal checks
  backfilled.add(jobId);
  fetch(workerRoot() + "/saved/bulk", { method: "POST", headers: { "x-api-key": $("key").value.trim(), "Content-Type": "application/json" }, body: JSON.stringify({ job: jobId, refs, complete: true }), signal: AbortSignal.timeout(8000) })
    .then((r) => { if (r.status === 501) sharedListOff = true; if (r.ok) diag("saved", `shared saved list filled in for this job (${refs.length} saved email(s))`); else backfilled.delete(jobId); })
    .catch(() => backfilled.delete(jobId));
}

// Which job an email thread was saved to, shared through the Worker, so a colleague's save fills in the job for the rest of the thread.
// Only one-way hashes of the emails' Message-IDs are sent (never the IDs, subjects or addresses).
let threadsOff = false;
async function threadKey(msgId) {
  const d = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(String(msgId).trim().toLowerCase()));
  return [...new Uint8Array(d)].slice(0, 16).map((b) => b.toString(16).padStart(2, "0")).join("");
}
const headerIds = (raw, name) => { // the <ids> in one header of a raw header block (folded lines joined)
  const m = new RegExp(`^${name}:[ \\t]*((?:.*)(?:\\r?\\n[ \\t].*)*)`, "im").exec(String(raw || ""));
  return m ? parseMsgIds(m[1]) : [];
};
// The Message-IDs that tie the open email to its thread: its own, the one it answers, and the earlier ones it lists.
async function openThreadIds() {
  const it = Office.context.mailbox.item, out = [];
  if (!it) return out;
  if (it.internetMessageId) out.push(String(it.internetMessageId));
  if (isCompose()) { const h = await readThreadHeadersFromOutlook(); out.push(h.inReplyTo, ...(h.refs || [])); }
  else if (typeof it.getAllInternetHeadersAsync === "function") {
    const raw = await new Promise((resolve) => { const t = setTimeout(() => resolve(""), 2500); try { it.getAllInternetHeadersAsync((r) => { clearTimeout(t); resolve(r.status === Office.AsyncResultStatus.Succeeded ? r.value : ""); }); } catch { clearTimeout(t); resolve(""); } });
    out.push(...headerIds(raw, "In-Reply-To"), ...headerIds(raw, "References"));
  }
  return [...new Set(out.filter(Boolean))].slice(-50);
}
async function threadJobFromWorker() {
  if (threadsOff || /\/\/api\.wunderbuild\.com/i.test(base()) || !$("key").value.trim()) return null;
  try {
    const ids = await openThreadIds();
    if (!ids.length) return null;
    const keys = await Promise.all(ids.map(threadKey));
    const r = await fetch(workerRoot() + "/threads/check", { method: "POST", headers: { "x-api-key": $("key").value.trim(), "Content-Type": "application/json" }, body: JSON.stringify({ keys }), signal: AbortSignal.timeout(3000) });
    if (r.status === 501) threadsOff = true;
    if (!r.ok) return null;
    const d = await r.json();
    return d && d.job ? d : null;
  } catch { return null; }
}
function shareThread(jobId, ids) {
  if (threadsOff || !ids || !ids.length || /\/\/api\.wunderbuild\.com/i.test(base())) return;
  Promise.all([...new Set(ids.filter(Boolean))].slice(-50).map(threadKey)).then((keys) =>
    fetch(workerRoot() + "/threads", { method: "POST", headers: { "x-api-key": $("key").value.trim(), "Content-Type": "application/json" }, body: JSON.stringify({ job: jobId, keys }), signal: AbortSignal.timeout(5000) })
      .then((r) => { if (r.status === 501) threadsOff = true; })).catch(() => {});
}
function shareSaved(id, jobId) {
  if (sharedListOff || /\/\/api\.wunderbuild\.com/i.test(base())) return;
  try { fetch(workerRoot() + "/saved", { method: "POST", headers: { "x-api-key": $("key").value.trim(), "Content-Type": "application/json" }, body: JSON.stringify({ job: jobId, ref: id }), signal: AbortSignal.timeout(5000) }).catch(() => {}); } catch { /* ignore */ }
}
function forgetSaved(id, jobId) { store.remove(savedMarkKey(id, jobId)); }

let dupRun = 0, justSaved = null; // justSaved = id of the job this email was just saved to
function resetDup() { dupRun++; savedBy = ""; dupFound = false; repliedOnly = false; savedAt = null; attOpen = false; $("dupNote").className = ""; $("dupNote").textContent = ""; }
async function checkDuplicate() {
  resetDup(); refreshSend();
  const run = dupRun, forJob = job, item = cur, note = $("dupNote");
  if (!forJob || !item || justSaved === forJob._id) return;
  if (isCompose() && !item.savedBefore) return; // a brand new email cannot already be saved, so nothing to look for
  // no "already saved" note straight after saving it
  const id = await emailId(item);
  if (run !== dupRun || job !== forJob) return;
  let mem = readSavedMark(id, forJob._id);
  // The Worker's shared list knows every save made with the add-in since 1.115 (and, once a job is "filled", every older one in its
  // Correspondence / Outlook Files). Its answer is trusted, so opening an email needs no Wunderbuild listing.
  const w = await workerSaved(forJob._id, id);
  if (run !== dupRun || job !== forJob) return;
  if (w.at) { rememberSaved(id, forJob._id, w.at); mem = readSavedMark(id, forJob._id); }
  const trusted = w.ok && (!!w.at || (w.filled > 0 && !mem)); // saved, or (whole list known and this PC does not say otherwise) not saved
  if (trusted && !w.at) notSavedAt.set(id + "_" + forJob._id, Date.now());
  const skipScan = trusted || (!mem && notSavedAt.get(id + "_" + forJob._id) > Date.now() - 10 * 60 * 1000); // looked a moment ago: not saved
  if (mem) { // saved earlier on this computer: show it straight away, confirm quietly below
    dupFound = true; savedAt = mem.saved ? new Date(mem.saved) : null;
    for (const row of $("attList").children) row.children[0].checked = false;
    if (isCompose()) note.textContent = "This email was already saved to Wunderbuild. Save and Send will update the saved copy, then send it.";
    refreshSend();
  } else if (!skipScan) { note.className = "busy"; note.textContent = "Checking whether this email is already saved…"; }
  try {
    const found = skipScan ? [] : await findExisting(forJob, $("folder").value, id, true);
    if (run !== dupRun || job !== forJob) return; // something changed meanwhile
    note.className = ""; note.textContent = "";
    let both = found.some(isEmlDoc) || (skipScan && !!mem); // the .eml carries the reference; its PDF was saved with it
    if (!skipScan && w.ok && !w.filled && found.all) backfillSaved(forJob._id, found.all); // the whole Outlook Files list was just read: share it once
    if (!skipScan) {
      if (both) rememberSaved(id, forJob._id, found.map(docSavedAt).filter(Boolean).sort((a, b) => a - b)[0] ? found.map(docSavedAt).filter(Boolean).sort((a, b) => a - b)[0].getTime() : (mem && mem.saved));
      else {
        if (mem) { forgetSaved(id, forJob._id); dupFound = false; savedAt = null; renderAttachments(); } // it is no longer in Wunderbuild
        if (!found.length) notSavedAt.set(id + "_" + forJob._id, Date.now());
      }
    }
    if (found.length) {
      dupFound = both; // received emails show a green "Sent to Wunderbuild" button instead of a message
      if (both) {
        savedAt = found.map(docSavedAt).filter(Boolean).sort((a, b) => a - b)[0] || null;
        savedBy = found.map(docSavedBy).find(Boolean) || "";
        diag("save", `saved file fields from Wunderbuild: ${Object.keys(found[0] || {}).slice(0, 25).join(", ")} | saved-by name: ${savedBy || "not reported"}`);
        for (const row of $("attList").children) row.children[0].checked = false; // already filed: tick one again to save it separately
      }
      if (isCompose()) note.textContent = both ? "This email was already saved to Wunderbuild. Save and Send will update the saved copy, then send it." : "Part of this email was saved earlier. Save and Send will save it again.";
      else if (!both) note.textContent = "Part of this email was saved earlier. Saving will add what is missing.";
    }
    // The email that was replied to (sent earlier than the saved reply) counts as saved when its reply was saved to this job.
    if (!both && !isCompose()) {
      const r = getReplyRecord(item.conversationId);
      if (r && r.jobId === forJob._id && item.date && item.date.getTime() <= r.at) { dupFound = true; savedAt = new Date(r.at); repliedOnly = true; for (const row of $("attList").children) row.children[0].checked = false; found.length || (note.textContent = ""); }
    }
  } catch (e) { if (run === dupRun) { note.className = ""; note.textContent = mem ? "" : `Could not check for an existing copy: ${e.message}`; } }
  if (run === dupRun) refreshSend();
}

/* ---------- attachments ---------- */
let currentAtts = [];
function renderAttachments() {
  // An email being written already carries its attachments (they are kept in the saved .eml), so only received emails offer to save them.
  currentAtts = (cur && !cur.compose ? cur.attachments || [] : []).filter((a) => !a.isInline);
  const box = $("attSection"), list = $("attList");
  list.innerHTML = "";
  box.hidden = currentAtts.length === 0;
  currentAtts.forEach((a) => {
    const kb = Math.max(1, Math.round((a.size || 0) / 1024));
    const row = document.createElement("div");
    row.className = "att";
    const cb = document.createElement("input");
    cb.type = "checkbox";
    cb.setAttribute("aria-label", `Save ${a.name}`);
    // Tick everything except tiny images (usually signature logos).
    cb.checked = cb.dataset.def = !(attType(a).startsWith("image/") && (a.size || 0) < 20480);
    const nm = document.createElement("input");
    // The file extension is shown (in green) at the right of the box and kept as it is, so only the name is edited.
    const full = a.name || "attachment";
    const em = /\.[A-Za-z0-9]{1,10}$/.exec(full);
    const extText = em && em.index > 0 ? em[0] : "";
    nm.type = "text"; nm.value = extText ? full.slice(0, -extText.length) : full; nm.spellcheck = false;
    if (extText) nm.style.paddingRight = `${extText.length + 2}ch`;
    nm.setAttribute("aria-label", `File name for ${a.name}`);
    const sz = document.createElement("small");
    sz.textContent = `${kb} KB`;
    cb.addEventListener("change", refreshSend);
    const fs = document.createElement("select");
    fs.setAttribute("aria-label", `Folder for ${a.name}`);
    fs.hidden = true; // shown when each attachment has its own folder
    fs.addEventListener("change", () => { fs.dataset.touched = "1"; });
    row.appendChild(cb); row.appendChild(nm); row.appendChild(sz); row.appendChild(fs);
    if (extText) { const ex = document.createElement("span"); ex.className = "ext"; ex.textContent = extText; row.appendChild(ex); }
    const fp = document.createElement("button"); // shows this attachment's folder and opens the folder pop-up
    fp.type = "button"; fp.className = "sec fpick"; fp.hidden = true; fp.setAttribute("aria-label", `Folder for ${a.name}. Press to browse for another folder`);
    fp.addEventListener("click", () => { if (!sending && job) openPick((id, path) => setFolderChoice(fs, id, path)); });
    row.appendChild(fp);
    list.appendChild(row);
  });
  $("attMode").checked = false; // one folder for all is the standard
  syncAttMode();
  fillAttRowSelects();
}
// An attachment that is already in the folder it would be saved to (same name, about the same size) is un-ticked, so it is not saved twice.
let dupAttRun = 0;
async function untickSavedAttachments() {
  const run = ++dupAttRun, forJob = job, folderId = $("attFolder").value;
  if (!forJob || !currentAtts.length || $("attFolder").disabled) return;
  try {
    const docs = await listDocs(forJob._id, folderId, true);
    if (run !== dupAttRun || job !== forJob) return;
    const have = new Map(); for (const d of docs) have.set(String(d.name || "").toLowerCase(), d.size || 0);
    [...$("attList").children].forEach((row, i) => {
      const a = currentAtts[i], cb = row.children[0], sz = row.children[2];
      if (!a || !cb || cb.dataset.dupNoted) return;
      const size = have.get(finalName(row.children[1].value, a.name || "attachment").toLowerCase());
      if (size === undefined || Math.abs(size - (a.size || 0)) > Math.max(2048, (a.size || 0) * 0.03)) return;
      cb.checked = false; cb.dataset.def = "false"; cb.dataset.dupNoted = "1"; // "Save Attachments Only" will not tick it again either
      if (sz) sz.textContent = `${sz.textContent} · already in this folder`;
    });
    refreshSend();
  } catch { /* only a convenience: the attachments stay ticked */ }
}
// Every attachment's folder list is a copy of the "Save attachments to" list.
function fillAttRowSelects() {
  const src = $("attFolder");
  for (const row of $("attList").children) {
    const sel = row.children[3];
    if (!sel) continue;
    const keep = sel.dataset.touched ? sel.value : null;
    sel.innerHTML = "";
    for (const o of src.options) sel.add(new Option(o.text, o.value));
    sel.value = keep !== null && [...sel.options].some((o) => o.value === keep) ? keep : src.value;
    sel.disabled = src.disabled;
    const b = row.querySelector(".fpick");
    if (b) { fitPickBtn(b, pickLabel(sel)); b.disabled = sel.disabled; }
  }
  syncAttPick();
}
function syncAttMode() {
  const each = $("attMode").checked;
  $("swOne").classList.toggle("on", !each); $("swEach").classList.toggle("on", each);
  $("attPick").hidden = each; $("attFolderLabel").hidden = each; // the list itself stays hidden: it only holds the choice
  for (const row of $("attList").children) { const b = row.querySelector(".fpick"); if (b) b.hidden = !each; }
  refitPicks();
}
// Rows are in the same order as currentAtts: [checkbox, name box, size].
function selectedAttachments() {
  return [...$("attList").children]
    .map((row, i) => ({ att: currentAtts[i], on: row.children[0].checked, typed: row.children[1].value, cb: row.children[0], folder: row.children[3] ? row.children[3].value : "" }))
    .filter((r) => r.on);
}
// Cleans the typed name and keeps the original file type if the new name has no extension.
function finalName(typed, original) { // the typed name plus the original file's extension
  const ext = (original.match(/\.[A-Za-z0-9]{1,10}$/) || [""])[0];
  const stem = ext ? original.slice(0, -ext.length) : original;
  const n = cleanName(typed).trim().replace(/[\\/:*?"<>|]+/g, "_") || stem;
  return ext && n.toLowerCase().endsWith(ext.toLowerCase()) ? n : n + ext;
}
// Emails being written do not report an attachment's type, so it is worked out from the file extension.
const EXT_TYPES = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", jpe: "image/jpeg", gif: "image/gif", bmp: "image/bmp", webp: "image/webp", svg: "image/svg+xml", tif: "image/tiff", tiff: "image/tiff", pdf: "application/pdf" };
function attType(a) {
  if (a.contentType) return a.contentType;
  const m = /\.([a-z0-9]+)$/i.exec(a.name || "");
  return (m && EXT_TYPES[m[1].toLowerCase()]) || "application/octet-stream";
}
// Outlook sometimes answers "The Exchange server returned an error" for one attachment when many are read at once (15 Dec 2026: one
// PDF of 34 attachments). That attachment is read again, up to twice, after a short pause.
async function getAttachment(a) {
  for (let i = 0; ; i++) {
    try { return await getAttachmentOnce(a); } catch (e) {
      if (i >= 2 || !/exchange server|server returned an error|internal ?server|timed? ?out|busy|try again/i.test(String(e && e.message))) throw e;
      diag("save", `reading ${a.name || "an attachment"} from Outlook failed (${e.message}); trying again`);
      await new Promise((ok) => setTimeout(ok, 1500 * (i + 1)));
    }
  }
}
function getAttachmentOnce(a) {
  return new Promise((resolve, reject) => {
    Office.context.mailbox.item.getAttachmentContentAsync(a.id, (r) => {
      if (r.status !== Office.AsyncResultStatus.Succeeded) return reject(new Error(r.error.message));
      const v = r.value, name = (a.name || "attachment").replace(/[\\/:*?"<>|]+/g, "_");
      if (v.format === "base64") return resolve({ name, type: attType(a), bytes: b64ToBytes(v.content) });
      if (v.format === "eml") return resolve({ name: /\.eml$/i.test(name) ? name : name + ".eml", type: "message/rfc822", bytes: new TextEncoder().encode(v.content) });
      if (v.format === "iCalendar") return resolve({ name: /\.ics$/i.test(name) ? name : name + ".ics", type: "text/calendar", bytes: new TextEncoder().encode(v.content) });
      reject(new Error("it is a cloud link rather than a file"));
    });
  });
}

// Attachments of a draft are read from Outlook quietly in the background while the email is being written, so pressing Save and Send does not wait for them.
// An attachment's content never changes, so a copy is kept for the open item (up to about 60 MB) and dropped when another email is selected.
const attCache = new Map();
const ATT_CACHE_MAX = 60 * 1024 * 1024;
function cachedAttachment(a) {
  if (!attCache.has(a.id)) { const p = getAttachment(a); attCache.set(a.id, p); p.catch(() => attCache.delete(a.id)); }
  return attCache.get(a.id);
}
let prefetchBusy = false;
async function prefetchAttachments() {
  if (prefetchBusy || sending || !cur || !isCompose()) return;
  prefetchBusy = true;
  try {
    const it = Office.context.mailbox.item;
    const atts = await asyncVal((cb) => it.getAttachmentsAsync(cb));
    let held = 0;
    for (const a of atts || []) held += attCache.has(a.id) ? (a.size || 0) : 0;
    for (const a of atts || []) {
      if (sending || !isCompose() || Office.context.mailbox.item !== it) break; // the person has started saving, or moved to another email
      if (attCache.has(a.id) || held + (a.size || 0) > ATT_CACHE_MAX) continue;
      held += a.size || 0;
      try { await cachedAttachment(a); } catch { /* read again when saving */ }
    }
  } catch { /* only a head start: saving reads whatever is missing */ }
  prefetchBusy = false;
}

/* ---------- keeping browser storage small ---------- */
// Old folder lists, saved-email indexes and saved marks were never removed, so a PC with many jobs slowly filled its 5 MB, after which saving
// marks and the job list silently stopped updating. Entries past their own life span (the readers ignore them anyway) are removed, and if the
// big ones (folder lists, saved-email indexes) still pass 3 MB, the oldest go first. Runs a few seconds after the panel opens.
function pruneStorage() {
  const now = Date.now(), jsonAt = (k) => { try { const r = JSON.parse(store.get(k) || "null"); return r && typeof r === "object" ? Number(r.at) || 0 : -1; } catch { return -1; } };
  let removed = 0;
  const rules = [[ "wb_ftree_", TREE_MAX_AGE ], [ EML_PREFIX, 30 * 864e5 ], [ SAVED_PREFIX, CONV_MAX_AGE ], [ CONV_PREFIX, CONV_MAX_AGE ], [ CPDF_PREFIX, 180 * 864e5 ]];
  for (const k of store.keys()) {
    for (const [p, age] of rules) {
      if (!k.startsWith(p)) continue;
      const at = jsonAt(k);
      if (at > 0 && now - at > age) { store.remove(k); removed++; }
      break;
    }
  }
  const big = store.keys().filter((k) => k.startsWith("wb_ftree_") || k.startsWith(EML_PREFIX)).map((k) => ({ k, size: (store.get(k) || "").length, at: jsonAt(k) }));
  let total = big.reduce((n, x) => n + x.size, 0);
  if (total > 3000000) { // characters are about 2 bytes each in browser storage
    for (const x of big.sort((a, b) => a.at - b.at)) { if (total <= 3000000) break; store.remove(x.k); total -= x.size; removed++; }
  }
  if (removed) diag("storage", `tidied browser storage: ${removed} old saved item(s) removed`);
}
setTimeout(() => { try { pruneStorage(); } catch { /* tidying must never get in the way */ } }, 5000);

/* ---------- stray files ---------- */
// A file the add-in has to take back (a half-finished save) is deleted at once. If Wunderbuild refuses (an outage, a run of 429s) the file's id is
// remembered on this computer and it is deleted at the start of the next save for that job, so nothing is left behind unnoticed.
const ORPHAN_PREFIX = "wb_orphan_";
async function removeOrJot(jobId, docId) {
  try { await api(`/documents/job/${jobId}/${docId}`, { method: "DELETE" }); return true; }
  catch (e) {
    if (/returned (404|400)\b/.test(String(e && e.message))) return true; // already gone
    store.set(ORPHAN_PREFIX + jobId + "_" + docId, String(Date.now()));
    diag("save", `a stray file could not be removed now (${e && e.message}); it will be removed at the next save`);
    return false;
  }
}
async function sweepOrphans(jobId) {
  const prefix = ORPHAN_PREFIX + jobId + "_";
  for (const k of Object.keys(localStorage)) {
    if (!k.startsWith(prefix)) continue;
    if (Date.now() - (Number(localStorage.getItem(k)) || 0) > 14 * 864e5) { store.remove(k); continue; }
    try { await api(`/documents/job/${jobId}/${k.slice(prefix.length)}`, { method: "DELETE" }); store.remove(k); diag("save", "a stray file left by an earlier save was removed"); }
    catch (e) { if (/returned (404|400)\b/.test(String(e && e.message))) store.remove(k); }
  }
}

/* ---------- upload ---------- */
// Wunderbuild's storage site refuses uploads straight from Outlook (CORS), so every file ended up going through the Worker after a wasted direct try.
// Once a site has refused, the direct try is skipped for a week; big uploads are timed in the Troubleshooter.
const WORKER_ONLY_KEY = "wb_workerhosts";
const hostOf = (u) => { try { return new URL(u).host; } catch { return ""; } };
function directRefused(host) { try { const m = JSON.parse(store.get(WORKER_ONLY_KEY) || "{}"); return !!m[host] && Date.now() - m[host] < 7 * 864e5; } catch { return false; } }
function markDirectRefused(host) { try { const m = JSON.parse(store.get(WORKER_ONLY_KEY) || "{}"); m[host] = Date.now(); store.set(WORKER_ONLY_KEY, JSON.stringify(m)); } catch { /* storage unavailable */ } }
async function sendToStorage(uploadUrl, type, blob, name) {
  const host = hostOf(uploadUrl), t0 = Date.now();
  let put, upVia = "direct", directMs = 0;
  if (host && !directRefused(host)) {
    try { put = await fetch(uploadUrl, { method: "PUT", headers: { "Content-Type": type }, body: blob }); }
    catch { directMs = Date.now() - t0; markDirectRefused(host); upVia = "Worker"; } // the storage site blocked the browser
  } else upVia = "Worker";
  if (upVia === "Worker") {
    put = await fetch(base().replace(/\/api$/, "") + "/upload", { method: "PUT", headers: { "x-api-key": $("key").value.trim(), "x-upload-url": uploadUrl, "Content-Type": type }, body: blob });
  }
  const ms = Date.now() - t0;
  if (blob.size > 1048576 || directMs > 1000) diag("upload", `${name}: ${(blob.size / 1048576).toFixed(1)} MB sent ${upVia === "Worker" ? "through the Worker" : "directly"} in ${(ms / 1000).toFixed(1)} s (${(blob.size / 1048576 / Math.max(ms / 1000, 0.001)).toFixed(2)} MB/s)${directMs ? `; the direct try failed after ${directMs} ms` : ""}`);
  return { put, upVia };
}
async function uploadFile(name, type, bytes, folderId, jobId = job._id) {
  let docId = null;
  try {
    const doc = await api(`/documents/job/${jobId}`, {
      method: "POST",
      body: JSON.stringify({ name, type, size: bytes.length, ...(folderId ? { folderId } : {}) }),
    });
    docId = doc._id;
    if (!doc.uploadUrl) throw new Error("Wunderbuild did not return an upload URL.");
    const { put, upVia } = await sendToStorage(doc.uploadUrl, type, new Blob([bytes], { type }), name);
    noteStorageHost(doc.uploadUrl, upVia);
    if (!put.ok) { let why = ""; try { why = (await put.clone().text()).replace(/\s+/g, " ").slice(0, 200); } catch { /* no body */ } diag("upload", `${name}: ${bytes.length} bytes sent ${upVia === "Worker" ? "through the Worker" : "directly"}, answer ${put.status} ${why}`); }
    if (!put.ok) throw upVia === "Worker" ? await proxyFileError(put, `Saving ${name}`, (st) => `Upload of ${name} failed (${st}).`) : new Error(`Upload of ${name} failed (${put.status}).`);
    return doc;
  } catch (e) {
    if (docId) await removeOrJot(jobId, docId);
    throw e;
  }
}

// Sends bytes to a signed storage address (straight from Outlook, or through the Worker when the storage site refuses the browser).
async function storagePut(uploadUrl, type, bytes, name) {
  const { put, upVia } = await sendToStorage(uploadUrl, type, new Blob([bytes], { type }), name);
  noteStorageHost(uploadUrl, upVia);
  if (!put.ok) throw upVia === "Worker" ? await proxyFileError(put, `Saving ${name}`, (st) => `Upload of ${name} failed (${st}).`) : new Error(`Upload of ${name} failed (${put.status}).`);
}
// Replaces the file of an existing Wunderbuild document in place (same document, same place, no " (1)" name). Only used once the test on this
// computer has shown that Wunderbuild does it properly (see "Run Wunderbuild Tests" in the Troubleshooter).
async function replaceFile(jobId, docId, name, type, bytes) {
  const doc = await api(`/documents/job/${jobId}/${docId}`, { method: "PUT", body: JSON.stringify({ newFile: true, name, type, size: bytes.length }) });
  if (!doc || !doc.uploadUrl) throw new Error("Wunderbuild did not return an upload URL for the replacement file.");
  await storagePut(doc.uploadUrl, type, bytes, name);
  return Object.assign({}, doc, { _id: doc._id || docId });
}
const INPLACE_KEY = "wb_inplace", FOLDERDOC_KEY = "wb_folderdocs";
const EARLY_KEY = "wb_earlypdf", EARLY_EST = 250000; // "0" = this computer's storage refused an early PDF entry; the size given before the PDF is drawn
// Finds (or creates) a sub-folder called "Outlook Files" inside parentId (or the job root when empty).
// A folder list fetched a moment ago answers "yes, it is there" without another request; "not there" is always checked.
async function findOutlookFolderId(parentId, jobId = job._id) {
  const t = treeCache && treeCache.jobId === jobId ? treeCache.full : null;
  if (t) {
    const parent = t.find((f) => f.id === parentId);
    const want = (parent && parent.id ? parent.path + " / " : "") + "Outlook Files";
    const hit = parent && t.find((f) => f.path.toLowerCase() === want.toLowerCase());
    if (hit) return hit.id;
  }
  const detail = await api(parentId ? `/documents/job/${jobId}/folders/${parentId}` : `/documents/job/${jobId}/folders`);
  const hit = (detail.subFolders || []).find((f) => (f.name || "").trim().toLowerCase() === "outlook files");
  return hit ? hit._id : null;
}
async function ensureOutlookFolder(parentId, jobId = job._id) {
  const existing = await findOutlookFolderId(parentId, jobId);
  if (existing) return existing;
  const created = await api(`/documents/job/${jobId}/folders`, {
    method: "POST",
    body: JSON.stringify({ name: "Outlook Files", ...(parentId ? { parentId } : {}) }),
  });
  dropTree(jobId); // the folder list has changed
  return created._id;
}

$("clearCache").addEventListener("click", () => {
  jobsCache = null; jobsAt = 0;
  purge((k) => k === JOBS_KEY || k === "wb_job" || k.startsWith("wb_ftree_") || k.startsWith("wb_sent_") || k.startsWith(SAVED_PREFIX) || k.startsWith(EML_PREFIX) || k.startsWith(CONV_PREFIX) || k.startsWith(CPDF_PREFIX));
  store.remove(CC_IDS); ccDb = null; try { indexedDB.deleteDatabase("wb_conv_cache"); } catch { /* none kept */ } // the conversation PDF copies too
  $("clearNote").textContent = "Saved job list and conversation history cleared.";
});
// Set-up helper: reads the folder list of every job once and keeps it on this computer, so later jobs open at once.
// Works through the jobs two at a time in the background line (anything you are doing in the panel still goes first).
let prepRun = 0;
$("prepFolders").addEventListener("click", async () => {
  const btn = $("prepFolders"), note = $("prepNote");
  if (btn.dataset.busy) { prepRun++; return; } // pressed again while running = stop
  if (!$("key").value.trim()) { note.textContent = "Add your API key first."; return; }
  const run = ++prepRun; btn.dataset.busy = "1"; btn.textContent = "Stop Loading Folder Lists";
  let done = 0, failed = 0, total = 0, emails = 0;
  try {
    note.textContent = "Getting the job list…";
    const jobs = (await loadAllJobs()).filter((j) => !readSavedTree(j._id) || !readEmlIndex(j._id) || Date.now() - readEmlIndex(j._id).at > 15 * 60 * 1000);
    total = jobs.length;
    if (!total) note.textContent = "Every job is already up to date.";
    const queue = [...jobs];
    const worker = async () => {
      while (queue.length && run === prepRun) {
        const j = queue.shift();
        try {
          if (!readSavedTree(j._id)) await startWalk(j._id, true).promise; // the folder list
          emails += await indexJobEmails(j._id); // the saved email references
        } catch { failed++; }
        done++; if (run === prepRun) note.textContent = `Loading folder lists and saved emails… ${done} of ${total} jobs${failed ? ` (${failed} could not be read)` : ""}. This can take a while; you can keep working.`;
      }
    };
    await Promise.all([worker(), worker()]);
    if (total) note.textContent = run === prepRun ? `Done: ${done - failed} of ${total} jobs saved (${emails} saved emails found)${failed ? `, ${failed} could not be read (run it again to retry them)` : ""}.` : `Stopped after ${done} of ${total} jobs. Run it again to carry on.`;
    diag("folders", `set-up: ${done - failed} of ${total} jobs saved, ${failed} failed, ${emails} saved emails found`);
  } catch (e) { note.textContent = `Could not finish: ${describeError(e)}`; }
  delete btn.dataset.busy; btn.textContent = "Load Folder Lists and Saved Emails for All Jobs (Set-Up)";
});

$("signOut").addEventListener("click", () => {
  jobsCache = null; jobsAt = 0;
  purge((k) => k.startsWith("wb_"));
  $("key").value = ""; $("base").value = DEFAULT_BASE; $("fmtPdf").checked = true; $("convPdf").checked = true; $("askSend").checked = false; $("subjPrefix").checked = false; syncSwitch(); loadPrefs();
  try { const rs = Office.context.roamingSettings; rs.set("wb_ask", false); rs.remove("wb_key"); rs.remove("wb_base"); rs.saveAsync(() => {}); } catch { /* ignore */ } // the copy kept in the mailbox goes too
  clearJob();
  $("clearNote").textContent = "Your key and all saved data were removed from this computer.";
});

let sending = false, pendingRefresh = false;
function lockUI(on) {
  if (on) $("send").disabled = true;
  $("q").disabled = on; $("chosen").disabled = on; $("name").disabled = on; $("pcBtn").disabled = on; $("browseBtn").disabled = on || !job; $("brClose").disabled = on; $("brGo").disabled = on || (brMode !== "pick" && brPicked.size === 0); $("wbClearBtn").disabled = on; $("subjPrefix").disabled = on; $("attMode").disabled = on;
  $("folder").disabled = on || !job; $("attFolder").disabled = on || !job; $("attPick").disabled = on || !job;
  for (const el of $("attList").querySelectorAll("input,select,button")) el.disabled = on;
  for (const el of $("jobs").querySelectorAll("button")) el.disabled = on;
}

// Rebuilds an .eml from a draft (Outlook cannot export a draft). Cloud-linked attachments cannot be included.
async function buildDraftEml(snap, bodyHtml, bodyText, readAtt) {
  const parts = [], reads = []; let skipped = 0;
  for (const a of snap.attachments) {
    const r = await readAtt(a);
    if (r.f) { const p = { name: r.f.name || a.name, type: r.f.type, bytes: r.f.bytes, isInline: a.isInline }; parts.push(p); reads.push({ a, f: r.f, p }); }
    else skipped++;
  }
  try { // which picture each cid: reference in the body really points at (several pictures can share one file name)
    for (const [id, r] of assignPictures(bodyHtml, reads.filter((x) => x.p.isInline && String(x.p.type || "").startsWith("image/")))) (r.p.cids = r.p.cids || []).push(id);
  } catch { /* the eml falls back to matching by name */ }
  return { bytes: buildEml({ id: snap.wbId, from: snap.from, to: snap.to, cc: snap.cc, bcc: snap.bcc, subject: snap.subject,
    date: snap.compose ? new Date() : snap.date, bodyHtml, bodyText, attachments: parts }), skipped };
}
// Sends the draft that was just saved. Only available in newer Outlook (Mailbox 1.15 and later).
function sendDraft() {
  return new Promise((resolve, reject) => {
    const it = Office.context.mailbox.item;
    if (!it || typeof it.sendAsync !== "function") return reject(new Error("unsupported"));
    try { it.sendAsync((r) => (r.status === Office.AsyncResultStatus.Succeeded ? resolve() : reject(new Error((r.error && r.error.message) || "Outlook could not send")))); }
    catch (e) { reject(e); }
  });
}
function markSaved(snap) { // lets the send-time prompt know this draft has been saved
  return new Promise((resolve) => {
    if (!snap.compose || !snap.props) return resolve();
    try { snap.props.set("wbSaved", true); if (snap.pdfRef) snap.props.set("wbPdf", snap.pdfRef); snap.props.saveAsync(() => resolve()); } catch { resolve(); }
  });
}

$("folder").addEventListener("change", () => { if (job && !sending) checkDuplicate(); });
$("attFolder").addEventListener("change", () => { if (job && !sending) untickSavedAttachments(); });
for (const id of ["folder", "attFolder"]) { $(id).addEventListener("mousedown", () => refreshFolders("folder box opened")); $(id).addEventListener("focus", () => refreshFolders("folder box opened")); }

// Which email Outlook has open right now (received emails only). Used to stop a save that started on one email from reading another.
const openItemKey = () => { try { const it = Office.context.mailbox.item; return it ? String(it.itemId || "") : ""; } catch { return ""; } };
let lastResult = null; // the outcome of the latest save
$("send").addEventListener("click", async () => {
  if (sending) return;
  lastResult = null;
  const forceResave = resaveNext; resaveNext = false; // true only when started by "Resave Email"
  sending = true; lockUI(true); $("send").disabled = true;
  const saveStart = Date.now();
  let lapT = saveStart; const lap = (what) => { const n = Date.now(); diag("timing", `${what}: ${((n - lapT) / 1000).toFixed(1)} s (${((n - saveStart) / 1000).toFixed(1)} s since the start)`); lapT = n; }; // where a save's time goes, shown in the Troubleshooter
  diag("save", `started (${isCompose() ? "email being written" : "received email"})`);
  let convLock = null; // held while a conversation PDF is being replaced
  let emailLock = null; // held while this one email is being saved
  let filed = false, attP = null; const attDocs = []; // attachments uploaded early (see startAtts) and whether the rest of the save went through
  let newPdfOk = false, newEmlOk = false, emlDoc = null, pdfDoc = null, emlJob = null; // the .eml is saved while the PDF is drawn (taken back if the save then fails)
  let earlyPdf = null; // the PDF's document entry, made early (taken back if the save stops before the PDF is in it)
  try {
    const baseName = cleanName($("name").value).trim().replace(/\.(eml|pdf|msg)$/i, "");
    if (corrMissing && job) { setStatus("Creating Correspondence folder…", "busy"); await createCorrespondence(job); }
    const folderId = $("folder").value, folderLabel = $("folder").selectedOptions[0].text;
    const attFolderId = $("attFolder").value, attFolderLabel = $("attFolder").selectedOptions[0].text;
    const atts = selectedAttachments();
    const problems = [], notes = []; // problems stop a draft from being sent; notes are only shown

    // Read everything from the open email first, in one go, so clicking another email cannot mix things up.
    setStatus(isCompose() ? "Reading your draft…" : "Reading email…", "busy");
    const snap = isCompose() ? await loadDraftSnapshot() : Object.assign(readSnapshot(), { wbId: cur && cur.wbId ? cur.wbId : null }); // a read email is captured instantly (keeping the reference a saved reply carries)
    const subject = snap.subject, meta = emailMeta(snap);
    const convId = snap.conversationId, jobAtSend = job;
    const idPromise = emailId(snap); // identity of the email that is open right now
    const useFmt = $("fmtPdf").checked;
    const memo = new Map();
    const readAtt = (a) => { if (!memo.has(a.id)) memo.set(a.id, cachedAttachment(a).then((f) => ({ f }), (e) => ({ e }))); return memo.get(a.id); };
    const perFile = $("attMode").checked; // a folder chosen for each attachment, or one folder for all
    const reads = atts.map(({ att, typed, cb, folder }) => readAtt(att).then((r) => ({ att, typed, cb, folder, f: r.f, e: r.e })));
    const itemAtStart = snap.compose ? "" : openItemKey();
    // Every read from Outlook is started right now, in the same moment, so there is no gap in which another click could swap the email.
    const textP = getBodyText(), emlP = snap.compose ? null : getEml().catch(() => null), htmlP = (useFmt || snap.compose) ? getBodyHtml() : Promise.resolve("");
    textP.catch(() => {}); if (emlP) emlP.catch(() => {});
    const threadIdsP = openThreadIds().catch(() => []); // shared after the save, so colleagues' replies in this thread get the job filled in
    const htmlNow = await htmlP;
    const cidNames = new Set([...htmlNow.matchAll(/cid:([^"'\s)>]+)/gi)].map((m) => m[1].toLowerCase().split("@")[0]));
    // pictures can be listed by Outlook as ordinary attachments while the email shows them inline (common in replies)
    const customIds = new Set([...htmlNow.matchAll(/data-custom\s*=\s*["']([^"']+)["']/gi)].map((m) => { try { return decodeURIComponent(m[1]); } catch { return m[1]; } })); // Outlook on the web names a picture's attachment here
    const inlineAtts = snap.attachments.filter((a) => attType(a).startsWith("image/") && (a.size || 0) < 30 * 1024 * 1024 && (a.isInline || cidNames.has((a.name || "").toLowerCase()) || customIds.has(a.id)));
    const inlineReads = useFmt ? inlineAtts.map((a) => readAtt(a).then(async (r) => (r.f ? { a, f: await shrinkImage(r.f) } : null))) : [];
    const [bodyText, bodyHtml, emlB64, ...rest] = await Promise.all([textP, htmlNow, emlP, ...reads, ...inlineReads]);
    if (itemAtStart && openItemKey() !== itemAtStart) { // another email was clicked while this one was being read: nothing read can be trusted
      diag("save", "stopped: another email was selected while the open email was being read");
      throw new Error("You selected a different email while this one was being read, so nothing was saved. Select the email again and press Save.");
    }
    const got = rest.slice(0, reads.length), inl = rest.slice(reads.length);
    lap("read the email and attachments from Outlook");
    if (useFmt) diag("save", `pictures in the email: ${cidNames.size + customIds.size ? `${Math.max(cidNames.size, customIds.size)} linked to attachments` : "none linked"}; ${snap.attachments.length} attachment(s) listed, ${inlineAtts.length} used as pictures, ${inl.filter(Boolean).length} read`);
    let eml;
    if (snap.compose) {
      const built = await buildDraftEml(snap, bodyHtml, bodyText, readAtt);
      eml = built.bytes;
      if (built.skipped) problems.push(`${built.skipped} attachment${built.skipped === 1 ? "" : "s"} could not be included in the rebuilt email file (cloud links)`);
    } else if (emlB64) eml = b64ToBytes(emlB64);
    else { // this Outlook cannot export the email (e.g. classic Outlook): rebuild the .eml from its details
      const built = await buildDraftEml(Object.assign({}, snap, { wbId: await idPromise }), bodyHtml, bodyText, readAtt);
      eml = built.bytes;
      diag("save", "this Outlook cannot export the email; the .eml was rebuilt from its text and attachments");
      if (built.skipped) problems.push(`${built.skipped} attachment${built.skipped === 1 ? "" : "s"} could not be included in the rebuilt email file`);
    }

    const exactPics = useFmt && !snap.compose && eml && emlB64 ? await exactPictures(eml, bodyHtml) : new Map();
    // Check, right now, whether this email is already in the job (e.g. a colleague saved it first).
    const id = await idPromise;
    // The formatted PDF takes the longest, so it starts now, alongside the check below (unless the panel already knows it is saved).
    let convOn = useFmt && $("convPdf").checked; // one PDF for the whole conversation
    if (useFmt) { // the page tools are loaded now, only because they are needed
      try { await (convOn ? loadConvTools() : loadThreadTool()); }
      catch (e) { diag("save", `tools not loaded: ${e.message}`); convOn = false; }
    }
    const renderP = useFmt && !convOn && (snap.compose || forceResave || !dupFound)
      ? (async () => renderPdf(buildEmailHtml({ subject, meta, bodyHtml, cid: buildCidMap(bodyHtml, inl, (m) => diag("pictures", m), exactPics) })))()
      : Promise.resolve(null);
    renderP.catch(() => {}); // a failure is reported where the result is used
    sweepOrphans(jobAtSend._id).catch(() => {}); // takes back strays left by an earlier failed save (does not hold this save up)
    let existing = [];
    if (!snap.compose && id) { // two people saving the same email at the same moment: the second waits, then finds the first copy and saves nothing twice
      emailLock = await acquireConvLock(`${jobAtSend._id}:email:${id}`, "this email");
    }
    // Both locks are taken before anything is listed (always in the same order: this email, then its conversation), so the folders are read only once, while nobody else can change them.
    const convKey = `${jobAtSend._id}:${hash40(window.WBThread ? window.WBThread.subjectKey(subject) : String(subject))}`;
    let lockedEarly = false;
    if (convOn && (snap.compose || forceResave || !dupFound)) { convLock = await acquireConvLock(convKey); lockedEarly = !!convLock; }
    if (!snap.compose || snap.savedBefore) { // a brand new email has no earlier copy, so the check is skipped
      try { setStatus("Checking for an existing copy…", "busy"); existing = await findExisting(jobAtSend, folderId, id); }
      catch (e) { problems.push(`could not check for an existing copy (${e.message})`); }
    }
    lap("locks and already-saved check");    const oldPdf = existing.filter(isPdfDoc), oldEml = existing.filter(isEmlDoc);
    const replace = snap.compose || forceResave; // a draft is saved afresh each time, so the saved copy always matches what is sent
    const needPdf = replace || !(oldPdf.length || oldEml.length), needEml = replace || !oldEml.length; // the PDF has a clean name, so a saved .eml means its PDF is saved too; // a received email only fills in what is missing
    const duplicate = !needPdf && !needEml;
    if (lockedEarly && !needPdf) { releaseConvLock(convLock); convLock = null; lockedEarly = false; } // no PDF to write: nobody needs to wait for this save
    const fileBase = `${baseName} [${id}]`; // only the .eml (in "Outlook Files") carries the reference; the PDF keeps a clean name
    // an earlier PDF of this same draft (its Wunderbuild id is kept on the draft) is replaced, so it does not count as a name clash
    let priorPdf = null;
    if (replace && snap.props) { try { const v = String(snap.props.get("wbPdf") || ""); const [j, d] = v.split(":"); if (j === jobAtSend._id && d) priorPdf = d; } catch { /* none */ } }
    let nameDocs = existing.all;
    if (needPdf && !nameDocs) { try { nameDocs = await listDocs(jobAtSend._id, folderId); } catch { nameDocs = []; } }
    const uniquePdfName = (docs) => {
      const used = new Set((docs || []).filter((d) => d._id !== priorPdf).map((d) => String(d.name || "").toLowerCase()));
      let nm = `${baseName}.pdf`;
      for (let n = 2; used.has(nm.toLowerCase()) && n < 100; n++) nm = `${baseName} (${n}).pdf`;
      return nm;
    };
    let pdfName = uniquePdfName(nameDocs);

    let pdf = null, convOld = null, convUsed = false, convKeys = [];
    // Ticked attachments are uploaded three at a time in the background while the PDF is being drawn. If the rest of the save fails they are taken back.
    let savedAtts = 0; const attResult = new Array(got.length);
    const startAtts = () => {
      if (attP) return;
      let nextAtt = 0;
      const attWorker = async () => {
        while (nextAtt < got.length) {
          const i = nextAtt++, r = got[i];
          if (!r.f) { attResult[i] = `${r.att.name}: ${r.e.message}`; continue; }
          try {
            const d = await uploadFile(finalName(r.typed, r.f.name), r.f.type, r.f.bytes, perFile ? r.folder : attFolderId, jobAtSend._id);
            attDocs.push({ j: jobAtSend._id, d: d && d._id, cb: r.cb }); savedAtts++; r.cb.checked = false; // done: no need to save it again
          } catch (e) { attResult[i] = `${r.att.name}: ${e.message}`; }
        }
      };
      if (got.length) setStatus(`Saving ${got.length} attachment${got.length === 1 ? "" : "s"} while the PDF is made…`, "busy");
      attP = Promise.all(Array.from({ length: Math.min(3, got.length) }, attWorker));
    };
    const emlName = `${fileBase}.eml`;
    let outlookFolderId = null; // known early, so the conversation PDF can link to the saved original email
    if (convOn && needPdf && needEml) { try { outlookFolderId = await ensureOutlookFolder(folderId, jobAtSend._id); } catch { /* tried again when the original email is saved */ } }
    // The original email does not need the PDF, so it is saved now, while the PDF is drawn. If the PDF then fails it is taken back.
    emlJob = needEml ? (async () => {
      try {
        const ofId = outlookFolderId || await ensureOutlookFolder(folderId, jobAtSend._id);
        emlDoc = Object.assign(await uploadFile(emlName, "message/rfc822", eml, ofId, jobAtSend._id), { wbJob: jobAtSend._id });
        newEmlOk = true;
      } catch (e) { problems.push(`original email not saved (${e.message})`); }
    })() : Promise.resolve();
    // A2: the PDF's document entry is made in Wunderbuild now too (that request alone has taken up to 3 s), and the file is sent to it once
    // drawn. Its size is not known yet, so an estimate is given and corrected afterwards. If the storage refuses the early entry, it is
    // removed, a normal upload follows, and this computer stops making early entries.
    const earlyPdfP = needPdf && store.get(EARLY_KEY) !== "0" && store.get(INPLACE_KEY) !== "1" ? (async () => {
      try {
        const d = await api(`/documents/job/${jobAtSend._id}`, { method: "POST", body: JSON.stringify({ name: pdfName, type: "application/pdf", size: EARLY_EST, ...(folderId ? { folderId } : {}) }) });
        if (!d || !d._id) return null;
        earlyPdf = Object.assign(d, { wbJob: jobAtSend._id });
        if (!d.uploadUrl) { await removeOrJot(jobAtSend._id, d._id); earlyPdf = null; }
        return earlyPdf;
      } catch { return null; }
    })() : Promise.resolve(null);
    let pdfSizes = [], convMeta = null; // sizes Wunderbuild may list for the new PDF, and its conversation record (for the copy kept here)
    const fixName = async () => { // Wunderbuild adds " (1)" when a name is already taken: once the earlier copy is gone the new PDF takes its name
      if (!pdfDoc || !pdfDoc._id) return;
      try {
        let curName = pdfDoc.name; // the answer to the upload request already names the file: no need to ask again (one Wunderbuild wait saved)
        if (typeof curName !== "string") { const cur = await api(`/documents/job/${jobAtSend._id}/${pdfDoc._id}`); curName = cur && cur.name; }
        if (curName && curName !== pdfName) await api(`/documents/job/${jobAtSend._id}/${pdfDoc._id}`, { method: "PUT", body: JSON.stringify({ name: pdfName }) });
      } catch (e) { notes.push(`the PDF could not be renamed to ${pdfName} (${e.message})`); } // the file is saved; only its name differs, so this is a note and not a problem
    };
    if (convOn && needPdf) {
      if (!convLock) convLock = await acquireConvLock(convKey); // throws if someone else is updating it (already held when taken before the check)
      if (convLock && !lockedEarly) { // someone may have replaced the conversation PDF while this save was waiting: look at the folder again, now that nobody else can change it
        try { setStatus("Checking the folder again…", "busy"); nameDocs = await listDocs(jobAtSend._id, folderId); pdfName = uniquePdfName(nameDocs); }
        catch (e) { diag("save", `folder not re-read after the lock: ${e.message}`); }
      }
      startAtts();
      try {
        setStatus("Adding this email to its conversation PDF…", "busy");
        const r = await buildConversationPdf({ snap, subject, bodyHtml, inl, id, jobId: jobAtSend._id, docs: nameDocs, outlookFolderId, emlName, topLink: wbLink(jobAtSend._id, folderId), exactPics, emlBytes: snap.compose ? null : eml });
        pdf = r.bytes; convOld = r.old; convUsed = true; convKeys = r.keys; convMeta = r.meta;
        if (r.old && r.old.name) pdfName = r.old.name; // the conversation PDF keeps its name
        diag("save", `conversation PDF: ${r.count} message(s)${r.old ? ", replacing the earlier one" : ", new"}`);
      } catch (e) {
        diag("save", `conversation PDF not used: ${e && e.message}`);
        notes.push("this email was saved on its own, not added to its conversation PDF, so it may show as a separate PDF (reason: " + String((e && e.message) || "unknown").replace(/\.$/, "").slice(0, 120) + ")");
      }
    }
    startAtts();
    if (useFmt && needPdf && !pdf) {
      try {
        setStatus("Rendering formatted PDF…", "busy");
        pdf = await renderP;
        if (!pdf) pdf = await renderPdf(buildEmailHtml({ subject, meta, bodyHtml, cid: buildCidMap(bodyHtml, inl, (m) => diag("pictures", m), exactPics) }));
      } catch (e) { notes.push(`the formatted PDF was not available (${e.message}), so a basic text PDF was saved instead`); } // a note, not a problem: it must not stop a draft from being sent
    }
    lap("conversation PDF read and drawn");
    // The PDF and the original email are saved together; a failed PDF stops everything, a failed original email is only reported.
    let inPlaceDone = false; // the conversation PDF was replaced in its own document (only when the test on this computer showed Wunderbuild does that properly)
    const pdfJob = needPdf ? (async () => {
      if (!pdf) pdf = emailToPdf({ subject, meta, body: bodyText });
      if (convUsed && convOld && convOld._id && store.get(INPLACE_KEY) === "1") {
        try {
          pdfDoc = await replaceFile(jobAtSend._id, convOld._id, pdfName, "application/pdf", pdf);
          inPlaceDone = true; newPdfOk = true; diag("save", "conversation PDF replaced in place");
          return;
        } catch (e) { diag("save", `replacing in place failed (${e.message}); the old PDF is left as it was and a new file is saved instead`); }
      }
      const early = await earlyPdfP;
      if (early) {
        try {
          await storagePut(early.uploadUrl, "application/pdf", pdf, pdfName);
          pdfDoc = early; newPdfOk = true; pdfSizes = [EARLY_EST, pdf.length];
          // the real size, in the background. Wunderbuild wants the name and type with it (a size alone was refused with 400, 15 Dec 2026)
          api(`/documents/job/${jobAtSend._id}/${early._id}`, { method: "PUT", body: JSON.stringify({ name: early.name || pdfName, type: "application/pdf", size: pdf.length, ...(folderId ? { folderId } : {}) }), low: true })
            .then(() => diag("save", "PDF saved to its early entry; size corrected")).catch((e) => diag("save", `PDF saved to its early entry; size not corrected (${e.message})`));
          return;
        } catch (e) {
          store.set(EARLY_KEY, "0");
          diag("save", `the early PDF entry was refused by the storage (${e.message}); a normal upload is used from now on on this computer`);
          await removeOrJot(jobAtSend._id, early._id); earlyPdf = null;
        }
      }
      pdfDoc = await uploadFile(pdfName, "application/pdf", pdf, folderId, jobAtSend._id);
      newPdfOk = true; pdfSizes = [pdf.length];
    })() : Promise.resolve();
    if (needPdf || needEml) setStatus(`Saving ${needPdf && needEml ? "PDF and original email" : needPdf ? "PDF" : "original email"}…`, "busy");
    const [pdfDone] = await Promise.allSettled([pdfJob, emlJob]);
    lap("PDF and original email uploaded");
    if (pdfDone.status === "rejected") { // nothing half-saved: take back the original email that was saved alongside
      if (emlDoc) { await removeOrJot(jobAtSend._id, emlDoc._id); emlDoc = null; }
      throw pdfDone.reason;
    }
    if (newPdfOk && needEml && !newEmlOk && !inPlaceDone) { // the PDF has no reference of its own, so without the .eml a retry would save it twice: take it back
      const removed = pdfDoc ? await removeOrJot(jobAtSend._id, pdfDoc._id) : true;
      throw new Error(`Nothing was saved because the original email could not be filed (${problems[problems.length - 1] || "unknown problem"}).${removed ? "" : " A stray PDF could not be taken back just now; it will be removed automatically the next time you save to this job."} Please try again.`);
    }
    if (convUsed && newPdfOk && pdfDoc) {
      rememberConvPdf(convKeys, jobAtSend._id, pdfDoc._id);
      if (convMeta) convCachePut(pdfDoc._id, { meta: JSON.stringify(convMeta), bytes: pdf, sizes: [...new Set([...pdfSizes, Number(pdfDoc.size)].filter((n) => n > 0))], name: pdfName, at: Date.now() });
    }
    // The updated conversation PDF is in, so the earlier version of it goes and the new one takes its name. For a received email this
    // happens after "Saved" is shown (the person has nothing to wait for); a draft does it first, because sending closes the panel.
    const tidyConv = async () => {
      if (convOld && newPdfOk && !inPlaceDone && (!needEml || newEmlOk)) {
        const gone = await removeOrJot(jobAtSend._id, convOld._id); // a failure is remembered and retried at the next save to this job
        if (!gone) notes.push("the earlier version of the conversation PDF could not be removed just now; it will be removed at the next save");
        await fixName(); // the earlier PDF is gone, so the name is free again
      }
      releaseConvLock(convLock); convLock = null; // the conversation PDF is final: let the next person in
    };
    let tidyLater = null;
    if (snap.compose || replace) await tidyConv(); else tidyLater = tidyConv;
    if (replace) { // the new copies are in, so the earlier copies of this draft can go
      { // the earlier copies of a draft go; one that cannot be removed now is remembered and removed at the next save (a note, not a problem: the new copies are saved)
        let left = 0;
        const keepId = inPlaceDone && pdfDoc ? pdfDoc._id : ""; // the conversation PDF that was just replaced in its own document is never removed
        for (const d of newPdfOk ? oldPdf : []) if (d._id !== keepId && !(await removeOrJot(jobAtSend._id, d._id))) left++;
        if (newPdfOk && priorPdf && priorPdf !== keepId && !oldPdf.some((d) => d._id === priorPdf)) if (!(await removeOrJot(jobAtSend._id, priorPdf))) left++;
        for (const d of newEmlOk ? oldEml : []) if (!(await removeOrJot(jobAtSend._id, d._id))) left++;
        if (left) notes.push(`${left} earlier saved cop${left === 1 ? "y" : "ies"} could not be removed just now; ${left === 1 ? "it" : "they"} will be removed at the next save`);
      }
      if (newPdfOk && !inPlaceDone && (priorPdf || oldPdf.length)) await fixName();
    }

    // Attachments were started earlier (while the PDF was being drawn); here they are waited for. Reported in their original order.
    startAtts();
    await attP;
    filed = true;
    lap("clean-up and attachments finished");
    for (const m of attResult) if (m) problems.push(m);

    // Remember which job this conversation was filed to (kept on this computer only).
    if (snap.compose && snap.wbId) store.set(sentKey(snap.subject, snap.to), JSON.stringify({ at: Date.now(), id: snap.wbId })); // so the sent copy is recognised as saved
    saveConvRecord(convId, jobAtSend);
    rememberAddrJob(snap, jobAtSend._id);
    rememberRecentJob(jobAtSend);
    threadIdsP.then((ids) => shareThread(jobAtSend._id, ids));
    if (id) { rememberSaved(id, jobAtSend._id); shareSaved(id, jobAtSend._id); }
    if (snap.compose) saveReplyRecord(convId, jobAtSend);
    if (snap.compose && pdfDoc && !convUsed) snap.pdfRef = `${jobAtSend._id}:${pdfDoc._id}`; // so the next save of this draft can replace this PDF
    await markSaved(snap);

    let msg;
    if (duplicate) {
      msg = `This email is already saved in this job (${existing[0].name}), so the PDF and original email were not saved again.`;
      if (!atts.length) msg += " Nothing new to save.";
    } else {
      justSaved = jobAtSend._id;
      if (needPdf) {
        msg = `${replace && (oldPdf.length || priorPdf) ? "Saved copy updated" : "Saved"}. ${convUsed ? "Conversation PDF" : "PDF"} in ${folderLabel}.`;
        if (newEmlOk) msg += ` Original email in ${folderLabel} / Outlook Files.`;
      } else msg = `The PDF was already saved.${newEmlOk ? ` Added the missing original email in ${folderLabel} / Outlook Files.` : ""}`;
    }
    if (atts.length) msg += ` ${savedAtts} of ${atts.length} attachment${atts.length === 1 ? "" : "s"} in ${perFile ? "the chosen folders" : attFolderLabel}.`;
    if (notes.length) msg += ` Note: ${notes.join("; ")}.`;
    if (problems.length) msg += ` Problems: ${problems.join("; ")}.`;
    if (!snap.compose && !problems.length) { dupFound = true; if (!savedAt) savedAt = new Date(); if (!savedBy) savedBy = myFirstName(); } // everything saved: the button turns into the green "Sent to Wunderbuild"
    const wantSend = snap.compose; // a draft is always sent as it is saved, so the saved copy matches what went out
    if (wantSend && problems.length) {
      msg = `Saved, but not sent. ${msg} The email has NOT been sent because of the problems above. Fix them and press Save and Send again (the saved copy is replaced, not added twice), or send it yourself.`;
    } else if (wantSend) {
      setStatus(msg + " Sending…", "busy");
      try { await sendDraft(); msg += " Email sent."; }
      catch (e) {
        msg += e.message === "unsupported" ? " Saved. This version of Outlook cannot send from the add-in, so click Outlook's Send button now."
          : ` Saved, but not sent (${e.message}). Press Save and Send again to retry (the saved copy is replaced, not added twice), or click Send yourself.`;
        problems.push("not sent");
      }
    }
    diag("save", `finished in ${Math.round((Date.now() - saveStart) / 100) / 10} s${problems.length ? ` with ${problems.length} problem(s)` : ""}`);
    lastResult = { msg, kind: problems.length ? "err" : "ok", subject: snap.subject };
    setStatus(msg, lastResult.kind);
    if (tidyLater) { // a received email: "Saved" is already showing; the older conversation PDF is tidied away now
      refreshSend();
      const before = notes.length;
      await tidyLater();
      if (notes.length > before) { lastResult.msg = `${msg} Note: ${notes.slice(before).join("; ")}.`; setStatus(lastResult.msg, lastResult.kind); }
      lap("older conversation PDF tidied away (after the result was shown)");
    }
  } catch (e) {
    if (emlJob && !filed && !newPdfOk) { // the original email was saved early, but the save stopped before its PDF: take it back, so a retry does not count it as saved
      try { await emlJob; } catch { /* reported already */ }
      if (emlDoc) { await removeOrJot(emlDoc.wbJob, emlDoc._id); emlDoc = null; }
    }
    if (earlyPdf && !newPdfOk) { await removeOrJot(earlyPdf.wbJob, earlyPdf._id); earlyPdf = null; } // an empty early entry is never left behind
    if (attP && !filed) { // the PDF or original email failed: the attachments saved ahead of them are taken back, so a retry does not save them twice
      try { await attP; } catch { /* ignore */ }
      for (const x of attDocs) { if (x.d) await removeOrJot(x.j, x.d); x.cb.checked = true; }
    }
    lastResult = { msg: e.message, kind: "err", subject: "" };
    setStatus(e.message, "err");
  } finally {
    releaseConvLock(convLock); releaseConvLock(emailLock);
    sending = false; lockUI(false); refreshSend();
    if (pendingRefresh) { // another email was selected during the save: refresh, then bring the result back (it would otherwise be wiped)
      pendingRefresh = false;
      const keep = lastResult;
      refreshForItem(true).then(() => { if (keep && !sending) setStatus(keep.subject ? `Earlier email (${keep.subject.slice(0, 40)}): ${keep.msg}` : keep.msg, keep.kind); });
    }
  }
});

// Called when a different email is selected in the pinned panel (or the draft is refreshed).
// Reset also empties the email's attachments (pictures pasted into the body are not attachments and stay).
async function removeAllAttachments() {
  let n = 0;
  try {
    const it = Office.context.mailbox.item;
    const atts = await asyncVal((cb) => it.getAttachmentsAsync(cb));
    for (const a of atts || []) if (!a.isInline) { await new Promise((resolve) => it.removeAttachmentAsync(a.id, (r) => { if (r && r.status === Office.AsyncResultStatus.Succeeded) n++; resolve(); })); }
  } catch { /* nothing to remove, or Outlook refused */ }
  return n;
}

let snapRun = 0;
let nameEdited = false; // true once the person types in the file name box themselves

// Outlook has no "subject changed" event, so while a draft's options are showing the subject is
// checked every couple of seconds and the file name follows it (until the name is edited by hand).
let subjectTimer = null;
function startSubjectWatch() {
  if (subjectTimer) return;
  let tick = 0;
  subjectTimer = setInterval(async () => {
    if (sending || subjBusy || !cur || !isCompose()) return;
    if (++tick % 4 === 0 && job) prefetchAttachments(); // every 8 seconds, once a job is chosen
    try {
      const it = Office.context.mailbox.item;
      const subject = await asyncVal((cb) => it.subject.getAsync(cb));
      if (subject == null || sending || subject.trimEnd() === cur.subject.trimEnd()) return;
      cur.subject = subject;
      if (!nameEdited) { $("name").value = suggestName(); refreshSend(); }
      // Auto subject: put the job details back if they were deleted or damaged by hand
      if (subjectPrefixOn() && job && !jobAuto && !hasJobPrefix(subject, job)) { await applySubjectPrefix(); return; }
      // the subject changed: suggest jobs again, unless a job was picked by hand
      if (!job || jobAuto) { if (job) clearJob(); autoMatch(); }
    } catch { /* draft closed or Outlook busy: try again next time */ }
  }, 2000);
}
let lastComposeItem = null;
async function refreshForItem(keepStatus) {
  const run = ++snapRun;
  justSaved = null;
  attCache.clear();
  clearJob();
  const snap = await loadSnapshot();
  if (run !== snapRun) return; // another email was selected meanwhile
  cur = snap;
  nameEdited = false; appliedPrefix = "";
  if (isCompose() && lastComposeItem !== Office.context.mailbox.item) { // every email being written starts on Auto
    lastComposeItem = Office.context.mailbox.item;
    $("subjPrefix").checked = true; syncSwitch();
  }
  $("name").value = suggestName();
  renderAttachments();
  if (!keepStatus) setStatus("");
  refreshSend();
  await smartFill();
}
// A reply saved while being written keeps its reference on the sent copy, so the sent copy is recognised as already saved.
// Fallback for a sent reply whose saved reference did not travel with it: same subject and recipients as when it was saved.
const sentKey = (subject, to) => "wb_sent_" + hash40(`${String(subject || "").trim()}|${(to || []).map((a) => String((a && a.emailAddress) || "").toLowerCase()).sort().join(",")}`.toLowerCase());
function readSentRecord(key) {
  try { const r = JSON.parse(store.get(key) || "null"); if (r && r.id && Date.now() - r.at < CONV_MAX_AGE) return String(r.id); } catch { /* ignore */ }
  return null;
}
async function loadReadSnapshot() {
  const snap = readSnapshot();
  const it = Office.context.mailbox.item;
  if (snap && it && typeof it.loadCustomPropertiesAsync === "function") {
    const props = await asyncVal((cb) => it.loadCustomPropertiesAsync(cb));
    const wbId = props && props.get("wbId");
    if (wbId) snap.wbId = String(wbId);
    else { const k = readSentRecord(sentKey(snap.subject, snap.to)); if (k) snap.wbId = k; }
  }
  return snap;
}
const loadSnapshot = () => (isCompose() ? loadDraftSnapshot() : loadReadSnapshot());


/* ---------- troubleshooter ---------- */
const SUPPORT_EMAIL = "jason@tallwood.com.au"; // where the report is emailed
let diagText = "";
const hms = (t) => new Date(t).toLocaleTimeString("en-AU", { hour12: false });
function describeError(e) { return e && e.message ? e.message : String(e); }
// Runs one connection check with a time limit and reports how long it took.
async function timedCheck(label, fn) {
  const t0 = Date.now();
  try {
    const out = await Promise.race([fn(), new Promise((_, rej) => setTimeout(() => rej(new Error("no answer after 20 s")), 20000))]);
    return `${label}: OK in ${Date.now() - t0} ms${out ? ` (${out})` : ""}${/PDF/.test(label) ? "" : ` [waited ${apiLast.wait} ms in line, answered in ${apiLast.took} ms]`}`;
  } catch (e) { return `${label}: FAILED after ${Date.now() - t0} ms - ${describeError(e)}`; }
}
let diagStep = ""; // what the report is doing right now (shown with a running timer)
async function buildReport() {
  const L = [], add = (s = "") => L.push(s);
  diagStep = "Reading Outlook and add-in details";
  const key = $("key").value.trim();
  const safe = (t) => { let o = String(t); if (key) o = o.split(key).join("[key]"); return o; }; // the key can never end up in the report
  const now = new Date();
  add("SEND TO WUNDERBUILD - TROUBLESHOOTING REPORT");
  let zone = ""; try { zone = Intl.DateTimeFormat().resolvedOptions().timeZone; } catch { /* ignore */ }
  add(`Created: ${now.toLocaleString("en-AU")} (${zone}, ${now.toISOString()})`);
  const ver = $("ver").dataset.v;
  add(`Add-in version: v${APP_VERSION}${ver === APP_VERSION ? "" : ` (taskpane.html is v${ver}: files out of sync)`}`);
  try { const me = Office.context.mailbox.userProfile; add(`Reported by: ${me.displayName} <${me.emailAddress}>`); } catch { add("Reported by: unknown"); }

  add(); add("== OUTLOOK AND COMPUTER ==");
  try { const d = Office.context.mailbox.diagnostics; add(`Outlook: ${d.hostName} ${d.hostVersion}${d.OWAView ? `, web view ${d.OWAView}` : ""}`); } catch { add("Outlook: not reported"); }
  try { add(`Platform: ${Office.context.platform}`); } catch { /* ignore */ }
  try { const d = Office.context.diagnostics; add(`Office host: ${d.platform} ${d.version}`); } catch { /* ignore */ }
  try {
    const sets = []; for (let i = 1; i <= 15; i++) if (Office.context.requirements.isSetSupported("Mailbox", `1.${i}`)) sets.push(`1.${i}`);
    add(`Mailbox requirement sets supported: ${sets.join(", ") || "none reported"}`);
  } catch { add("Mailbox requirement sets: not reported"); }
  const item = Office.context.mailbox.item;
  const feat = (name, ok) => `${name}: ${ok ? "yes" : "NO"}`;
  add("Features: " + [feat("send from add-in", item && typeof item.sendAsync === "function"), feat("export email to file", item && typeof item.getAsFileAsync === "function"),
    feat("attach files", item && typeof item.addFileAttachmentFromBase64Async === "function"), feat("draft properties", item && typeof item.loadCustomPropertiesAsync === "function")].join(" | "));
  try { add(`Browser: ${navigator.userAgent}`); add(`Window: ${window.innerWidth} x ${window.innerHeight} | language ${navigator.language} | online ${navigator.onLine}`); } catch { add("Browser: not reported"); }
  let ls = "yes"; try { localStorage.setItem("wb_probe", "1"); localStorage.removeItem("wb_probe"); } catch { ls = "NO"; }
  let rsOk = "yes"; try { Office.context.roamingSettings.get("wb_ask"); } catch { rsOk = "NO"; }
  add(`Browser storage works: ${ls} | Outlook settings work: ${rsOk}`);

  add(); add("== EMAIL OPEN IN THE PANEL ==");
  try {
    add(`Mode: ${isCompose() ? "email being written" : "received/sent email being read"}`);
    if (cur) {
      add(`Subject: ${cur.subject || "(none)"}`);
      add(`From: ${fmtAddr(cur.from)} | To: ${(cur.to || []).length} | Cc: ${(cur.cc || []).length}`);
      add(`Date: ${cur.date ? cur.date.toLocaleString("en-AU") : "?"} | conversation id: ${cur.conversationId ? "yes" : "no"} | message id: ${cur.internetMessageId ? "yes" : "no"} | saved reference: ${cur.wbId || "none"}`);
      const atts = cur.attachments || [];
      add(`Attachments: ${atts.length}${atts.length ? " - " + atts.map((a) => `${a.name} (${Math.round((a.size || 0) / 1024)} KB${a.isInline ? ", inline" : ""})`).join("; ") : ""}`);
    } else add("No email loaded in the panel.");
  } catch (e) { add(`Could not read the email: ${describeError(e)}`); }

  add(); add("== ADD-IN STATE ==");
  add(`Job: ${job ? `${fullJobNo(job)} ${job.name} (${job._id})` : "none chosen"}${jobAuto ? " (filled in automatically)" : ""}`);
  add(`Folders: ${$("folder").options.length} listed | email folder: ${$("folder").selectedOptions[0] ? $("folder").selectedOptions[0].text : "-"} | attachment folder: ${$("attFolder").selectedOptions[0] ? $("attFolder").selectedOptions[0].text : "-"}`);
  add(`Folder list failed: ${foldersFailed} | still loading: ${foldersPending} | Correspondence missing: ${corrMissing}`);
  { // the file-storage sites seen in Wunderbuild's links (host names only)
    let m = {}; try { m = JSON.parse(store.get(STORAGE_KEY) || "{}"); } catch { /* ignore */ }
    const hs = Object.keys(m).sort((a, b) => m[b].at - m[a].at);
    add(""); add("== FILE STORAGE SITES SEEN (for the Worker's allowed list) ==");
    if (!hs.length) add("none yet: save an email or attach a Wunderbuild file, then make a new report");
    for (const h of hs) add(`${h} | ${m[h].n} time(s) | last ${new Date(m[h].at).toLocaleString("en-AU")} | reached ${m[h].via === "Worker" ? "through the Worker" : "directly from Outlook"}`);
  }
  { const out = (picLog || []); if (out.length) { add(""); add("== PICTURES IN THE LAST PDF =="); for (const l of out.slice(0, 40)) add(l); } }
  add(`Requests in progress: ${apiActive} | waiting: ${apiQueue.length} urgent + ${apiLowQueue.length} background`);
  add(`Already saved: ${dupFound}${savedAt ? ` (${savedAt.toLocaleString("en-AU")})` : ""}${repliedOnly ? " - because a reply was saved" : ""} | saving now: ${sending}`);
  add(`File name box: ${$("name").value} | edited by hand: ${nameEdited} | attachment folders: ${$("attMode").checked ? "individual" : "one folder"}`);
  add(`Send button: "${$("send").textContent}" ${$("send").disabled ? "(disabled)" : "(enabled)"}`);
  add(`Status line: ${$("status").textContent || "(empty)"}`);
  let askOn = "?"; try { askOn = Office.context.roamingSettings.get("wb_ask") === true; } catch { /* ignore */ }
  add(`Settings: formatted PDF ${$("fmtPdf").checked} | conversation PDF ${$("convPdf").checked} | auto subject ${$("subjPrefix").checked} | ask before sending ${askOn}`);
  let root = ""; try { root = new URL(base()).host; } catch { root = "(not a valid address)"; }
  { let ch = "(none yet)"; try { const c = JSON.parse(store.get("wb_channel") || "null"); if (c) ch = `${c.c}, decided ${Math.round((Date.now() - c.t) / 60000)} min ago`; } catch { /* ignore */ } add(`Copy: ${/\/dev\//.test(location.pathname) ? "dev" : /\/beta\//.test(location.pathname) ? "beta" : "live"} | tester check: ${ch}`); }
  add(`API: key ${key ? `set (${key.length} characters)` : "NOT SET"} | address ${base()} | host ${root} | https ${/^https:/i.test(base())}`);
  try { const rs = Office.context.roamingSettings; add(`Key copy kept in Outlook settings: ${rs.get("wb_key") ? "yes" : "no"}`); } catch { /* ignore */ }
  add(`Token kind: ${key ? (key.indexOf("wbt_") === 0 ? "a person's own token" : "the shared token, or a pasted Wunderbuild key") : "(none)"}`);
  { // what the automatic script (send prompt, Archicad emails) last did; it writes this trail itself (no subjects, no keys)
    add(""); add("== AUTOMATIC SCRIPT (send prompt and Archicad review emails) ==");
    let lg = []; try { lg = JSON.parse(store.get("wb_le_log") || "[]"); } catch { /* ignore */ }
    if (!lg.length) add("No lines yet. The script (1.31 or newer) writes here each time Outlook starts it. None means it has not run on this computer since then, or it cannot share storage with this panel.");
    for (const l of lg.slice(-15)) add(`${new Date(l.t).toLocaleString("en-AU", { timeZone: "Australia/Perth", hour12: false, month: "numeric", day: "numeric", hour: "2-digit", minute: "2-digit", second: "2-digit" })} ${l.m}`);
    add("");
  }
  const keys = store.keys().filter((k) => k.startsWith("wb_")).map((k) => `${k.replace(/_[0-9a-f]{24}$/i, "_<id>")}`);
  const counts = {}; for (const k of keys) counts[k] = (counts[k] || 0) + 1;
  add(`Saved on this computer: ${Object.entries(counts).map(([k, n]) => (n > 1 ? `${k} x${n}` : k)).join(", ") || "nothing"}`);
  add(`Job list in memory: ${jobsCache ? `${jobsCache.length} jobs, loaded ${Math.round((Date.now() - jobsAt) / 60000)} min ago` : "not loaded"}`);

  add(); add("== CONNECTION CHECKS ==");
  if (!key) add("Skipped: no API key is set.");
  else {
    diagStep = "Check 1 of 3: Wunderbuild job list (up to 20 s)";
    add(await timedCheck("Wunderbuild job list", async () => { const d = await api("/jobs?page=1&limit=1"); return `${(d.pagination && d.pagination.totalCount) || (d.result || []).length} job(s) reported`; }));
    diagStep = "Check 2 of 3: folders of the chosen job (up to 20 s)";
    if (job) add(await timedCheck("Folders of the chosen job", async () => { const d = await api(`/documents/job/${job._id}/folders`); return `${(d.subFolders || []).length} top-level folders`; }));
    else add("Folders of the chosen job: skipped (no job chosen)");
    diagStep = "Check 3 of 3: PDF service";
    add(await timedCheck("PDF service", async () => { const b = await renderPdf("<p>test</p>"); return `${b.length} bytes`; }));
  }

  add(); add("== SPEED TEST (where the time goes) ==");
  if ($("diagSkipSpeed").checked) add("Skipped: the speed test was switched off for this report.");
  else try {
    diagStep = "Speed test: Worker only";
    const root = base().replace(/\/api\/?$/, "");
    const one = async (url, init) => {
      const t0 = performance.now();
      try { const r = await fetch(url, { ...init, signal: AbortSignal.timeout(20000) }); await r.text(); return `${Math.round(performance.now() - t0)} ms (HTTP ${r.status})`; }
      catch (e) { return `FAILED after ${Math.round(performance.now() - t0)} ms (${describeError(e)})`; }
    };
    const stamp = () => `${Date.now()}${Math.floor(Math.random() * 1000)}`;
    add("A. Worker only, no key, no Wunderbuild (HTTP 401 is the expected answer here):");
    for (let i = 1; i <= 3; i++) add(`   try ${i}: ${await one(`${root}/ping?t=${stamp()}`)}`);
    const par = performance.now();
    const four = await Promise.all([1, 2, 3, 4].map(() => one(`${root}/ping?t=${stamp()}`)));
    add(`   4 at the same time: ${four.join(" | ")} (all done in ${Math.round(performance.now() - par)} ms)`);
    if (key) {
      let hit429 = false; // the 429 rule: when Wunderbuild says "too many requests", this test stops and background work pauses for a minute
      const timed = async (url) => { const t0 = performance.now(); try { const r = await fetch(url, { headers: { "x-api-key": key, "Content-Type": "application/json" }, signal: AbortSignal.timeout(30000) }); await r.text(); if (r.status === 429) { hit429 = true; apiLowPause = Math.max(apiLowPause, Date.now() + 60000); } return r.ok ? Math.round(performance.now() - t0) : null; } catch { return null; } };
      const stats = (label, arr, fails) => {
        const v = arr.filter((x) => x !== null).sort((x, y) => x - y);
        if (!v.length) return add(`   ${label}: no successful answers (${fails} failed)`);
        add(`   ${label}: fastest ${v[0]} ms | middle ${v[Math.floor(v.length / 2)]} ms | average ${Math.round(v.reduce((x, y) => x + y, 0) / v.length)} ms | slowest ${v[v.length - 1]} ms | ${v.length} answered${fails ? `, ${fails} failed` : ""}`);
      };
      add("B. Through the Worker to Wunderbuild, with the key (8 calls one after another each):");
      const jt = []; for (let i = 0; i < 8 && !hit429; i++) { diagStep = `Speed test: job list call ${i + 1} of 8 (each can take up to 30 s)`; jt.push(await timed(`${base()}/jobs?page=1&limit=1`)); }
      stats("Job list", jt, jt.filter((x) => x === null).length);
      add(`   each: ${jt.map((x) => (x === null ? "failed" : x + " ms")).join(", ")}`);
      if (job) {
        const ft = []; for (let i = 0; i < 8 && !hit429; i++) { diagStep = `Speed test: folder call ${i + 1} of 8 (each can take up to 30 s)`; ft.push(await timed(`${base()}/documents/job/${job._id}/folders`)); }
        stats("Folders of the chosen job", ft, ft.filter((x) => x === null).length);
        add(`   each: ${ft.map((x) => (x === null ? "failed" : x + " ms")).join(", ")}`);
      }
      if (hit429) add("   Stopped early: Wunderbuild answered 429 (too many requests). Under the 429 rule the test stops, and background work pauses for a minute.");
    }
    try {
      const es = performance.getEntriesByType("resource").filter((e) => e.name.indexOf("/ping") > -1);
      const e = es[es.length - 1];
      if (e) add(`Connection type seen by the browser: ${e.nextHopProtocol || "not reported"} | last ping took ${Math.round(e.duration)} ms in total`);
    } catch { /* ignore */ }
  } catch (e) { add(`Speed test could not run: ${describeError(e)}`); }

  diagStep = "Finishing the report";
  add(); add("== RECENT ACTIVITY (oldest first) ==");
  if (!diagLog.length) add("Nothing recorded yet.");
  for (const e of diagLog) add(`${hms(e.t)}  [${e.k}] ${e.m}`);
  add(); add("End of report. It does not contain your key or the text of any email (the open email's subject and attachment names are included).");
  return safe(L.join("\r\n"));
}
$("diagRun").addEventListener("click", async () => {
  $("diagRun").disabled = true; $("diagBtns").hidden = true;
  $("diagSkipSpeed").disabled = true;
  const t0 = Date.now(), tick = () => { $("diagNote").className = "busy"; $("diagNote").textContent = `Working: ${diagStep || "starting"}… ${Math.round((Date.now() - t0) / 1000)} s so far. ${$("diagSkipSpeed").checked ? "" : "The speed test can take several minutes when Wunderbuild is slow."}`; };
  diagStep = ""; tick(); const timer = setInterval(tick, 1000);
  try {
    diagText = await buildReport();
    $("diagOut").value = diagText;
    $("diagNote").className = "ok"; $("diagNote").textContent = `Report ready after ${Math.round((Date.now() - t0) / 1000)} s (${diagText.split("\n").length} lines). Choose what to do with it:`;
    $("diagBtns").hidden = false;
  } catch (e) { $("diagNote").className = "err"; $("diagNote").textContent = `Could not collect the information: ${describeError(e)}`; }
  clearInterval(timer); $("diagSkipSpeed").disabled = false;
  $("diagRun").disabled = false;
});
$("diagEmail").addEventListener("click", () => {
  try {
    let body = diagText;
    const LIMIT = 22000; // Outlook accepts about 32,000 characters in a new message
    if (body.length > LIMIT) body = body.slice(0, 4000) + "\r\n...(middle of the report left out to fit in an email)...\r\n" + body.slice(-(LIMIT - 4000));
    Office.context.mailbox.displayNewMessageForm({
      toRecipients: [SUPPORT_EMAIL],
      subject: `Wunderbuild add-in troubleshooting report (v${APP_VERSION})`,
      htmlBody: `<p>Troubleshooting report from the Send to Wunderbuild add-in. Please add a line below about what you were doing and what went wrong.</p><pre style="font:12px Consolas,monospace">${escHtml(body)}</pre>`,
    });
    $("diagNote").className = "ok"; $("diagNote").textContent = "A new email has opened with the report in it. Add a note about what went wrong, then press Send.";
  } catch (e) { $("diagNote").className = "err"; $("diagNote").textContent = `Could not open an email: ${describeError(e)}. Use Copy instead and paste the report into an email.`; }
});
$("diagSave").addEventListener("click", () => {
  try {
    const d = new Date(), p = (n) => String(n).padStart(2, "0");
    const name = `Wunderbuild-troubleshooting-${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}-${p(d.getHours())}${p(d.getMinutes())}.txt`;
    const a = document.createElement("a");
    a.href = URL.createObjectURL(new Blob([diagText], { type: "text/plain" })); a.download = name;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 10000);
    $("diagNote").className = "ok"; $("diagOut").hidden = false; $("diagNote").textContent = `Saving ${name}. If nothing downloads (some Outlook versions block it), press Copy, or select the report shown below and copy it.`;
  } catch (e) { $("diagNote").className = "err"; $("diagNote").textContent = `Could not save a file: ${describeError(e)}. Use Copy instead.`; }
});
$("diagCopy").addEventListener("click", async () => {
  let ok = false;
  try { await navigator.clipboard.writeText(diagText); ok = true; } catch { /* try the older way */ }
  if (!ok) { try { $("diagOut").hidden = false; $("diagOut").select(); ok = document.execCommand("copy"); } catch { /* ignore */ } }
  $("diagNote").className = ok ? "ok" : "err";
  $("diagNote").textContent = ok ? "Copied. Paste it into an email." : "Could not copy automatically. The report is shown below: select it all and copy it.";
  if (!ok) $("diagOut").hidden = false;
});

// Dev-only tests of two things Wunderbuild may or may not do, run on a job the person has chosen (a small test file is made there and removed).
// A passing result switches the matching speed-up on for this computer only; a failing one leaves the add-in doing what it always did.
$("wbTests").addEventListener("click", async () => {
  const out = $("wbTestsOut"), say = (m) => { out.textContent += m + "\n"; diag("test", m); };
  out.textContent = "";
  if (!job) { out.textContent = "Choose a test job first: a small test file appears in its top level for a moment and is then removed."; return; }
  if (sending) return;
  sending = true; lockUI(true); $("wbTests").disabled = true;
  const jobId = job._id; let testDoc = null;
  try {
    say(`Job: ${job.name}`);
    const name = `wb-addin-test ${Date.now()} (delete me).txt`;
    testDoc = await uploadFile(name, "text/plain", new TextEncoder().encode("first version"), "", jobId);
    say(`Test 1, replacing a file in place. Test file made (document ${testDoc._id}).`);
    let ok1 = false;
    try {
      const rep = await replaceFile(jobId, testDoc._id, name, "text/plain", new TextEncoder().encode("second version, longer"));
      const info = await api(`/documents/job/${jobId}/${testDoc._id}/download-url`);
      const text = new TextDecoder().decode(await fetchBytes(info.url));
      const copies = (await listDocs(jobId, "", true)).filter((d) => String(d.name || "").startsWith("wb-addin-test")).length;
      say(`  Replace answered with ${rep._id === testDoc._id ? "the same" : "a DIFFERENT"} document id. The file now reads "${text.slice(0, 40)}". Test files in the job's top level: ${copies} (1 expected).`);
      ok1 = rep._id === testDoc._id && text === "second version, longer" && copies === 1;
    } catch (e) { say(`  Replace failed: ${e.message}`); }
    store.set(INPLACE_KEY, ok1 ? "1" : "0");
    say(ok1 ? "RESULT 1: PASS. Replacing in place is now ON for this computer (the conversation PDF keeps its document, its place and its name)." : "RESULT 1: not switched on. The add-in keeps saving a new file and removing the old one.");
    say("Test 2, is a folder's detail complete? ");
    try {
      const tree = await folderTree(jobId);
      const f = tree.find((x) => /correspondence \/ outlook files$/i.test(x.path)) || tree.find((x) => /(^|\/ )correspondence$/i.test(x.path)) || tree.find((x) => x.id);
      if (!f) say("  This job has no folders to test with.");
      else {
        const detail = await api(`/documents/job/${jobId}/folders/${f.id}`);
        const listed = await listDocs(jobId, f.id, true);
        const dd = Array.isArray(detail.documents) ? detail.documents.filter((d) => !d.isDeleted) : null;
        say(`  Folder "${f.path}": its detail lists ${dd ? dd.length + " documents" : "no documents"}; the normal listing finds ${listed.length}. Detail fields: ${Object.keys(detail).join(", ")}.`);
        const names = new Set(listed.map((d) => d.name)), sameNames = !!dd && dd.slice(0, 8).every((d) => names.has(d.name));
        const complete = !!dd && dd.length === listed.length && sameNames;
        if (complete && listed.length > 100) { store.set(FOLDERDOC_KEY, "1"); say("RESULT 2: PASS. The folder detail is complete past 100 files, so the saved-emails folder is read in one call on this computer."); }
        else { store.set(FOLDERDOC_KEY, "0"); say(complete ? "RESULT 2: matches, but this folder has 100 files or fewer, so a cap cannot show. Choose a job whose Correspondence / Outlook Files folder has over 100 files and run it again. Not switched on." : "RESULT 2: not switched on (the detail does not match the normal listing)."); }
      }
    } catch (e) { say(`  Folder test failed: ${e.message}`); }
  } catch (e) { say(`Could not run the tests: ${e.message}`); }
  finally {
    if (testDoc && testDoc._id) { const gone = await removeOrJot(jobId, testDoc._id); say(gone ? "Test file removed." : "The test file could not be removed just now; it will be removed at the next save to this job."); }
    sending = false; lockUI(false); $("wbTests").disabled = false; refreshSend();
  }
});

// Dev-only: fills a job's Outlook Files folder with tiny dummy files so the folder-detail test has more than 100 files to look at, and takes them out again.
// Only use it on a job made for testing. Two requests at a time, so it is gentle on Wunderbuild's limit.
const FILL_PREFIX = "wb-addin-dummy ";
async function inPool(items, n, fn) { let i = 0; await Promise.all(Array.from({ length: n }, async () => { while (i < items.length) { const k = i++; await fn(items[k], k); } })); }
$("wbFill").addEventListener("click", async () => {
  const out = $("wbTestsOut"), say = (m) => { out.textContent += m + "\n"; diag("test", m); };
  out.textContent = "";
  if (!job) { out.textContent = "Choose the test job first."; return; }
  if (sending) return;
  say(`Job: ${job.name}. Only use this on a job made for testing.`);
  sending = true; lockUI(true); $("wbFill").disabled = $("wbUnfill").disabled = $("wbTests").disabled = true;
  const jobId = job._id; let made = 0, failed = 0;
  try {
    if (corrMissing) { say("Creating the Correspondence folder…"); await createCorrespondence(job); }
    const ofId = await ensureOutlookFolder($("folder").value, jobId);
    const have = new Set((await listDocs(jobId, ofId, true)).map((d) => d.name));
    const names = Array.from({ length: 110 }, (_, i) => `${FILL_PREFIX}${String(i + 1).padStart(3, "0")} (delete me).txt`).filter((n) => !have.has(n));
    say(`${110 - names.length} already there; making ${names.length} more…`);
    await inPool(names, 2, async (n, k) => {
      try { await uploadFile(n, "text/plain", new TextEncoder().encode(`dummy file for testing ${n}`), ofId, jobId); made++; }
      catch (e) { failed++; if (failed <= 3) say(`  ${n}: ${e.message}`); }
      if ((made + failed) % 10 === 0) setStatus(`Making dummy files: ${made + failed} of ${names.length}…`, "busy");
    });
    say(`Done: ${made} made, ${failed} failed. Now run the Wunderbuild Tests on this job.`);
  } catch (e) { say(`Stopped: ${e.message}`); }
  finally { sending = false; lockUI(false); $("wbFill").disabled = $("wbUnfill").disabled = $("wbTests").disabled = false; setStatus(""); refreshSend(); }
});
$("wbUnfill").addEventListener("click", async () => {
  const out = $("wbTestsOut"), say = (m) => { out.textContent += m + "\n"; diag("test", m); };
  out.textContent = "";
  if (!job) { out.textContent = "Choose the test job first."; return; }
  if (sending) return;
  sending = true; lockUI(true); $("wbFill").disabled = $("wbUnfill").disabled = $("wbTests").disabled = true;
  const jobId = job._id; let gone = 0, left = 0;
  try {
    const ofId = await ensureOutlookFolder($("folder").value, jobId);
    const mine = (await listDocs(jobId, ofId, true)).filter((d) => String(d.name || "").startsWith(FILL_PREFIX));
    say(`Removing ${mine.length} dummy files…`);
    await inPool(mine, 2, async (d) => { if (await removeOrJot(jobId, d._id)) gone++; else left++; });
    say(`Done: ${gone} removed${left ? `, ${left} could not be removed just now (they will be removed at the next save to this job)` : ""}.`);
  } catch (e) { say(`Stopped: ${e.message}`); }
  finally { sending = false; lockUI(false); $("wbFill").disabled = $("wbUnfill").disabled = $("wbTests").disabled = false; setStatus(""); refreshSend(); }
});

/* ---------- init ---------- */
$("name").addEventListener("input", () => { nameEdited = true; refreshSend(); });
// The automatic handler (launchevent.js) fills in emails from Publish to Wunderbuild; it reads these settings,
// with a roaming copy for Outlook versions where it can't share this page's storage.
function syncRoamingApi() {
  try {
    const rs = Office.context.roamingSettings, key = $("key").value.trim(), baseUrl = $("base").value.trim();
    if (!key) { // no key: nothing is kept in the mailbox either
      if (rs.get("wb_key") === undefined && rs.get("wb_base") === undefined) return;
      rs.remove("wb_key"); rs.remove("wb_base"); rs.saveAsync(() => {}); return;
    }
    if (rs.get("wb_key") === key && rs.get("wb_base") === baseUrl) return;
    rs.set("wb_key", key); rs.set("wb_base", baseUrl); rs.saveAsync(() => {});
  } catch { /* roaming settings unavailable */ }
}
["key", "base"].forEach((id) => $(id).addEventListener("change", () => { store.set("wb_" + id, $(id).value.trim()); syncRoamingApi(); }));
// ---- Setup code: a one-time code from Jason gives this PC its own token (nothing long to paste) ----
const connNote = (msg, cls) => { $("connNote").textContent = msg || ""; $("connNote").className = cls || ""; };
const onWorker = () => /^https:\/\//i.test(base()) && !/\/\/api\.wunderbuild\.com/i.test(base());
$("setupGo").addEventListener("click", async () => {
  const code = $("setupCode").value.trim();
  if (!code) return connNote("Type or paste the setup code first.", "err");
  if (!onWorker()) return connNote("Setup codes only work with the Worker address in API Base URL.", "err");
  $("setupGo").disabled = true; connNote("Connecting…");
  try {
    const r = await fetch(workerRoot() + "/setup/redeem", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ code, kind: "outlook" }), signal: AbortSignal.timeout(15000) });
    const t = await r.text();
    if (!r.ok) return connNote(plainError(t) || `The Worker answered ${r.status}.`, "err");
    const d = JSON.parse(t);
    if (!d || !d.token) return connNote("The Worker's answer was not understood. Ask Jason for a new code.", "err");
    $("key").value = d.token; $("key").dispatchEvent(new Event("change")); // the same path as pasting a key: saved on this PC and for the automatic handler
    $("setupCode").value = "";
    connNote(`Connected as ${d.name}. This PC now uses your own key.`, "ok");
    diag("setup", `connected with a setup code as ${d.name}`);
  } catch (e) { connNote(e && (e.name === "TimeoutError" || e.name === "AbortError") ? "The Worker did not answer. Try again." : "Could not reach the Worker. Check the API Base URL and try again.", "err"); }
  finally { $("setupGo").disabled = false; }
});
$("setupCode").addEventListener("keydown", (e) => { if (e.key === "Enter") { e.preventDefault(); $("setupGo").click(); } });
$("testConn").addEventListener("click", async () => {
  const key = $("key").value.trim();
  if (!key) return connNote("Add your setup code or key first.", "err");
  if (!onWorker()) return connNote("Test Connection needs the Worker address in API Base URL.", "err");
  $("testConn").disabled = true; connNote("Testing…");
  try {
    const r = await fetch(workerRoot() + "/me?check=1", { headers: { "x-api-key": key }, signal: AbortSignal.timeout(20000) });
    if (r.status === 401) return connNote("The Worker does not recognise this key. If Jason sent you a setup code, enter it above and press Connect.", "err");
    if (r.status === 404) return connNote("This Worker is older and cannot test the connection.", "err");
    if (!r.ok) return connNote(plainError(await r.text()) || `The Worker answered ${r.status}.`, "err");
    const d = await r.json(), ok = d.wb && d.wb.status === 200;
    connNote(`Connected as ${d.name}${d.shared ? " (the shared key)" : ""}. ${d.wb ? d.wb.note : ""}`.trim(), ok ? "ok" : "err");
  } catch (e) { connNote("Could not reach the Worker. Check the API Base URL and try again.", "err"); }
  finally { $("testConn").disabled = false; }
});
// ---- Settings dropdown: automatic subject details ----
function loadPrefs() {
  const o = subjOpts();
  $("sjNum").checked = o.num; $("sjName").checked = o.name; $("sjAddr").checked = o.addr;
  subjExample();
}
function subjExample() {
  const j = job || { jobNumber: 1041, name: "Hann", address: "12 Example Street" };
  const p = buildPrefix(j), o = subjOpts();
  const missing = job ? [o.addr && !String(job.address || "").trim() && "address", o.num && !fullJobNo(job) && "job number"].filter(Boolean) : [];
  $("sjExample").textContent = (p ? `Example: ${p}\u00a0 Your subject` : "Nothing selected: the subject will be left as typed.") +
    (missing.length ? ` (This job has no ${missing.join(" or ")} in Wunderbuild, so it is left out.)` : "");
}
[["sjNum", "wb_sj_num"], ["sjName", "wb_sj_name"], ["sjAddr", "wb_sj_addr"]].forEach(([id, k]) => $(id).addEventListener("change", () => {
  store.set(k, $(id).checked ? "1" : "0"); subjExample();
  if (isCompose() && $("subjPrefix").checked && job) applySubjectPrefix(false, true); // rewrite the details already in the subject
}));
$("askSend").addEventListener("change", () => {
  try { const rs = Office.context.roamingSettings; rs.set("wb_ask", $("askSend").checked); rs.saveAsync(() => {}); } catch { /* settings unavailable */ }
});
$("refreshDraft").addEventListener("click", async () => {
  if (sending) return;
  await applySubjectPrefix(true); // take the added job details back out of the subject first
  await removeAllAttachments();
  resetPicker();
  refreshForItem(false);
});
function syncSwitch() { $("swAuto").classList.toggle("on", $("subjPrefix").checked); $("swManual").classList.toggle("on", !$("subjPrefix").checked); }
$("subjPrefix").addEventListener("change", () => {
  syncSwitch();
  applySubjectPrefix(!$("subjPrefix").checked); // switching it off takes the added text back out
});
$("attMode").addEventListener("change", () => {
  syncAttMode();
  if ($("attMode").checked) for (const row of $("attList").children) { // start each one at the folder already chosen above
    const sel = row.children[3];
    if (sel && !sel.dataset.touched) sel.value = $("attFolder").value;
  }
});
$("resaveBtn").addEventListener("click", () => {
  if (sending || !job) return;
  resaveNext = true; $("send").disabled = false; $("send").click(); // the same save, but it replaces the saved copy
});
$("attOnlyBtn").addEventListener("click", () => {
  attOpen = true;
  for (const row of $("attList").children) row.children[0].checked = String(row.children[0].dataset.def) !== "false"; // back to the usual ticks
  refreshSend();
});
$("wbClearBtn").addEventListener("click", async () => {
  if (sending) return;
  sending = true; lockUI(true);
  try {
    const n = await removeAllAttachments();
    setStatus(n ? `Removed ${n} attachment${n === 1 ? "" : "s"} from the email.` : "There were no attachments to remove.", n ? "ok" : "");
  } finally {
    sending = false; lockUI(false); refreshSend();
    if (pendingRefresh) { pendingRefresh = false; refreshForItem(true); }
  }
});
// Attach from PC: files chosen on this computer are added to the email being written.
$("pcBtn").addEventListener("click", () => { if (!sending) { $("pcFiles").value = ""; $("pcFiles").click(); } });
$("pcFiles").addEventListener("change", async () => {
  const files = [...$("pcFiles").files];
  if (!files.length || sending) return;
  sending = true; lockUI(true);
  let done = 0; const failed = [];
  try {
    for (const f of files) {
      setStatus(`Attaching ${done + failed.length + 1} of ${files.length}: ${f.name}…`, "busy");
      try {
        if (f.size > MAX_ATTACH) throw new Error(`too large (${sizeText(f.size)}; the limit is ${sizeText(MAX_ATTACH)})`);
        await addAttachment(bytesToB64(new Uint8Array(await f.arrayBuffer())), f.name);
        done++;
      } catch (e) { failed.push(`${f.name}: ${e.message}`); }
    }
  } finally {
    sending = false; lockUI(false); refreshSend(); $("pcFiles").value = "";
    if (pendingRefresh) { pendingRefresh = false; refreshForItem(true); }
  }
  setStatus(attachSummary({ done, failed }), failed.length ? "err" : "ok");
});
$("openWbBtn").addEventListener("click", () => { // the folder the email (its PDF) is saved to
  if (!job) return;
  const url = wbLink(job._id, $("folder").value);
  try { if (!window.open(url, "_blank", "noopener")) throw new Error("blocked"); }
  catch { setStatus("Could not open Wunderbuild from here. Open the job in Wunderbuild and look in its Correspondence folder.", "err"); }
});
$("fmtPdf").addEventListener("change", () => store.set("wb_fmtpdf", $("fmtPdf").checked ? "1" : "0"));
$("convPdf").addEventListener("change", () => store.set("wb_convpdf", $("convPdf").checked ? "1" : "0"));

// Shows the controls that belong to the item in front of the person: a received email or one being written.
function applyMode() {
  const compose = isCompose();
  $("subjBar").hidden = !compose; syncSwitch();
  $("refreshDraft").hidden = !compose;
  $("wbAttach").hidden = !compose;
  refreshSend();
  if (compose) startSubjectWatch();
}

// The newest manifest in this repo (manifest.xml, or manifest-dev.xml on the dev copy). The installed one is shown in the button's hover text; tests/manifestver.test.js keeps this in step with the files.
const MANIFEST_VERSION = /\/dev\//.test(location.pathname) ? "1.0.0.7" : "1.0.0.21";
Office.onReady(async () => {
  const ver = $("ver");
  ver.textContent = `v${APP_VERSION} · ${/\/dev\//.test(location.pathname) ? "dev manifest" : "latest manifest"} ${MANIFEST_VERSION}` + (ver.dataset.v === APP_VERSION ? "" : ` (taskpane.html is v${ver.dataset.v}, files out of sync)`);
  purge((k) => k === "wb_job" || k === "wb_jobs_v1" || k.startsWith("wb_folder_")); // leftovers from older versions
  pruneConv();
  $("key").value = store.get("wb_key") || "";
  { const savedBase = store.get("wb_base"), movedBase = moveWorkerHost(savedBase); if (savedBase && movedBase !== savedBase) { store.set("wb_base", movedBase); diag("settings", "the Worker address was switched to the new workers.dev name"); } }
  $("base").value = store.get("wb_base") || DEFAULT_BASE;
  $("fmtPdf").checked = store.get("wb_fmtpdf") !== "0";
  $("convPdf").checked = store.get("wb_convpdf") !== "0"; // on unless switched off
  $("subjPrefix").checked = true; // Auto is always the starting choice
  try { $("askSend").checked = Office.context.roamingSettings.get("wb_ask") === true; } catch { /* settings unavailable */ }
  loadPrefs();
  if (!$("key").value) $("settings").open = true;
  else syncRoamingApi();
  $("wbTests").hidden = $("wbFill").hidden = $("wbUnfill").hidden = !/\/dev\//.test(location.pathname); // the Wunderbuild tests and the dummy-file buttons are for the dev copy only
  applyMode();
  // The pane stays open while other items are selected, and the same pane can show a received email or an email
  // being written (e.g. an inline reply), so the mode is re-checked every time the item changes.
  Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, () => { applyMode(); if (sending) { pendingRefresh = true; return; } refreshForItem(false); });
  await refreshForItem(false);
  // Once the panel is up and quiet, the PDF tools are fetched in the background so saving does not wait for them.
  if ($("fmtPdf").checked) setTimeout(() => { (($("convPdf").checked) ? loadConvTools() : loadThreadTool()).catch(() => {}); }, 2500);
});
