/* Two automatic handlers (no button press needed):
   1. OnMessageSend (Outlook "Smart Alerts"): if the person has switched on "Ask me to save sent emails", it
      offers to save the email to Wunderbuild first, but only when the email looks like it belongs to a job
      (see wbJobSignal). Safety rule: anything unexpected lets the email send. This must never trap an email.
   2. OnNewMessageCompose: when Archicad's "Publish to Wunderbuild" opens a new email whose subject ends in
      "#wb-<code>", it fills that email in (recipients, subject, message above the Outlook signature, the
      published files attached from Wunderbuild). Every other new email is left untouched.
   Messages starting with [WB] go to the browser console, to help find problems. */
const WB_LE_VERSION = "1.32";
// Every line goes to the console and also to a short trail in browser storage ("wb_le_log", last 40 lines) that the task pane's
// Troubleshooter shows. It holds no subjects, addresses or keys. Where this script has no browser storage (classic Outlook) only the console is used.
const wbLog = (m) => {
  try { console.log(`[WB ${WB_LE_VERSION}] ${m}`); } catch (e) { /* no console */ }
  try {
    const a = JSON.parse(localStorage.getItem("wb_le_log") || "[]");
    a.push({ t: Date.now(), m: `${WB_LE_VERSION} ${String(m).slice(0, 140)}` });
    localStorage.setItem("wb_le_log", JSON.stringify(a.slice(-40)));
  } catch (e) { /* no storage here */ }
};
wbLog("send-time script loaded");
try { window.addEventListener("error", (e) => wbLog(`script error: ${e && e.message}`)); } catch (e) { /* not a browser page */ }

function onMessageSendHandler(event) {
  wbLog("handler started");
  let finished = false;
  const done = (opts, why) => {
    if (finished) return;
    finished = true;
    wbLog(`completing: ${opts.allowEvent ? "allow send" : "ask to save"} (${why})`);
    try { event.completed(opts); } catch (e) { wbLog(`event.completed failed: ${e && e.message}`); }
  };
  try {
    const rs = Office.context.roamingSettings;
    if (!rs || rs.get("wb_ask") !== true) return done({ allowEvent: true }, "setting is off");
    const item = Office.context.mailbox.item;
    if (!item || typeof item.loadCustomPropertiesAsync !== "function") return done({ allowEvent: true }, "no draft properties");
    setTimeout(() => done({ allowEvent: true }, "timed out waiting for Outlook"), 8000); // never hold up sending
    item.loadCustomPropertiesAsync((r) => {
      try {
        if (r.status !== Office.AsyncResultStatus.Succeeded) return done({ allowEvent: true }, "could not read draft properties");
        if (r.value.get("wbSaved") === true) return done({ allowEvent: true }, "already saved");
        const block = (why) => done({
          allowEvent: false,
          errorMessage: "Would you like to save this email to Wunderbuild?",
          cancelLabel: "Send to Wunderbuild",
          commandId: "wbComposeButton",
        }, `not saved yet (${why})`);
        // Ask only when the email looks like it belongs to a job. Any doubt (subject unreadable, no job list) asks, as before.
        let convId = ""; try { convId = String(item.conversationId || ""); } catch (e) { convId = ""; }
        const decide = (subject) => {
          let v; try { v = wbJobSignal(subject, convId); } catch (e) { v = { ask: true, why: `check failed: ${e && e.message}` }; }
          return v.ask ? block(v.why) : done({ allowEvent: true }, `no job signal (${v.why})`);
        };
        try {
          if (!item.subject || typeof item.subject.getAsync !== "function") return decide(null);
          item.subject.getAsync((sr) => decide(sr.status === Office.AsyncResultStatus.Succeeded ? sr.value : null));
        } catch (e) { decide(null); }
      } catch (e) { done({ allowEvent: true }, `error: ${e && e.message}`); }
    });
  } catch (e) { done({ allowEvent: true }, `error: ${e && e.message}`); }
}

/* ---------- does this email look like it belongs to a job? ---------- */
// Everything here reads only what this computer already holds (the task pane's saved job list and conversation
// records), so it is instant and never calls Wunderbuild. Mirrors the rules in taskpane.js (norm, "- D" suffix).
const WB_CONV_MAX_AGE = 90 * 864e5;
const wbNorm = (s) => (s || "").toLowerCase().normalize("NFKD").replace(/[\u0300-\u036f]/g, "").replace(/&/g, " and ").replace(/[^a-z0-9]+/g, " ").trim();
function wbReadJson(k) { try { return JSON.parse(localStorage.getItem(k) || "null"); } catch (e) { return null; } }
function wbJobSignal(subject, convId) {
  // 1. a conversation this computer has already saved (the email replied to, or a reply to it)
  if (convId) {
    for (const k of ["wb_conv_" + convId, "wb_conv_reply_" + convId]) {
      const r = wbReadJson(k);
      if (r && (!r.at || Date.now() - r.at < WB_CONV_MAX_AGE)) return { ask: true, why: "thread saved before" };
    }
  }
  if (subject == null) return { ask: true, why: "subject not readable" };
  const raw = String(subject);
  // 2. "J-" followed by a number
  if (/(^|[^A-Za-z])J-\s?\d/i.test(raw)) return { ask: true, why: "job reference J-" };
  // 3. the saved job list. Stricter than before so ordinary emails are not interrupted:
  //    - a bare 4 or 5 digit number counts only next to "job", "project", "#J" or "No."/"#"
  //    - a name of two or more words counts on its own
  //    - a one-word name counts only with a second clue: its own job number, or the word job/project/site
  const c = wbReadJson("wb_jobs_v2");
  const jobs = c && Array.isArray(c.jobs) ? c.jobs : null;
  if (!jobs || !jobs.length) return { ask: true, why: "no saved job list" };
  const padded = " " + wbNorm(raw) + " ";
  const hasWord = /(^|[^a-z])(job|project|site)([^a-z]|$)/i.test(raw);
  for (const j of jobs) {
    const n = String(j.jobNumber == null ? "" : j.jobNumber).replace(/\D/g, "").replace(/^0+(?=\d)/, "");
    const numHit = n.length >= 4 && n.length <= 5 && new RegExp(`(^|[^0-9])0*${n}(?![0-9])`).test(raw);
    if (numHit && (hasWord || /#\s?j?\s?0*\d/i.test(raw) || /\bno\.?\s*0*\d/i.test(raw))) return { ask: true, why: "job number " + n };
    const name = wbNorm(String(j.name || "").replace(/\s*[-\u2013]\s*D\s*$/i, ""));
    if (name.length >= 3 && padded.includes(" " + name + " ")) {
      if (name.includes(" ")) return { ask: true, why: "job name " + name };
      if (numHit || hasWord) return { ask: true, why: "job name " + name + " with a second clue" };
    }
  }
  return { ask: false, why: "no match" };
}

/* ---------- 2. Fill in an email prepared by Publish to Wunderbuild ---------- */
const WB_MAIL_TAG = /\s*#wb-([A-Za-z0-9]{6,16})\s*$/;
const WB_SUBJECT_TRIES = 10, WB_SUBJECT_STEP = 300; // empty subject at event time: look again every 0.3 s, up to 3 s
const WB_MAX_ATTACH = 20 * 1024 * 1024; // same limit as the task pane
// The API settings saved by the task pane (this page shares its storage; roaming settings are the fallback).
function wbSetting(k) {
  try { const v = localStorage.getItem(k); if (v) return v; } catch (e) { /* no storage here */ }
  try { return Office.context.roamingSettings.get(k) || ""; } catch (e) { return ""; }
}
function wbCall(fn) {
  return new Promise((resolve, reject) => fn((r) => (r.status === Office.AsyncResultStatus.Succeeded
    ? resolve(r.value) : reject(new Error((r.error && r.error.message) || "Outlook refused")))));
}
function wbB64(bytes) {
  let s = "";
  for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
  return btoa(s);
}
function wbNote(item, text, isError) {
  try {
    item.notificationMessages.replaceAsync("wbPublish", {
      type: isError ? Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage
        : Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
      message: String(text).slice(0, 150), icon: "Icon.16", persistent: !isError,
    }, () => {});
  } catch (e) { /* notifications unavailable */ }
}
const wbSleep = (ms) => new Promise((r) => setTimeout(r, ms));
// Outlook adds the user's signature to a new email itself. Wait for it (up to 4 s) so the message can go above it.
async function wbWaitForSignature(item) {
  let auto = true;
  try { auto = await wbCall((cb) => item.isClientSignatureEnabledAsync(cb)); } catch (e) { /* older Outlook: assume yes */ }
  if (!auto) return;
  for (let i = 0; i < 16; i++) {
    try {
      const text = await wbCall((cb) => item.body.getAsync(Office.CoercionType.Text, cb));
      if (String(text || "").trim()) return;
    } catch (e) { return; }
    await wbSleep(250);
  }
}
// A storage site that refused the browser is not tried directly again for a week (the same note the task pane keeps, "wb_workerhosts").
function wbDirectRefused(host) { try { const m = JSON.parse(localStorage.getItem("wb_workerhosts") || "{}"); return !!m[host] && Date.now() - m[host] < 7 * 864e5; } catch (e) { return false; } }
function wbMarkRefused(host) { try { const m = JSON.parse(localStorage.getItem("wb_workerhosts") || "{}"); m[host] = Date.now(); localStorage.setItem("wb_workerhosts", JSON.stringify(m)); } catch (e) { /* no storage here */ } }
async function wbFetchBytes(root, key, url) {
  let res, host = "";
  try { host = new URL(url).host; } catch (e) { host = ""; }
  if (host && !wbDirectRefused(host)) { try { res = await fetch(url); } catch (e) { wbMarkRefused(host); } }
  if (!res) res = await fetch(root + "/download", { headers: { "x-api-key": key, "x-download-url": url } });
  if (!res.ok) throw new Error(`download failed (${res.status})`);
  return new Uint8Array(await res.arrayBuffer());
}
// New Outlook does not show the info bar on these drafts, so a failure is also written as one line at the top of the email itself.
async function wbBodyNote(item, text) {
  const safe = String(text).replace(/[<>&]/g, (c) => ({ "<": "&lt;", ">": "&gt;", "&": "&amp;" }[c])).slice(0, 300);
  try {
    await wbCall((cb) => item.body.prependAsync(`<p style="color:#a00;font:12px Arial,Helvetica,sans-serif;border:1px solid #a00;padding:4px 6px">${safe} (Delete this line before sending.)</p>`, { coercionType: Office.CoercionType.Html }, cb));
  } catch (e) { wbLog(`could not add the note to the email: ${e && e.message}`); }
}

function onNewMessageComposeHandler(event) {
  wbLog("new-email event received");
  let finished = false;
  const done = (why) => {
    if (finished) return;
    finished = true;
    wbLog(`new email: ${why}`);
    try { event.completed(); } catch (e) { wbLog(`event.completed failed: ${e && e.message}`); }
  };
  setTimeout(() => done("stopped waiting"), 170000);
  const item = Office.context.mailbox.item;
  (async () => {
    let subject = await wbCall((cb) => item.subject.getAsync(cb));
    let tag = WB_MAIL_TAG.exec(subject || "");
    if (!tag && !String(subject || "").trim()) {
      // A mailto: link can fill in the subject a moment after Outlook raises this event. Look again for up to 3 s, but only while the
      // subject is still empty (any other text means this is not one of ours). This runs in the background; it never holds up typing or Send.
      const t0 = Date.now();
      for (let i = 0; i < WB_SUBJECT_TRIES && !tag; i++) {
        await wbSleep(WB_SUBJECT_STEP);
        try { subject = await wbCall((cb) => item.subject.getAsync(cb)); } catch (e) { break; }
        tag = WB_MAIL_TAG.exec(subject || "");
        if (String(subject || "").trim()) break;
      }
      wbLog(tag ? `subject arrived after ${Date.now() - t0} ms` : `subject ${String(subject || "").trim() ? "has no tag" : "still empty"} after ${Date.now() - t0} ms`);
    }
    if (!tag) return done("not from Publish to Wunderbuild");          // every other new email: untouched
    const base = (wbSetting("wb_base") || "").trim().replace(/\/+$/, "");
    const key = (wbSetting("wb_key") || "").trim();
    if (!base || !key) {
      wbNote(item, "Publish to Wunderbuild: open the Wunderbuild add-in once so it can fill in these emails.", true);
      await wbBodyNote(item, "Publish to Wunderbuild could not fill in this email: open the Send to Wunderbuild add-in once in this Outlook, then publish again.");
      return done("no API settings");
    }
    const root = base.replace(/\/api$/, "");
    wbLog(`collecting ${tag[1]} from ${root.replace(/^https?:\/\//, "").split("/")[0]} with a ${key.indexOf("wbt_") === 0 ? "person" : "shared"} token`);
    const res = await fetch(`${root}/mail/${tag[1]}`, { headers: { "x-api-key": key } });
    wbLog(`collect answered ${res.status}`);
    if (!res.ok) throw new Error(`couldn't collect the email (${res.status})`);
    const mail = await res.json();
    wbNote(item, "Publish to Wunderbuild is filling in this email…", false);
    await wbCall((cb) => item.subject.setAsync(mail.subject || subject.replace(WB_MAIL_TAG, ""), cb));
    if (Array.isArray(mail.to) && mail.to.length) await wbCall((cb) => item.to.setAsync(mail.to, cb));
    await wbWaitForSignature(item);
    await wbCall((cb) => item.body.prependAsync(mail.html || "", { coercionType: Office.CoercionType.Html }, cb));
    // The files are fetched three at a time, then attached one by one in their own order (Outlook is asked one thing at a time).
    const files = Array.isArray(mail.files) ? mail.files : [];
    const got = new Array(files.length);
    let next = 0;
    const worker = async () => {
      while (next < files.length) {
        const i = next++, f = files[i];
        try {
          const info = await (await fetch(`${base}/documents/job/${f.job}/${f.doc}/download-url`,
            { headers: { "x-api-key": key, "Content-Type": "application/json" } })).json();
          const bytes = await wbFetchBytes(root, key, info.url);
          if (bytes.length > WB_MAX_ATTACH) throw new Error("too large to attach");
          got[i] = { name: f.name || info.name, b64: wbB64(bytes) };
        } catch (e) { got[i] = { name: f.name, err: e.message }; }
      }
    };
    const t0 = Date.now();
    await Promise.all(Array.from({ length: Math.min(3, files.length) }, worker));
    const failed = [];
    for (const g of got) {
      if (g.err) { failed.push(`${g.name}: ${g.err}`); continue; }
      try { await wbCall((cb) => item.addFileAttachmentFromBase64Async(g.b64, g.name, { isInline: false }, cb)); }
      catch (e) { failed.push(`${g.name}: ${e.message}`); }
    }
    if (files.length) wbLog(`${files.length - failed.length} of ${files.length} file(s) attached in ${Date.now() - t0} ms`);
    wbNote(item, failed.length ? `Not attached: ${failed.join("; ")}` :
      "Prepared by Publish to Wunderbuild. Check it, then Send.", failed.length > 0);
    if (failed.length) await wbBodyNote(item, `Publish to Wunderbuild could not attach: ${failed.join("; ")}.`);
    done(failed.length ? "filled in, some files not attached" : "filled in");
  })().catch(async (e) => {
    wbNote(item, `Publish to Wunderbuild couldn't fill in this email: ${e && e.message}`, true);
    await wbBodyNote(item, `Publish to Wunderbuild could not fill in this email (${e && e.message}). Archicad opens its own copy if the add-in did not collect it; otherwise publish again.`);
    done(`error: ${e && e.message}`);
  });
}

try {
  Office.actions.associate("onNewMessageComposeHandler", onNewMessageComposeHandler);
  wbLog("new-email handler registered");
} catch (e) { wbLog(`could not register new-email handler: ${e && e.message}`); }
try {
  Office.actions.associate("onMessageSendHandler", onMessageSendHandler); // must happen as soon as the script loads
  wbLog("handler registered");
} catch (e) { wbLog(`could not register handler: ${e && e.message}`); }
try { Office.onReady(() => wbLog("Office is ready")); } catch (e) { /* logging only; not needed for sending */ }
