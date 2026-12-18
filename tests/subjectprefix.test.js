// offline test: auto subject must not add the job details when the subject already has them (replies, forwards)
const fs = require("fs"), path = require("path");
const src = fs.readFileSync(path.join(__dirname, "..", "taskpane.js"), "utf8");
let bad = 0;
const check = (ok, msg) => { console.log(`${ok ? "ok  " : "FAIL"} ${msg}`); if (!ok) bad++; };

function grab(re, what) { const m = re.exec(src); if (!m) { console.log(`FAIL could not find ${what} in taskpane.js`); process.exit(1); } return m[0]; }
const parts = [
  grab(/^const norm = .*$/m, "norm"),
  grab(/^const subjectJobName = .*$/m, "subjectJobName"),
  grab(/^const BRACKET_LEAD = .*$/m, "BRACKET_LEAD"),
  grab(/^const LEAD_RE = .*$/m, "LEAD_RE"),
  grab(/^function hasJobPrefix\(subject, j\) \{[\s\S]*?\n\}\n/m, "hasJobPrefix"),
];
const has = new Function(parts.join("\n") + "\nreturn hasJobPrefix;")();

const zoller = { name: "Zoller - D", jobNumber: "J-01025", address: "" };
const hann = { name: "Hann", jobNumber: "J-01041", address: "12 Example Street, Busselton" };

check(has("Fw: [Zoller - 162 Geographe Bay Road] Ready for CDC Approval", zoller), "forward with [Name - Address] already on a job named \"Zoller - D\": not doubled");
check(has("Re: [Zoller] Ready for CDC Approval", zoller), "reply with [Zoller] on the job \"Zoller - D\": not doubled");
check(has("[Zoller - D] Ready", zoller), "a bracket with the full job name still counts");
check(has("[J-01025 - Zoller] Ready", zoller), "a bracket with the job number still counts");
check(has("J-01025 Zoller - Ready", zoller), "job number in front still counts");
check(!has("Fw: [Smith - 5 Other Road] Ready", zoller), "another job's bracket does not count");
check(!has("Fw: Ready for CDC Approval", zoller), "no bracket: details are added");
check(!has("[J-01041 - Hann] Ready", zoller), "another job number does not count");
check(has("[Hann - 12 Example Street] Ready", hann), "a plain job name works as before");
check(!has("[Hannah Smith] Ready", { name: "Zoller - D", jobNumber: "J-01025", address: "" }), "an unrelated bracket does not count");

// The whole subject block (lines from "let appliedPrefix" to the end of applySubjectPrefix), run against a stand-in Outlook draft.
const block = grab(/^let appliedPrefix = [\s\S]*?^async function applySubjectPrefix\(remove, force\) \{[\s\S]*?\n\}\n/m, "subject block");
const extra = [grab(/^const norm = .*$/m, "norm"), grab(/^const fullJobNo = .*$/m, "fullJobNo"), grab(/^const asyncVal = .*$/m, "asyncVal")].join("\n");
function draft(subject, opts) {
  const store = { wb_sj_num: opts.num ? "1" : "0", wb_sj_name: "1", wb_sj_addr: opts.addr ? "1" : "0" };
  const els = { subjNote: { textContent: "" }, subjPrefix: { checked: true }, name: { value: "" } };
  const item = { subject: { getAsync: (cb) => cb({ status: "ok", value: item.s }), setAsync: (v, cb) => { item.s = v; cb({ status: "ok" }); } }, s: subject };
  const env = { store: { get: (k) => (k in store ? store[k] : null) }, $: (id) => els[id], isCompose: () => true, cur: { subject }, job: opts.job,
    Office: { AsyncResultStatus: { Succeeded: "ok" }, context: { mailbox: { item } } }, nameEdited: true, suggestName: () => "", refreshSend: () => {} };
  const run = new Function(...Object.keys(env), extra + "\n" + block + "\nreturn { applySubjectPrefix, setStore: (k, v) => {} };");
  return { api: run(...Object.values(env)), item, store };
}

(async () => {
  const zollerAddr = { name: "Zoller - D", jobNumber: "J-01025", address: "162 Geographe Bay Road" };
  // opening a forward: the details it carries are rewritten to match the switches (name + address on)
  let d = draft("Fw: [Zoller] Ready for CDC Approval", { job: zollerAddr, addr: true });
  await d.api.applySubjectPrefix();
  check(d.item.s === "Fw: [Zoller - #162 Geographe Bay Road]  Ready for CDC Approval", "a forward's details are rewritten to match the switches when it opens");
  await d.api.applySubjectPrefix();
  check(d.item.s === "Fw: [Zoller - #162 Geographe Bay Road]  Ready for CDC Approval", "running again changes nothing (never doubled)");
  // switches say name only: the address that came with the reply is taken out to match
  d = draft("Re: [Zoller - 162 Geographe Bay Road] Ready", { job: zollerAddr, addr: false });
  await d.api.applySubjectPrefix();
  check(d.item.s === "Re: [Zoller]  Ready", "a reply's details follow the switches (address off: taken out)");
  // a subject already doubled by the old add-in is repaired
  d = draft("Fw: [Zoller] [Zoller - 162 Geographe Bay Road] Ready for CDC Approval", { job: zollerAddr, addr: true });
  await d.api.applySubjectPrefix();
  check(d.item.s === "Fw: [Zoller - #162 Geographe Bay Road]  Ready for CDC Approval", "an already doubled subject ends with one copy");
  // a reply to a reply with old and new layouts
  d = draft("RE: Fw: J-01025 Zoller - [J-01025 - Zoller] Ready", { job: zollerAddr, addr: false, num: true });
  await d.api.applySubjectPrefix();
  check(d.item.s === "RE: Fw: [J-01025 - Zoller]  Ready", "old and new layouts together end with one copy");
  // an unrelated bracket (not a job) is kept
  d = draft("Fw: [External] Ready", { job: zollerAddr, addr: false });
  await d.api.applySubjectPrefix();
  check(d.item.s === "Fw: [Zoller]  [External] Ready", "a bracket that is not job details is kept");
  // the new layout (18 Dec 2026): "#" before the house number, two spaces after the bracket; a subject already in it is left alone
  d = draft("Re: [Zoller - #162 Geographe Bay Road]  Ready", { job: zollerAddr, addr: true });
  await d.api.applySubjectPrefix();
  check(d.item.s === "Re: [Zoller - #162 Geographe Bay Road]  Ready", "a subject already in the new layout is not changed");
  d = draft("Ready", { job: { name: "Soulos - D", jobNumber: "J-01042", address: "Lot 100 Austral Parade" }, addr: true });
  await d.api.applySubjectPrefix();
  check(d.item.s === "[Soulos - Lot 100 Austral Parade]  Ready", "an address that starts with a word gets no \"#\"");
  d = draft("Ready", { job: { name: "Hann", jobNumber: "J-01041", address: "3/12 Example Street" }, addr: true });
  await d.api.applySubjectPrefix();
  check(d.item.s === "[Hann - #3/12 Example Street]  Ready", "a unit number gets the \"#\" in front");
  // turning the Address switch on (force) on a draft the add-in already set
  d = draft("Fw: [Zoller] Ready for CDC Approval", { job: zollerAddr, addr: false });
  await d.api.applySubjectPrefix();
  d.store.wb_sj_addr = "1";
  await d.api.applySubjectPrefix(false, true);
  check(d.item.s === "Fw: [Zoller - #162 Geographe Bay Road]  Ready for CDC Approval", "turning Address on rewrites the details with the address");
  // turning on the job number too
  d = draft("Re: [Zoller - 162 Geographe Bay Road] Ready", { job: zollerAddr, addr: true, num: true });
  await d.api.applySubjectPrefix(false, true);
  check(d.item.s === "Re: [J-01025 - Zoller - #162 Geographe Bay Road]  Ready", "turning Job number on adds it to a reply's details, once");
  // a forward carrying ANOTHER job's details is still replaced by this job's, not doubled
  d = draft("Fw: [J-00999 - Smith] Hello", { job: zollerAddr, addr: false });
  await d.api.applySubjectPrefix();
  check(d.item.s === "Fw: [Zoller]  Hello", "another job's details are replaced, not doubled");

  if (bad) { console.log(`${bad} failed`); process.exit(1); }
  console.log("all passed");
})();
