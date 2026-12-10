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

if (bad) { console.log(`${bad} failed`); process.exit(1); }
console.log("all passed");
