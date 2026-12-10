// offline test: thread Message-IDs read from raw headers (shared thread jobs) and the recent-jobs list
const fs = require("fs"), path = require("path");
const src = fs.readFileSync(path.join(__dirname, "..", "taskpane.js"), "utf8");
let bad = 0;
const check = (ok, msg) => { console.log(`${ok ? "ok  " : "FAIL"} ${msg}`); if (!ok) bad++; };
function grab(re, what) { const m = re.exec(src); if (!m) { console.log(`FAIL could not find ${what} in taskpane.js`); process.exit(1); } return m[0]; }

const headerIds = new Function([
  grab(/^const parseMsgIds = .*$/m, "parseMsgIds"),
  grab(/^const headerIds = \(raw, name\) => \{[\s\S]*?\n\};\n/m, "headerIds"),
].join("\n") + "\nreturn headerIds;")();

const raw = "Subject: Re: Ready\r\nIn-Reply-To: <abc@mail.example>\r\nReferences: <one@mail.example>\r\n <two@mail.example>\r\n\t<abc@mail.example>\r\nX-Other: <not@this>\r\n";
check(JSON.stringify(headerIds(raw, "In-Reply-To")) === JSON.stringify(["<abc@mail.example>"]), "In-Reply-To is read");
check(JSON.stringify(headerIds(raw, "References")) === JSON.stringify(["<one@mail.example>", "<two@mail.example>", "<abc@mail.example>"]), "References folded over several lines are all read");
check(headerIds(raw, "References").every((x) => x !== "<not@this>"), "the next header is not read into References");
check(headerIds("", "References").length === 0 && headerIds("Subject: x", "In-Reply-To").length === 0, "missing headers give nothing");
check(headerIds("references: <low@case>", "References").length === 1, "header names are matched whatever their case");

// recent jobs: newest first, five at most, current details from the job list
const store = new Map();
const recent = new Function("store", [
  grab(/^const RECENT_KEY = .*$/m, "RECENT_KEY"),
  grab(/^function rememberRecentJob\(j\) \{[\s\S]*?\n\}\n/m, "rememberRecentJob"),
  grab(/^function recentJobs\(jobs\) \{[\s\S]*?\n\}\n/m, "recentJobs"),
].join("\n") + "\nreturn { rememberRecentJob, recentJobs };")({ get: (k) => (store.has(k) ? store.get(k) : null), set: (k, v) => store.set(k, v) });
for (const n of [1, 2, 3, 4, 5, 6]) recent.rememberRecentJob({ _id: "job" + n, name: "Job " + n });
recent.rememberRecentJob({ _id: "job3", name: "Job 3" });
const list = recent.recentJobs([]).map((j) => j._id);
check(JSON.stringify(list) === JSON.stringify(["job3", "job6", "job5", "job4", "job2"]), "newest first, no repeats, five at most");
const fresh = recent.recentJobs([{ _id: "job6", name: "Job 6 renamed" }, { _id: "job3", name: "Job 3" }]);
check(fresh.length === 2 && fresh.find((j) => j._id === "job6").name === "Job 6 renamed", "with a job list: only jobs still in it, with their current details");

if (bad) { console.log(`${bad} failed`); process.exit(1); }
console.log("all passed");
