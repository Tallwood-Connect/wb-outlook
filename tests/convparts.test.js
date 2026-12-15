// offline test: conversation PDFs made of a cover and the messages, joined and numbered with pdf-lib (A5)
const fs = require("fs"), path = require("path"), vm = require("vm");
const root = path.join(__dirname, "..");
vm.runInThisContext(fs.readFileSync(path.join(root, "pdf-lib.min.js"), "utf8"));
vm.runInThisContext(fs.readFileSync(path.join(root, "thread.js"), "utf8"));
const T = globalThis.WBThread, L = globalThis.PDFLib;
let bad = 0;
const check = (ok, msg) => { console.log(`${ok ? "ok  " : "FAIL"} ${msg}`); if (!ok) bad++; };

const mk = (i, reply) => ({ id: "e" + i, at: new Date(Date.UTC(2026, 11, i, 2)).toISOString(), dir: "received", from: "P" + i, fromAddr: `p${i}@x.test`, to: "", cc: "",
  atts: [], html: `<p>email ${i}</p>`, hashes: [], pairs: [], quote: "", quoteCount: 0, quoteRatio: 0, convId: "", msgId: `<${i}@x>`, inReplyTo: reply ? `<${reply}@x>` : "", refs: reply ? [`<${reply}@x>`] : [] });
// stand-in for a page the Worker drew: a flipped drawing that is not wrapped in q/Q (as Chrome's are), then some text
async function rendered(pages, label) {
  const d = await L.PDFDocument.create(), f = await d.embedFont(L.StandardFonts.Helvetica);
  for (let i = 0; i < pages; i++) { const p = d.addPage([595.28, 841.89]); p.drawText(`${label} ${i + 1}`, { x: 50, y: 700, size: 12, font: f }); }
  return d.save();
}
const contents = (doc, page) => { const c = page.node.get(L.PDFName.of("Contents")); return c instanceof L.PDFArray ? c.asArray() : [c]; };
const text = (doc, ref) => { const s = doc.context.lookup(ref); return s instanceof L.PDFRawStream && !s.dict.get(L.PDFName.of("Filter")) ? new TextDecoder().decode(s.contents) : null; };

(async () => {
  // when can a new email go on top?
  let m2 = T.addEntry(T.addEntry(null, "Subj", mk(1)), "Subj", mk(2, 1));
  const old = Object.assign({}, m2, { entries: m2.entries.slice(), layout: 2, coverPages: 1, inc: 0 });
  const m3 = T.addEntry(Object.assign({}, m2, { entries: m2.entries.slice() }), "Subj", mk(3, 2));
  check(T.canAddOnTop(old, m3, "e3"), "the next reply at the end of a straight thread goes on top");
  const m3b = T.addEntry(Object.assign({}, m2, { entries: m2.entries.slice() }), "Subj", mk(3, 1));
  check(!T.canAddOnTop(old, m3b, "e3"), "a reply to an earlier email (a branch) is drawn in full");
  check(!T.canAddOnTop(Object.assign({}, old, { layout: undefined }), m3, "e3"), "a PDF in the older one-page layout is drawn in full");
  check(!T.canAddOnTop(Object.assign({}, old, { inc: 10 }), m3, "e3"), "after 10 additions in a row the PDF is drawn in full once");
  check(!T.canAddOnTop(old, m2, "e2"), "an email saved again is drawn in full");
  check(/Messages in this PDF/.test(T.coverHtml(m3, {})) && /3 messages/.test(T.coverHtml(m3, {})), "the cover lists the messages and the count");
  check(!/Email conversation/.test(T.entriesHtml(m3, {})) && /email 3/.test(T.entriesHtml(m3, {})), "the messages part has no header");
  // one request to the PDF service (Cloudflare's free plan draws one PDF every 10 seconds): cover, page break, messages
  const book = T.bookHtml(m3, {}), only = T.bookHtml(m3, {}, m3.entries.find((e) => e.id === "e3"));
  check(/Messages in this PDF/.test(book) && /break-after:page/.test(book) && /email 1/.test(book) && /email 3/.test(book), "one page for the service: cover, a page break, then every message");
  check(/3 messages/.test(only) && /email 3/.test(only) && !/email 1/.test(only), "adding on top: the cover (with the new count) and only the new email");
  let many = null; for (let i = 1; i <= 40; i++) many = T.addEntry(many, "Subj", mk(i, i - 1));
  const cover40 = T.coverHtml(many, {});
  check((cover40.match(/<tr>/g) || []).length === 30 && /and 10 earlier messages/.test(cover40) && /height:235mm;overflow:hidden/.test(cover40), "the cover lists at most 30 messages in a box shorter than a page, so it is always exactly page 1");

  // join, number, then reuse the result three more times
  let pdf = await T.joinAndNumber([{ bytes: await rendered(1, "cover") }, { bytes: await rendered(3, "body") }], L);
  for (let round = 0; round < 3; round++) pdf = await T.joinAndNumber([{ bytes: await rendered(1, "cover") }, { bytes: await rendered(1, "new") }, { bytes: pdf, skip: 1 }], L);
  const doc = await L.PDFDocument.load(pdf);
  check(doc.getPageCount() === 1 + 1 + 1 + 1 + 3, `pages add up after three additions (${doc.getPageCount()})`);
  let ok = true, sizes = new Set();
  for (const p of doc.getPages()) {
    const arr = contents(doc, p), t = arr.map((r) => text(doc, r));
    const opens = t.filter((x) => x === "q\n% wb-open\n").length, closes = t.filter((x) => x === "Q\n% wb-close\n").length;
    if (opens !== 1 || closes !== 1) ok = false;
    sizes.add(arr.length);
  }
  check(ok, "every page has its drawing wrapped exactly once, however often it was reused");
  check(sizes.size === 1, `old page numbers are replaced, not stacked (streams per page: ${[...sizes].join(", ")})`);

  // the record travels inside the PDF with its layout fields
  const meta = Object.assign({}, m3, { layout: 2, coverPages: 1, inc: 3 });
  const back = await T.unpackMeta(await T.packMeta(pdf, meta, L), L);
  check(back && back.layout === 2 && back.coverPages === 1 && back.inc === 3 && back.entries.length === 3, "the record keeps layout, cover pages and the count of additions");
  check((await T.pageCount(pdf, L)) === 7, "pageCount reads the number of pages");

  if (bad) { console.log(`${bad} failed`); process.exit(1); }
  console.log("all passed");
})();
