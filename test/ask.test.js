// node --test test/
const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const ask = require("../ask.js");

const DOMAINS = ["mittalinvestments.com"];
const demo = () => JSON.parse(fs.readFileSync(path.join(__dirname, "demo-menu.json"), "utf8"));

test("a file is named after the lower-case email", () => {
  assert.equal(ask.fileName(" Nita@MittalInvestments.com "), "nita@mittalinvestments.com.json");
});

test("addresses are tried once each, blanks left out", () => {
  assert.deepEqual(ask.candidates(["A@x.com", "a@x.com", "", null, "nonsense", "b@x.com"]), ["a@x.com", "b@x.com"]);
});

test("a subject is the tag and the question, cut at a word like AUM's subject_for", () => {
  assert.equal(ask.subjectFor("[Tally]", "Fees last month?"), "[Tally] Fees last month");
  const long = ask.subjectFor("[Sample]", "A longer question, to show how a subject line is cut at a word when it runs on");
  assert.equal(long, "[Sample] A longer question, to show how a subject line is…");
  assert.ok(long.length <= ask.SUBJECT_MAX + 1);
});

test("the demo menu's subjects are the ones this code would make", () => {
  for (const skill of demo().skills) {
    for (const q of skill.questions) assert.equal(ask.subjectFor(skill.tag, q.text), q.subject);
  }
});

test("a sharing token is u! and base64url with no padding", () => {
  const token = ask.shareToken("https://x.sharepoint.com/sites/AUM-Users/Shared%20Documents/a@x.com.json");
  assert.match(token, /^u![A-Za-z0-9_-]+$/);
  const b64 = token.slice(2).replace(/-/g, "+").replace(/_/g, "/");
  assert.equal(Buffer.from(b64, "base64").toString(), "https://x.sharepoint.com/sites/AUM-Users/Shared%20Documents/a@x.com.json");
});

test("a published menu comes through with only the fields the pane uses", () => {
  const menu = ask.cleanMenu(demo(), DOMAINS);
  assert.equal(menu.mailbox, "aum@mittalinvestments.com");
  assert.deepEqual(menu.skills.map((s) => s.label), ["Sample", "Another"]);
  assert.deepEqual(Object.keys(menu.skills[0].questions[0]).sort(), ["body", "expect", "subject", "text"]);
});

test("a menu addressed to a mailbox on another domain is refused", () => {
  for (const mailbox of ["someone@example.com", "aum@mittalinvestments.com.example.com", "a@b@mittalinvestments.com, x@example.com", ""]) {
    assert.equal(ask.cleanMenu({ ...demo(), mailbox }, DOMAINS), null, mailbox);
  }
});

test("things that aren't a menu are refused", () => {
  assert.equal(ask.cleanMenu(null, DOMAINS), null);
  assert.equal(ask.cleanMenu({ ...demo(), version: 2 }, DOMAINS), null);
  assert.equal(ask.cleanMenu({ ...demo(), skills: "x" }, DOMAINS), null);
});

test("a skill without a proper tag is left out, and a subject without its tag is made again", () => {
  const raw = demo();
  raw.skills[1].tag = "Another";
  raw.skills[0].questions[0].subject = "[Other] something else";
  const menu = ask.cleanMenu(raw, DOMAINS);
  assert.deepEqual(menu.skills.map((s) => s.label), ["Sample"]);
  assert.equal(menu.skills[0].questions[0].subject, "[Sample] What happened last month");
});

test("a typed question gets the skill's tag and keeps its full words in the body", () => {
  const q = ask.ownQuestion({ tag: "[WCAL]" }, "  Where is everyone next week?  ");
  assert.equal(q.subject, "[WCAL] Where is everyone next week");
  assert.equal(q.body, "Where is everyone next week?");
});

test("the email body is escaped", () => {
  assert.equal(ask.escapeHtml(`<b>"a" & 'b'</b>`), "&lt;b&gt;&quot;a&quot; &amp; &#39;b&#39;&lt;/b&gt;");
});
