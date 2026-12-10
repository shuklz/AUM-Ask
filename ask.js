// Ask AUM: the parts with no Outlook and no sign-in in them, so they can be tested with Node.
// Kept in step with AUM's core/assistant/questionbank/store.py (subject_for, menu_for) and publish.py.
(function (root) {
  "use strict";

  var SUBJECT_MAX = 60; // store.SUBJECT_MAX
  var MAX_SKILLS = 60;
  var MAX_QUESTIONS = 200;
  var MAX_TEXT = 2000;

  function text(value, max) {
    return typeof value === "string" ? value.slice(0, max || MAX_TEXT).trim() : "";
  }

  /** `Nita@MittalInvestments.com` → `nita@mittalinvestments.com.json` (publish.file_name). */
  function fileName(email) {
    return String(email || "").trim().toLowerCase() + ".json";
  }

  /** The addresses to look a menu up by, in order, without repeats or blanks. */
  function candidates(emails) {
    var seen = {};
    var out = [];
    (emails || []).forEach(function (e) {
      var email = String(e || "").trim().toLowerCase();
      if (email.indexOf("@") > 0 && !seen[email]) {
        seen[email] = true;
        out.push(email);
      }
    });
    return out;
  }

  /** `[Tally] Bank balances as at …`: the tag, then the question cut at a word (store.subject_for). */
  function subjectFor(tag, question) {
    var lead = String(tag || "").trim() + " ";
    var room = SUBJECT_MAX - lead.length;
    var words = String(question || "").replace(/\s+/g, " ").trim().replace(/[ .?]+$/, "");
    if (words.length > room) {
      var cut = words.slice(0, room);
      var space = cut.lastIndexOf(" ");
      if (space > 0) cut = cut.slice(0, space);
      words = cut.replace(/[ ,;:]+$/, "") + "…";
    }
    return lead + words;
  }

  /** Graph's sharing token for a file's address: `u!` + base64url of the URL. */
  function shareToken(url) {
    var bytes = unescape(encodeURIComponent(url));
    var b64 = typeof btoa === "function" ? btoa(bytes) : Buffer.from(bytes, "binary").toString("base64");
    return "u!" + b64.replace(/=+$/, "").replace(/\//g, "_").replace(/\+/g, "-");
  }

  function onDomain(email, domains) {
    var at = email.lastIndexOf("@");
    if (at < 1 || /[\s<>,;"]/.test(email)) return false;
    var domain = email.slice(at + 1).toLowerCase();
    return (domains || []).some(function (d) {
      return String(d).toLowerCase() === domain;
    });
  }

  /**
   * A menu as AUM publishes it, checked before anything is shown or addressed: only the fields the
   * pane uses, as plain strings, and a mailbox on one of AUM's own domains. Returns null if it
   * isn't a menu.
   */
  function cleanMenu(raw, domains) {
    if (!raw || typeof raw !== "object" || raw.version !== 1 || !Array.isArray(raw.skills)) return null;
    var mailbox = text(raw.mailbox, 200).toLowerCase();
    if (!onDomain(mailbox, domains)) return null;
    var skills = [];
    raw.skills.slice(0, MAX_SKILLS).forEach(function (s) {
      if (!s || typeof s !== "object") return;
      var label = text(s.label, 60);
      var tag = text(s.tag, 60);
      if (!label || !/^\[[^\[\]]+\]$/.test(tag)) return;
      var questions = [];
      (Array.isArray(s.questions) ? s.questions : []).slice(0, MAX_QUESTIONS).forEach(function (q) {
        if (!q || typeof q !== "object") return;
        var words = text(q.text);
        if (!words) return;
        var subject = text(q.subject, 200);
        questions.push({
          text: words,
          expect: text(q.expect, 200),
          // a subject that doesn't carry this skill's tag is made again here
          subject: subject.indexOf(tag) === 0 ? subject : subjectFor(tag, words),
          body: text(q.body) || words,
        });
      });
      skills.push({ skill: text(s.skill, 60), label: label, tag: tag, about: text(s.about, 400), questions: questions });
    });
    return { name: text(raw.name, 120), email: text(raw.email, 200).toLowerCase(), mailbox: mailbox, skills: skills };
  }

  /** The email for a question the user typed themself. */
  function ownQuestion(skill, typed) {
    var words = String(typed || "").trim();
    return { text: words, expect: "", subject: subjectFor(skill.tag, words), body: words };
  }

  function escapeHtml(s) {
    return String(s).replace(/[&<>"']/g, function (c) {
      return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c];
    });
  }

  var api = {
    SUBJECT_MAX: SUBJECT_MAX,
    fileName: fileName,
    candidates: candidates,
    subjectFor: subjectFor,
    shareToken: shareToken,
    cleanMenu: cleanMenu,
    ownQuestion: ownQuestion,
    escapeHtml: escapeHtml,
  };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.AskAUM = api;
})(typeof self !== "undefined" ? self : this);
