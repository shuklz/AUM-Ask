// Ask AUM: the pane. Signs in as the person using Outlook, reads that person's own menu file from the
// AUM-Users SharePoint site, shows their skills and questions, and opens the email ready to send.
// Nothing here knows a name, a skill or a question: it all comes from the user's file.
(function () {
  "use strict";

  var cfg = window.ASK_AUM_CONFIG;
  var ask = window.AskAUM;
  var GRAPH = "https://graph.microsoft.com/v1.0";
  var NOT_YOURS = "not-yours"; // no file for this person (or not theirs to read)

  var inOutlook = false;
  var pca = null; // MSAL, nested in Outlook
  var dialogToken = null; // {value, until} from the fallback sign-in
  var menu = null;
  var chosen = 0;

  function $(id) {
    return document.getElementById(id);
  }

  // ---- what is on show -------------------------------------------------------------------------------

  var STATES = ["loading", "signin", "empty", "error", "outside", "menu"];

  function show(state) {
    STATES.forEach(function (s) {
      $("state-" + s).hidden = s !== state;
    });
  }

  function notice(words) {
    var el = $("notice");
    el.textContent = words || "";
    el.hidden = !words;
  }

  function drawMenu() {
    $("who").textContent = [menu.name, menu.email].filter(Boolean).join(" · ");
    if (!menu.skills.length) {
      show("empty");
      return;
    }
    if (chosen >= menu.skills.length) chosen = 0;
    var pills = $("pills");
    pills.textContent = "";
    menu.skills.forEach(function (skill, i) {
      var b = document.createElement("button");
      b.type = "button";
      b.className = "pill";
      b.textContent = skill.label;
      b.setAttribute("aria-pressed", String(i === chosen));
      b.addEventListener("click", function () {
        chosen = i;
        remember("skill", skill.skill);
        notice("");
        drawMenu();
      });
      pills.appendChild(b);
    });

    var skill = menu.skills[chosen];
    $("about").textContent = skill.about;
    $("about").hidden = !skill.about;
    var list = $("questions");
    list.textContent = "";
    skill.questions.forEach(function (q) {
      var li = document.createElement("li");
      var b = document.createElement("button");
      b.type = "button";
      b.className = "question";
      b.appendChild(document.createTextNode(q.text));
      if (q.expect) {
        var hint = document.createElement("span");
        hint.className = "hint";
        hint.textContent = "You'll get: " + q.expect;
        b.appendChild(hint);
      }
      b.addEventListener("click", function () {
        compose(q);
      });
      li.appendChild(b);
      list.appendChild(li);
    });
    if (!skill.questions.length) {
      var none = document.createElement("li");
      none.className = "none";
      none.textContent = "No suggested questions yet: type your own below.";
      list.appendChild(none);
    }
    $("own-text").placeholder = "A question for " + skill.label;
    show("menu");
  }

  // ---- small per-browser memory (which pill was open, the last menu) -----------------------------------

  function remember(key, value) {
    try {
      localStorage.setItem("askaum." + key, value);
    } catch (e) {
      /* private window: nothing kept */
    }
  }

  function recall(key) {
    try {
      return localStorage.getItem("askaum." + key);
    } catch (e) {
      return null;
    }
  }

  function forget(key) {
    try {
      localStorage.removeItem("askaum." + key);
    } catch (e) {
      /* nothing kept */
    }
  }

  function take(raw) {
    var clean = ask.cleanMenu(raw, cfg.mailboxDomains);
    if (!clean) return false;
    menu = clean;
    var last = recall("skill");
    menu.skills.forEach(function (s, i) {
      if (s.skill === last) chosen = i;
    });
    drawMenu();
    return true;
  }

  // ---- sign-in -----------------------------------------------------------------------------------------

  function nested() {
    try {
      return Office.context.requirements.isSetSupported("NestedAppAuth", "1.1");
    } catch (e) {
      return false;
    }
  }

  function interactionNeeded(error) {
    return (
      (window.msal && error instanceof msal.InteractionRequiredAuthError) ||
      /interaction_required|login_required|consent_required|no_account/i.test(String(error && (error.errorCode || error.message)))
    );
  }

  /** A Graph token for the signed-in person. `interactive` only after they pressed a button. */
  async function token(interactive) {
    var request = { scopes: cfg.scopes };
    if (nested()) {
      if (!pca) {
        pca = await msal.createNestablePublicClientApplication({
          auth: { clientId: cfg.clientId, authority: "https://login.microsoftonline.com/" + cfg.tenantId },
          cache: { cacheLocation: "localStorage" },
        });
      }
      try {
        return (await pca.acquireTokenSilent(request)).accessToken;
      } catch (error) {
        if (!interactionNeeded(error)) throw error;
        if (!interactive) throw new SignInNeeded();
        return (await pca.acquireTokenPopup(request)).accessToken;
      }
    }
    // An older Outlook: sign in once in an Office dialog (auth.html), token kept for this pane only.
    if (dialogToken && dialogToken.until > Date.now() + 60000) return dialogToken.value;
    if (!interactive) throw new SignInNeeded();
    dialogToken = await signInByDialog();
    return dialogToken.value;
  }

  function SignInNeeded() {
    this.name = "SignInNeeded";
  }

  function signInByDialog() {
    return new Promise(function (resolve, reject) {
      var page = new URL(cfg.fallbackPage, window.location.href).href;
      Office.context.ui.displayDialogAsync(page, { height: 60, width: 30 }, function (opened) {
        if (opened.status !== Office.AsyncResultStatus.Succeeded) {
          reject(new Error("dialog: " + opened.error.message));
          return;
        }
        var dialog = opened.value;
        dialog.addEventHandler(Office.EventType.DialogMessageReceived, function (arg) {
          dialog.close();
          try {
            var said = JSON.parse(arg.message);
            if (said.token) resolve({ value: said.token, until: said.until || Date.now() + 30 * 60000 });
            else reject(new Error("sign-in: " + (said.error || "failed")));
          } catch (e) {
            reject(e);
          }
        });
        dialog.addEventHandler(Office.EventType.DialogEventReceived, function () {
          reject(new Error("sign-in closed"));
        });
      });
    });
  }

  // ---- the user's file ---------------------------------------------------------------------------------

  async function item(tok, path) {
    // No $select: SharePoint leaves the download address out of a reply that selects fields.
    var reply = await fetch(GRAPH + path, { headers: { Authorization: "Bearer " + tok } });
    if (reply.status === 404 || reply.status === 403) return null;
    if (!reply.ok) throw new Error("Graph " + reply.status);
    return reply.json();
  }

  /** The menu file for one address: by its place in the library, then by its sharing address. */
  async function fileFor(tok, email) {
    var name = ask.fileName(email);
    var found = await item(tok, "/drives/" + cfg.driveId + "/root:/" + encodeURIComponent(name) + ":");
    if (!found) {
      var url = cfg.libraryUrl + "/" + encodeURIComponent(name);
      found = await item(tok, "/shares/" + ask.shareToken(url) + "/driveItem");
    }
    if (!found) return null;
    var link = found["@microsoft.graph.downloadUrl"] || found["@content.downloadUrl"];
    var reply;
    if (link) {
      // The download address is already signed: no Authorization header (and none is allowed across sites).
      reply = await fetch(link);
    } else {
      if (!found.id) throw new Error("no download address");
      var drive = (found.parentReference && found.parentReference.driveId) || cfg.driveId;
      reply = await fetch(GRAPH + "/drives/" + drive + "/items/" + found.id + "/content", {
        headers: { Authorization: "Bearer " + tok },
      });
    }
    if (!reply.ok) throw new Error("download " + reply.status);
    return reply.json();
  }

  function addresses() {
    var list = [];
    try {
      list.push(Office.context.mailbox.userProfile.emailAddress);
    } catch (e) {
      /* not in a mailbox */
    }
    if (pca) {
      (pca.getAllAccounts() || []).forEach(function (a) {
        list.push(a.username);
      });
    }
    return ask.candidates(list);
  }

  async function load(interactive) {
    notice("");
    var mine = addresses()[0] || "";
    var kept = null;
    try {
      kept = JSON.parse(recall("menu") || "null");
    } catch (e) {
      kept = null;
    }
    // The last menu for this same person shows at once; the file is still read again behind it.
    var showing = !!(kept && mine && kept.email === mine && take(kept));
    if (!showing) show("loading");

    var step = "sign-in" + (nested() ? " (nested)" : " (dialog)");
    try {
      var tok = await token(interactive);
      step = "reading the file";
      var raw = null;
      var emails = addresses();
      for (var i = 0; i < emails.length && !raw; i++) raw = await fileFor(tok, emails[i]);
      if (!raw) throw new Error(NOT_YOURS);
      step = "checking the menu";
      if (!take(raw)) throw new Error("not a menu");
      remember("menu", JSON.stringify(raw));
    } catch (error) {
      if (error instanceof SignInNeeded) {
        show("signin");
      } else if (error && error.message === NOT_YOURS) {
        forget("menu");
        menu = null;
        $("who").textContent = mine;
        show("empty");
      } else {
        console.error("Ask AUM:", error);
        // The reason stays folded away under "Details": a step and an error code, never a token.
        $("why").textContent = (step + ": " + String((error && (error.errorCode || error.message)) || error)).slice(0, 400);
        if (!showing) show("error");
      }
    }
  }

  // ---- the email -----------------------------------------------------------------------------------------

  function setAsync(target, value, options) {
    return new Promise(function (resolve, reject) {
      var done = function (result) {
        if (result.status === Office.AsyncResultStatus.Succeeded) resolve();
        else reject(new Error(result.error && result.error.message));
      };
      if (options) target.setAsync(value, options, done);
      else target.setAsync(value, done);
    });
  }

  function getAsync(target) {
    return new Promise(function (resolve) {
      target.getAsync(function (result) {
        resolve(result.status === Office.AsyncResultStatus.Succeeded ? result.value : null);
      });
    });
  }

  async function compose(q) {
    notice("");
    if (!inOutlook) {
      preview(q);
      return;
    }
    var form = {
      toRecipients: [menu.mailbox],
      subject: q.subject,
      htmlBody: "<p>" + ask.escapeHtml(q.body).replace(/\n/g, "<br>") + "</p>",
    };
    try {
      var open = Office.context.mailbox.item;
      var drafting = !!(open && open.subject && typeof open.subject.setAsync === "function");
      if (drafting) {
        // Opened from a draft: fill it only while it is still blank, never over what someone wrote.
        var subject = await getAsync(open.subject);
        if (subject === "") {
          await setAsync(open.to, [menu.mailbox]);
          await setAsync(open.subject, q.subject);
          await setAsync(open.body, q.body, { coercionType: Office.CoercionType.Text });
          notice("Your question is in this email. Check it and press Send.");
          return;
        }
      }
      Office.context.mailbox.displayNewMessageForm(form);
      notice("A new email has opened with your question. Check it and press Send.");
    } catch (error) {
      console.error("Ask AUM:", error);
      notice("Couldn't open the email. Start a new email, open Ask AUM there and pick the question again.");
    }
  }

  function preview(q) {
    $("preview-to").textContent = menu.mailbox;
    $("preview-subject").textContent = q.subject;
    $("preview-body").textContent = q.body;
    $("preview").hidden = false;
    $("preview").scrollIntoView({ block: "nearest" });
  }

  // ---- start -----------------------------------------------------------------------------------------------

  function wire() {
    $("signin").addEventListener("click", function () {
      load(true);
    });
    $("retry").addEventListener("click", function () {
      load(false);
    });
    var box = $("own-text");
    box.addEventListener("input", function () {
      $("own-compose").disabled = !box.value.trim();
    });
    $("own").addEventListener("submit", function (event) {
      event.preventDefault();
      if (!menu || !box.value.trim()) return;
      compose(ask.ownQuestion(menu.skills[chosen], box.value));
    });
  }

  /** Outside Outlook: `?demo` shows the pane with a made-up menu (test/demo-menu.json); else a pointer. */
  async function outside() {
    if (!/[?&]demo\b/.test(window.location.search)) {
      show("outside");
      return;
    }
    try {
      var raw = await (await fetch("test/demo-menu.json")).json();
      if (!take(raw)) throw new Error("not a menu");
    } catch (error) {
      console.error("Ask AUM demo:", error);
      show("error");
    }
  }

  function start(info) {
    wire();
    inOutlook = !!(info && info.host);
    if (inOutlook) load(false);
    else outside();
  }

  if (window.Office && Office.onReady) Office.onReady(start);
  else document.addEventListener("DOMContentLoaded", function () { start(null); }); // office.js didn't load
})();
