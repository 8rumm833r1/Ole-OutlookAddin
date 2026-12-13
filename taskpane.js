/* Ole side panel.
   1. "File to project": saves the attachments of the open mail to
      Kundendaten / <Client> / <Project> / 1_Input / YYMMDD_Input <Sender>_<Label>.
      No AI. The files go from Outlook directly to SharePoint.
      It learns from each filing which client and project a sender belongs to.
   2. "Send to Ole": forwards the open mail to the Ole address, with an optional note.
   3. "Send email drafted by Ole": reads the OLE-MAIL block of a mail from Ole and
      creates a draft in Iwan's mailbox. Iwan checks it and clicks Send himself.
   The panel opens with a menu. A starred function, else the last used one, opens
   directly for each selected mail. See SPEC-panel-v2.md. */
(function () {
  "use strict";

  var cfg = window.OLE_CONFIG || {};
  var GRAPH = "https://graph.microsoft.com/v1.0";
  var FILE_SCOPES = ["Files.ReadWrite.All"];
  var MAIL_SCOPES = ["Mail.Send"];
  var MAILRW_SCOPES = ["Mail.ReadWrite"];
  var PROJECT_FOLDERS = cfg.projectFolders || ["1_Input", "2_WIP", "3_Output", "4_Admin"];
  var INPUT_FOLDER = cfg.inputFolder || "1_Input";

  var pcaPromise = null;
  var root = null; // { driveId, id, name }
  var mail = null; // data of the open mail
  var newClient = false;
  var newProject = false;
  var state = "idle"; // idle | saving | saved

  function $(id) { return document.getElementById(id); }

  /* ---------- sign-in and Graph ---------- */

  function getPca() {
    if (!pcaPromise) {
      pcaPromise = msal.createNestablePublicClientApplication({
        auth: { clientId: cfg.clientId, authority: "https://login.microsoftonline.com/" + cfg.tenantId },
        cache: { cacheLocation: "localStorage" }
      });
    }
    return pcaPromise;
  }

  async function getToken(scopes) {
    var pca = await getPca();
    try {
      return (await pca.acquireTokenSilent({ scopes: scopes })).accessToken;
    } catch (e) {
      return (await pca.acquireTokenPopup({ scopes: scopes })).accessToken;
    }
  }

  async function graph(scopes, url, options) {
    var token = await getToken(scopes);
    var opts = options || {};
    opts.headers = Object.assign({ Authorization: "Bearer " + token }, opts.headers || {});
    var response = await fetch(url.indexOf("https://") === 0 ? url : GRAPH + url, opts);
    if (!response.ok) {
      var detail = "";
      try { detail = (await response.json()).error.message; } catch (e) { /* no body */ }
      var err = new Error("Graph " + response.status + (detail ? ": " + detail : ""));
      err.status = response.status;
      throw err;
    }
    if (response.status === 202 || response.status === 204) { return null; }
    return response.json();
  }

  /* ---------- SharePoint folders ---------- */

  var siteId = null;

  async function getSiteId() {
    if (!siteId) {
      siteId = (await graph(FILE_SCOPES, "/sites/" + cfg.sharepointHost + ":" + cfg.sitePath + "?$select=id")).id;
    }
    return siteId;
  }

  async function getRoot() {
    if (!root) {
      var sid = await getSiteId();
      var path = cfg.kundendatenPath.split("/").map(encodeURIComponent).join("/");
      var item = await graph(FILE_SCOPES, "/sites/" + sid + "/drive/root:/" + path + "?$select=id,name,parentReference");
      root = { driveId: item.parentReference.driveId, id: item.id, name: item.name };
    }
    return root;
  }

  function itemUrl(id) { return "/drives/" + root.driveId + "/items/" + id; }

  async function listFolders(parentId) {
    var out = [];
    var url = itemUrl(parentId) + "/children?$select=id,name,folder&$top=200";
    while (url) {
      var page = await graph(FILE_SCOPES, url);
      page.value.forEach(function (c) { if (c.folder) { out.push({ id: c.id, name: c.name }); } });
      url = page["@odata.nextLink"] || null;
    }
    return out;
  }

  // Returns the folder. Creates it if it is missing.
  async function ensureFolder(parentId, name) {
    try {
      return await graph(FILE_SCOPES, itemUrl(parentId) + ":/" + encodeURIComponent(name) + "?$select=id,name,webUrl");
    } catch (e) {
      if (e.status !== 404) { throw e; }
    }
    return graph(FILE_SCOPES, itemUrl(parentId) + "/children", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ name: name, folder: {}, "@microsoft.graph.conflictBehavior": "fail" })
    });
  }

  function upload(parentId, name, blob) {
    return graph(FILE_SCOPES, itemUrl(parentId) + ":/" + encodeURIComponent(name) + ":/content?@microsoft.graph.conflictBehavior=rename", {
      method: "PUT",
      headers: { "Content-Type": "application/octet-stream" },
      body: blob
    });
  }

  /* ---------- names ---------- */

  // Removes the characters that SharePoint does not accept in a name.
  function clean(text) {
    return String(text || "")
      .replace(/["*:<>?\/\\|#%~]/g, " ")
      .replace(/\s+/g, " ")
      .replace(/^[\s.]+|[\s.]+$/g, "");
  }

  function yymmdd(date) {
    function two(n) { return (n < 10 ? "0" : "") + n; }
    return two(date.getFullYear() % 100) + two(date.getMonth() + 1) + two(date.getDate());
  }

  function defaultLabel(subject) {
    var s = String(subject || "");
    var prev;
    do { prev = s; s = s.replace(/^\s*(re|aw|fw|fwd|wg|tr)\s*:\s*/i, ""); } while (s !== prev);
    return clean(s).substring(0, 60);
  }

  function folderName() {
    var label = clean($("label").value);
    return mail.date + "_Input " + clean(mail.fromName) + (label ? "_" + label : "");
  }

  /* ---------- the open mail ---------- */

  function readMail() {
    var item = Office.context.mailbox.item;
    var from = item.from || {};
    mail = {
      messageId: item.internetMessageId || item.itemId || "",
      subject: item.subject || "",
      fromName: from.displayName || from.emailAddress || "Unknown",
      fromAddress: from.emailAddress || "",
      to: (item.to || []).map(function (r) { return r.displayName || r.emailAddress; }),
      created: item.dateTimeCreated || new Date(),
      attachments: (item.attachments || []).map(function (a) {
        return { id: a.id, name: a.name, inline: !!a.isInline, cloud: a.attachmentType === "cloud" };
      })
    };
    mail.date = yymmdd(mail.created);
  }

  function attachmentContent(id) {
    return new Promise(function (resolve, reject) {
      Office.context.mailbox.item.getAttachmentContentAsync(id, function (result) {
        if (result.status !== Office.AsyncResultStatus.Succeeded) {
          reject(new Error(result.error && result.error.message ? result.error.message : "Attachment not readable"));
          return;
        }
        var v = result.value;
        if (v.format === "base64") {
          var bin = atob(v.content);
          var bytes = new Uint8Array(bin.length);
          for (var i = 0; i < bin.length; i++) { bytes[i] = bin.charCodeAt(i); }
          resolve(new Blob([bytes]));
        } else if (v.format === "url") {
          reject(new Error("is a cloud link, not a file"));
        } else {
          resolve(new Blob([v.content], { type: "text/plain" }));
        }
      });
    });
  }

  function bodyText() {
    return new Promise(function (resolve) {
      var item = Office.context.mailbox.item;
      if (!item || !item.body) { resolve(""); return; }
      item.body.getAsync(Office.CoercionType.Text, function (result) {
        resolve(result.status === Office.AsyncResultStatus.Succeeded ? result.value : "");
      });
    });
  }

  async function markdown(savedNames) {
    var lines = [
      "# " + (mail.subject || "(no subject)"),
      "",
      "- From: " + mail.fromName + (mail.fromAddress ? " <" + mail.fromAddress + ">" : ""),
      "- To: " + mail.to.join(", "),
      "- Date: " + mail.created.toISOString().substring(0, 16).replace("T", " ") + " UTC"
    ];
    if (savedNames.length) { lines.push("- Attachments: " + savedNames.join(", ")); }
    lines.push("", "---", "", (await bodyText()).replace(/\r\n/g, "\n").trim(), "");
    return new Blob([lines.join("\n")], { type: "text/markdown" });
  }

  /* ---------- UI ---------- */

  function status(text, isError, link, linkText) {
    var el = $("status");
    el.className = "status" + (isError ? " err" : "");
    el.textContent = text;
    if (link) {
      var a = document.createElement("a");
      a.href = link;
      a.target = "_blank";
      a.rel = "noopener";
      a.textContent = linkText || "Open folder";
      el.appendChild(document.createTextNode(" "));
      el.appendChild(a);
    }
  }

  function fill(select, folders, selectedName) {
    select.textContent = "";
    folders.forEach(function (f) {
      var o = document.createElement("option");
      o.value = f.id;
      o.textContent = f.name;
      if (f.name === selectedName) { o.selected = true; }
      select.appendChild(o);
    });
  }

  function selectedName(select) {
    return select.selectedIndex >= 0 ? select.options[select.selectedIndex].textContent : "";
  }

  function checkedAttachments() {
    return mail.attachments.filter(function (a, i) {
      var box = $("att" + i);
      return box && box.checked;
    });
  }

  function refresh() {
    var client = newClient ? clean($("clientNew").value) : selectedName($("client"));
    var project = newProject ? clean($("projectNew").value) : selectedName($("project"));
    $("previewPath").textContent = [root ? root.name : "Kundendaten", client || "…", project || "…", INPUT_FOLDER].join(" / ") + " /";
    $("previewName").textContent = folderName();
    var count = checkedAttachments().length;
    var md = $("saveMd").checked;
    var btn = $("fileBtn");
    btn.classList.toggle("saved", state === "saved");
    if (state === "saving") {
      btn.textContent = "Saving…";
      btn.disabled = true;
      return;
    }
    if (state === "saved") {
      btn.textContent = "Saved ✓";
      btn.disabled = true;
      return;
    }
    var what = count ? count + (count === 1 ? " attachment" : " attachments") : "email text";
    btn.textContent = (filedRecord() ? "File again: " : "File ") + what;
    btn.disabled = !root || !client || !project || (!count && !md);
  }

  /* ---------- filed state ---------- */

  function filedRecord() {
    return memory && memory.filed && mail && mail.messageId ? memory.filed[mail.messageId] : null;
  }

  function formatDate(iso) {
    var d = new Date(iso);
    function two(n) { return (n < 10 ? "0" : "") + n; }
    return two(d.getDate()) + "." + two(d.getMonth() + 1) + "." + d.getFullYear() + ", " + two(d.getHours()) + ":" + two(d.getMinutes());
  }

  function showFiled() {
    var rec = filedRecord();
    var box = $("filed");
    box.textContent = "";
    box.hidden = !rec;
    if (!rec) { return; }
    var title = document.createElement("div");
    title.className = "filed-title";
    title.textContent = "✓ Filed " + formatDate(rec.at) + (rec.count > 1 ? " (" + rec.count + " times)" : "");
    var where = document.createElement("div");
    where.textContent = rec.client + " / " + rec.project + " / " + INPUT_FOLDER + " / " + rec.folder;
    box.appendChild(title);
    box.appendChild(where);
    if (rec.webUrl && /^https:\/\//.test(rec.webUrl)) {
      var a = document.createElement("a");
      a.href = rec.webUrl;
      a.target = "_blank";
      a.rel = "noopener";
      a.textContent = "Open folder";
      box.appendChild(a);
    }
  }

  function renderMail() {
    $("from").textContent = mail.fromName;
    $("subject").textContent = mail.subject;
    var box = $("atts");
    box.textContent = "";
    mail.attachments.forEach(function (a, i) {
      var label = document.createElement("label");
      label.className = "check";
      var input = document.createElement("input");
      input.type = "checkbox";
      input.id = "att" + i;
      input.checked = !a.inline && !a.cloud;
      input.disabled = a.cloud;
      input.addEventListener("change", refresh);
      label.appendChild(input);
      label.appendChild(document.createTextNode(" " + a.name + (a.cloud ? " (cloud link)" : a.inline ? " (inline)" : "")));
      box.appendChild(label);
    });
    $("label").value = defaultLabel(mail.subject);
  }

  /* ---------- learning (no AI) ----------
     The panel learns from each filing and keeps it in Kundendaten/_ole-memory.json:
     sender -> client and project, company domain -> client and project.
     Preselection: 1. a project name that is in the email, 2. last project of this
     sender, 3. last project for the sender's company domain. */

  var MEMORY_FILE = "_ole-memory.json";
  var PUBLIC_DOMAINS = ["gmail.com", "googlemail.com", "outlook.com", "hotmail.com", "live.com", "icloud.com", "me.com",
    "yahoo.com", "gmx.ch", "gmx.net", "gmx.de", "web.de", "bluewin.ch", "proton.me", "protonmail.com"];
  var OWN_DOMAINS = cfg.ownDomains || ["notation.design"];
  var memory = null;

  function companyDomain(address) {
    var d = String(address || "").toLowerCase().split("@")[1] || "";
    return d && PUBLIC_DOMAINS.indexOf(d) < 0 && OWN_DOMAINS.indexOf(d) < 0 ? d : "";
  }

  async function loadMemory() {
    if (memory) { return memory; }
    var data = null;
    try {
      var meta = await graph(FILE_SCOPES, itemUrl(root.id) + ":/" + MEMORY_FILE);
      var response = await fetch(meta["@microsoft.graph.downloadUrl"]);
      if (response.ok) { data = await response.json(); }
    } catch (e) {
      if (e.status !== 404) { console.warn("Ole memory not read", e); }
    }
    memory = data && typeof data === "object" ? data : {};
    memory.people = memory.people || {};
    memory.domains = memory.domains || {};
    memory.filed = memory.filed || {};
    return memory;
  }

  async function learn(clientName, projectName, target) {
    try {
      await loadMemory();
      var now = new Date().toISOString();
      if (mail.messageId) {
        var before = memory.filed[mail.messageId];
        memory.filed[mail.messageId] = {
          at: now, client: clientName, project: projectName, folder: target.name,
          webUrl: target.webUrl || "", count: before ? (before.count || 1) + 1 : 1
        };
        var keys = Object.keys(memory.filed);
        if (keys.length > 3000) { // keep the file small: drop the oldest entries
          keys.sort(function (a, b) { return memory.filed[a].at.localeCompare(memory.filed[b].at); });
          keys.slice(0, keys.length - 3000).forEach(function (k) { delete memory.filed[k]; });
        }
      }
      var address = mail.fromAddress.toLowerCase();
      if (address) { memory.people[address] = { name: mail.fromName, client: clientName, project: projectName, at: now }; }
      var d = companyDomain(address);
      if (d) { memory.domains[d] = { client: clientName, project: projectName, at: now }; }
      await graph(FILE_SCOPES, itemUrl(root.id) + ":/" + MEMORY_FILE + ":/content?@microsoft.graph.conflictBehavior=replace", {
        method: "PUT",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(memory, null, 1)
      });
    } catch (e) {
      console.warn("Ole memory not saved", e); // filing worked; only the learning failed
    }
  }

  function nameWords(projectName) {
    return projectName.replace(/^\d{6}_?/, "").toLowerCase()
      .split(/[^a-z0-9äöüéèàç]+/).filter(function (w) { return w.length >= 3; });
  }

  // The project whose name words are all in the subject or the start of the email text.
  function projectFromText(projectNames) {
    var text = (mail.subject + " " + (mail.bodyStart || "")).toLowerCase();
    var best = null;
    var bestCount = 0;
    projectNames.forEach(function (n) {
      var w = nameWords(n);
      if (w.length && w.length > bestCount && w.every(function (x) { return text.indexOf(x) >= 0; })) {
        best = n;
        bestCount = w.length;
      }
    });
    return best;
  }

  function selectByName(select, name) {
    for (var i = 0; i < select.options.length; i++) {
      if (select.options[i].textContent === name) { select.selectedIndex = i; return true; }
    }
    return false;
  }

  function showGuess(text) {
    $("guessHint").textContent = text ? "Preselected: " + text : "";
    $("guessHint").hidden = !text;
  }

  async function preselect() {
    await loadMemory();
    showFiled();
    var rec = filedRecord();
    if (rec && selectByName($("client"), rec.client)) {
      await loadProjects(rec.project);
      showGuess("");
      refresh();
      return;
    }
    if (mail.bodyStart === undefined) { mail.bodyStart = (await bodyText()).substring(0, 2000); }
    var address = mail.fromAddress.toLowerCase();
    var d = companyDomain(address);
    var person = memory.people[address];
    var company = d ? memory.domains[d] : null;
    var hit = person || company;
    var why = person ? "last project of " + mail.fromName : company ? "last project for @" + d : "";
    if (!hit || !selectByName($("client"), hit.client)) {
      showGuess("");
      await loadProjects();
      return;
    }
    var projects = await loadProjects(hit.project);
    var fromText = projectFromText(projects.map(function (p) { return p.name; }));
    if (fromText && fromText !== hit.project) {
      selectByName($("project"), fromText);
      why = "project name is in the email";
    } else if (selectedName($("project")) !== hit.project) {
      why = hit.client + " (last project not found)";
    }
    showGuess(why);
    refresh();
  }

  async function loadProjects(preferred) {
    var clientId = $("client").value;
    if (!clientId) { fill($("project"), []); refresh(); return []; }
    var folders = await listFolders(clientId);
    folders.sort(function (a, b) { return b.name.localeCompare(a.name); }); // newest date first
    fill($("project"), folders, preferred);
    refresh();
    return folders;
  }

  async function loadClients() {
    if (!cfg.sharepointHost || !cfg.sitePath || !cfg.kundendatenPath) {
      status("Filing is not configured. Put the place of the Kundendaten folder into config.js.", true);
      return;
    }
    // Keep a notice that is already shown (for example "Select an email." or an error).
    var el = $("status");
    var before = { text: el.textContent, err: /err/.test(el.className) };
    if (!before.text) { status("Loading clients…"); }
    await getRoot();
    var folders = await listFolders(root.id);
    folders.sort(function (a, b) { return a.name.localeCompare(b.name); });
    fill($("client"), folders);
    await preselect();
    if (!before.text) { status(""); }
  }

  function toggleClient() {
    newClient = !newClient;
    $("client").hidden = newClient;
    $("clientNew").hidden = !newClient;
    $("clientToggle").textContent = newClient ? "Cancel" : "+ New client";
    if (newClient && !newProject) { toggleProject(); } // a new client has no project yet
    if (newClient) { $("clientNew").focus(); }
    refresh();
  }

  function toggleProject() {
    newProject = !newProject;
    $("project").hidden = newProject;
    $("projectNew").hidden = !newProject;
    $("projectHint").hidden = !newProject;
    $("projectToggle").textContent = newProject ? "Cancel" : "+ New project";
    if (newProject && !$("projectNew").value) { $("projectNew").value = yymmdd(new Date()) + "_"; }
    refresh();
  }

  /* ---------- actions ---------- */

  async function fileToProject() {
    state = "saving";
    refresh();
    try {
      if (!Office.context.requirements.isSetSupported("Mailbox", "1.8")) {
        throw new Error("This Outlook version cannot read attachments.");
      }
      status("Filing…");
      var clientName, clientId, projectName, projectId;
      if (newClient) {
        clientName = clean($("clientNew").value);
        clientId = (await ensureFolder(root.id, clientName)).id;
      } else {
        clientName = selectedName($("client"));
        clientId = $("client").value;
      }
      if (newProject) {
        projectName = clean($("projectNew").value);
        projectId = (await ensureFolder(clientId, projectName)).id;
        for (var p = 0; p < PROJECT_FOLDERS.length; p++) { await ensureFolder(projectId, PROJECT_FOLDERS[p]); }
      } else {
        projectName = selectedName($("project"));
        projectId = $("project").value;
      }
      // An old project can lack the input folder. Then it is created.
      var input = await ensureFolder(projectId, INPUT_FOLDER);
      var target = await ensureFolder(input.id, folderName());

      var saved = [];
      var failed = [];
      var list = checkedAttachments();
      for (var i = 0; i < list.length; i++) {
        status("Filing " + (i + 1) + " of " + list.length + "…");
        try {
          await upload(target.id, clean(list[i].name) || "attachment", await attachmentContent(list[i].id));
          saved.push(list[i].name);
        } catch (e) {
          failed.push(list[i].name + " (" + e.message + ")");
        }
      }
      if ($("saveMd").checked) {
        var label = clean($("label").value);
        var mdName = mail.date + "_Email " + clean(mail.fromName) + (label ? "_" + label : "") + ".md";
        await upload(target.id, mdName, await markdown(saved));
      }
      await learn(clientName, projectName, target);
      state = failed.length ? "idle" : "saved";
      showFiled();
      if (failed.length) {
        status("Filed " + saved.length + ". NOT filed: " + failed.join("; "), true, target.webUrl);
      } else {
        status("Filed " + saved.length + (saved.length === 1 ? " file" : " files") + ($("saveMd").checked ? " and the email text." : "."), false, target.webUrl);
      }
      if (newClient || newProject) {
        if (newClient) { toggleClient(); }
        if (newProject) { toggleProject(); }
        var folders = await listFolders(root.id);
        folders.sort(function (a, b) { return a.name.localeCompare(b.name); });
        fill($("client"), folders, clientName);
        await loadProjects(projectName);
      }
    } catch (e) {
      state = "idle";
      status("Not filed: " + (e && e.message ? e.message : e), true);
    }
    refresh();
    if (state === "saved") {
      setTimeout(function () { if (state === "saved") { state = "idle"; refresh(); } }, 4000);
    }
  }

  function graphMessageId() {
    var mailbox = Office.context.mailbox;
    var id = mailbox.item.itemId;
    var host = mailbox.diagnostics.hostName;
    if (host === "OutlookIOS" || host === "OutlookAndroid") { return id; }
    return mailbox.convertToRestId(id, Office.MailboxEnums.RestVersion.v2_0);
  }

  async function sendToOle() {
    $("oleBtn").disabled = true;
    try {
      status("Sending to Ole…");
      await graph(MAIL_SCOPES, "/me/messages/" + encodeURIComponent(graphMessageId()) + "/forward", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          comment: $("note").value.trim(),
          toRecipients: [{ emailAddress: { address: cfg.recipient } }]
        })
      });
      $("note").value = "";
      status("Sent to Ole.");
    } catch (e) {
      status("Not sent to Ole: " + (e && e.message ? e.message : e), true);
    }
    $("oleBtn").disabled = false;
  }

  /* ---------- menu and default function ---------- */

  var FUNCTIONS = { forward: "Forward to Ole", store: "Store files", send: "Send email drafted by Ole" };
  var VIEWS = { menu: "vMenu", forward: "vForward", store: "vStore", send: "vSend" };
  var view = "menu";
  var localSettings = {};

  function setting(name) {
    try {
      var rs = Office.context.roamingSettings;
      if (rs) { return rs.get(name) || ""; }
    } catch (e) { /* no roaming settings here */ }
    return localSettings[name] || "";
  }

  function saveSetting(name, value) {
    try {
      var rs = Office.context.roamingSettings;
      if (rs) {
        if (value) { rs.set(name, value); } else { rs.remove(name); }
        rs.saveAsync(function () {});
        return;
      }
    } catch (e) { /* no roaming settings here */ }
    localSettings[name] = value;
  }

  // Starred function, else the last used one, else the menu.
  function autoView() {
    var def = setting("defaultFn");
    if (FUNCTIONS[def]) { return def; }
    var last = setting("lastFn");
    return FUNCTIONS[last] ? last : "menu";
  }

  function renderMenu() {
    var def = setting("defaultFn");
    var last = setting("lastFn");
    Array.prototype.forEach.call(document.querySelectorAll(".fn"), function (row) {
      var on = row.getAttribute("data-fn") === def;
      row.classList.toggle("def", on);
      var star = row.querySelector(".star");
      star.textContent = on ? "★" : "☆";
      star.setAttribute("aria-label", on ? "Remove default" : "Set as default");
    });
    $("defLine").textContent = FUNCTIONS[def]
      ? "Default: " + FUNCTIONS[def] + " (starred). Opens directly for each mail."
      : FUNCTIONS[last]
        ? "Default: last used (" + FUNCTIONS[last] + "). Star a function to fix it."
        : "Default: last used. Star a function to fix it.";
    var cur = $("starBtn");
    var curOn = view !== "menu" && view === def;
    cur.classList.toggle("on", curOn);
    cur.textContent = (curOn ? "★" : "☆") + " Default";
    cur.setAttribute("aria-label", curOn ? "Remove default" : "Set as default");
  }

  function show(name) {
    view = VIEWS[name] ? name : "menu";
    Object.keys(VIEWS).forEach(function (k) { $(VIEWS[k]).hidden = k !== view; });
    $("title").textContent = view === "menu" ? "Ole" : FUNCTIONS[view];
    $("backBtn").hidden = view === "menu";
    $("starBtn").hidden = view === "menu";
    if (view !== "menu") { saveSetting("lastFn", view); }
    if (view === "send") { loadOleDraft(); }
    renderMenu();
  }

  function toggleDefault(name) {
    saveSetting("defaultFn", setting("defaultFn") === name ? "" : name);
    renderMenu();
  }

  /* ---------- 3. send email drafted by Ole ---------- */

  var draftData = null;
  var ADDRESS = /^[^\s@<>,;]+@[^\s@<>,;]+\.[^\s@<>,;]+$/;

  // Finds the last OLE-MAIL block in the text and checks it.
  function parseOleBlock(text) {
    var t = String(text || "").replace(/ /g, " ").replace(/[“”]/g, '"');
    var start = t.lastIndexOf("<<<OLE-MAIL");
    if (start < 0) { return { error: "No Ole draft in this mail." }; }
    var end = t.indexOf("OLE-MAIL>>>", start);
    if (end < 0) { return { error: "The Ole draft has no end line (OLE-MAIL>>>)." }; }
    var d;
    try { d = JSON.parse(t.substring(start + "<<<OLE-MAIL".length, end)); } catch (e) {
      return { error: "The Ole draft is not valid JSON." };
    }
    if (!d || typeof d !== "object") { return { error: "The Ole draft is empty." }; }
    function list(v) { return Array.isArray(v) ? v.map(function (x) { return String(x).trim(); }).filter(Boolean) : []; }
    d.to = list(d.to); d.cc = list(d.cc); d.bcc = list(d.bcc);
    d.attachments = Array.isArray(d.attachments) ? d.attachments.filter(function (a) { return a && a.name; }) : [];
    if (!d.to.length) { return { error: "The Ole draft has no recipient (to)." }; }
    if (!d.subject) { return { error: "The Ole draft has no subject." }; }
    if (typeof d.body !== "string" || !d.body.trim()) { return { error: "The Ole draft has no text (body)." }; }
    d.bad = d.to.concat(d.cc, d.bcc).filter(function (a) { return !ADDRESS.test(a); });
    if (d.send_at) {
      var when = new Date(d.send_at);
      if (isNaN(when.getTime())) { d.sendWarn = "Send time not readable. It is left out."; d.send_at = ""; }
      else if (when.getTime() < Date.now()) { d.sendWarn = "Send time is in the past. It is left out."; d.send_at = ""; }
    }
    return { draft: d };
  }

  function escapeHtml(text) {
    return String(text).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  }

  // Plain text to minimal HTML: line breaks, **bold**, "- " bullets. Nothing else.
  function textToHtml(text) {
    var lines = String(text).replace(/\r\n/g, "\n").split("\n");
    var out = "";
    var inList = false;
    lines.forEach(function (line) {
      var bullet = /^\s*- /.test(line);
      var html = escapeHtml(bullet ? line.replace(/^\s*- /, "") : line).replace(/\*\*(.+?)\*\*/g, "<b>$1</b>");
      if (bullet) {
        // A list is a block: the line break before it would add an empty line.
        if (!inList) { out = out.replace(/<br>$/, "") + "<ul style=\"margin-top:0;margin-bottom:0\">"; inList = true; }
        out += "<li>" + html + "</li>";
      } else {
        if (inList) { out += "</ul>"; inList = false; }
        out += html + "<br>";
      }
    });
    if (inList) { out += "</ul>"; }
    return "<div>" + out.replace(/(<br>)+$/, "") + "</div>";
  }

  function localTime(iso) {
    var d = new Date(iso);
    function two(n) { return (n < 10 ? "0" : "") + n; }
    return two(d.getDate()) + "." + two(d.getMonth() + 1) + "." + d.getFullYear() + ", " + two(d.getHours()) + ":" + two(d.getMinutes());
  }

  function fieldRow(box, label, value, bad) {
    var row = document.createElement("div");
    var b = document.createElement("b");
    b.textContent = label;
    var v = document.createElement("span");
    v.textContent = value || "–";
    if (bad) { v.className = "bad"; }
    row.appendChild(b);
    row.appendChild(v);
    box.appendChild(row);
  }

  function checkBox(cls, text) {
    var box = $("sendCheck");
    box.className = cls;
    box.textContent = text;
  }

  async function loadOleDraft() {
    draftData = null;
    $("sendBtn").disabled = true;
    $("sendBtn").textContent = "Create email";
    $("sendFields").hidden = true;
    $("sendBodyBox").hidden = true;
    checkBox("hint", "Reading the mail…");
    var r = parseOleBlock(await bodyText());
    if (r.error) { checkBox("warn", r.error); return; }
    var d = r.draft;
    var box = $("sendFields");
    box.textContent = "";
    function addrs(list) { return list.join(", "); }
    function hasBad(list) { return list.some(function (a) { return d.bad.indexOf(a) >= 0; }); }
    fieldRow(box, "To", addrs(d.to), hasBad(d.to));
    fieldRow(box, "CC", addrs(d.cc), hasBad(d.cc));
    fieldRow(box, "BCC", addrs(d.bcc.concat(cfg.recipient ? [cfg.recipient + " (auto)"] : [])), hasBad(d.bcc));
    fieldRow(box, "Subject", d.subject);
    fieldRow(box, "Send at", d.send_at ? localTime(d.send_at) : "when you click Send");
    fieldRow(box, "Attach", d.attachments.map(function (a) { return a.name; }).join(", "));
    box.hidden = false;
    $("sendBody").innerHTML = textToHtml(d.body); // escaped in textToHtml
    $("sendBodyBox").hidden = false;
    if (d.bad.length) { checkBox("warn", "Address not valid: " + d.bad.join(", ")); return; }
    checkBox(d.sendWarn ? "warn" : "ok", d.sendWarn || "✓ Ole draft found in this mail");
    draftData = d;
    $("sendBtn").disabled = false;
  }

  function recipients(list) {
    return list.map(function (a) { return { emailAddress: { address: a } }; });
  }

  var MAX_ATTACHMENT = 3 * 1024 * 1024;

  function toBase64(buffer) {
    var bytes = new Uint8Array(buffer);
    var s = "";
    for (var i = 0; i < bytes.length; i += 0x8000) {
      s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
    }
    return btoa(s);
  }

  // A file that Ole put into the Ole outbox folder on the Geschaeftsdaten site.
  // Only for mails from Ole, and only inside that folder.
  async function fromOleOutbox(a) {
    var outbox = String(cfg.oleOutboxPath || "").replace(/^\/+|\/+$/g, "");
    var p = String(a.sharepoint_path).replace(/^\/+/, "");
    if (!outbox || p.indexOf(outbox + "/") !== 0 || p.split("/").indexOf("..") >= 0) {
      throw new Error("not in the Ole outbox folder");
    }
    if (!mail || mail.fromAddress.toLowerCase() !== String(cfg.recipient).toLowerCase()) {
      throw new Error("only a mail from Ole can attach outbox files");
    }
    var sid = await getSiteId();
    var meta = await graph(FILE_SCOPES, "/sites/" + sid + "/drive/root:/" + p.split("/").map(encodeURIComponent).join("/"));
    if (meta.size > MAX_ATTACHMENT) { return { name: a.name, size: meta.size }; }
    var response = await fetch(meta["@microsoft.graph.downloadUrl"]);
    if (!response.ok) { throw new Error("download " + response.status); }
    return {
      name: a.name,
      contentType: (meta.file && meta.file.mimeType) || "application/octet-stream",
      size: meta.size,
      contentBytes: toBase64(await response.arrayBuffer())
    };
  }

  async function findAttachment(a) {
    if (a.sharepoint_path) { return fromOleOutbox(a); }
    // First the open mail itself, then the mail named by its ID, then a search by file name.
    try {
      var own = await graph(MAILRW_SCOPES, "/me/messages/" + encodeURIComponent(graphMessageId()) + "/attachments");
      var ownHit = (own.value || []).filter(function (x) { return x.name === a.name && x.contentBytes; })[0];
      if (ownHit) { return ownHit; }
    } catch (e) { /* go on with the other sources */ }
    var sources = [];
    if (a.source_internet_message_id) {
      var filter = "internetMessageId eq '" + String(a.source_internet_message_id).replace(/'/g, "''") + "'";
      var byId = await graph(MAILRW_SCOPES, "/me/messages?$select=id&$filter=" + encodeURIComponent(filter));
      sources = sources.concat(byId.value || []);
    }
    if (!sources.length) {
      var byName = await graph(MAILRW_SCOPES, "/me/messages?$select=id&$top=5&$search=" + encodeURIComponent('"attachment:' + a.name.replace(/"/g, "") + '"'));
      sources = sources.concat(byName.value || []);
    }
    for (var i = 0; i < sources.length; i++) {
      var list = await graph(MAILRW_SCOPES, "/me/messages/" + encodeURIComponent(sources[i].id) + "/attachments");
      var hit = (list.value || []).filter(function (x) { return x.name === a.name && x.contentBytes; })[0];
      if (hit) { return hit; }
    }
    return null;
  }

  async function createEmail() {
    var d = draftData;
    if (!d) { return; }
    $("sendBtn").disabled = true;
    $("sendBtn").textContent = "Creating…";
    try {
      status("Creating the email…");
      var message = {
        subject: d.subject,
        body: { contentType: "HTML", content: textToHtml(d.body) },
        toRecipients: recipients(d.to),
        ccRecipients: recipients(d.cc),
        // Ole always gets a blind copy, so Ole sees what went out.
        bccRecipients: recipients(d.bcc.concat(cfg.recipient && d.to.concat(d.cc, d.bcc).indexOf(cfg.recipient) < 0 ? [cfg.recipient] : []))
      };
      if (d.send_at) {
        message.singleValueExtendedProperties = [{ id: "SystemTime 0x3FEF", value: new Date(d.send_at).toISOString() }];
      }
      var draft = await graph(MAILRW_SCOPES, "/me/messages", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(message)
      });
      var missing = [];
      for (var i = 0; i < d.attachments.length; i++) {
        var a = d.attachments[i];
        status("Attaching " + a.name + "…");
        try {
          var found = await findAttachment(a);
          if (!found) { missing.push(a.name); continue; }
          if (found.size > MAX_ATTACHMENT) { missing.push(a.name + " (over 3 MB)"); continue; }
          await graph(MAILRW_SCOPES, "/me/messages/" + encodeURIComponent(draft.id) + "/attachments", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({
              "@odata.type": "#microsoft.graph.fileAttachment",
              name: found.name,
              contentType: found.contentType || "application/octet-stream",
              contentBytes: found.contentBytes
            })
          });
        } catch (e) {
          missing.push(a.name);
        }
      }
      var opened = false;
      try {
        var mailbox = Office.context.mailbox;
        mailbox.displayMessageForm(mailbox.convertToEwsId(draft.id, Office.MailboxEnums.RestVersion.v2_0));
        opened = true;
      } catch (e) { /* this Outlook cannot open it: the link below works */ }
      var archived = true;
      try {
        await graph(MAILRW_SCOPES, "/me/messages/" + encodeURIComponent(graphMessageId()) + "/move", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ destinationId: "archive" })
        });
      } catch (e) { archived = false; }
      var text = "Email created in Drafts" + (opened ? " and opened." : ".") +
        (missing.length ? " Not found: " + missing.join(", ") + ". Add it by hand." : "") +
        (archived ? " Ole's mail is in Archive." : " Ole's mail was NOT archived.");
      status(text, missing.length > 0 || !archived, opened ? null : draft.webLink, "Open email");
      $("sendBtn").textContent = "Created ✓";
    } catch (e) {
      status("Email not created: " + (e && e.message ? e.message : e), true);
      $("sendBtn").textContent = "Create email";
      $("sendBtn").disabled = false;
    }
  }

  window.OleSend = { parseOleBlock: parseOleBlock, textToHtml: textToHtml };

  /* ---------- start ---------- */

  // The panel can be pinned. Then it stays open and follows the selected mail.
  function onItemChanged() {
    if (!Office.context.mailbox.item) {
      mail = emptyMail();
      status("Select an email.");
      $("fileBtn").disabled = true;
      return;
    }
    state = "idle";
    try {
      readMail();
      renderMail();
    } catch (e) { mail = emptyMail(); fail("Mail not read", e); return; }
    showFiled();
    if (newClient) { toggleClient(); }
    if (newProject) { toggleProject(); }
    $("note").value = "";
    status("");
    refresh();
    showGuess("");
    if (root) {
      preselect().catch(function (e) { status("Projects not loaded: " + e.message, true); });
    }
    show(autoView());
  }

  // The buttons must work even if the mail cannot be read (pinned panel that
  // loads with no mail selected, or an Outlook error). So: buttons first, mail second.
  function bindButtons() {
    $("projectHint").textContent = "Creates " + PROJECT_FOLDERS.join(", ") + ".";
    $("clientToggle").addEventListener("click", toggleClient);
    $("projectToggle").addEventListener("click", toggleProject);
    $("client").addEventListener("change", function () {
      showGuess("");
      loadProjects().catch(function (e) { status("Projects not loaded: " + e.message, true); });
    });
    $("project").addEventListener("change", function () { showGuess(""); refresh(); });
    $("saveMd").addEventListener("change", refresh);
    ["label", "clientNew", "projectNew"].forEach(function (id) { $(id).addEventListener("input", refresh); });
    $("fileBtn").addEventListener("click", fileToProject);
    $("oleBtn").addEventListener("click", sendToOle);
    $("sendBtn").addEventListener("click", createEmail);
    $("backBtn").addEventListener("click", function () { show("menu"); });
    $("starBtn").addEventListener("click", function () { toggleDefault(view); });
    Array.prototype.forEach.call(document.querySelectorAll("[data-open]"), function (b) {
      b.addEventListener("click", function () { show(b.getAttribute("data-open")); });
    });
    Array.prototype.forEach.call(document.querySelectorAll("[data-star]"), function (b) {
      b.addEventListener("click", function () { toggleDefault(b.getAttribute("data-star")); });
    });
  }

  function emptyMail() {
    return { messageId: "", subject: "", fromName: "", fromAddress: "", to: [], created: new Date(), date: yymmdd(new Date()), attachments: [] };
  }

  function fail(where, e) {
    status(where + ": " + (e && e.message ? e.message : e), true);
  }

  Office.onReady(function () {
    window.addEventListener("error", function (ev) { fail("Panel error", ev.error || ev.message); });
    window.addEventListener("unhandledrejection", function (ev) { fail("Panel error", ev.reason); });
    mail = emptyMail();
    try { bindButtons(); } catch (e) { fail("Buttons not ready", e); }
    try {
      Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, onItemChanged);
    } catch (e) { /* pinning is not supported here */ }
    var hasMail = false;
    try {
      if (Office.context.mailbox.item) {
        readMail();
        renderMail();
        hasMail = true;
      }
    } catch (e) { mail = emptyMail(); fail("Mail not read", e); }
    try { show(hasMail ? autoView() : "menu"); } catch (e) { fail("Menu not shown", e); }
    try { refresh(); } catch (e) { fail("Panel not ready", e); }
    if (!hasMail && !$("status").textContent) { status("Select an email."); }
    if (!Office.context.requirements.isSetSupported("NestedAppAuth", "1.1")) {
      status("This Outlook version is too old.", true);
      return;
    }
    loadClients().catch(function (e) { status("Clients not loaded: " + (e && e.message ? e.message : e), true); });
  });
})();
