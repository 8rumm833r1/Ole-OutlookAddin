/* Ole side panel.
   1. "File to project": saves the attachments of the open mail to
      Kundendaten / <Client> / <Project> / 1_Input / YYMMDD_Input <Sender>_<Label>.
      No AI. The files go from Outlook directly to SharePoint.
      It learns from each filing which client and project a sender belongs to.
   2. "Send to Ole": forwards the open mail to the Ole address, with an optional note. */
(function () {
  "use strict";

  var cfg = window.OLE_CONFIG || {};
  var GRAPH = "https://graph.microsoft.com/v1.0";
  var FILE_SCOPES = ["Files.ReadWrite.All"];
  var MAIL_SCOPES = ["Mail.Send"];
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

  async function getRoot() {
    if (!root) {
      var site = await graph(FILE_SCOPES, "/sites/" + cfg.sharepointHost + ":" + cfg.sitePath + "?$select=id");
      var path = cfg.kundendatenPath.split("/").map(encodeURIComponent).join("/");
      var item = await graph(FILE_SCOPES, "/sites/" + site.id + "/drive/root:/" + path + "?$select=id,name,parentReference");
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
      Office.context.mailbox.item.body.getAsync(Office.CoercionType.Text, function (result) {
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

  function status(text, isError, link) {
    var el = $("status");
    el.className = "status" + (isError ? " err" : "");
    el.textContent = text;
    if (link) {
      var a = document.createElement("a");
      a.href = link;
      a.target = "_blank";
      a.rel = "noopener";
      a.textContent = "Open folder";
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
    status("Loading clients…");
    await getRoot();
    var folders = await listFolders(root.id);
    folders.sort(function (a, b) { return a.name.localeCompare(b.name); });
    fill($("client"), folders);
    await preselect();
    status("");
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

  /* ---------- start ---------- */

  // The panel can be pinned. Then it stays open and follows the selected mail.
  function onItemChanged() {
    if (!Office.context.mailbox.item) {
      status("Select an email.");
      $("fileBtn").disabled = true;
      return;
    }
    state = "idle";
    readMail();
    renderMail();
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
  }

  Office.onReady(function () {
    readMail();
    renderMail();
    try {
      Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, onItemChanged);
    } catch (e) { /* pinning is not supported here */ }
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
    refresh();
    if (!Office.context.requirements.isSetSupported("NestedAppAuth", "1.1")) {
      status("This Outlook version is too old.", true);
      return;
    }
    loadClients().catch(function (e) { status("Clients not loaded: " + (e && e.message ? e.message : e), true); });
  });
})();
