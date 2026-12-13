// Runs the real taskpane.html + taskpane.js with a fake Outlook and a fake SharePoint.
const fs = require("fs");
const { JSDOM } = require("jsdom");
const REPO = require("path").resolve(__dirname, "..");

let fail = 0;
function check(name, cond, extra) {
  console.log((cond ? "PASS " : "FAIL ") + name + (cond || !extra ? "" : "  -> " + extra));
  if (!cond) fail++;
}
const tick = (ms = 30) => new Promise((r) => setTimeout(r, ms));

// ---- fake SharePoint ----
let nextId = 1;
function folder(name, children = []) { return { id: "i" + nextId++, name, folder: true, children, files: {} }; }
function makeTree() {
  const sonova = folder("Sonova", [folder("261120_Charging Case", [folder("02_Input")]), folder("260915_Earbud Study")]);
  const meta = folder("Meta");
  return folder("Kundendaten", [sonova, meta]);
}
function find(node, id) {
  if (node.id === id) return node;
  for (const c of node.children) { const f = find(c, id); if (f) return f; }
  return null;
}

function makeFetch(tree, log) {
  return async (url, opts = {}) => {
    const method = opts.method || "GET";
    const u = decodeURIComponent(url.replace("https://graph.microsoft.com/v1.0", ""));
    log.push(method + " " + u);
    const json = (status, body) => ({ ok: status < 300, status, json: async () => body });
    let m;
    if ((m = u.match(/^\/sites\/[^:]+:\/sites\/GeschftsdatenIwanHnggi\?/))) return json(200, { id: "site1" });
    if ((m = u.match(/^\/sites\/site1\/drive\/root:\/Kundendaten\?/)))
      return json(200, { id: tree.id, name: tree.name, parentReference: { driveId: "d1" } });
    if ((m = u.match(/^\/drives\/d1\/items\/([^/:?]+)\/children\?/))) {
      const n = find(tree, m[1]);
      return json(200, { value: n.children.map((c) => ({ id: c.id, name: c.name, folder: {} })) });
    }
    if (u === "https://dl/mem") return json(200, JSON.parse(tree.files["_ole-memory.json"]));
    if ((m = u.match(/^\/drives\/d1\/items\/([^/:?]+):\/_ole-memory\.json$/)))
      return tree.files["_ole-memory.json"] ? json(200, { "@microsoft.graph.downloadUrl": "https://dl/mem" }) : json(404, { error: { message: "itemNotFound" } });
    if ((m = u.match(/^\/drives\/d1\/items\/([^/:?]+):\/(.+):\/content\?/)) && method === "PUT") {
      const n = find(tree, m[1]);
      let name = m[2];
      if (!/replace/.test(u)) while (n.files[name]) name = "dup-" + name;
      n.files[name] = opts.body;
      return json(201, { id: "f" + nextId++, name });
    }
    if ((m = u.match(/^\/drives\/d1\/items\/([^/:?]+):\/([^?]+)\?/))) {
      const n = find(tree, m[1]);
      const c = n.children.find((x) => x.name === m[2]);
      return c ? json(200, { id: c.id, name: c.name, webUrl: "https://sp/" + c.name }) : json(404, { error: { message: "itemNotFound" } });
    }
    if ((m = u.match(/^\/drives\/d1\/items\/([^/:?]+)\/children$/)) && method === "POST") {
      const n = find(tree, m[1]);
      const body = JSON.parse(opts.body);
      if (n.children.find((x) => x.name === body.name)) return json(409, { error: { message: "nameAlreadyExists" } });
      const f = folder(body.name);
      n.children.push(f);
      return json(201, { id: f.id, name: f.name, webUrl: "https://sp/" + f.name });
    }
    if (u === "/me/messages" && method === "POST") { log.draft = JSON.parse(opts.body); return json(201, { id: "draft1", webLink: "https://outlook/draft1" }); }
    if ((m = u.match(/^\/me\/messages\?\$select=id&\$filter=/))) return json(200, { value: /mid-src/.test(u) ? [{ id: "src1" }] : [] });
    if ((m = u.match(/^\/me\/messages\?\$select=id&\$top=5&\$search=/))) return json(200, { value: [] });
    if (u === "/me/messages/rest-olemail/attachments") return json(200, { value: [] });
    if (/^\/sites\/site1\/drive\/root:\/Ole_Outbox\/RE-00067\.pdf$/.test(u)) return json(200, { name: "RE-00067.pdf", size: 4, file: { mimeType: "application/pdf" }, "@microsoft.graph.downloadUrl": "https://dl/outbox" });
    if (/^\/sites\/site1\/drive\/root:\/Ole_Outbox\//.test(u)) return json(404, { error: { message: "itemNotFound" } });
    if (u === "https://dl/outbox") return { ok: true, status: 200, arrayBuffer: async () => new Uint8Array([37, 80, 68, 70]).buffer };
    if (u === "/me/messages/src1/attachments") return json(200, { value: [{ name: "Invoice-2026-042.pdf", contentType: "application/pdf", size: 1000, contentBytes: "UERG" }] });
    if (u === "/me/messages/draft1/attachments" && method === "POST") { (log.atts = log.atts || []).push(JSON.parse(opts.body)); return json(201, { id: "att" }); }
    if ((m = u.match(/^\/me\/messages\/(.+)\/move$/))) { log.moved = m[1]; log.moveBody = JSON.parse(opts.body); return json(201, { id: "moved" }); }
    if ((m = u.match(/^\/me\/messages\/(.+)\/forward$/))) { log.forward = JSON.parse(opts.body); return { ok: true, status: 202, json: async () => null }; }
    return json(500, { error: { message: "unexpected " + u } });
  };
}

function sel(t, id) { const s = t.$(id); return s.selectedIndex >= 0 ? s.options[s.selectedIndex].textContent : ""; }
function selectBy(t, id, name) {
  const s = t.$(id);
  s.selectedIndex = [...s.options].findIndex((o) => o.textContent === name);
  s.dispatchEvent(new t.w.Event("change"));
}
// ---- fake Outlook ----
function makeItem(n) {
  return {
    itemId: "msg" + n,
    internetMessageId: "<mid-" + n + "@mail>",
    subject: n === 1 ? "RE: CMF feedback round 2" : "Fwd: Colours: final / approved?",
    from: n === 1 ? { displayName: "Markus Keller", emailAddress: "markus.keller@sonova.com" } : { displayName: "Anna Muster", emailAddress: "anna@meta.com" },
    to: [{ displayName: "Iwan Hänggi", emailAddress: "iwan@notation.design" }],
    dateTimeCreated: new Date("2026-12-09T10:15:00Z"),
    attachments: n === 1
      ? [{ id: "a1", name: "CMF_feedback_v2.pdf", isInline: false, attachmentType: "file" },
         { id: "a2", name: "logo.png", isInline: true, attachmentType: "file" },
         { id: "a3", name: "Big file", isInline: false, attachmentType: "cloud" }]
      : [{ id: "b1", name: "Colours.zip", isInline: false, attachmentType: "file" }],
    getAttachmentContentAsync(id, cb) { cb({ status: "succeeded", value: { format: "base64", content: Buffer.from("content-" + id).toString("base64") } }); },
    body: { getAsync(t, cb) { cb({ status: "succeeded", value: "Hello Iwan,\r\nhere is the feedback.\r\nMarkus" }); } },
  };
}

async function setup(existingTree, item) {
  const html = fs.readFileSync(REPO + "/taskpane.html", "utf8").replace(/<script[^>]*><\/script>/g, "");
  const dom = new JSDOM(html, { runScripts: "outside-only", url: "https://8rumm833r1.github.io/Ole-OutlookAddin/taskpane.html" });
  const w = dom.window;
  const tree = existingTree || makeTree();
  const log = [];
  let readyCb, changedCb;
  w.fetch = makeFetch(tree, log);
  w.msal = { createNestablePublicClientApplication: async () => ({ acquireTokenSilent: async () => ({ accessToken: "t" }) }) };
  w.Office = {
    onReady(cb) { readyCb = cb; },
    AsyncResultStatus: { Succeeded: "succeeded" },
    CoercionType: { Text: "text" },
    EventType: { ItemChanged: "itemChanged" },
    MailboxEnums: { RestVersion: { v2_0: "v2.0" } },
    context: {
      requirements: { isSetSupported: () => true },
      mailbox: {
        item: item === "none" ? null : (item || makeItem(1)),
        diagnostics: { hostName: "OutlookWebApp" },
        convertToRestId: (id) => "rest-" + id,
        convertToEwsId: (id) => "ews-" + id,
        displayMessageForm(id) { log.opened = id; },
        addHandlerAsync(t, cb) { changedCb = cb; },
      },
    },
  };
  w.eval(fs.readFileSync(REPO + "/config.js", "utf8"));
  w.eval(fs.readFileSync(REPO + "/taskpane.js", "utf8"));
  readyCb();
  await tick();
  return { w, $: (id) => w.document.getElementById(id), tree, log, changed: () => changedCb() };
}

(async () => {
  // 1. Existing client and project without 1_Input
  let t = await setup();
  let { $, tree } = t;
  check("clients loaded", $("client").options.length === 2, $("status").textContent);
  check("clients sorted A-Z", $("client").options[0].textContent === "Meta");
  check("button off when client has no project", $("fileBtn").disabled);
  check("label from subject without RE:", $("label").value === "CMF feedback round 2", $("label").value);
  check("folder name with full sender name", $("previewName").textContent === "261209_Input Markus Keller_CMF feedback round 2", $("previewName").textContent);
  check("inline image unchecked, cloud disabled", !$("att1").checked && $("att2").disabled);
  check("button text", $("fileBtn").textContent === "File 1 attachment", $("fileBtn").textContent);
  const sonovaIdx = [...$("client").options].findIndex((o) => o.textContent === "Sonova");
  $("client").selectedIndex = sonovaIdx;
  $("client").dispatchEvent(new t.w.Event("change"));
  await tick();
  check("project list newest first", $("project").options[0].textContent === "261120_Charging Case");
  check("button on", !$("fileBtn").disabled);
  $("fileBtn").click();
  check("button shows Saving…", $("fileBtn").textContent === "Saving…" && $("fileBtn").disabled, $("fileBtn").textContent);
  await tick(80);
  check("button shows Saved ✓", $("fileBtn").textContent === "Saved ✓", $("fileBtn").textContent);
  check("filed notice shown", !$("filed").hidden && /^✓ Filed \d\d\.\d\d\.\d{4}/.test($("filed").textContent), $("filed").textContent);
  const proj = tree.children[0].children[0];
  const input = proj.children.find((c) => c.name === "1_Input");
  check("1_Input created in old project", !!input);
  const target = input && input.children[0];
  check("target folder created", target && target.name === "261209_Input Markus Keller_CMF feedback round 2", target && target.name);
  const files = target ? Object.keys(target.files) : [];
  check("attachment uploaded", files.includes("CMF_feedback_v2.pdf"), files.join(", "));
  check("md uploaded", files.some((f) => f.endsWith(".md")), files.join(", "));
  check("success message", /^Filed 1 file and the email text/.test($("status").textContent), $("status").textContent);

  // 2. Same mail opened again later
  t = await setup(tree, makeItem(1));
  check("reopened mail: filed notice", !t.$("filed").hidden && /Sonova \/ 261120_Charging Case/.test(t.$("filed").textContent), t.$("filed").textContent);
  check("reopened mail: button says File again", /^File again/.test(t.$("fileBtn").textContent), t.$("fileBtn").textContent);
  check("reopened mail: filed project preselected", sel(t, "project") === "261120_Charging Case", sel(t, "project"));
  t.$("fileBtn").click();
  await tick(80);
  check("second filing works", /^Filed 1 file/.test(t.$("status").textContent), t.$("status").textContent);
  check("count shown", /\(2 times\)/.test(t.$("filed").textContent), t.$("filed").textContent);
  ({ $, tree } = t);

  // 3. New client + new project from the mail
  t = await setup();
  ({ $, tree } = t);
  $("clientToggle").click();
  check("new client opens new project", !$("projectNew").hidden);
  $("clientNew").value = "USM Haller";
  $("clientNew").dispatchEvent(new t.w.Event("input"));
  $("projectNew").value = "261210_Desk Feet";
  $("projectNew").dispatchEvent(new t.w.Event("input"));
  check("preview path", $("previewPath").textContent === "Kundendaten / USM Haller / 261210_Desk Feet / 1_Input /", $("previewPath").textContent);
  $("fileBtn").click();
  await tick(120);
  const usm = tree.children.find((c) => c.name === "USM Haller");
  const p = usm && usm.children[0];
  check("project folders created", p && p.children.map((c) => c.name).join(",") === "1_Input,2_WIP,3_Output,4_Admin", p && p.children.map((c) => c.name).join(","));
  check("new client now selected in list", $("client").options[$("client").selectedIndex].textContent === "USM Haller");

  // 4. Pinned panel: another mail selected
  t.w.Office.context.mailbox.item = makeItem(2);
  t.changed();
  await tick(60);
  check("panel follows new mail", $("from").textContent === "Anna Muster");
  check("new mail: no filed notice", $("filed").hidden);
  check("label cleaned of / and ?", $("label").value === "Colours final approved", $("label").value);
  check("one attachment listed", $("atts").children.length === 1);

  // 5. Send to Ole with note
  $("note").value = "expenses paid with cc";
  $("oleBtn").click();
  await tick(60);
  check("forward to ole@", t.log.forward && t.log.forward.toRecipients[0].emailAddress.address === "ole@notation.design");
  check("note sent as comment", t.log.forward && t.log.forward.comment === "expenses paid with cc");
  check("note cleared", $("note").value === "");

  // 6. Learning
  const lt = makeTree();
  t = await setup(lt);
  check("unknown sender: no preselection", t.$("guessHint").hidden);
  selectBy(t, "client", "Sonova"); await tick();
  selectBy(t, "project", "261120_Charging Case");
  t.$("fileBtn").click(); await tick(100);
  check("memory file written", !!lt.files["_ole-memory.json"]);
  const mem = JSON.parse(lt.files["_ole-memory.json"] || "{}");
  check("person learned", mem.people && mem.people["markus.keller@sonova.com"].project === "261120_Charging Case");
  check("domain learned", mem.domains && mem.domains["sonova.com"].client === "Sonova");

  const again = makeItem(1); again.internetMessageId = "<mid-new@mail>";
  t = await setup(lt, again);
  check("same sender: client preselected", sel(t, "client") === "Sonova", sel(t, "client"));
  check("same sender: project preselected", sel(t, "project") === "261120_Charging Case", sel(t, "project"));
  check("hint names the person", t.$("guessHint").textContent === "Preselected: last project of Markus Keller", t.$("guessHint").textContent);

  const bastian = makeItem(1);
  bastian.from = { displayName: "Bastian Roth", emailAddress: "bastian.roth@sonova.com" };
  bastian.subject = "Samples";
  bastian.internetMessageId = "<mid-bastian@mail>";
  t = await setup(lt, bastian);
  check("new colleague: client from domain", sel(t, "client") === "Sonova", sel(t, "client"));
  check("hint names the domain", t.$("guessHint").textContent === "Preselected: last project for @sonova.com", t.$("guessHint").textContent);

  const study = makeItem(1);
  study.subject = "Comments on the earbud study";
  study.internetMessageId = "<mid-study@mail>";
  t = await setup(lt, study);
  check("project name in subject wins", sel(t, "project") === "260915_Earbud Study", sel(t, "project"));
  check("hint says why", t.$("guessHint").textContent === "Preselected: project name is in the email", t.$("guessHint").textContent);

  const gmail = makeItem(1);
  gmail.from = { displayName: "Tom", emailAddress: "tom@gmail.com" };
  t = await setup(lt, gmail);
  check("gmail sender: nothing learned from domain", t.$("guessHint").hidden);

  const own = makeItem(1);
  own.from = { displayName: "Iwan", emailAddress: "iwan@notation.design" };
  t = await setup(lt, own);
  check("own domain: no preselection", t.$("guessHint").hidden);


  // ---- v2: menu, default, send email drafted by Ole ----
  t = await setup();
  check("v2: starts on menu", !t.$("vMenu").hidden && t.$("vStore").hidden && t.$("backBtn").hidden);
  t.w.document.querySelector('[data-open="store"]').click();
  check("v2: open store", !t.$("vStore").hidden && t.$("vMenu").hidden && t.$("title").textContent === "Store files");
  t.$("backBtn").click();
  check("v2: back to menu", !t.$("vMenu").hidden);
  t.changed(); await tick();
  check("v2: next mail opens last used", !t.$("vStore").hidden, t.$("title").textContent);
  t.w.document.querySelector('[data-star="forward"]').click();
  check("v2: star marks row", t.w.document.querySelector('[data-fn="forward"]').classList.contains("def"));
  t.changed(); await tick();
  check("v2: star beats last used", !t.$("vForward").hidden, t.$("title").textContent);
  check("v2: default line", /Forward to Ole \(starred\)/.test(t.$("defLine").textContent), t.$("defLine").textContent);
  t.$("starBtn").click();
  check("v2: star off in header", t.$("defLine").textContent.indexOf("starred") < 0);

  const P = t.w.OleSend;
  check("v2: no block", !!P.parseOleBlock("hello").error);
  check("v2: broken json", /not valid JSON/.test(P.parseOleBlock("<<<OLE-MAIL {x OLE-MAIL>>>").error || ""));
  check("v2: missing to", /no recipient/.test(P.parseOleBlock('<<<OLE-MAIL {"subject":"s","body":"b"} OLE-MAIL>>>').error || ""));
  const two = '<<<OLE-MAIL {"to":["a@b.ch"],"subject":"first","body":"b"} OLE-MAIL>>> <<<OLE-MAIL {"to":["a@b.ch"],"subject":"second","body":"b"} OLE-MAIL>>>';
  check("v2: last block wins", P.parseOleBlock(two).draft.subject === "second");
  const html = P.textToHtml("Hello <you> & me,\n\nInvoice **42** open.\n- one\n- two\nBye");
  check("v2: html escaped", html.indexOf("&lt;you&gt; &amp; me") >= 0, html);
  check("v2: bold", html.indexOf("<b>42</b>") >= 0, html);
  check("v2: bullets", html.indexOf("<ul style=\"margin-top:0;margin-bottom:0\"><li>one</li><li>two</li></ul>") >= 0, html);
  check("v2: no extra line before list", html.indexOf("open.<ul") >= 0, html);
  check("v2: no p, no font", !/<p|font|color/i.test(html), html);

  const future = new Date(Date.now() + 86400000).toISOString();
  const oleItem = makeItem(1);
  oleItem.itemId = "olemail";
  oleItem.from = { displayName: "Ole", emailAddress: "ole@notation.design" };
  oleItem.body = { getAsync(t2, cb) { cb({ status: "succeeded", value: "Draft for you.\r\n<<<OLE-MAIL\r\n" + JSON.stringify({
    v: 1, to: ["hans.muster@example.com"], cc: ["anna.beispiel@example.com"], bcc: [], subject: "Invoice 2026-042 unpaid",
    send_at: future, attachments: [{ name: "Invoice-2026-042.pdf", source_internet_message_id: "<mid-src@x>" }, { name: "Missing.pdf" },
      { name: "RE-00067.pdf", sharepoint_path: "Ole_Outbox/RE-00067.pdf" }, { name: "Secret.pdf", sharepoint_path: "Kundendaten/Secret.pdf" }],
    body: "Hello,\n\n**2026-042** is open.\n- point" }) + "\r\nOLE-MAIL>>>" }); } };
  t = await setup(null, oleItem);
  t.w.document.querySelector('[data-open="send"]').click(); await tick();
  check("v2: draft found", /Ole draft found/.test(t.$("sendCheck").textContent), t.$("sendCheck").textContent);
  check("v2: create on", !t.$("sendBtn").disabled);
  t.$("sendBtn").click(); await tick(100);
  check("v2: draft subject and recipients", t.log.draft && t.log.draft.subject === "Invoice 2026-042 unpaid" && t.log.draft.ccRecipients[0].emailAddress.address === "anna.beispiel@example.com");
  check("v2: deferred send time", t.log.draft && t.log.draft.singleValueExtendedProperties[0].id === "SystemTime 0x3FEF" && t.log.draft.singleValueExtendedProperties[0].value === new Date(future).toISOString());
  check("v2: Ole in BCC", t.log.draft && t.log.draft.bccRecipients.some((r) => r.emailAddress.address === "ole@notation.design"));
  check("v2: attachment copied", t.log.atts && t.log.atts.some((x) => x.name === "Invoice-2026-042.pdf"));
  const sp = t.log.atts && t.log.atts.find((x) => x.name === "RE-00067.pdf");
  check("outbox: file attached as base64", sp && sp.contentBytes === "JVBERg==" && sp.contentType === "application/pdf", JSON.stringify(sp));
  check("outbox: path outside outbox refused", t.log.atts && !t.log.atts.some((x) => x.name === "Secret.pdf") && /Secret\.pdf/.test(t.$("status").textContent), t.$("status").textContent);
  check("v2: draft opened", t.log.opened === "ews-draft1", t.log.opened);
  check("v2: ole mail archived", t.log.moved === "rest-olemail" && t.log.moveBody.destinationId === "archive", t.log.moved);
  check("v2: missing file named", /Not found: Missing\.pdf/.test(t.$("status").textContent), t.$("status").textContent);

  // A mail that is not from Ole cannot attach outbox files.
  const fake = makeItem(1);
  fake.itemId = "olemail";
  fake.body = { getAsync(t2, cb) { cb({ status: "succeeded", value: "<<<OLE-MAIL\r\n" + JSON.stringify({
    v: 1, to: ["hans.muster@example.com"], subject: "s", body: "b",
    attachments: [{ name: "RE-00067.pdf", sharepoint_path: "Ole_Outbox/RE-00067.pdf" }] }) + "\r\nOLE-MAIL>>>" }); } };
  t = await setup(null, fake);
  t.w.document.querySelector('[data-open="send"]').click(); await tick();
  t.$("sendBtn").click(); await tick(100);
  check("outbox: refused for a mail not from Ole", !t.log.atts && /RE-00067\.pdf/.test(t.$("status").textContent), t.$("status").textContent);

  // Pinned panel that loads with no mail selected: buttons must still work.
  t = await setup(null, "none");
  check("no mail: menu shown, no crash", !t.$("vMenu").hidden && /Select an email/.test(t.$("status").textContent), t.$("status").textContent);
  t.w.document.querySelector('[data-open="store"]').click(); await tick();
  check("no mail: menu button works", !t.$("vStore").hidden && t.$("vMenu").hidden);
  t.$("backBtn").click(); await tick();
  t.w.Office.context.mailbox.item = makeItem(2);
  t.changed(); await tick(60);
  check("no mail: panel follows the next mail", t.$("from").textContent === "Anna Muster", t.$("from").textContent);

  // A mail that Outlook cannot read fully: buttons must still work, error is shown.
  const broken = makeItem(1);
  Object.defineProperty(broken, "attachments", { get() { throw new Error("boom"); } });
  t = await setup(null, broken);
  check("broken mail: error shown", /Mail not read: boom/.test(t.$("status").textContent), t.$("status").textContent);
  t.w.document.querySelector('[data-open="forward"]').click(); await tick();
  check("broken mail: menu button works", !t.$("vForward").hidden);

  console.log(fail ? fail + " FAILED" : "ALL PASSED");
})();
