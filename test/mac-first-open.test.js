/* Outlook for Mac can initialize its compose window from the first draft snapshot. */
"use strict";
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const test = require("node:test");
const vm = require("node:vm");

const command = fs.readFileSync(path.join(__dirname, "../src/commands/commands.js"), "utf8");
const graphFile = "#microsoft.graph.fileAttachment";
const graphItem = "#microsoft.graph.itemAttachment";

function pdf(id, name, data = Buffer.from("%PDF-1.4\n" + id + "\n%%EOF")) {
  return { "@odata.type": graphFile, id, name, contentType: "application/pdf",
    size: data.length, contentBytes: data.toString("base64"), isInline: false };
}

function visibleFiles(files) {
  return files.filter(f => !f.isInline).map(f => [f.name, f.contentBytes]);
}

function attachedMessage(id, name = "Quote") {
  return { "@odata.type": graphItem, id, name, isInline: false, contentType: null };
}

function mimeBytes(label) {
  const nested = pdf("nested", "estimate.pdf");
  const lines = ["From: Sender <sender@example.test>", "Subject: Quote", "MIME-Version: 1.0",
    'Content-Type: multipart/mixed; boundary="parts"', "", "--parts",
    "Content-Type: text/plain; charset=iso-8859-1", "Content-Transfer-Encoding: 8bit", "", label + " café",
    "--parts", "Content-Type: application/pdf", 'Content-Disposition: attachment; filename="estimate.pdf"',
    "Content-Transfer-Encoding: base64", "", nested.contentBytes, "--parts--", ""];
  return Buffer.from(lines.join("\r\n"), "latin1");
}

async function runReply(files, options = {}) {
  const platform = options.platform || "Mac";
  const creates = [], drafts = [], opens = [], uploads = [], notices = [], unexpected = [];
  let completionCount = 0, draftListReads = 0;
  const originalBody = options.body || "<html><body><p>Quoted message</p></body></html>";
  const signature = '<b>Test signature</b><img src="data:image/png;base64,YWJj">';
  function addAttachment(draft, file) {
    const row = { ...file, id: "attachment-" + (draft.files.length + 1) };
    draft.files.push(row);
    return row;
  }
  const item = {
    itemId: "source", attachments: options.officeAttachments || files.map(f => ({ id: f.id, name: f.name,
      attachmentType: f["@odata.type"] === graphItem ? "item" : "file", size: f.size })),
    notificationMessages: { replaceAsync(key, notice) { notices.push(notice); } }
  };
  if (options.officeContent) {
    item.getAttachmentContentAsync = (id, cb) => cb({ status: "succeeded", value: options.officeContent[id] });
  }
  const mailbox = {
    item, diagnostics: { hostName: "Outlook", hostVersion: "16.110" },
    convertToRestId: id => id, convertToEwsId: id => id,
    displayMessageFormAsync(id, cb) {
      const draft = drafts.find(d => d.id === id);
      assert.ok(draft);
      opens.push({ id, files: platform === "Mac" ? draft.initialFiles : draft.files.slice() });
      cb({ status: "succeeded" });
    }
  };
  function response(status, body) {
    return { ok: status >= 200 && status < 300, status, headers: { get: () => null },
      json: async () => body, text: async () => JSON.stringify(body) };
  }
  async function fetch(url, req) {
    const { pathname, searchParams } = new URL(url);
    const endpoint = pathname.replace("/v1.0/me/messages/", "");
    const body = req.body && JSON.parse(req.body);
    if (req.method === "POST" && endpoint === "source/createReplyAll") {
      const attached = body?.message?.attachments || [];
      creates.push({ files: attached, length: Buffer.byteLength(req.body || "") });
      if (attached.length && options.rejectEnriched === 400) {
        return response(400, { error: { code: "ErrorInvalidRequest", message: "Attachment data is unsupported" } });
      }
      if (attached.length && options.rejectEnriched === 413) {
        return response(413, { error: { code: "ErrorMessageSizeExceeded", message: "Request too large" } });
      }
      const draft = { id: "reply-" + (drafts.length + 1), files: [], content: originalBody };
      drafts.push(draft);
      attached.forEach(f => addAttachment(draft, f));
      draft.initialFiles = draft.files.slice();
      // A 503 can reach the client after Exchange has committed the draft.
      if (attached.length && options.rejectEnriched === 503) {
        return response(503, { error: { code: "ServiceUnavailable" } });
      }
      return response(201, { id: draft.id, body: { contentType: "HTML", content: draft.content } });
    }
    const [message, collection, id, suffix] = endpoint.split("/");
    if ((req.method || "GET") === "GET" && message === "source" && collection === "attachments" && suffix === "$value") {
      const raw = options.mime?.[decodeURIComponent(id)];
      if (!raw) { return response(404, {}); }
      return { ok: true, status: 200, headers: { get: key => key.toLowerCase() === "content-type" ?
        (options.mimeType || "application/octet-stream") : null }, arrayBuffer: async () => Uint8Array.from(raw).buffer };
    }
    const draft = drafts.find(d => d.id === message);
    if (req.method === "POST" && draft && collection === "attachments" && !id) {
      uploads.push(body);
      return response(201, addAttachment(draft, body));
    }
    if (req.method === "PATCH" && draft && !collection) {
      draft.content = body.body.content;
      return response(200, { id: draft.id });
    }
    if (req.method === "GET" && (draft || message === "source")) {
      if (!collection) {
        return response(200, { id: message, body: { contentType: "HTML", content: draft ? draft.content : originalBody } });
      }
      if (collection === "attachments") {
        const rows = draft ? draft.files : files;
        if (id) {
          const row = rows.find(r => r.id === decodeURIComponent(id));
          return response(row ? 200 : 404, row || {});
        }
        if (draft && ++draftListReads <= (options.staleReads || 0)) {
          return response(200, { value: [] });
        }
        const select = searchParams.get("$select");
        return response(200, { value: rows.map(row => select ?
          Object.fromEntries(Object.entries(row).filter(([k]) => k === "@odata.type" || select.split(",").includes(k))) :
          { ...row }) });
      }
    }
    unexpected.push(req.method + " " + endpoint);
    throw new Error("Unexpected Graph request " + unexpected.at(-1));
  }
  const context = {
    fetch, setTimeout(fn, ms) { if (ms < 10000) { fn(); } return 1; }, clearTimeout() {},
    atob: b64 => Buffer.from(b64, "base64").toString("binary"),
    btoa: binary => Buffer.from(binary, "binary").toString("base64"), TextEncoder, TextDecoder,
    SignatureLayout: { prepare: html => html },
    Office: { onReady() {}, actions: { associate() {} }, AsyncResultStatus: { Succeeded: "succeeded" },
      PlatformType: { Mac: "Mac" }, MailboxEnums: { RestVersion: { v2_0: "v2" },
        ItemNotificationMessageType: { ErrorMessage: "error", InformationalMessage: "info" } },
      context: { platform, mailbox, roamingSettings: { get(key) {
        if (options.signature && key === "raa.sig.meta") { return 1; }
        return options.signature && key === "raa.sig.0" ? signature : null;
      } } } }
  };
  vm.runInNewContext(command, context);
  context.getToken = async () => "token";
  await context.replyAllWithAttachments({ completed() { completionCount++; } });
  assert.deepEqual(unexpected, []);
  assert.equal(completionCount, 1);
  return { creates, drafts, opens, uploads, notices, draftListReads };
}

const ordinary = [pdf("proposal", "proposal.pdf"), pdf("sample", "sample.pdf")];

const screenshot = { "@odata.type": graphFile, id: "photo", name: "image001.PNG", contentType: "image/png",
  contentBytes: "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAAAAAA6fptVAAAACklEQVR4nGNgAAAAAgABSK+kcQAAAABJRU5ErkJggg==" };

test("Mac keeps a listed PNG separate from a same-name quoted logo and the new signature on first open", async () => {
  const picture = { ...screenshot, isInline: true, contentId: "download@example.test", contentType: "application/octet-stream" };
  const logo = { ...screenshot, id: "logo", contentId: "brand@example.test", isInline: false, contentBytes: "YWJj" };
  const result = await runReply([logo, picture, ordinary[0]], {
    signature: true, staleReads: 1,
    body: '<img src="cid:brand%40example.test"><a href="cid:download%40example.test">Download</a>',
    officeAttachments: [
      { id: "office-logo", attachmentType: "file", name: logo.name, isInline: true },
      { id: "office-photo", attachmentType: "file", name: picture.name, isInline: false }
    ]
  });
  assert.equal(result.opens.length, 1);
  assert.deepEqual(visibleFiles(result.opens[0].files), visibleFiles([screenshot, ordinary[0]]));
  assert.equal(result.drafts[0].files.filter(f => f.isInline).length, 1);
  assert.match(result.drafts[0].content, /cid:brand%40example.test/);
  assert.equal(result.notices.at(-1).persistent, false, result.notices.at(-1).message);
});

test("Mac uses the attachment list when Graph flags a visible PNG as inline and no Office bytes are available", async () => {
  const image = { ...screenshot, contentId: "screen", isInline: true };
  const result = await runReply([image], { officeAttachments: [
    { id: "ews-local", name: image.name, attachmentType: "file", isInline: false }
  ] });
  assert.deepEqual(visibleFiles(result.opens[0].files), visibleFiles([screenshot]));
  assert.equal(result.notices.at(-1).persistent, false, result.notices.at(-1).message);
});

test("Mac puts a PNG listed only by Office on the first draft alongside the attached email", async () => {
  const raw = mimeBytes("Attached");
  const image = { id: "local", name: "drawing", contentType: "image/png", isInline: false, attachmentType: "file" };
  const result = await runReply([attachedMessage("mail")], {
    officeAttachments: [image], officeContent: { local: { format: "Base64", content: screenshot.contentBytes } },
    mime: { mail: raw }
  });
  assert.deepEqual(visibleFiles(result.opens[0].files),
    [["Quote.eml", raw.toString("base64")], ["drawing", screenshot.contentBytes]]);
  assert.equal(result.notices.at(-1).persistent, false, result.notices.at(-1).message);
});

test("Mac displays both PDFs on the first open and preserves the signature and quote", async () => {
  const result = await runReply(ordinary, { signature: true, staleReads: 1 });
  assert.equal(result.drafts.length, 1);
  assert.equal(result.opens.length, 1);
  assert.deepEqual(visibleFiles(result.opens[0].files), visibleFiles(ordinary));
  assert.deepEqual(visibleFiles(result.uploads), [], "delayed attachment reads must not duplicate files");
  assert.deepEqual(visibleFiles(result.drafts[0].files), visibleFiles(ordinary));
  assert.match(result.drafts[0].content, /Test signature/);
  assert.match(result.drafts[0].content, /Quoted message/);
  const logos = result.drafts[0].files.filter(f => f.isInline);
  assert.equal(logos.length, 1);
  assert.ok(result.drafts[0].content.includes("cid:" + logos[0].contentId));
  assert.equal(result.notices.at(-1).persistent, false, result.notices.at(-1).message);
});

test("same-name PDFs retain both sets of original bytes at first open", async () => {
  const sameName = [pdf("one", "plan.pdf"), pdf("two", "plan.pdf")];
  const result = await runReply(sameName, { staleReads: 2 });
  assert.equal(result.opens.length, 1);
  assert.deepEqual(visibleFiles(result.opens[0].files), visibleFiles(sameName));
  assert.deepEqual(visibleFiles(result.drafts[0].files), visibleFiles(sameName));
});

for (const platform of ["Mac", "PC"]) {
  test(platform + " opens the reply with both same-subject emails, their nested PDFs, and the original PDF", async () => {
    const one = attachedMessage("mail/1+="), two = attachedMessage("mail/2+=");
    const mime = { [one.id]: mimeBytes("First"), [two.id]: mimeBytes("Second") };
    const result = await runReply([ordinary[0], one, two], { platform, mime, signature: true,
      mimeType: platform === "Mac" ? "application/octet-stream" : "message/rfc822" });
    const expected = [[ordinary[0].name, ordinary[0].contentBytes], ...[one, two].map(
      item => ["Quote.eml", mime[item.id].toString("base64")])];
    const copied = platform === "Mac" ? result.creates[0].files : result.uploads;
    const mail = copied.filter(f => f.name === "Quote.eml");
    assert.equal(mail.length, 2);
    assert.ok(mail.every(f => f["@odata.type"] === graphFile && f.contentType === "message/rfc822" && !f.isInline));
    assert.deepEqual(visibleFiles(copied), expected);
    assert.equal(result.opens.length, 1);
    assert.deepEqual(visibleFiles(result.opens[0].files), expected);
    assert.equal(result.drafts.length, 1);
    assert.match(result.drafts[0].content, /Test signature/);
    assert.equal(result.notices.at(-1).persistent, false, result.notices.at(-1).message);
  });
}

for (const [description, raw] of [
  ["an unreadable attached item", undefined],
  ["a contact card", "BEGIN:VCARD\r\nVERSION:3.0\r\nFN:Contact\r\nEND:VCARD\r\n"],
  ["a calendar event", "BEGIN:VCALENDAR\r\nBEGIN:VEVENT\r\nSUMMARY:Event\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n"],
  ["an invalid MIME message", "Not a MIME message\r\n\r\nNot an attachment."]
]) {
  test("Mac keeps the readable PDF on first open and identifies " + description, async () => {
    const bad = attachedMessage("bad", "Uncopied");
    const result = await runReply([bad, ordinary[0]], { mime: { bad: raw && Buffer.from(raw) } });
    assert.equal(result.opens.length, 1);
    assert.deepEqual(visibleFiles(result.opens[0].files), visibleFiles([ordinary[0]]));
    const warning = result.notices.at(-1);
    assert.equal(warning.persistent, true, warning.message);
    assert.match(warning.message, /1 unconfirmed/i);
    assert.match(warning.message, /Uncopied/);
  });
}

test("inline .msg and .eml file attachments remain visible in the reply", async () => {
  const files = ["mail.msg", "mail.eml"].map(name => ({ ...ordinary[0], id: name, name, isInline: true,
    contentType: "application/octet-stream", contentBytes: Buffer.from(name).toString("base64") }));
  const result = await runReply(files);
  assert.deepEqual(visibleFiles(result.opens[0].files), files.map(f => [f.name, f.contentBytes]));
  assert.equal(result.notices.at(-1).persistent, false, result.notices.at(-1).message);
});

test("a message listed only by Office is attached from its Eml text with UTF-8 preserved", async () => {
  const content = "From: sender@example.test\r\nSubject: Quote\r\nContent-Type: text/plain; charset=utf-8\r\n\r\nRésumé";
  const result = await runReply([], { officeAttachments: [{ id: "office", name: "Quote", attachmentType: "item" }],
    officeContent: { office: { format: "eml", content } } });
  assert.deepEqual(visibleFiles(result.opens[0].files), [["Quote.eml", Buffer.from(content).toString("base64")]]);
  assert.equal(result.notices.at(-1).persistent, false, result.notices.at(-1).message);
});

test("an empty Office list cannot hide the only attached message from the first Mac draft", async () => {
  const mail = { ...attachedMessage("only", "Re: A/B.msg"), isInline: true };
  const longHeaders = Buffer.from(("X-Diagnostic: " + "x".repeat(900) + "\r\n").repeat(20));
  const raw = Buffer.concat([longHeaders, mimeBytes("Attached")]);
  const result = await runReply([mail], { officeAttachments: [], mime: { only: raw } });
  assert.deepEqual(visibleFiles(result.opens[0].files), [["Re_ A_B.eml", raw.toString("base64")]]);
  assert.equal(result.notices.at(-1).persistent, false, result.notices.at(-1).message);
});

test("same-subject email recovery tolerates different MIME line endings without guessing from partial data", async () => {
  const known = "From: sender@example.test\nSubject: Quote\n\nOriginal";
  const extra = known + " with updates";
  const graph = Buffer.from(known.replace(/\n/g, "\r\n"));
  for (const complete of [true, false]) {
    const result = await runReply([attachedMessage("graph")], { mime: { graph },
      officeAttachments: ["old", "new"].map(id => ({ id, name: "Quote", attachmentType: "item" })),
      officeContent: { old: { format: "Eml", content: known }, new: complete && { format: "Eml", content: extra } } });
    assert.deepEqual(visibleFiles(result.opens[0].files), (complete ? [known, extra] : [graph])
      .map(content => ["Quote.eml", Buffer.from(content).toString("base64")]));
    assert.equal(result.notices.at(-1).persistent, !complete);
  }
});

test("an Office recovery listed before the known email does not get lost or duplicated", async () => {
  const mail = attachedMessage("graph");
  const known = "From: sender@example.test\r\nSubject: Quote\r\n\r\nOriginal";
  const extra = known + " with updates";
  const result = await runReply([mail], { mime: { graph: Buffer.from(known) },
    officeAttachments: ["new", "old"].map(id => ({ id, name: "Quote", attachmentType: "item" })),
    officeContent: { new: { format: "Eml", content: extra }, old: { format: "Eml", content: known } } });
  assert.deepEqual(visibleFiles(result.opens[0].files),
    [known, extra].map(content => ["Quote.eml", Buffer.from(content).toString("base64")]));
  assert.equal(result.notices.at(-1).persistent, false, result.notices.at(-1).message);
});

test("a failed Graph export falls back only to EML from the selected Outlook item", async () => {
  const mail = attachedMessage("graph");
  const content = "From: sender@example.test\r\nSubject: Quote\r\n\r\nFallback";
  for (const format of ["eml", "url", "iCalendar", "base64"]) {
    const result = await runReply([mail], { officeAttachments: [{ id: "local", name: mail.name, attachmentType: "item" }],
      officeContent: { local: { format, content } } });
    assert.deepEqual(visibleFiles(result.opens[0].files),
      format === "eml" ? [["Quote.eml", Buffer.from(content).toString("base64")]] : []);
    assert.equal(result.notices.at(-1).persistent, format !== "eml");
  }
});

test("the non-Mac command keeps its normal draft and attachment sequence", async () => {
  const result = await runReply(ordinary, { platform: "PC" });
  assert.equal(result.creates.length, 1);
  assert.equal(result.creates[0].files.length, 0);
  assert.deepEqual(visibleFiles(result.uploads), visibleFiles(ordinary));
  assert.deepEqual(visibleFiles(result.opens[0].files), visibleFiles(ordinary));
});

test("a combined payload over the Graph request limit still saves both files", async () => {
  const large = [pdf("one", "one.pdf", Buffer.alloc(1800000, 1)), pdf("two", "two.pdf", Buffer.alloc(1800000, 2))];
  const result = await runReply(large);
  assert.ok(result.creates.every(c => c.length <= 4 * 1024 * 1024), "limit includes Base64 expansion");
  assert.equal(result.drafts.length, 1);
  assert.equal(result.opens.length, 1);
  assert.deepEqual(visibleFiles(result.drafts[0].files), visibleFiles(large));
});

for (const status of [400, 413]) {
  test("confirmed HTTP " + status + " rejection falls back to one complete draft", async () => {
    const result = await runReply(ordinary, { rejectEnriched: status });
    assert.deepEqual(result.creates.map(c => c.files.length), [2, 0]);
    assert.equal(result.drafts.length, 1);
    assert.equal(result.opens.length, 1);
    assert.deepEqual(visibleFiles(result.uploads), visibleFiles(ordinary));
  });
}

test("an ambiguous HTTP 503 during creation does not produce a second draft", async () => {
  const result = await runReply(ordinary, { rejectEnriched: 503 });
  assert.deepEqual(result.creates.map(c => c.files.length), [2]);
  assert.equal(result.drafts.length, 1);
  assert.equal(result.opens.length, 0);
  assert.equal(result.uploads.length, 0);
  assert.match(result.notices.at(-1).message, /Drafts/i);
});
