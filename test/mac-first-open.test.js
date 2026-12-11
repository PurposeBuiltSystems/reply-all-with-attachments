/* Outlook for Mac can initialize its compose window from the first draft snapshot. */
"use strict";
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const test = require("node:test");
const vm = require("node:vm");

const command = fs.readFileSync(path.join(__dirname, "../src/commands/commands.js"), "utf8");
const graphFile = "#microsoft.graph.fileAttachment";

function pdf(id, name, data = Buffer.from("%PDF-1.4\n" + id + "\n%%EOF")) {
  return { "@odata.type": graphFile, id, name, contentType: "application/pdf",
    size: data.length, contentBytes: data.toString("base64"), isInline: false };
}

function visibleFiles(files) {
  return files.filter(f => !f.isInline).map(f => [f.name, f.contentBytes]);
}

async function runReply(files, options = {}) {
  const platform = options.platform || "Mac";
  const creates = [], drafts = [], opens = [], uploads = [], notices = [], unexpected = [];
  let completionCount = 0, draftListReads = 0;
  const originalBody = "<html><body><p>Quoted message</p></body></html>";
  const signature = '<b>Test signature</b><img src="data:image/png;base64,YWJj">';
  function addAttachment(draft, file) {
    const row = { ...file, id: "attachment-" + (draft.files.length + 1) };
    draft.files.push(row);
    return row;
  }
  const item = {
    itemId: "source", attachments: files.map(f => ({ id: f.id, name: f.name, attachmentType: "file", size: f.size })),
    notificationMessages: { replaceAsync(key, notice) { notices.push(notice); } }
  };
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
    const [message, collection, id] = endpoint.split("/");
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
    atob: b64 => Buffer.from(b64, "base64").toString("binary"), TextEncoder,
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
