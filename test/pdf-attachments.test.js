/* Run the real command against a simulated source message and saved reply. */
"use strict";
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const test = require("node:test");
const vm = require("node:vm");
const command = fs.readFileSync(path.join(__dirname, "../src/commands/commands.js"), "utf8");

function pdf(n, overrides = {}) {
  const bytes = Buffer.from("%PDF-1.4\n" + n + "\n%%EOF");
  return {
    "@odata.type": "#microsoft.graph.fileAttachment", id: "source-" + n, name: "file" + n + ".pdf",
    contentType: "application/pdf", size: bytes.length, contentBytes: bytes.toString("base64"),
    isInline: false, ...overrides
  };
}

function png(n, overrides = {}) {
  // Two one-pixel PNGs of equal size with different pixel values.
  const contentBytes = [
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAAAAAA6fptVAAAACklEQVR4nGNgAAAAAgABSK+kcQAAAABJRU5ErkJggg==",
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAAAAAA6fptVAAAACklEQVR4nGNgBAAAAwACS/Xd6gAAAABJRU5ErkJggg=="
  ][n - 1];
  return {
    "@odata.type": "#microsoft.graph.fileAttachment", id: "png-" + n, name: "photo" + n + ".png",
    contentType: "image/png", size: Buffer.from(contentBytes, "base64").length, contentBytes, isInline: false, ...overrides
  };
}

async function reply(files, { existing = [], nextPage = [], hideUpload = false, officeFiles, officeRead,
  graphDetails = [], rawMail = new Map(), rejectUpload } = {}) {
  const writes = [], notices = [], opens = [], draft = existing.slice(), officeReads = [], chunks = [];
  function saveCopy(file) {
    if (hideUpload !== true && hideUpload !== file.name) { draft.push(file); }
  }
  let session;
  let completed = 0, creations = 0;
  const content = '<img src="cid:logo"><a href="cid:document">Document</a>';
  const context = {
    atob: text => Buffer.from(text, "base64").toString("binary"),
    btoa: text => Buffer.from(text, "binary").toString("base64"), TextDecoder,
    setTimeout(fn, ms) { if (ms < 10000) { fn(); } return 1; }, clearTimeout() {},
    Office: { onReady() {}, actions: { associate() {} }, AsyncResultStatus: { Succeeded: "succeeded" },
      MailboxEnums: { RestVersion: { v2_0: "v2" }, ItemNotificationMessageType: { ErrorMessage: "error", InformationalMessage: "info" } },
      context: { roamingSettings: { get() { return null; } }, mailbox: {
        item: { itemId: "source", attachments: officeFiles,
          getAttachmentContentAsync: officeRead && ((id, cb) => { officeReads.push(id); cb(officeRead(id)); }),
          notificationMessages: { replaceAsync(key, notice) { notices.push(notice); } } },
        convertToRestId: id => id, convertToEwsId: id => id,
        displayMessageFormAsync(id, cb) { opens.push(id); cb({ status: "succeeded" }); }
      } } },
    fetch: async (url, opts) => {
      const { pathname, searchParams } = new URL(url);
      const endpoint = pathname.replace("/v1.0/me/messages/", "");
      let body;
      if (endpoint === "source/createReplyAll" && opts.method === "POST") {
        creations++; body = { id: "draft", body: { content } };
      } else if (endpoint === "draft/attachments/createUploadSession" && opts.method === "POST") {
        session = JSON.parse(opts.body).AttachmentItem;
        body = { uploadUrl: "https://outlook.office.com/upload" };
      } else if (url === "https://outlook.office.com/upload" && opts.method === "PUT") {
        chunks.push(Buffer.from(opts.body));
        const bytes = Buffer.concat(chunks);
        if (bytes.length < session.size) { return { ok: true, status: 200 }; }
        const file = { ...session, contentBytes: bytes.toString("base64") };
        writes.push(file);
        saveCopy({ ...file, id: "large-copy", isInline: false });
        return { ok: true, status: 201 };
      } else if (endpoint === "draft/attachments" && opts.method === "POST") {
        const file = JSON.parse(opts.body);
        writes.push(file);
        if (file.name === rejectUpload) { return { ok: false, status: 400, text: async () => "Rejected" }; }
        body = { id: "copy-" + writes.length, isInline: false, ...file };
        saveCopy(body);
      } else if (opts.method === "GET" && endpoint === "draft") {
        body = { body: { content } };
      } else if (opts.method === "GET" && /^(source|draft)\/attachments(\/|$)/.test(endpoint)) {
        const [message, , id, part] = endpoint.split("/");
        const rows = message === "draft" ? draft : searchParams.has("page") ? nextPage : files;
        if (message === "source" && part === "$value") {
          const bytes = rawMail.get(decodeURIComponent(id));
          assert.ok(bytes, "unknown raw attachment " + id);
          return { ok: true, status: 200, arrayBuffer: async () => bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.length) };
        } else if (id) {
          body = (message === "source" ? graphDetails.concat(rows) : rows).find(row => row.id === decodeURIComponent(id));
          assert.ok(body, "unknown attachment " + id);
        } else {
          const select = searchParams.get("$select");
          const fields = select && ["@odata.type", ...select.split(",")];
          body = { value: rows.map(row => fields ?
            Object.fromEntries(Object.entries(row).filter(([key]) => fields.includes(key))) : { ...row }) };
          if (message === "source" && nextPage.length && !searchParams.has("page")) {
            body["@odata.nextLink"] = "https://graph.microsoft.com/v1.0/me/messages/source/attachments?page=2";
          }
        }
      } else { throw new Error("Unexpected request " + opts.method + " " + url); }
      return { ok: true, status: opts.method === "POST" ? 201 : 200, json: async () => body };
    }
  };
  vm.runInNewContext(command, context);
  context.getToken = async () => "token";
  await context.replyAllWithAttachments({ completed() { completed++; } });
  assert.equal(creations, 1);
  assert.deepEqual(opens, ["draft"]);
  assert.equal(completed, 1);
  return { writes, notice: notices.at(-1), officeReads, chunkCount: chunks.length };
}

function checkCopies(result, expected) {
  assert.deepEqual(result.writes.map(f => [f.name, f.contentBytes, !!f.isInline]),
    expected.map(f => [f.name, f.contentBytes, false]), "only the expected files, as regular attachments");
  assert.equal(result.notice.persistent, false, result.notice.message);
}

for (const [scenario, flags, inlineOnDraft] of [
  ["marked inline", { isInline: true }],
  ["linked by content ID", { contentId: "document" }],
  ["identified only by MIME type", { name: "document", isInline: true }],
  ["identified only by extension", { name: "PLAN.PDF", contentType: "application/octet-stream", isInline: true }],
  ["already present only as an inline draft attachment", {}, true]
]) {
  test("copies both PDFs when the second is " + scenario, async () => {
    const first = pdf(1), second = pdf(2, flags);
    const logo = { "@odata.type": "#microsoft.graph.fileAttachment", id: "logo", name: "logo.png",
      contentType: "image/png", contentId: "logo", contentBytes: "YWJj", size: 3, isInline: false };
    const existing = [{ ...logo, id: "quoted-logo", isInline: true }];
    const inlineLogo = { ...logo, id: "signature", name: "signature.png", contentId: "signature", isInline: true };
    if (inlineOnDraft) { existing.push({ ...second, id: "inline-pdf", isInline: true }); }
    checkCopies(await reply([first, second, logo, inlineLogo], { existing }), [first, second]);
  });
}

test("same name and size without IDs do not collapse PDFs with different bytes", async () => {
  const files = [1, 2].map(n => pdf(n, { name: "plan.pdf", id: undefined }));
  checkCopies(await reply(files), files);
});

test("an inherited file cannot mask a missing upload with the same name", async () => {
  const files = [1, 2].map(n => pdf(n, { name: "plan.pdf" }));
  const result = await reply(files, { existing: [{ ...files[0], id: "inherited" }], hideUpload: true });
  assert.deepEqual(result.writes.map(f => f.contentBytes), [files[1].contentBytes]);
  assert.equal(result.notice.persistent, true);
  assert.match(result.notice.message, /plan\.pdf/);
});

test("a source ID repeated across Graph pages is copied only once", async () => {
  const first = pdf(1), second = pdf(2);
  checkCopies(await reply([first], { nextPage: [{ ...first }, second] }), [first, second]);
});

function officeFile(file) {
  return { id: "office-" + file.id, name: file.name, attachmentType: "file", size: file.size };
}
function success(file) {
  return { status: "succeeded", value: { format: "base64", content: file.contentBytes } };
}

for (const [scenario, flags] of [
  ["marked inline without a content ID", { isInline: true }],
  ["linked from the message by a CID hyperlink", { contentId: "document", isInline: true }]
]) {
  test("copies a PNG " + scenario + " as a visible attachment", async () => {
    const image = png(1, flags);
    checkCopies(await reply([image]), [image]);
  });
}

test("Office's inline PNG logo stays in the quoted body while the ordinary image is copied", async () => {
  const image = png(1), logo = png(2, { name: "logo.png", contentId: "logo", isInline: true });
  const result = await reply([image, logo], { existing: [{ ...logo, id: "quoted-logo" }],
    officeFiles: [officeFile(image), { ...officeFile(logo), isInline: true }], officeRead: () => success(logo) });
  assert.deepEqual(result.officeReads, []);
  checkCopies(result, [image]);
});

test("Outlook's file list distinguishes a visible PNG with a preview from a logo with missing Graph flags", async () => {
  const preview = png(1, { contentId: "logo", isInline: true });
  const logo = png(2, { name: "footer.png", isInline: false });
  const result = await reply([preview, logo], { officeFiles: [
    { ...officeFile(preview), isInline: false }, { ...officeFile(logo), isInline: true }
  ] });
  checkCopies(result, [preview]);
});

test("an inline draft copy cannot satisfy a missing visible PNG", async () => {
  const image = png(1);
  const result = await reply([image], { existing: [{ ...image, id: "inline", isInline: true }], hideUpload: true });
  assert.equal(result.writes.length, 1);
  assert.equal(result.notice.persistent, true);
  assert.match(result.notice.message, /1 unconfirmed \(photo1\.png\)/);
});

test("a PNG cloud link is flagged without fetching the link or copying a placeholder", async () => {
  const link = { "@odata.type": "#microsoft.graph.referenceAttachment", id: "link", name: "shared.png" };
  const result = await reply([link], { officeFiles: [{ ...officeFile(link), attachmentType: "cloud" }],
    officeRead: () => ({ status: "succeeded", value: { format: "url", content: "https://example.test/shared.png" } }) });
  assert.deepEqual(result.writes, []);
  assert.deepEqual(result.officeReads, []);
  assert.equal(result.notice.persistent, true);
  assert.match(result.notice.message, /1 unconfirmed \(shared\.png\)/);
});

test("reads a PNG missing from Graph from Outlook and attaches it with its image MIME type", async () => {
  const image = png(1);
  const result = await reply([], { officeFiles: [{ ...officeFile(image), isInline: false }],
    officeRead: () => success(image) });
  checkCopies(result, [image]);
  assert.deepEqual(result.officeReads, ["office-png-1"]);
  assert.equal(result.writes[0].contentType, "image/png");
});

test("recovers missing bytes for a same-name PNG without duplicating the known image", async () => {
  const first = png(1), second = png(2, { name: first.name });
  const result = await reply([first, { ...second, contentBytes: null }], {
    officeFiles: [officeFile(first), officeFile(second)],
    officeRead: id => success(id === "office-png-1" ? first : second)
  });
  checkCopies(result, [first, second]);
});

test("warns by name when Outlook cannot supply an Office-only PNG", async () => {
  const image = png(1), present = pdf(1);
  const result = await reply([present], { officeFiles: [officeFile(present), officeFile(image)],
    officeRead: () => ({ status: "failed" }) });
  assert.deepEqual(result.writes.map(f => f.name), [present.name]);
  assert.equal(result.notice.persistent, true);
  assert.match(result.notice.message, /photo1\.png/);
});

test("reads a second PDF missing from Graph directly from the selected Outlook message", async () => {
  const files = [pdf(1), pdf(2)];
  const result = await reply([files[0]], { officeFiles: files.map(officeFile), officeRead: () => success(files[1]) });
  assert.deepEqual(result.officeReads, ["office-source-2"]);
  checkCopies(result, files);
});

test("a missing same-name PDF is recovered by bytes even when Office lists the known file first", async () => {
  const files = [pdf(1, { name: "plan.pdf" }), pdf(2, { name: "PLAN.PDF" })];
  const result = await reply([files[0]], { officeFiles: files.map(officeFile),
    officeRead: id => {
      const result = success(files.find(f => officeFile(f).id === id));
      result.value.content += "\r\n";
      return result;
    } });
  checkCopies(result, files);
});

test("fetches a nonempty PDF by encoded Graph ID before falling back to Office", async () => {
  const files = [pdf(1), pdf(2, { id: "a/b+c=" })];
  const result = await reply([files[0], { ...files[1], contentBytes: "" }], {
    graphDetails: [files[1]], officeFiles: files.map(officeFile), officeRead: () => ({ status: "failed" })
  });
  checkCopies(result, files);
  assert.deepEqual(result.officeReads, []);
});

test("uses Outlook when neither Graph response contains the second PDF's bytes", async () => {
  const files = [pdf(1), pdf(2)];
  const result = await reply([files[0], { ...files[1], contentBytes: null }], {
    officeFiles: files.map(officeFile), officeRead: () => success(files[1])
  });
  checkCopies(result, files);
});

test("unavailable Office content and cloud URLs prompt a named warning without attaching a placeholder", async () => {
  const files = [pdf(1), pdf(2)];
  for (const officeRead of [undefined, () => ({ status: "failed" }),
    () => ({ status: "succeeded", value: { format: "url", content: "https://example.com/file2.pdf" } })]) {
    const result = await reply([files[0]], { officeFiles: files.map(officeFile), officeRead });
    assert.deepEqual(result.writes.map(f => f.name), ["file1.pdf"]);
    assert.equal(result.notice.persistent, true);
    assert.match(result.notice.message, /file2\.pdf/);
  }
});

test("preexisting copies are matched by bytes regardless of order", async () => {
  const first = pdf(1, { name: "plan.pdf" }), second = pdf(2, { name: "plan.pdf" });
  checkCopies(await reply([first, second], { existing: [{ ...second, id: "carried" }] }), [first]);
});

test("an unrelated file with the same name cannot stand in for a missing PDF", async () => {
  const result = await reply([pdf(1)], { existing: [pdf(2, { name: "file1.pdf" })], hideUpload: true });
  assert.equal(result.writes.length, 1);
  assert.equal(result.notice.persistent, true);
  assert.match(result.notice.message, /file1\.pdf/);
});

test("warns about both a rejected upload and a second file absent from the saved draft", async () => {
  const result = await reply([pdf(1), pdf(2)], { rejectUpload: "file1.pdf", hideUpload: true });
  assert.equal(result.writes.length, 2);
  assert.equal(result.notice.persistent, true);
  assert.match(result.notice.message, /file1\.pdf/);
  assert.match(result.notice.message, /file2\.pdf/);
});

test("copies a small PDF and a large multi-chunk PDF without any fallback reads", async () => {
  const data = Buffer.alloc(4000000, 65);
  data.write("%PDF-1.4\n");
  const files = [pdf(1), pdf(2, { size: data.length, contentBytes: data.toString("base64") })];
  const result = await reply(files, { officeFiles: files.map(officeFile), officeRead: () => ({ status: "failed" }) });
  assert.deepEqual(result.officeReads, []);
  checkCopies(result, files);
});

for (const hideMail of [false, true]) {
  test(hideMail ? "names the attached email when a completed upload is missing from the draft" :
    "verifies a small PDF and a large attached email copied in chunks", async () => {
    const small = pdf(1);
    const mail = { "@odata.type": "#microsoft.graph.itemAttachment", id: "mail/1+=", name: "Site report", isInline: false };
    const name = mail.name + ".eml";
    const mime = Buffer.from([
      "From: engineer@example.test", "Subject: Site report", "MIME-Version: 1.0",
      'Content-Type: multipart/mixed; boundary="report"', "", "--report",
      "Content-Type: text/plain; charset=iso-8859-1", "Content-Transfer-Encoding: 8bit", "", "Café",
      "--report", "Content-Type: application/octet-stream", 'Content-Disposition: attachment; filename="survey.bin"',
      "Content-Transfer-Encoding: base64", "", ("AQID".repeat(19) + "\r\n").repeat(45000) + "--report--", ""
    ].join("\r\n"), "latin1");
    const result = await reply([small, mail], { rawMail: new Map([[mail.id, mime]]), hideUpload: hideMail && name });
    assert.deepEqual(result.writes.map(f => f.name), [small.name, name]);
    assert.equal(result.writes[0].contentBytes, small.contentBytes);
    assert.ok(result.chunkCount > 1, "large email used multiple upload chunks");
    assert.equal(result.writes[1].contentType, "message/rfc822");
    assert.ok(Buffer.from(result.writes[1].contentBytes, "base64").equals(mime), "complete MIME bytes, including the nested file");
    assert.equal(result.notice.persistent, hideMail, result.notice.message);
    if (hideMail) {
      assert.match(result.notice.message, /1 unconfirmed \(Site report\.eml\)/);
    }
  });
}

test("a PDF cloud link is flagged without fetching or uploading its URL", async () => {
  const link = { "@odata.type": "#microsoft.graph.referenceAttachment", id: "link", name: "shared.pdf" };
  const result = await reply([pdf(1), link], { officeFiles: [officeFile(pdf(1)), { ...officeFile(link), attachmentType: "cloud" }],
    officeRead: () => ({ status: "failed" }) });
  assert.deepEqual(result.officeReads, []);
  assert.deepEqual(result.writes.map(f => f.name), ["file1.pdf"]);
  assert.equal(result.notice.persistent, true);
  assert.match(result.notice.message, /shared\.pdf/);
});
