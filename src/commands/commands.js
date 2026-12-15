/*
 * Reply All with Attachments — Microsoft Graph implementation (v2).
 *
 * WHY Graph: Outlook's client-side reply APIs can't reliably re-attach files on
 * Outlook on the web / New Outlook (office-js #4599). Doing it server-side via
 * Microsoft Graph works on every platform: we create the reply-all DRAFT and
 * copy the original attachments onto it through Graph, then open the draft.
 *
 * AUTH: Nested App Authentication (NAA) via MSAL — no backend server. Requires
 * an Entra app registration (see GRAPH-SETUP below) and the Mail.ReadWrite
 * delegated permission. With admin consent granted, token acquisition is silent
 * so the button stays one-click.
 *
 * GRAPH-SETUP: paste your Entra app's Application (client) ID into CLIENT_ID.
 */

/* global Office, msal, SignatureLayout */

var CLIENT_ID = "87764ff9-16e7-4e2f-8164-38eff9f3a895"; // Entra app registration (PurposeBuiltSystems)
var GRAPH = "https://graph.microsoft.com/v1.0";
var SCOPES = ["Mail.ReadWrite"];

var pcaPromise = null;
var commandAssociated = false;

function associateCommand() {
  if (!commandAssociated && Office.actions && Office.actions.associate) {
    Office.actions.associate("replyAllWithAttachments", replyAllWithAttachments);
    commandAssociated = true;
  }
}
// Some cold runtimes expose actions only after Office finishes initializing.
// Register immediately when possible and try again when the host is ready.
associateCommand();
Office.onReady(associateCommand);

// Older cached HTML may not include the new layout script yet. Load it on
// demand so a fresh command script still works on the very first click.
async function ensureSignatureLayout() {
  if (typeof SignatureLayout !== "undefined") { return; }
  await new Promise(function (resolve, reject) {
    var timer = setTimeout(function () { reject(new Error("Signature layout didn't load. Check your connection and try again.")); }, 20000);
    var script = document.createElement("script");
    script.src = new URL("../signature-layout.js?v=2", document.baseURI).href;
    script.onload = function () {
      clearTimeout(timer);
      if (typeof SignatureLayout !== "undefined") { resolve(); }
      else { reject(new Error("Signature layout couldn't load. Reopen the Signature pane and try again.")); }
    };
    script.onerror = function () { clearTimeout(timer); reject(new Error("Signature layout couldn't load. Check your connection and try again.")); };
    document.head.appendChild(script);
  });
}

/** Lazily create the MSAL nestable client (NAA). */
function getPca() {
  if (!pcaPromise) {
    pcaPromise = msal.createNestablePublicClientApplication({
      auth: {
        clientId: CLIENT_ID,
        authority: "https://login.microsoftonline.com/common",
      },
    }).catch(function (err) {
      // A rejected broker initialization must not poison later attempts.
      pcaPromise = null;
      throw err;
    });
  }
  return pcaPromise;
}

/**
 * Sign-in must never hang. An un-timed await on the popup flow leaves the
 * ribbon button doing nothing visible, with no way for the user to tell
 * whether it is working or stuck.
 */
function withTimeout(promise, ms, message) {
  var timer;
  return Promise.race([
    promise.then(function (v) { clearTimeout(timer); return v; },
                 function (e) { clearTimeout(timer); throw e; }),
    new Promise(function (_, reject) {
      timer = setTimeout(function () { reject(new Error(message)); }, ms);
    }),
  ]);
}

/** Get a Graph token: silent first, interactive only if needed. */
async function getToken() {
  var pca;
  for (var attempt = 0; attempt < 2; attempt++) {
    try {
      pca = await withTimeout(getPca(), 20000,
        "Sign-in didn't start. Fully quit Outlook (Cmd+Q) and reopen, then try again.");
      break;
    } catch (initError) {
      // Retry a definite initialization failure once, within the first click.
      // A timeout can still be running, so do not start a second broker then.
      if (attempt > 0 || pcaPromise) { throw initError; }
      await delay(250);
    }
  }
  try {
    // The pane's Sign out sets this. Honour it here, or that button is
    // decorative: the command would keep working on a silent token.
    var out = false;
    try { out = Office.context.roamingSettings.get("raaSignedOut") === true; } catch (e2) { out = false; }
    if (out) { throw new Error("signed out of the add-in"); }
    return (await withTimeout(pca.acquireTokenSilent({ scopes: SCOPES }), 20000, "silent timeout")).accessToken;
  } catch (e) {
    var interactive = await withTimeout(
      pca.acquireTokenPopup({ scopes: SCOPES }), 120000,
      "Sign-in didn't finish \u2014 a Microsoft sign-in window may have opened behind Outlook. " +
      "Check for it, finish signing in, and click again. If none appeared, fully quit Outlook " +
      "(Cmd+Q), reopen, and retry.");
    try {
      Office.context.roamingSettings.set("raaSignedOut", false);
      Office.context.roamingSettings.saveAsync(function () {});
    } catch (e3) { /* non-fatal */ }
    return interactive.accessToken;
  }
}

/** Thin Graph fetch helper. */
function delay(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }


// Bound both the request and its response body. A stalled connection must
// release Outlook's command runtime and show a recoverable error.
async function fetchBounded(url, opts) {
  var controller = typeof AbortController !== "undefined" ? new AbortController() : null;
  var options = Object.assign({}, opts);
  if (controller) { options.signal = controller.signal; }
  try {
    return await withTimeout(fetch(url, options), 30000, "Microsoft request timed out. Check your connection.");
  } catch (err) {
    if (controller) { controller.abort(); }
    throw err;
  }
}

// Retry throttles once, respecting Retry-After. A 503 on a write may have
// committed already, so only replay reads for that ambiguous failure.
async function fetchRetry(url, opts) {
  var res = await fetchBounded(url, opts);
  if (res.status === 429 || (res.status === 503 && (!opts || !opts.method || opts.method === "GET"))) {
    var retryAfter = res.headers.get("Retry-After");
    var wait = retryAfter && /^\d+(\.\d+)?$/.test(retryAfter.trim())
      ? Number(retryAfter) * 1000 : Date.parse(retryAfter) - Date.now();
    if (!isFinite(wait)) { wait = 3000; }
    wait = Math.max(0, wait);
    // Surface long throttles rather than retrying before the server allows it.
    if (wait > 15000) { return res; }
    await new Promise(function (r) { setTimeout(r, wait); });
    res = await fetchBounded(url, opts);
  }
  return res;
}

async function graph(token, method, path, body) {
  var url = path.indexOf(GRAPH + "/") === 0 ? path : GRAPH + path;
  var res = await fetchRetry(url, {
    method: method,
    headers: {
      Authorization: "Bearer " + token,
      "Content-Type": "application/json",
    },
    body: body ? JSON.stringify(body) : undefined,
  });
  if (!res.ok) {
    var text = await withTimeout(res.text(), 30000, "Microsoft error response timed out.");
    var error = new Error("Graph " + method + " " + path + " → " + res.status + " " + text);
    error.status = res.status;
    throw error;
  }
  return res.status === 204 ? null : withTimeout(res.json(), 30000, "Microsoft response timed out. Check your connection.");
}

// A new draft can briefly return 404 immediately after createReplyAll. Retry
// its reads only; never replay draft creation or attachment writes.
async function readNewDraft(token, path) {
  for (var attempt = 0; attempt < 3; attempt++) {
    try { return await graph(token, "GET", path); }
    catch (err) {
      if (err.status !== 404 || attempt === 2) { throw err; }
      await delay(250 * (attempt + 1));
    }
  }
}

/** Read every page, including attachment collections with server-side paging. */
async function graphAll(token, path, newDraft) {
  var out = [];
  var next = path;
  var pages = 0;
  while (next && pages++ < 100) {
    var page = newDraft ? await readNewDraft(token, next) : await graph(token, "GET", next);
    out = out.concat(page.value || []);
    next = page["@odata.nextLink"] || null;
    if (next && next.indexOf(GRAPH + "/") !== 0) {
      throw new Error("Unexpected Graph paging URL.");
    }
  }
  if (next) { throw new Error("Attachment results exceeded the scan limit."); }
  return out;
}

function isPdf(file) {
  return /\.pdf\s*$/i.test(file.name || "") || /^application\/(?:x-)?pdf(?:\s*;|$)/i.test(file.contentType || "");
}

function isPng(file) {
  return /\.png\s*$/i.test(file.name || "") || /^image\/(?:x-)?png(?:\s*;|$)/i.test(file.contentType || "");
}

// Outlook's attachment list can disagree with Graph's inline flag. IDs can
// differ between APIs, and a screenshot and a logo can both be image001.png.
function visiblePng(file, html, source, officePngs) {
  var cid = (file.contentId || "").replace(/^<|>$/g, "");
  function sameName(a) {
    return file.name && a.name && a.name.toLowerCase() === file.name.toLowerCase();
  }
  var match = officePngs.find(function (a) { return file.id && a.id === file.id; });
  if (!match && cid) {
    var byCid = officePngs.filter(function (a) { return a.contentId === cid; });
    if (byCid.length === 1) { match = byCid[0]; }
  }
  if (!match) {
    var named = officePngs.filter(sameName);
    if (named.length === 1 && source.filter(sameName).length === 1 &&
        !(cid && named[0].contentId && named[0].contentId !== cid)) {
      match = named[0];
    }
  }
  if (match && typeof match.isInline === "boolean") { return !match.isInline; }

  // A CID used as a download link does not display the image in the quote.
  if (cid && html) {
    var images = html.match(/(?:\b(?:src|background)\s*=\s*|url\(\s*)["']?cid:[^"'\s<>)]*/gi) || [];
    if (referencesImage(images.join(" "), cid)) { return false; }
    if (referencesImage(html, cid)) { return true; }
  }
  // A bare inline flag without a way to reference the PNG can hide a file.
  return !file.isInline || (!cid && !file.contentLocation);
}

function isMailFile(file) {
  return /\.(?:eml|msg)\s*$/i.test(file.name || "") ||
    /^(?:message\/rfc822|application\/vnd\.ms-outlook)(?:\s*;|$)/i.test(file.contentType || "");
}

// An Outlook item's display name is usually its subject, not a filename.
function emlName(subject) {
  var base = String(subject || "").replace(/[\x00-\x1f\x7f<>:"/\\|?*\u202a-\u202e\u2066-\u2069]/g, "_")
    .trim().replace(/\.(eml|msg)$/i, "").slice(0, 120).replace(/[\ud800-\udbff]$/, "").replace(/[. ]+$/, "");
  return (base || "Attached message") + ".eml";
}

// Graph also exports contacts and events through /$value. Check the header
// block for mail before copying anything. Preserve every byte of the export,
// including non-UTF-8 bodies and the message's own MIME attachments.
function encodeMail(bytes) {
  // Long transport headers can precede From. Find the blank line without
  // decoding the body, and bound the check for malformed exports.
  var end = bytes.subarray(0, 1024 * 1024).findIndex(function (b, i) {
    return b === 10 && (bytes[i + 1] === 10 || (bytes[i + 1] === 13 && bytes[i + 2] === 10));
  });
  var headers = end > 0 ? new TextDecoder().decode(bytes.subarray(0, end)) : "";
  if (!/^[\w-]+:/.test(headers) || /^BEGIN:/i.test(headers) ||
      !/^(?:from|to|date|subject|message-id|received|return-path|mime-version):/im.test(headers)) {
    throw new Error("Outlook item did not contain an email.");
  }
  // Align each chunk to three bytes so only the final one gets padding.
  var parts = [];
  var chunk = 3 * 8192;
  for (var i = 0; i < bytes.length; i += chunk) {
    parts.push(btoa(String.fromCharCode.apply(null, bytes.subarray(i, i + chunk))));
  }
  return parts.join("");
}

async function readAttachedMail(token, restId, id) {
  var url = GRAPH + "/me/messages/" + restId + "/attachments/" + encodeURIComponent(id) + "/$value";
  var response = await fetchRetry(url, { method: "GET", headers: { Authorization: "Bearer " + token } });
  if (!response.ok) { throw new Error("Attachment read failed (" + response.status + ")."); }
  var body = await withTimeout(response.arrayBuffer(), 30000, "Outlook message read timed out.");
  return encodeMail(new Uint8Array(body));
}

function hasBytes(file) {
  return typeof file.contentBytes === "string" && (file.contentBytes.length > 0 || file.size === 0);
}

function sameBytes(left, right) {
  // Office can wrap Base64 at line breaks that Graph omits.
  return typeof left === "string" && typeof right === "string" &&
    (left === right || left.replace(/\s/g, "") === right.replace(/\s/g, ""));
}

// Graph pages can overlap. Names and sizes alone cannot identify a file.
function distinctAttachments(attachments) {
  var seen = Object.create(null);
  var anonymous = [];
  return attachments.filter(function (a) {
    if (a.id) {
      if (seen[a.id]) { return false; }
      seen[a.id] = true;
    } else if (hasBytes(a)) {
      if (anonymous.some(function (b) { return b.name === a.name && sameBytes(b.contentBytes, a.contentBytes); })) { return false; }
      anonymous.push(a);
    }
    return true;
  });
}

// Office attachment IDs are local to the selected item. Files come back as
// Base64, attached mail as EML text. Never follow a cloud URL.
async function readOfficeFile(item, id, asMail) {
  var result = await withTimeout(new Promise(function (resolve) {
    item.getAttachmentContentAsync(id, resolve);
  }), 10000, "Outlook attachment read timed out.");
  if (result && result.status === Office.AsyncResultStatus.Succeeded && result.value &&
      typeof result.value.content === "string") {
    var format = String(result.value.format).toLowerCase();
    if (asMail && format === "eml") { return encodeMail(new TextEncoder().encode(result.value.content)); }
    if (!asMail && format === "base64") { return result.value.content.replace(/\s/g, ""); }
  }
  throw new Error("Outlook did not return a file.");
}

// Cross-check Outlook's PDFs, PNGs and attached emails against Graph. Only
// read Office content when a file or its bytes are missing. For repeated
// names, match known bytes one-for-one before filling any gaps.
async function recoverOfficeFiles(item, officeFiles, files, embeddedPngs) {
  var groups = Object.create(null);
  officeFiles.forEach(function (a) {
    var type = String(a.attachmentType || "file").toLowerCase();
    var asMail = type === "item";
    if (!asMail && (type !== "file" || !a.name || !(isPdf(a) || isMailFile(a) || isPng(a)))) { return; }
    var name = asMail ? emlName(a.name) : a.name;
    var key = name.toLowerCase();
    var contentType = a.contentType;
    if (asMail) { contentType = "message/rfc822"; }
    else if (isPdf(a)) { contentType = "application/pdf"; }
    else if (isPng(a)) {
      // Older clients can omit the inline flag. Don't recover a logo that
      // was already identified in the body as a second, visible file.
      if (a.isInline || (a.isInline !== false && embeddedPngs.has(key))) { return; }
      contentType = "image/png";
    } else if (!contentType) { contentType = /\.msg\s*$/i.test(name) ? "application/vnd.ms-outlook" : "message/rfc822"; }
    (groups[key] || (groups[key] = [])).push({ id: a.id, name: name, asMail: asMail,
      sourceName: a.name, contentType: contentType });
  });
  var names = Object.keys(groups);
  for (var n = 0; n < names.length; n++) {
    var office = groups[names[n]];
    var matches = files.filter(function (file) { return file.name && file.name.toLowerCase() === names[n]; });
    while (matches.length < office.length) {
      var source = office[matches.length];
      var extra = { name: source.name, contentType: source.contentType, sourceName: source.sourceName, asMail: source.asMail };
      matches.push(extra);
      files.push(extra);
    }
    var missing = matches.filter(function (file) { return !hasBytes(file); });
    if (!missing.length || typeof item.getAttachmentContentAsync !== "function") { continue; }
    var known = matches.filter(hasBytes);
    var candidates = [];
    for (var i = 0; i < office.length; i++) {
      if (!office[i].id) { continue; }
      try {
        var bytes = await readOfficeFile(item, office[i].id, office[i].asMail);
        var index = known.findIndex(function (file) { return sameBytes(file.contentBytes, bytes); });
        if (index !== -1) { known.splice(index, 1); }
        else if (bytes) { candidates.push({ file: office[i], bytes: bytes }); }
        if (!known.length && candidates.length >= missing.length) { break; }
      } catch (err) { /* Unreadable files are flagged by name below. */ }
    }
    // Outlook can serialize the same mail differently (e.g. LF vs CRLF).
    // When bytes can't identify the missing message, use the complete Office
    // set for that subject. Never guess from a partial set of exports.
    if (known.length && candidates.length === missing.length + known.length &&
        matches.length === office.length && matches.every(function (f) { return f.asMail; }) &&
        office.every(function (f) { return f.asMail; })) {
      missing = known.concat(missing);
      known = [];
    }
    candidates.forEach(function (candidate) {
      if (!missing.length || (candidate.file.asMail && known.length)) { return; }
      var recovered = missing.shift();
      recovered.contentBytes = candidate.bytes;
      if (!recovered.id) { recovered.name = candidate.file.name; }
    });
  }
}

async function originalFiles(token, restId, item, attachments, html) {
  var files = [], unsupported = [];
  var source = distinctAttachments(attachments);
  var office = Array.isArray(item.attachments) ? distinctAttachments(item.attachments) : [];
  var officePngs = office.filter(function (a) {
    return String(a.attachmentType || "file").toLowerCase() === "file" && isPng(a);
  });
  var embeddedPngs = new Set();
  source.forEach(function (a) {
    if (a["@odata.type"] === "#microsoft.graph.itemAttachment") {
      files.push({ id: a.id, name: emlName(a.name), sourceName: a.name, contentType: "message/rfc822", asMail: true });
    } else if (a["@odata.type"] === "#microsoft.graph.fileAttachment") {
      if (isPdf(a) || isMailFile(a)) { files.push(a); }
      else if (isPng(a)) {
        if (visiblePng(a, html, source, officePngs)) {
          files.push(Object.assign({}, a, { contentType: "image/png" }));
        } else if (a.name) { embeddedPngs.add(a.name.toLowerCase()); }
      } else if (!(a.isInline || (a.contentId && referencesImage(html, a.contentId)))) {
        files.push(a);
      }
    } else if (!a.isInline || isPdf(a) || isMailFile(a)) { unsupported.push(a.name); }
  });
  for (var i = 0; i < files.length; i++) {
    var file = files[i];
    if (hasBytes(file) || !file.id) { continue; }
    try {
      if (file.asMail) { file.contentBytes = await readAttachedMail(token, restId, file.id); }
      else {
        var full = await graph(token, "GET", "/me/messages/" + restId + "/attachments/" + encodeURIComponent(file.id));
        file.contentBytes = full.contentBytes;
      }
    } catch (err) { /* Try Outlook below and keep processing the other files. */ }
  }
  await recoverOfficeFiles(item, office, files, embeddedPngs);
  // One unreadable item must not prevent the rest from appearing when the
  // Mac compose window opens. Report it once, outside the upload plan.
  var available = files.filter(function (file) {
    if (hasBytes(file)) { return true; }
    unsupported.push(file.sourceName || file.name);
    return false;
  });
  return { files: available, unsupported: unsupported };
}

function isMacOutlook() {
  var diagnostics = Office.context.mailbox.diagnostics || {};
  return Office.context.platform === "Mac" || diagnostics.hostName === "OutlookMac";
}

// Build the initial Graph message only when every file can travel in one
// request. Bound Base64 plus a conservative UTF-8 allowance for JSON metadata
// before serializing anything. Large files keep their upload-session path.
function replyCreationBody(files) {
  if (!files.length) { return null; }
  var bytes = 64;
  var attachments = [];
  for (var i = 0; i < files.length; i++) {
    var f = files[i];
    if (!hasBytes(f)) { return null; }
    var entry = { "@odata.type": "#microsoft.graph.fileAttachment", name: f.name,
      contentType: f.contentType, isInline: false, contentBytes: "" };
    bytes += 1 + 3 * JSON.stringify(entry).length + f.contentBytes.length;
    if (bytes >= 4000000) { return null; }
    entry.contentBytes = f.contentBytes;
    attachments.push(entry);
  }
  return { message: { attachments: attachments } };
}

// A quoted inline copy is not a visible attachment. Check regular files
// carried over by createReplyAll by content, including same-name PDFs that
// arrive in a different order or have different Exchange storage sizes.
async function planCopies(token, draftId, files, existing) {
  var pending = files.slice();
  var extraNames = [];
  var carried = distinctAttachments(existing).filter(function (a) {
    return !a.isInline && files.some(function (f) { return f.name === a.name; });
  });
  for (var i = 0; i < carried.length; i++) {
    var a = carried[i];
    var match = -1;
    try {
      var full = a.id ? await readNewDraft(token, "/me/messages/" + draftId + "/attachments/" + encodeURIComponent(a.id)) : a;
      match = pending.findIndex(function (f) {
        return f.name === a.name && hasBytes(f) && sameBytes(f.contentBytes, full.contentBytes);
      });
    } catch (err) { /* An unconfirmed match must not suppress a source file. */ }
    if (match !== -1) { pending.splice(match, 1); }
    else { extraNames.push(a.name); }
  }
  // A different file already on the draft cannot satisfy a later upload.
  return { pending: pending, extraNames: extraNames,
    expectedNames: carried.concat(pending).map(function (f) { return f.name; }) };
}

/** Graph requires an upload session for files at or above 3 MB. */
async function copyFileAttachment(token, draftId, file, base64) {
  var path = "/me/messages/" + draftId + "/attachments";
  // Small uploads already need base64. Avoid decoding a second full copy just
  // to measure it, especially when copying several files at once.
  var padding = /==$/.test(base64) ? 2 : /=$/.test(base64) ? 1 : 0;
  var byteLength = base64.length * 3 / 4 - padding;
  if (byteLength < 3000000) {
    return graph(token, "POST", path, {
      "@odata.type": "#microsoft.graph.fileAttachment",
      name: file.name,
      contentType: file.contentType,
      contentBytes: base64,
    });
  }
  var binary = atob(base64);
  var session = await graph(token, "POST", path + "/createUploadSession", {
    AttachmentItem: { attachmentType: "file", name: file.name, size: binary.length, contentType: file.contentType },
  });
  // Sequential ranges under 4 MB; the final response must confirm creation.
  var CHUNK = 3276800;
  for (var start = 0; start < binary.length; start += CHUNK) {
    var end = Math.min(start + CHUNK, binary.length);
    var bytes = new Uint8Array(end - start);
    for (var i = start; i < end; i++) { bytes[i - start] = binary.charCodeAt(i); }
    var res = await fetchRetry(session.uploadUrl, {
      method: "PUT",
      headers: {
        "Content-Type": "application/octet-stream",
        "Content-Range": "bytes " + start + "-" + (end - 1) + "/" + binary.length,
      },
      body: bytes,
    });
    // The session URL is pre-authenticated: do not send a Graph bearer token.
    if (!res.ok || (end === binary.length && res.status !== 201)) {
      throw new Error("Attachment upload " + file.name + " -> " + res.status);
    }
  }
}

/** @param {Office.AddinCommands.Event} event */
async function replyAllWithAttachments(event) {
  var creationStarted = false;
  try {
    var item = Office.context.mailbox.item;
    // Office gives an EWS id; Graph needs a REST id.
    var restId = Office.context.mailbox.convertToRestId(
      item.itemId,
      Office.MailboxEnums.RestVersion.v2_0
    );

    notify("info", "Signing in to Outlook…");
    var sig = readSignature(Office.context.roamingSettings);
    // Load/format the saved signature while Outlook's authentication broker
    // is working, rather than adding that work after sign-in.
    var layoutP = sig ? ensureSignatureLayout().then(function () {
      return extractInlineImages(SignatureLayout.prepare(sig));
    }) : Promise.resolve({ html: "", images: [] });
    layoutP.catch(function () {});
    var token = await getToken();

    // Each Graph round trip costs a few hundred ms, and they used to run one
    // after another. Anything that doesn't depend on the draft starts now.
    // An empty Office list can miss the entire set when the only attachment
    // is an Outlook item. Check the server before treating the message as empty.
    var originalsP = graphAll(token, "/me/messages/" + restId + "/attachments");
    originalsP.catch(function () {}); // awaited below; don't report it twice

    // Mac can cache the first version of a new reply until its compose
    // window is closed. Put ordinary files on that first version when possible.
    var inventory;
    var creationBody = null;
    var mac = isMacOutlook();
    if (mac) {
      notify("info", "Preparing the attachments for the new reply…");
      var source = await originalsP;
      var sourceHtml = "";
      // Check PNG download links as well as quoted logos before creation.
      var needsBody = source.some(function (a) {
        return a["@odata.type"] === "#microsoft.graph.fileAttachment" && a.contentId &&
          (!a.isInline || isPng(a)) && !isPdf(a) && !isMailFile(a);
      });
      if (needsBody) {
        try { sourceHtml = (await graph(token, "GET", "/me/messages/" + restId + "?$select=body")).body.content; }
        catch (readError) { sourceHtml = null; } // Use the existing quoted-body path below.
      }
      if (typeof sourceHtml === "string") {
        inventory = await originalFiles(token, restId, item, source, sourceHtml);
        creationBody = replyCreationBody(inventory.files);
      }
    }

    // 1. Create one reply draft. A definite request rejection leaves no draft.
    // Other creation failures can have committed already and must not be replayed.
    notify("info", creationBody ? "Creating your reply with its files already attached…" : "Creating your reply draft…");
    creationStarted = true;
    var createPath = "/me/messages/" + restId + "/createReplyAll";
    var draft;
    try { draft = await graph(token, "POST", createPath, creationBody || {}); }
    catch (createError) {
      if (!creationBody || (createError.status !== 400 && createError.status !== 413)) { throw createError; }
      creationBody = null;
      draft = await graph(token, "POST", createPath, {});
    }

    if (!draft || !draft.id) { throw new Error("Microsoft did not return the draft ID."); }
    notify("info", "Reading the original attachments…");
    var createdWithFiles = creationBody && draft.hasAttachments !== false;
    var noAttachments = Array.isArray(item.attachments) && item.attachments.length === 0 && !(await originalsP).length;

    // Its body and the inline images createReplyAll already carried over.
    var reads = await Promise.all([
      // createReplyAll normally returns the body already. Fetch only when a
      // client/service response omits it, preserving the compatibility path.
      draft.body && typeof draft.body.content === "string" ? Promise.resolve(draft) :
        readNewDraft(token, "/me/messages/" + draft.id + "?$select=body"),
      noAttachments || createdWithFiles ? Promise.resolve([]) : graphAll(token, "/me/messages/" + draft.id + "/attachments?$select=id,name,isInline", true),
    ]);
    var body = (reads[0] && reads[0].body && reads[0].body.content) || "";
    var existing = reads[1];

    // 1b. Tidy the quoted-thread header (Graph mashes the divider + From/Sent/
    //     To/Subject onto one line for plain-text originals) and, if the user
    //     saved a signature, insert it above the quoted thread — embedding its
    //     logo as an inline cid attachment so it renders reliably (some clients
    //     strip raw data: URIs in mail).
    var preparedSignature = await layoutP;
    var tidied = tidyQuotedHeader(body);
    var content = tidied;
    var images = [];
    if (sig) {
      var ex = preparedSignature;
      images = ex.images;
      content = prependSignature(tidied, ex.html);
    }

    // 2. Keep the full original inventory for verification, including files
    //    already present on the draft and any that fail during copying.
    if (!inventory) { inventory = await originalFiles(token, restId, item, await originalsP, body); }
    var files = inventory.files;
    // After an accepted attachment-bearing create, a stale collection read
    // must not enqueue the files again. A service explicitly returning an
    // empty draft is reconciled on the same ID using the usual copy path.
    var plan = createdWithFiles ? { pending: [], extraNames: [],
      expectedNames: files.map(function (f) { return f.name; }) } : await planCopies(token, draft.id, files, existing);
    var toCopy = plan.pending;

    // 3. Serialize writes to this message. Attachments and body changes all
    // update the same Exchange item; parallel writes can leave a partial draft.
    // A failed file must not prevent the remaining files or the saved draft
    // from being presented for review. Never replay an ambiguous failed write.
    notify("info", createdWithFiles ? "Checking the new reply and saving your signature…" :
      "Copying " + toCopy.length + " attachment(s) and saving your signature…");
    var failedNames = [];
    async function copyPendingFiles() {
      for (var fileIndex = 0; fileIndex < toCopy.length; fileIndex++) {
        var f = toCopy[fileIndex];
        notify("info", "Copying attachment " + (fileIndex + 1) + " of " + toCopy.length + ": " + f.name);
        try {
          if (!hasBytes(f)) { throw new Error("Attachment content unavailable."); }
          await copyFileAttachment(token, draft.id, f, f.contentBytes);
        } catch (copyError) { failedNames.push(f.name); }
      }
    }
    // On the Mac fallback path let the final body update sync a draft whose
    // visible files are already present, including files from upload sessions.
    if (mac) { await copyPendingFiles(); }
    var signatureError = null;
    try {
      if (sig || tidied !== body) {
        for (var imageIndex = 0; imageIndex < images.length; imageIndex++) {
          var im = images[imageIndex];
          await graph(token, "POST", "/me/messages/" + draft.id + "/attachments", {
            "@odata.type": "#microsoft.graph.fileAttachment",
            name: im.name,
            contentType: im.contentType,
            contentBytes: im.contentBytes,
            isInline: true,
            contentId: im.cid,
          });
        }
        await graph(token, "PATCH", "/me/messages/" + draft.id, {
          body: { contentType: "HTML", content: content },
        });
      }
    } catch (signatureWriteError) { signatureError = signatureWriteError; }
    if (!mac) { await copyPendingFiles(); }

    // 4. Outlook opens its locally synced copy of the draft, which can lag the
    //    writes above. Wait briefly for the server to show them; if it still
    //    doesn't, open anyway and say what to check. Refusing to open left
    //    people waiting on an error for a draft that was already in Drafts.
    notify("info", "Checking that your reply has synced…");
    var ready;
    var verificationFailed = false;
    try { ready = await waitForDraft(token, draft.id, signatureError ? [] : images, plan.expectedNames); }
    catch (verifyError) {
      // A failed verification read should not prevent opening the saved draft
      // and make the user create another on click two.
      verificationFailed = true;
    }

    if (mac && toCopy.length > failedNames.length) {
      // The server can confirm separately uploaded files before Outlook's
      // local Drafts folder has processed them. Give that client a sync window.
      notify("info", "Waiting for Outlook for Mac to pick up the saved attachments…");
      await delay(8000);
    }
    notify("info", "Opening your reply draft…");
    var notes = [];
    // Count a failed upload only once if the final read also found it missing.
    var missing = ready ? ready.missing.slice() : [];
    failedNames.forEach(function (name) {
      var index = missing.indexOf(name);
      if (index !== -1) { missing.splice(index, 1); }
    });
    var unconfirmed = failedNames.concat(missing, inventory.unsupported);
    if (unconfirmed.length) {
      notes.push("CHECK ATTACHMENTS: " + unconfirmed.length + " unconfirmed (" + unconfirmed.join(", ").slice(0, 50) + "). " +
        (missing.length ? "Close the draft and reopen it from Drafts before sending." : "Add missing files before sending."));
    } else if (plan.extraNames.length) {
      notes.push("Check for extra copies of " + plan.extraNames.join(", ").slice(0, 65) + " before sending.");
    }
    if (signatureError) { notes.push("Signature could not be saved. Review it before sending."); }
    if (verificationFailed) { notes.push("Draft saved; verification was interrupted. Check attachments and signature before sending."); }
    else if (!ready.signature) { notes.push("Your signature logo is still syncing; check it before sending."); }
    try {
      await openDraft(draft.id);
      var readyNotice = createdWithFiles ? "Reply draft ready with " + files.length + (files.length === 1 ? " file" : " files") + " attached at creation. Review it before sending." :
        "Reply draft ready. Review it before sending.";
      notify(notes.length ? "warning" : "info", notes.length ? notes.join(" ") : readyNotice);
    } catch (openErr) {
      notify("warning", "Draft saved. Open Drafts to review it; do not click Reply All again. " +
        (notes.length ? notes.join(" ") : "Outlook couldn't open the saved reply."));
    }
    finish(event);
  } catch (e) {
    notify("error", (creationStarted ? "Reply interrupted. Check Drafts before trying again. " : "Reply could not start. ") + (e && e.message ? e.message : e));
    finish(event);
  }
}

/** Run fn over items, at most `limit` at a time, keeping result order. */
async function mapLimit(items, limit, fn) {
  var out = new Array(items.length);
  var next = 0;
  async function worker() {
    while (next < items.length) {
      var i = next++;
      out[i] = await fn(items[i]);
    }
  }
  var workers = [];
  for (var w = 0; w < Math.min(limit, items.length); w++) { workers.push(worker()); }
  await Promise.all(workers);
  return out;
}

// Insert into the existing document's body, not before its <html>/<head>.
// An empty line goes ABOVE the signature, as Outlook's own replies do: the
// draft opens with the cursor at the top, and without it the first thing
// typed lands inside the signature and takes on its formatting.
function prependSignature(html, signature) {
  var prefix = "<div><br></div>" + signature + "<br><br>";
  if (/<body\b[^>]*>/i.test(html)) {
    return html.replace(/<body\b[^>]*>/i, function (bodyTag) { return bodyTag + prefix; });
  }
  return prefix + html;
}

function referencesImage(html, cid) {
  var refs = String(html || "").match(/cid:[^"'\s<>]+/gi) || [];
  return refs.some(function (ref) {
    try { return decodeURIComponent(ref.slice(4)) === cid; }
    catch (e) { return ref.slice(4) === cid; }
  });
}

/**
 * Poll until the server shows the signature logo (referenced and attached)
 * and every expected file. Copies are matched by NAME: Exchange's attachment
 * size counts stored properties too, so a copy needn't report the original's
 * size, and matching on it can wait out every retry for a file already there.
 */
async function waitForDraft(token, draftId, images, expectedNames) {
  var state = { signature: !images.length, files: !expectedNames.length, missing: expectedNames };
  for (var attempt = 0; attempt < 5 && !(state.signature && state.files); attempt++) {
    if (attempt > 0) { await delay(300 * attempt); }
    var reads = await Promise.all([
      state.signature ? null : readNewDraft(token, "/me/messages/" + draftId + "?$select=body"),
      graphAll(token, "/me/messages/" + draftId + "/attachments?$select=id,name,isInline", true),
    ]);
    var html = (reads[0] && reads[0].body && reads[0].body.content) || "";
    var atts = distinctAttachments(reads[1]);
    // contentId belongs to fileAttachment, not the base attachment collection.
    // Select base fields, then read only inline images that need CID verification.
    if (!state.signature) {
      for (var a = 0; a < atts.length; a++) {
        if (atts[a].isInline && !atts[a].contentId && atts[a].id) {
          var full = await readNewDraft(token, "/me/messages/" + draftId + "/attachments/" + encodeURIComponent(atts[a].id));
          atts[a].contentId = full.contentId;
        }
      }
    }
    if (!state.signature) {
      state.signature = images.every(function (im) {
        return referencesImage(html, im.cid) && atts.some(function (a) {
          return a.isInline && a.contentId === im.cid;
        });
      });
    }
    var have = Object.create(null);
    atts.forEach(function (a) { if (!a.isInline) { have[a.name] = (have[a.name] || 0) + 1; } });
    state.missing = expectedNames.filter(function (name) {
      if (!have[name]) { return true; }
      have[name]--;
      return false;
    });
    state.files = !state.missing.length;
  }
  return state;
}

// Keep the command runtime alive until Outlook confirms the open request.
// Transient 'item not found' failures retry the SAME draft, without copying again.
async function openDraft(draftId) {
  var mailbox = Office.context.mailbox;
  var ewsId = mailbox.convertToEwsId(draftId, Office.MailboxEnums.RestVersion.v2_0);
  var requirements = Office.context.requirements;
  var useAsync = typeof mailbox.displayMessageFormAsync === "function" &&
    (!requirements || requirements.isSetSupported("Mailbox", "1.9"));
  if (!useAsync) {
    mailbox.displayMessageForm(ewsId);
    // Legacy API has no acknowledgement; avoid tearing its runtime down immediately.
    await delay(500);
    return;
  }
  var classic = Office.context.platform === "PC" &&
    mailbox.diagnostics && mailbox.diagnostics.hostName === "Outlook";
  var maxAttempts = classic ? 5 : 3;
  for (var attempt = 0; attempt < maxAttempts; attempt++) {
    // A missing callback has an unknown outcome, so a timeout exits without
    // retrying. Only a definite failed callback is retried below.
    var result = await withTimeout(new Promise(function (resolve) {
      mailbox.displayMessageFormAsync(ewsId, resolve);
    }), 10000, "Outlook didn't confirm opening the draft. Check Drafts before trying again.");
    if (result && result.status === Office.AsyncResultStatus.Succeeded) { return; }
    if (attempt === maxAttempts - 1) { throw new Error((result && result.error && result.error.message) || "Outlook couldn't open the draft."); }
    // Classic's cached mailbox may lag Graph. Extend only definite item-not-
    // found failures there; other clients retain their short retry window.
    if (classic && (!result || !result.error || Number(result.error.code) !== 9049)) {
      throw new Error((result && result.error && result.error.message) || "Outlook couldn't open the draft.");
    }
    await delay(classic ? 1500 * (attempt + 1) : 600 * (attempt + 1));
  }
}

// Graph's createReplyAll collapses the quoted-thread header onto a single line
// for plain-text originals (e.g. "____ From: … Sent: … To: … Subject: …").
// Drop the divider onto its own line and put each English field label on its
// own line. Best-effort and English-only — leaves other layouts/locales as-is.
// Only run on the quoted body, never on the user's signature.
function tidyQuotedHeader(html) {
  return html
    .replace(/(_{5,})/g, "$1<br>")
    .replace(/ (From|Sent|To|Cc|Bcc|Subject):/g, "<br>$1:");
}

// Pull base64 data-URI images out of the signature HTML and rewrite them to
// reference inline attachments by cid. Returns the rewritten HTML plus the list
// of images to POST as inline attachments on the draft.
function extractInlineImages(html) {
  var images = [];
  var n = 0;
  var instance = Date.now().toString(36) + Math.random().toString(36).slice(2);
  function take(ctype, b64) {
    n++;
    // A Content-ID must be an addr-spec (id@domain), per RFC 2045/2392. A bare
    // token like "raasig1" is not, and Exchange silently DROPS the
    // <img src="cid:raasig1"> reference while KEEPING the attachment - leaving
    // an inline image nothing points at, which Outlook then renders wherever
    // it likes. That is the reported bug: the logo appearing beside the last
    // line of the signature instead of where it was placed.
    var cid = "raasig" + instance + "-" + n + "@purposebuilt.systems";
    var ext = (/\/(\w+)/.exec(ctype) || [])[1] || "png";
    images.push({ cid: cid, contentType: ctype, contentBytes: b64, name: "image" + n + "." + ext });
    return cid;
  }
  // Handles src="data:..." and src='data:...'
  var out = html.replace(
    /src\s*=\s*"data:([^;]+);base64,([^"]+)"/gi,
    function (m, ctype, b64) { return 'src="cid:' + take(ctype, b64) + '"'; }
  );
  out = out.replace(
    /src\s*=\s*'data:([^;]+);base64,([^']+)'/gi,
    function (m, ctype, b64) { return "src='cid:" + take(ctype, b64) + "'"; }
  );
  return { html: out, images: images };
}

// Read the signature saved by the settings pane (chunked in roamingSettings).
function readSignature(rs) {
  try {
    var n = rs.get("raa.sig.meta");
    if (!n) { return ""; }
    var out = "";
    for (var i = 0; i < n; i++) { out += rs.get("raa.sig." + i) || ""; }
    return out;
  } catch (e) { return ""; }
}

function notify(kind, text) {
  try {
    var item = Office.context.mailbox.item;
    if (!item || !item.notificationMessages) { return; }
    item.notificationMessages.replaceAsync("raAttach", {
      type:
        kind === "error"
          ? Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage
          : Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
      message: String(text).substring(0, 150),
      icon: "Icon.16",
      persistent: kind === "warning" || kind === "error",
    });
  } catch (e) { /* ignore */ }
}

function finish(event) {
  if (event && typeof event.completed === "function") { event.completed(); }
}
