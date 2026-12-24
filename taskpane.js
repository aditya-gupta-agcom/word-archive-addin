// AGCOM Archive add-in - task pane logic.
//
// What "Archive final copy" does, in order:
//   1. Reads the document number, subject and type from the open document.
//   2. Builds the standard file name and folder from config.js.
//   3. Takes the document's current content from Word (DOCX and PDF). This works
//      whether the user saved the file on C:, a USB stick, a network drive or
//      never saved it at all - Word hands over what is open, not a file path.
//   4. Uploads both to the SharePoint archive library under the standard name.
//   5. Only after every upload succeeds, reports success with links.
// The user's own copy keeps whatever name and location they chose.

"use strict";

const C = window.AGCOM_CONFIG;
const ADDIN_VERSION = "1.2";
const GRAPH = "https://graph.microsoft.com/v1.0";
const SCOPES = ["https://graph.microsoft.com/" + (C.graphPermission || "Sites.ReadWrite.All")];
const SIMPLE_UPLOAD_LIMIT = 4 * 1024 * 1024;   // larger files use an upload session
const CHUNK_SIZE = 320 * 1024 * 12;             // 3.75 MB; Graph wants multiples of 320 KB

let busy = false;
let partial = null;   // set when the DOCX went up but the PDF did not

Office.onReady((info) => {
  if (info.host !== Office.HostType.Word) return;
  document.getElementById("archiveBtn").onclick = archive;
  document.getElementById("refreshBtn").onclick = refreshPreview;
  document.getElementById("retryPdfBtn").onclick = retryPdf;
  setText("version", "Add-in version " + ADDIN_VERSION);
  Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, scheduleRefresh);
  refreshPreview();
});

// ---------------------------------------------------------------------------
// Screen helpers
// ---------------------------------------------------------------------------

function setText(id, text) { document.getElementById(id).textContent = text; }

function showStatus(kind, html) {
  const el = document.getElementById("status");
  el.className = kind;
  el.innerHTML = html;
}

function escapeHtml(s) {
  return String(s).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
}

function setBusy(value) {
  busy = value;
  document.getElementById("archiveBtn").disabled = value;
  document.getElementById("refreshBtn").disabled = value;
  document.getElementById("retryPdfBtn").disabled = value;
}

// An error whose message is safe and useful to show the user as it is.
class UserError extends Error {}

// ---------------------------------------------------------------------------
// 1. Read values from the document
// ---------------------------------------------------------------------------

async function readDocInfo() {
  // Content controls first. Custom properties are read separately, so a problem
  // there can't stop the document number from being read.
  const ccInfo = await readAllControls();

  let props = { typeCode: "", archivedUrl: "", archivedName: "", archivedAt: "" };
  try {
    props = await Word.run(async (ctx) => {
      const custom = ctx.document.properties.customProperties;
      const typeProp = custom.getItemOrNullObject(C.docTypeProperty);
      const urlProp = custom.getItemOrNullObject("AGCOM.ArchiveUrl");
      const nameProp = custom.getItemOrNullObject("AGCOM.ArchivedName");
      const atProp = custom.getItemOrNullObject("AGCOM.ArchivedAt");
      [typeProp, urlProp, nameProp, atProp].forEach((p) => p.load("value"));
      await ctx.sync();
      const v = (p) => (p.isNullObject ? "" : String(p.value).trim());
      return { typeCode: v(typeProp), archivedUrl: v(urlProp), archivedName: v(nameProp), archivedAt: v(atProp) };
    });
  } catch (e) {
    console.warn("Could not read custom document properties", e);
  }

  const number = findControl(ccInfo, C.docNumberTag);
  const subject = findControl(ccInfo, C.subjectTag);
  return {
    docNumber: number.cc ? number.cc.text : "",
    docNumberFoundBy: number.foundBy,   // "tag", "title" or ""
    subject: subject.cc ? subject.cc.text : "",
    controls: ccInfo,
    ...props
  };
}

// Older Word API versions only report rich-text content controls; plain-text ones
// were added in WordApi 1.5. Where 1.5 is available, ask for both types explicitly;
// otherwise (or if that call fails) fall back to the basic collection.
async function readAllControls() {
  const toInfo = (items) => items.map((cc) => ({ tag: cc.tag || "", title: cc.title || "", text: (cc.text || "").trim() }));
  if (Office.context.requirements.isSetSupported("WordApi", "1.5")) {
    try {
      return await Word.run(async (ctx) => {
        const all = ctx.document.getContentControls({
          types: [Word.ContentControlType.richText, Word.ContentControlType.plainText]
        });
        all.load("items/tag,items/title,items/text");
        await ctx.sync();
        return toInfo(all.items);
      });
    } catch (e) {
      console.warn("getContentControls not available, using contentControls", e);
    }
  }
  return Word.run(async (ctx) => {
    const all = ctx.document.contentControls;
    all.load("items/tag,items/title,items/text");
    await ctx.sync();
    return toInfo(all.items);
  });
}

// Finds a content control by its Tag. If none has that Tag, also accepts one whose
// Title matches (a common slip in Word's Properties dialog). Ignores letter case.
function findControl(controls, name) {
  const key = String(name).toLowerCase();
  const byTag = controls.find((c) => c.tag.toLowerCase() === key);
  if (byTag) return { cc: byTag, foundBy: "tag" };
  const byTitle = controls.find((c) => c.title.toLowerCase() === key);
  if (byTitle) return { cc: byTitle, foundBy: "title" };
  return { cc: null, foundBy: "" };
}

// Explains what the add-in can see when it can't find the number control.
function describeControls(info) {
  if (info.controls.length === 0) {
    return "No content controls found in this document. Either the number is plain text or in a text box, " +
      "or it is in a <b>Plain Text</b> content control, which this version of Word does not report to add-ins. " +
      "Use a <b>Rich Text</b> content control (Developer tab) with the Tag " + escapeHtml(C.docNumberTag) + ".";
  }
  const list = info.controls.slice(0, 10).map((c) =>
    "&bull; Tag: <b>" + escapeHtml(c.tag || "(empty)") + "</b>, Title: " + escapeHtml(c.title || "(empty)") +
    ", Text: " + escapeHtml(c.text.slice(0, 40) || "(empty)")).join("<br>");
  return "No content control has the Tag <b>" + escapeHtml(C.docNumberTag) + "</b>. Content controls found in this document:<br>" +
    list + (info.controls.length > 10 ? "<br>&hellip;and " + (info.controls.length - 10) + " more" : "") +
    "<br>In Word: click the number's control > Developer tab > Properties > set <b>Tag</b> (not only Title) to " +
    escapeHtml(C.docNumberTag) + ", then click Refresh.";
}

// ---------------------------------------------------------------------------
// 2. Build the standard name
// ---------------------------------------------------------------------------

function istNow() {
  // Shift UTC by +5:30 and then read the parts with getUTC*.
  return new Date(Date.now() + 5.5 * 60 * 60 * 1000);
}

function currentFinancialYear() {
  const d = istNow();
  const startYear = d.getUTCMonth() >= 3 ? d.getUTCFullYear() : d.getUTCFullYear() - 1;  // month 3 = April
  return startYear + "-" + String((startYear + 1) % 100).padStart(2, "0");
}

function istDateString() {
  return istNow().toISOString().slice(0, 10);   // yyyy-MM-dd
}

// Makes text safe as a SharePoint file or folder name.
function safeName(text) {
  let s = text.replace(/[\/\\:*?"<>|#%\u0000-\u001f]/g, "_");
  s = s.replace(/\s+/g, " ").replace(/_+/g, "_");
  s = s.replace(/^[\s.]+|[\s.]+$/g, "");   // no leading/trailing spaces or dots
  return s.slice(0, 120);
}

function fillPattern(pattern, tokens) {
  const missing = [];
  const result = pattern.replace(/\{(\w+)\}/g, (whole, key) => {
    if (!(key in tokens)) throw new UserError("Unknown token {" + key + "} in config.js");
    if (!tokens[key]) missing.push(key);
    return tokens[key] || "";
  });
  return { result, missing };
}

function buildNames(info) {
  if (C.docNumberRegex && info.docNumber && !new RegExp(C.docNumberRegex).test(info.docNumber)) {
    throw new UserError('The document number "' + info.docNumber + '" is not in the expected format. ' +
      "Check the number in the document and try again.");
  }
  const fyMatch = info.docNumber.match(/\d{4}-\d{2}/);
  // Type code: the template's custom property, else the second part of the
  // number (AGCOM/PO/2026-27/313 -> PO), else "General".
  const numberParts = info.docNumber.split("/");
  const typeFromNumber = numberParts.length >= 4 ? numberParts[1].trim() : "";
  const tokens = {
    DocNumber: info.docNumber,
    Serial: numberParts[numberParts.length - 1].trim(),   // AGCOM/PO/2026-27/313 -> 313
    TypeCode: info.typeCode || typeFromNumber || "General",
    FY: fyMatch ? fyMatch[0] : currentFinancialYear(),
    Date: istDateString(),
    Subject: info.subject
  };

  const file = fillPattern(C.fileNamePattern, tokens);
  const folder = fillPattern(C.folderPattern, tokens);
  const missing = [...new Set([...file.missing, ...folder.missing])];
  if (missing.length) {
    const friendly = { DocNumber: "document number", Serial: "document number", Subject: "subject" };
    throw new UserError("Fill in the " + missing.map((m) => friendly[m] || m).join(" and ") +
      " in the document before archiving.");
  }

  const baseName = safeName(file.result);
  const folderSegments = folder.result.split("/").map(safeName).filter((s) => s.length);
  if (!baseName) throw new UserError("The file name came out empty. Check fileNamePattern in config.js.");
  return { baseName, folderSegments, tokens };
}

async function refreshPreview() {
  if (busy) return;
  const btn = document.getElementById("archiveBtn");
  let info = null;
  try {
    info = await readDocInfo();
  } catch (e) {
    setText("docNumber", "-");
    setText("fileName", "-");
    setText("folder", "-");
    btn.disabled = true;
    showStatus("error", "Could not read the document: " + escapeHtml(e.message || String(e)) +
      (e.code ? " (code " + escapeHtml(e.code) + ")" : ""));
    return;
  }

  setText("docNumber", info.docNumber || "(not found)");
  setText("lastArchived", info.archivedName ? info.archivedName + "  -  " + info.archivedAt : "Not yet archived from this document");

  if (!info.docNumberFoundBy) {
    setText("fileName", "-");
    setText("folder", "-");
    btn.disabled = true;
    showStatus("error", describeControls(info));
    return;
  }

  try {
    const names = buildNames(info);
    setText("fileName", names.baseName + ".docx" + (C.savePdf ? "  +  .pdf" : ""));
    setText("folder", C.libraryName + " / " + names.folderSegments.join(" / "));
    btn.disabled = false;
    if (!partial) {
      if (info.docNumberFoundBy === "title") {
        showStatus("info", "Found the number by the control's <b>Title</b>. It works, but please also set its <b>Tag</b> to " +
          escapeHtml(C.docNumberTag) + " in the template.");
      } else {
        showStatus("", "");
      }
    }
  } catch (e) {
    setText("fileName", "-");
    setText("folder", "-");
    btn.disabled = true;
    showStatus("error", escapeHtml(e instanceof UserError ? e.message : "Could not build the file name: " + e.message));
  }
}

// Re-reads the document a moment after the user stops moving around in it,
// so the preview follows edits without clicking Refresh.
let refreshTimer = null;
function scheduleRefresh() {
  clearTimeout(refreshTimer);
  refreshTimer = setTimeout(refreshPreview, 1000);
}

// ---------------------------------------------------------------------------
// 3. Get the document's content from Word
// ---------------------------------------------------------------------------

// fileType: Office.FileType.Compressed (DOCX) or Office.FileType.Pdf
function getFileBytes(fileType) {
  return new Promise((resolve, reject) => {
    Office.context.document.getFileAsync(fileType, { sliceSize: 4 * 1024 * 1024 }, (res) => {
      if (res.status !== Office.AsyncResultStatus.Succeeded) {
        reject(new Error("Word could not export the document (" + res.error.message + ")"));
        return;
      }
      const file = res.value;
      const parts = [];
      const readSlice = (index) => {
        file.getSliceAsync(index, (sliceRes) => {
          if (sliceRes.status !== Office.AsyncResultStatus.Succeeded) {
            file.closeAsync();
            reject(new Error("Word could not export the document (" + sliceRes.error.message + ")"));
            return;
          }
          parts.push(new Uint8Array(sliceRes.value.data));
          if (index + 1 < file.sliceCount) {
            readSlice(index + 1);
          } else {
            file.closeAsync();   // must close, or the next export fails
            resolve(joinBytes(parts));
          }
        });
      };
      readSlice(0);
    });
  });
}

function joinBytes(parts) {
  const total = parts.reduce((n, p) => n + p.length, 0);
  const out = new Uint8Array(total);
  let offset = 0;
  for (const p of parts) { out.set(p, offset); offset += p.length; }
  return out;
}

// ---------------------------------------------------------------------------
// Sign-in
// ---------------------------------------------------------------------------

let cachedToken = null;   // { token, expires (ms) }
let naaApp = null;

function keepToken(token, expiresOn) {
  const expires = expiresOn ? new Date(expiresOn).getTime() : Date.now() + 50 * 60 * 1000;
  cachedToken = { token, expires };
  return token;
}

async function getToken() {
  if (cachedToken && cachedToken.expires - Date.now() > 5 * 60 * 1000) return cachedToken.token;

  // Single sign-on inside Word, where this Office build supports it.
  if (Office.context.requirements.isSetSupported("NestedAppAuth", "1.1")) {
    try {
      if (!naaApp) {
        naaApp = await msal.createNestablePublicClientApplication({
          auth: { clientId: C.clientId, authority: "https://login.microsoftonline.com/" + C.tenantId }
        });
      }
      let r;
      try { r = await naaApp.acquireTokenSilent({ scopes: SCOPES }); }
      catch (e) { r = await naaApp.acquireTokenPopup({ scopes: SCOPES }); }
      return keepToken(r.accessToken, r.expiresOn);
    } catch (e) {
      if (String(e && e.message).includes("AADSTS50105")) throw new UserError(signInMessage(e.message));
      console.warn("Nested app auth failed, using sign-in window instead", e);
    }
  }
  return getTokenFromDialog();
}

// AADSTS50105 = the app is set to "Assignment required" and this user isn't assigned.
function signInMessage(error) {
  if (String(error).includes("AADSTS50105")) {
    return "You are not yet allowed to use the AGCOM Archive add-in. Ask your administrator to assign it to you.";
  }
  return "Sign-in failed: " + error;
}

// Fallback for Office builds without nested app auth (e.g. Office 2024 perpetual).
function getTokenFromDialog() {
  const url = new URL("auth.html", location.href).href;
  return new Promise((resolve, reject) => {
    Office.context.ui.displayDialogAsync(url, { height: 60, width: 30 }, (res) => {
      if (res.status !== Office.AsyncResultStatus.Succeeded) {
        reject(new UserError("Could not open the sign-in window: " + res.error.message));
        return;
      }
      const dialog = res.value;
      dialog.addEventHandler(Office.EventType.DialogMessageReceived, (arg) => {
        dialog.close();
        let msg;
        try { msg = JSON.parse(arg.message); } catch (e) { msg = { ok: false, error: "bad reply" }; }
        if (msg.ok) resolve(keepToken(msg.token, msg.expiresOn));
        else reject(new UserError(signInMessage(msg.error)));
      });
      dialog.addEventHandler(Office.EventType.DialogEventReceived, (arg) => {
        reject(new UserError(arg.error === 12006 ? "The sign-in window was closed." : "Sign-in failed (code " + arg.error + ")."));
      });
    });
  });
}

// ---------------------------------------------------------------------------
// Microsoft Graph helpers
// ---------------------------------------------------------------------------

class GraphError extends Error {
  constructor(status, body) {
    let detail = body;
    try { detail = JSON.parse(body).error.message; } catch (e) { /* keep raw text */ }
    super("SharePoint returned " + status + ": " + detail);
    this.status = status;
  }
}

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

// Calls Graph as the signed-in user. Retries briefly when SharePoint is busy (429/503).
async function graph(method, path, { json, bytes } = {}) {
  for (let attempt = 1; ; attempt++) {
    const token = await getToken();
    const headers = { Authorization: "Bearer " + token };
    let body;
    if (json !== undefined) { headers["Content-Type"] = "application/json"; body = JSON.stringify(json); }
    if (bytes !== undefined) { headers["Content-Type"] = "application/octet-stream"; body = bytes; }

    const res = await fetch(GRAPH + path, { method, headers, body });
    if ((res.status === 429 || res.status === 503) && attempt < 4) {
      const wait = Number(res.headers.get("Retry-After")) || attempt * 2;
      await sleep(wait * 1000);
      continue;
    }
    if (res.status === 401 && attempt < 2) { cachedToken = null; continue; }
    if (!res.ok) throw new GraphError(res.status, await res.text());
    return res.status === 204 ? null : res.json();
  }
}

// "2026-27/PO/AGCOM_PO_2026-27_313.docx" -> each part URL-encoded
const encodePath = (p) => p.split("/").map(encodeURIComponent).join("/");

let driveId = null;

async function getArchiveDriveId() {
  if (driveId) return driveId;
  let site;
  try {
    site = await graph("GET", "/sites/" + C.siteHost + ":" + C.sitePath + "?$select=id");
  } catch (e) {
    if (e.status === 403 || e.status === 404) {
      const hint = C.graphPermission === "Sites.Selected"
        ? " If you are already a member of the site, an admin may still need to grant the add-in access to it (README, Optional tightening B)."
        : "";
      throw new UserError("Could not open the archive site " + C.sitePath + ". You may not have access to it." + hint);
    }
    throw e;
  }
  const drives = await graph("GET", "/sites/" + site.id + "/drives?$select=id,name");
  const drive = drives.value.find((d) => d.name === C.libraryName);
  if (!drive) throw new UserError('Library "' + C.libraryName + '" was not found on ' + C.sitePath + ", or you do not have access to it.");
  driveId = drive.id;
  return driveId;
}

async function ensureFolder(segments) {
  const drive = await getArchiveDriveId();
  let path = "";
  for (const seg of segments) {
    const parent = path;
    path = path ? path + "/" + seg : seg;
    try {
      await graph("GET", "/drives/" + drive + "/root:/" + encodePath(path) + "?$select=id");
    } catch (e) {
      if (e.status !== 404) throw e;
      const url = parent ? "/drives/" + drive + "/root:/" + encodePath(parent) + ":/children" : "/drives/" + drive + "/root/children";
      try {
        await graph("POST", url, { json: { name: seg, folder: {}, "@microsoft.graph.conflictBehavior": "fail" } });
      } catch (e2) {
        if (e2.status !== 409) throw e2;   // someone else created it a moment ago: fine
      }
    }
  }
}

// conflict: "fail" | "replace" | "rename". Returns the Graph driveItem.
async function uploadFile(path, bytes, conflict) {
  const drive = await getArchiveDriveId();
  if (bytes.length <= SIMPLE_UPLOAD_LIMIT) {
    return graph("PUT", "/drives/" + drive + "/root:/" + encodePath(path) + ":/content?@microsoft.graph.conflictBehavior=" + conflict, { bytes });
  }

  // Large file: upload session, sent in chunks.
  const session = await graph("POST", "/drives/" + drive + "/root:/" + encodePath(path) + ":/createUploadSession",
    { json: { item: { "@microsoft.graph.conflictBehavior": conflict } } });
  try {
    for (let start = 0; start < bytes.length; start += CHUNK_SIZE) {
      const end = Math.min(start + CHUNK_SIZE, bytes.length);
      // The upload URL is pre-authorised: no Authorization header here.
      const res = await fetch(session.uploadUrl, {
        method: "PUT",
        headers: { "Content-Range": "bytes " + start + "-" + (end - 1) + "/" + bytes.length },
        body: bytes.slice(start, end)
      });
      if (res.status === 200 || res.status === 201) return res.json();   // last chunk
      if (res.status !== 202) throw new GraphError(res.status, await res.text());
    }
    throw new Error("Upload ended without SharePoint confirming the file.");
  } catch (e) {
    fetch(session.uploadUrl, { method: "DELETE" }).catch(() => {});   // tidy up, ignore errors
    throw e;
  }
}

// ---------------------------------------------------------------------------
// 4. Archive
// ---------------------------------------------------------------------------

async function archive() {
  if (busy) return;
  setBusy(true);
  partial = null;
  document.getElementById("retryPdfBtn").classList.add("hidden");

  try {
    showStatus("info", "Checking the document...");
    const info = await readDocInfo();
    const names = buildNames(info);
    const folder = names.folderSegments.join("/");

    // Export everything first, so a failed PDF conversion does not leave half an upload.
    showStatus("info", "Preparing the document...");
    const docx = await getFileBytes(Office.FileType.Compressed);
    const pdf = C.savePdf ? await getFileBytes(Office.FileType.Pdf) : null;

    showStatus("info", "Signing in and uploading...");
    await getArchiveDriveId();
    await ensureFolder(names.folderSegments);

    // Upload the DOCX, choosing the final name.
    let revision = 0;
    let finalName;
    let docxItem;
    if (C.onExisting === "replace") {
      finalName = names.baseName;
      docxItem = await uploadFile(folder + "/" + finalName + ".docx", docx, "replace");
    } else {
      for (revision = 0; revision <= 99; revision++) {
        finalName = revision === 0 ? names.baseName : names.baseName + "_R" + revision;
        try {
          docxItem = await uploadFile(folder + "/" + finalName + ".docx", docx, "fail");
          break;
        } catch (e) {
          if (e.status !== 409) throw e;
          if (C.onExisting === "stop") {
            throw new UserError(finalName + ".docx is already in the archive. Nothing was uploaded.");
          }
          // "revision": try the next _R number
        }
      }
      if (!docxItem) throw new UserError("Too many revisions of " + names.baseName + " already exist.");
    }

    // Upload the PDF under the same name.
    let pdfItem = null;
    if (pdf) {
      try {
        pdfItem = await uploadPdf(folder, finalName, pdf);
      } catch (e) {
        partial = { folder, finalName, pdf, docxItem, revision, names };
        document.getElementById("retryPdfBtn").classList.remove("hidden");
        showStatus("error",
          "The Word copy was archived as <a href=\"" + escapeHtml(docxItem.webUrl) + "\" target=\"_blank\">" + escapeHtml(finalName) + ".docx</a>, " +
          "but the PDF upload failed:<br>" + escapeHtml(e.message) + "<br>Click <b>Retry PDF only</b>.");
        return;
      }
    }

    await finish(docxItem, pdfItem, finalName, revision, names);
  } catch (e) {
    const msg = e instanceof UserError ? e.message : "Archiving failed: " + e.message;
    showStatus("error", escapeHtml(msg) + "<br>Nothing has been reported as archived.");
  } finally {
    setBusy(false);
  }
}

async function uploadPdf(folder, finalName, pdf) {
  const conflict = C.onExisting === "replace" ? "replace" : "fail";
  return uploadFile(folder + "/" + finalName + ".pdf", pdf, conflict);
}

async function retryPdf() {
  if (busy || !partial) return;
  setBusy(true);
  try {
    showStatus("info", "Uploading the PDF...");
    const p = partial;
    const pdfItem = await uploadPdf(p.folder, p.finalName, p.pdf);
    partial = null;
    document.getElementById("retryPdfBtn").classList.add("hidden");
    await finish(p.docxItem, pdfItem, p.finalName, p.revision, p.names);
  } catch (e) {
    showStatus("error", "The PDF upload failed again: " + escapeHtml(e.message));
  } finally {
    setBusy(false);
  }
}

// Runs only after every upload has succeeded.
async function finish(docxItem, pdfItem, finalName, revision, names) {
  const warnings = [];

  if (C.stampMetadata) {
    const fields = {
      DocumentNumber: names.tokens.DocNumber,
      TypeCode: names.tokens.TypeCode,
      FinancialYear: names.tokens.FY,
      RevisionNumber: revision
    };
    for (const item of [docxItem, pdfItem].filter(Boolean)) {
      try {
        await graph("PATCH", "/drives/" + driveId + "/items/" + item.id + "/listItem/fields", { json: fields });
      } catch (e) {
        warnings.push("Library columns not filled for " + item.name + " (" + e.message + ")");
      }
    }
  }

  // Note in the open document where its official copy went. This changes the
  // document, so Word will ask to save it; the archived copy is not affected.
  const archivedAt = istNow().toISOString().slice(0, 16).replace("T", " ") + " IST";
  try {
    await Word.run(async (ctx) => {
      const custom = ctx.document.properties.customProperties;
      custom.add("AGCOM.ArchiveUrl", docxItem.webUrl);
      custom.add("AGCOM.ArchivedName", finalName);
      custom.add("AGCOM.ArchivedAt", archivedAt);
      await ctx.sync();
    });
  } catch (e) {
    warnings.push("Could not note the archive link in this document (" + e.message + ")");
  }

  setText("lastArchived", finalName + "  -  " + archivedAt);
  let html = "<b>Archived.</b><br>" +
    '<a href="' + escapeHtml(docxItem.webUrl) + '" target="_blank">' + escapeHtml(docxItem.name) + "</a>";
  if (pdfItem) html += '<br><a href="' + escapeHtml(pdfItem.webUrl) + '" target="_blank">' + escapeHtml(pdfItem.name) + "</a>";
  if (revision > 0) html += "<br>An earlier copy with this number exists, so this one was saved as revision " + revision + ".";
  if (warnings.length) html += "<br><br>Warnings:<br>" + warnings.map(escapeHtml).join("<br>");
  showStatus("ok", html);
}
