// AGCOM Archive add-in - settings.
// This is the only file you normally need to edit (plus the URLs in manifest.xml).

window.AGCOM_CONFIG = {
  // --- Entra ID app registration (see README, step 2) ---
  tenantId: "c9e08ec4-4716-4909-879d-c94568b61350",      // Directory (tenant) ID"
  clientId: "6abf9d44-149a-45e0-8ca9-8c26331a1b5d",      // Application (client) ID of the add-in's app

  // Microsoft Graph permission the add-in asks for. Must match the app registration.
  //   "Sites.ReadWrite.All" - simplest; the add-in can act on any site the user can open
  //   "Sites.Selected"      - tighter; only sites an admin has granted to this app
  //                           (see README, "Optional tightening", B)
  graphPermission: "Sites.Selected",

  // --- Where official copies go ---
  siteHost: "agraharicom.sharepoint.com",     // your SharePoint host name
  sitePath: "/sites/agrahari_communications",     // the site that holds the archive library
  libraryName: "Dispatch Register", // library name exactly as shown in SharePoint

  // --- File and folder naming ---
  // Tokens: {DocNumber} {Serial} {TypeCode} {FY} {Date} {Subject}
  //   {DocNumber}  text of the content control tagged docNumberTag, e.g. AGCOM/PO/2026-27/313
  //   {Serial}     last part of the document number, e.g. 313
  //   {TypeCode}   custom document property docTypeProperty, e.g. PO; if missing, the
  //                second part of the document number; if that fails, "General"
  //   {FY}         financial year found inside the document number, else the current Indian FY
  //   {Date}       archiving date in IST, yyyy-MM-dd
  //   {Subject}    text of the content control tagged subjectTag
  // Characters SharePoint does not allow ( / \ : * ? " < > | # % ) become "_",
  //
  // AGCOM/PO/2026-27/313 archived on 18 Dec 2026 -> 2026-27/313_2026-12-18.docx
  // All document types currently share one number sequence, so one folder per FY
  // is enough. Keep {FY}: serials restart each year, so 313 repeats across years.
  // If types later get their own sequences, change this to "{FY}/{TypeCode}".
  fileNamePattern: "{Serial}_{Date}",
  folderPattern: "{FY}",

  // Document number must match this before archiving (stops placeholder text and typos).
  // Set to null to skip the check.
  docNumberRegex: "^AGCOM/[A-Za-z]+/\\d{4}-\\d{2}/\\d+$",

  // --- Behaviour ---
  savePdf: true,          // also save a PDF next to the .docx
  // What to do when a file with the same name is already in the archive:
  //   "revision" - save as ..._R1, ..._R2 and keep the earlier copies (recommended)
  //   "stop"     - refuse and tell the user
  //   "replace"  - overwrite; SharePoint keeps the old one in version history
  //                (users then need Edit permission on the library)
  onExisting: "revision",
  // Write DocumentNumber / TypeCode / FinancialYear / RevisionNumber into library
  // columns of the same names. Needs those columns and Edit permission for users.
  stampMetadata: false,

  // --- Where to read values in the document ---
  docNumberTag: "AGCOM.DocNumber",
  subjectTag: "AGCOM.Subject",
  docTypeProperty: "AGCOM.DocType"
};
