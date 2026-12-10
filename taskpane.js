/*
 * Restack - Outlook add-in (test build).
 *
 * Everything happens inside this side panel: attachments are read through Outlook's
 * add-in API and combined here with pdf-lib, PDF.js and UTIF.js. The only upload is the
 * optional "attach automatically" step, to the team admin's own PDF Emails Azure function.
 */

const VERSION = '0.28.15';
const SMALL_INLINE_BYTES = 50 * 1024; // logo test for images whose pixel size can't be read
const LOGO_MAX_SIDE = 400;            // pictures in the email body this small (in pixels) are logos/icons...
const LOGO_THIN_SIDE = 120;           // ...and so are thin banners, unless they were pasted into the message itself
const ICON_SIDE = 100;                // a picture this small is an icon (or an emoji) wherever it is...
const LINE_SIDE = 24;                 // ...and one this thin is a dividing line
const MAX_IMAGE_SIDE = 2400;          // fax scans and locked PDF pages are drawn at most this big
const PHOTO_MAX_SIDE = 2000;          // photos are scaled to this (long side) before going into a PDF: the whole photo, smaller
const LOCKED_PDF_DPI = 200;           // locked PDFs are copied in as page images at this quality
const PREVIEW_PAGE_LIMIT = 40;
const THUMB_PX = 240;                 // list pictures are drawn this big: sharp at every View and text size
const PENDING_KEY = 'pending-pdf';
const PENDING_MAX_AGE_MS = 2 * 60 * 60 * 1000;
const MB = 1000 * 1000;                // sizes are in MB as people read them (not MiB)
const SPLIT_MB = 10;                   // every PDF stays under this; bigger ones split into -1, -2…
const SPLIT_LIMIT = SPLIT_MB * MB - 1;
const EMAIL_MB = 35;                   // the email size limit to start (a team setting): most Microsoft 365 mailboxes take 35 or 36 MB
const MIME_GROWTH = (4 / 3) * (78 / 76); // files travel in an email as text (base64, in lines of 76), about a third bigger
const EMAIL_EXTRA = 200 * 1000;         // the message, the sent with restack picture and the email's headers, generously
const AZURE_FUNCTION = 'PdfEmails';    // the function's name in the team admin's Function App
const PDF_TYPES = [{ description: 'PDF file', accept: { 'application/pdf': ['.pdf'] } }];
const TEAM_FILE = 'team.json';
// The "sent with restack" line under the message of every email Restack creates (a team setting, off to
// start): one small picture from this site, attached inside the email so it shows without a "download
// pictures" prompt and looks the same in every mail app. Drawn at 3x for sharp screens, shown at this size.
const SENT_WITH = { file: 'sent-with-restack.png', width: 136, height: 23, alt: 'sent with restack' };
const MAX_ADMINS = 20;                  // team admins (the admin console's Team settings tab), at each level
// Admin levels (0.28): Full admins change everything; template admins make the team's templates and see
// Usage. Each template admin has a key of their own (TEMPLATE_KEY_PREFIX and 32 random characters);
// team.json lists its SHA-256, and the Restack Usage function checks it when they publish or read Usage.
const TEMPLATE_KEY_PREFIX = 'rtk_';
const TEMPLATE_KEY_SETTING = 'templateKey'; // a template admin's key, kept in their browser by the console
const MAX_CUSTOMERS = 50;               // templates made at once with Add Customer (the first one included)
const ROAMING_ROOM = 32 * 1024;         // what Outlook keeps of Restack's roaming settings, for each person
const SITE_ROOT = new URL('./', window.location.href).href; // this site
// The admin console: this page opened in a browser (console.html), for the team's templates, settings and usage
const CONSOLE = new URLSearchParams(window.location.search).has('console');
// This browser's saved bits: thread-attachments.* (the console's under .console.)
const STORE_PREFIX = `thread-attachments.${CONSOLE ? 'console.' : ''}`;
const MY_TEMPLATES_KEY = 'myTemplates'; // each person's own templates (Outlook roaming settings)
const DRAFT_KEY = 'teamDraft';          // the team admin's unpublished edits
const NEW_TEMPLATE = { body: 'Attached are the POD(s) for load {load}.', file: '{load}', lumperName: '{load} Receipt' };
const OLD_RECEIPT_NAME = '{load} Lumper'; // the receipt file's name before 0.16; templates still on it get the new one
// The accessorials on the Create email step: offered by Add an accessorial, shown and written in this order
const ACC_KINDS = ['lum', 'det', 'lay', 'oth'];
const ACC_WORD = { lum: 'lumper', det: 'detention', lay: 'layover', oth: 'other' }; // their names in WORDS
const ACC_FIELDS = {
  lum: ['at', 'total'],
  det: ['at', 'in', 'appt', 'apptEnd', 'out', 'hours'], // apptEnd: the end of an FCFS window (0.28.12)
  lay: ['at', 'inDate', 'inTime', 'appt', 'outDate', 'outTime'], // IN and OUT: a date and a time; APPT: a time
  oth: ['at', 'type', 'explain', 'total'],
};
const ACC_TIME_FIELDS = new Set(['in', 'appt', 'apptEnd', 'out', 'inTime', 'outTime']); // 24-hour times, like 14:30
const ACC_DATE_FIELDS = new Set(['inDate', 'outDate']);                       // dates, like 10/19/26
const STOP_CHOICES = 9;                 // the stop picker offers at least Stop 1-9
const QUIZ = {                          // a template's questions, asked before the Create email step
  maxQuestions: 12,
  maxAnswers: 8,
  intro: 'This is a {company} load. Please answer the following before continuing:',
};
const RC = {                            // the rate confirmation check
  minWords: 15,                         // digital pages with fewer words than this are too sparse to be one
  scanWords: 3,                         // pages with fewer words than this are scans, compared by layout
  textMatch: 0.45,                      // share of the sample's words found on a page
  layoutMatch: 0.7,                     // layout likeness for scanned pages and photos (-1 to 1)
  boxSlack: 0.2,                        // a scan's printed area may differ this much (share of the page) from the sample's
  maxPages: 30,                         // pages checked per file
  samplePages: 3,                       // pages kept from each sample rate confirmation
  sampleFiles: 20,                      // rate confirmations the check can hold
  sampleWords: 250,                     // words kept per sample page
  gridW: 24,                            // a page's layout is ink density in a 24 x 32 grid
  gridH: 32,
  renderW: 220,                         // pages are drawn this many pixels wide to measure their layout
};

const COMBINABLE = new Set(['PDF', 'Image', 'TIFF']);
const IMAGE_EXT = new Set(['jpg', 'jpeg', 'jfif', 'png', 'gif', 'bmp', 'webp']);
const OFFICE_EXT = new Set(['doc', 'docx', 'docm', 'rtf', 'odt', 'xls', 'xlsx', 'xlsm', 'xlsb', 'csv', 'ods', 'ppt', 'pptx']);
const MIME = { jpg: 'image/jpeg', jpeg: 'image/jpeg', jfif: 'image/jpeg', png: 'image/png', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp' };
const KIND_LABEL = { PDF: 'PDF', Image: 'Image', TIFF: 'Scan (TIFF)', HEIC: 'iPhone photo', Office: 'Office file', Email: 'Email', Link: 'Cloud link', Other: 'File' };
const WHY_NOT = {
  HEIC: "iPhone .heic photos can't go into the PDF yet",
  Office: "Word and Excel files can't go into the PDF yet",
  Email: "Attached emails can't go into the PDF",
  Link: "Cloud links can't go into the PDF",
  Other: "This file type can't go into the PDF",
};
const EYE_SVG = '<svg viewBox="0 0 20 20" width="18" height="18" aria-hidden="true"><path d="M1.8 10S5 4.5 10 4.5 18.2 10 18.2 10 15 15.5 10 15.5 1.8 10 1.8 10Z" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linejoin="round"/><circle cx="10" cy="10" r="2.6" fill="none" stroke="currentColor" stroke-width="1.5"/></svg>';

// File-type icons for the list (shown until a file's picture is ready, and for files with no picture)
const ICON_LINE = '#8a8a8a';
const OFFICE_COLOR = { doc: '#185abd', docx: '#185abd', docm: '#185abd', rtf: '#185abd', odt: '#185abd', xls: '#107c41', xlsx: '#107c41', xlsm: '#107c41', xlsb: '#107c41', csv: '#107c41', ods: '#107c41', ppt: '#c43e1c', pptx: '#c43e1c' };
const ENVELOPE_SVG = '<svg viewBox="0 0 28 28" aria-hidden="true"><rect x="3.5" y="7" width="21" height="14.5" rx="1.5" fill="#fff" stroke="#0f6cbd" stroke-width="1.3"/><path d="M4.2 8 14 15.5 23.8 8" fill="none" stroke="#0f6cbd" stroke-width="1.3" stroke-linejoin="round"/></svg>';
const CLOUD_SVG = '<svg viewBox="0 0 28 28" aria-hidden="true"><path d="M8.6 21h11.6a4.4 4.4 0 0 0 .5-8.8 6.2 6.2 0 0 0-11.9 1.7A3.6 3.6 0 0 0 8.6 21Z" fill="#fff" stroke="#0f6cbd" stroke-width="1.3" stroke-linejoin="round"/></svg>';
const X_SVG = '<svg viewBox="0 0 20 20" width="14" height="14" aria-hidden="true"><path d="m5 5 10 10M15 5 5 15" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/></svg>';
const GRIP_SVG = '<svg viewBox="0 0 8 14" width="7" height="12" aria-hidden="true"><g fill="currentColor"><circle cx="2" cy="2" r="1.2"/><circle cx="6" cy="2" r="1.2"/><circle cx="2" cy="7" r="1.2"/><circle cx="6" cy="7" r="1.2"/><circle cx="2" cy="12" r="1.2"/><circle cx="6" cy="12" r="1.2"/></g></svg>';
const UP_SVG = '<svg viewBox="0 0 20 20" width="14" height="14" aria-hidden="true"><path d="M5 12.5 10 7.5l5 5" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/></svg>';
const DOWN_SVG = '<svg viewBox="0 0 20 20" width="14" height="14" aria-hidden="true"><path d="M5 7.5 10 12.5l5-5" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/></svg>';
const STOP_SVG = '<svg viewBox="0 0 20 20" width="20" height="20" aria-hidden="true"><path d="M7 2.5h6L17.5 7v6L13 17.5H7L2.5 13V7Z" fill="#b10e1c"/><path d="M6.5 10h7" stroke="#fff" stroke-width="2" stroke-linecap="round"/></svg>';
// The how-to animation's little pictures (a mouse pointer, Outlook's expand arrows, a paperclip)
const CURSOR_SVG = '<svg viewBox="0 0 16 22" width="16" height="22" aria-hidden="true"><path d="M1 1v17.5l4.4-4.2 2.9 6.6 2.7-1.2-2.9-6.5h6.1Z" fill="#fff" stroke="#242424" stroke-width="1.3" stroke-linejoin="round"/></svg>';
const CHEVRON_SVG = '<svg viewBox="0 0 10 10" aria-hidden="true"><path d="m3.5 1.5 3.5 3.5-3.5 3.5" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round"/></svg>';
const TRIANGLE_SVG = '<svg viewBox="0 0 10 10" aria-hidden="true"><path d="M3 1.5v7L8 5Z" fill="none" stroke="currentColor" stroke-width="1.1" stroke-linejoin="round"/></svg>';
// A pushpin: Axle's orange on a pinned template, an outline on the others
const PIN_SVG = '<svg class="pin-icon" viewBox="0 0 20 20" width="16" height="16" aria-hidden="true"><g transform="rotate(45 10 10)"><rect x="6.2" y="1.8" width="7.6" height="2.8" rx="1.3"/><path d="M7.3 4.6h5.4l-.7 4.9 2.7 2.5v1.5H5.3V12l2.7-2.5z"/><path class="pin-needle" d="M10 13.6v4.6"/></g></svg>';
const CLIP_SVG = '<svg viewBox="0 0 12 12" aria-hidden="true"><path d="M8.2 3.6 4.6 7.2a.9.9 0 0 0 1.3 1.3l3.9-3.9a1.9 1.9 0 0 0-2.7-2.7L3.2 5.8a2.9 2.9 0 0 0 4.1 4.1L9.6 7.6" fill="none" stroke="currentColor" stroke-width=".9" stroke-linecap="round"/></svg>';

const $ = (id) => document.getElementById(id);

// =============================================================================================
// WORDING: most of what reps read on the panel, in one place. To reword something, change the
// text between the double quotes. Keep the double quotes, the comma at the end, and anything in
// {curly brackets}. An apostrophe is fine; a double quote inside the text isn't. Then upload
// taskpane.js: the label changes everywhere it's used, within a few minutes (or close and reopen
// Outlook). Messages and warnings, and the template screens, aren't in this list.
// =============================================================================================
const WORDS = {
  // The list of files
  selectAll: "Select all",                         // the checkbox above the list
  selected: "{n} of {total} selected",             // next to Select all
  multiStop: "Multi-stop",                         // the checkbox above the list
  multiStopNote: "one PDF per stop: -1, -2…",      // the grey text after Multi-stop
  stop: "Stop {n}",                                // the stop picker on each file (and page), with Multi-stop on
  byPage: "By page",                               // a file's stop picker when its pages are at different stops
  accessorialTag: "Accessorial",                   // the drop-down tag on each checked file and on pages in the preview, until it's tagged
  notAccessorial: "Not an accessorial",            // in that drop-down, once something's tagged: takes the tag off
  taggedPages: "{type}: {pages}",                  // under a file tagged page by page, like "Lumper: page 2"
  oneEmailTip: "Only 1 email came through. To include the whole thread, select every email in it.",
  keepAddingTip: "Or keep adding as you click each one",  // the button under that tip
  keepAddingNote: "Click each email in the thread to add its files.", // in the Keep adding bar
  showLogos: "Show logos & icons",                 // under the list, when emails have logos in them

  // The buttons under the list, and the Email menu
  email: "Email",
  savePdf: "Save PDF…",
  blankEmail: "Blank email",
  blankEmailNote: "Just the PDF, no recipients",   // under Blank email
  team: "Team",                                    // the menu's headings over the templates
  mine: "Mine",
  pinned: "Pinned",                                // the heading over your pinned templates
  otherTemplates: "Other templates",               // under them: opens the rest, A to Z
  accessorialOnly: "Accessorial Only",             // the section for Accessorial Only templates (closed to start)
  pin: "Pin to the top",                           // the pin on each template
  unpin: "Unpin",
  manageTemplates: "My templates…",                // your own templates (the team's are made in the admin console)

  // Save PDF
  nameThePdf: "Name the PDF",
  save: "Save",
  cancel: "Cancel",                                // Save PDF and Create email

  // Create email (the accessorials' names and fields are written the same way in the email)
  loadNumber: "Load number",
  bolNumber: "BOL number",                         // needed for every email: it goes in the subject (0.28.5)
  noBol: "No BOL",                                 // the box to tick for a load without one (0.28.6): the subject leaves it out
  accessorials: "Accessorials",
  addAccessorial: "Add an accessorial",            // drops down the accessorials; each one picked gets its own box
  lumper: "Lumper",
  detention: "Detention",
  layover: "Layover",
  other: "Other",
  timeIn: "IN",                                    // Detention's and Layover's times
  appointment: "APPT",
  timeOut: "OUT",
  hoursRequested: "Hours requested",
  total: "Total",                                  // Lumper's and Other's amount
  otherType: "Type",                               // what the Other accessorial is (the request's subject says it)
  explain: "Explain",                              // Other's explanation, as typed (it goes in the email)
  shipper: "Shipper",                              // where a charge was
  receiver: "Receiver",
  receiverAtStop: "Receiver (Stop {n})",           // with Multi-stop on
  shipperOrReceiver: "Shipper or receiver?",       // the drop-down's prompt
  shipperOrStop: "Shipper or which stop?",         // the same, with Multi-stop on
  createEmail: "Create email",
  subject: "{load} // {bol} POD(s)",               // the email's subject ({bol}: the BOL number typed with the load number)
  subjectNoBol: "{load} POD(s)",                   // ...with No BOL ticked
  subjectAcc: "{load} // {bol} POD(s) - {types}",  // ...with accessorials in the email (0.28.14); {types} is like Lumper/Detention
  subjectAccNoBol: "{load} POD(s) - {types}",      // ...and No BOL ticked
  blankSubject: "{load} // {bol}",                 // a Blank email's subject, and an Accessorial Only template's with none picked (0.28.14); with accessorials it's accessorialSubject, below
  blankSubjectNoBol: "{load}",                     // ...with No BOL ticked

  // The separate accessorial email (for templates with "Accessorials in a separate email")
  accessorialSubject: "{load} // {bol} - {types}", // its subject, and an Accessorial Only template's; {types} is like Lumper/Detention
  accessorialSubjectNoBol: "{load} - {types}",     // ...with No BOL ticked
  accessorialIntro: "Please see the {types} request for load {load} below.", // its first line, unless the template has its own

  // The rate confirmation check
  looksLikeRateCon: "Looks like a rate confirmation", // under a flagged file
  leaveItOut: "Leave it out",
  leaveThemOut: "Leave them out",
  notARateCon: "Not a rate con",
  rateConBadge: "Rate con?",                       // on a flagged page in the preview

  // The preview
  includeInPdf: "Include in PDF",
  rotate: "Rotate",                                // the button on each page and photo (turns it a quarter clockwise)
  movePageUp: "Move page up",                      // the arrows on each page of a PDF or fax in the preview
  movePageDown: "Move page down",
  pageOrder: "New page order: {pages}",            // under a file whose pages were moved, like "New page order: 2, 1, 3"
  resetOrder: "Reset page order",                  // in the preview, once pages have been moved

  // The bottom of the panel, and Settings (the gear across from Test report)
  testReport: "Test report",
  copyReport: "Copy report",
  settings: "Settings",
  appearance: "Appearance",                        // drops down Light, Dark and Match Outlook
  light: "Light",
  dark: "Dark",
  matchOutlook: "Match Outlook",
  textSize: "Text size",                           // drops down Small, Medium and Large
  textSmall: "Small",
  textMedium: "Medium",
  textLarge: "Large",
  tagAccessorials: "Tag accessorials by file name", // a switch: files named like receipts start out tagged Lumper
  tagAccessorialsNote: "Files named like receipts start out tagged Lumper", // under that switch
  keepAdding: "Keep adding",                       // a switch: each email you click adds its files to the list
  keepAddingSwitchNote: "Each email you click adds its files", // under that switch
  help: "Help",                                    // the last thing in Settings: opens the Restack wiki in your browser

  // A new email
  attachPdf: "Attach PDF",                         // in the panel and messages (the ribbon's is in the install file)
};

/** A WORDS entry with its {placeholders} filled in. */
function word(key, values = {}) {
  const text = Object.prototype.hasOwnProperty.call(WORDS, key) ? WORDS[key] : key;
  return String(text).replace(/\{(\w+)\}/g, (match, name) => (Object.prototype.hasOwnProperty.call(values, name) ? String(values[name]) : match));
}

/** Puts WORDS into the page's fixed labels: elements marked data-w (text), data-w-aria and data-w-title. */
function applyWords() {
  for (const node of document.querySelectorAll('[data-w]')) node.textContent = word(node.dataset.w);
  for (const node of document.querySelectorAll('[data-w-aria]')) node.setAttribute('aria-label', word(node.dataset.wAria));
  for (const node of document.querySelectorAll('[data-w-title]')) node.title = word(node.dataset.wTitle);
}

/** The team key from the install file (?team=… in the add-in's address). Read first thing. */
function readTeamKey() {
  try {
    // The console: from the link Outlook opened (#k=…), or kept in this browser from last time
    const key = CONSOLE
      ? new URLSearchParams(window.location.hash.replace(/^#/, '')).get('k') || readSetting('teamKey')
      : new URLSearchParams(window.location.search).get('team');
    return key && /^[A-Za-z0-9_-]{22}$/.test(key) ? key : null;
  } catch (error) {
    return null;
  }
}

const team = {
  key: readTeamKey(),
  status: 'unknown',   // nokey | nofile | ok | wrongkey | error
  published: null,     // the decrypted team.json
  draft: null,         // the admin's edits that aren't published yet
  draftBase: null,     // what they started from (0.26): the published version, and each template's and setting's fingerprint
  merged: null,        // opening the console added another admin's newer changes to them: { by, updated, conflicts }
  sent: null,          // what this browser last published, until the site has it (0.26): { base, parent, team }
  replaced: null,      // a version not built on your last publish replaced it, so your changes are back: { by, updated }
  publishedVia: '',    // how the last Publish to team went: github, function (Restack Usage) or download
  me: '',              // this Outlook account's email address
  level: 'full',       // the console's admin: full, or templates (a template admin, 0.28)
  error: '',
  justPublished: false,
};

const state = {
  files: [],
  checked: new Set(),
  showLogos: false,
  topic: '',
  fileName: '',          // the name typed in "Name the PDF" (for the current thread)
  loadNumber: '',        // the load number typed for an email template (for the current thread)
  bolNumber: '',         // ...and its BOL number (0.28.5)
  noBol: false,          // ...or No BOL ticked for it (0.28.6)
  accessorials: emptyAccessorials(), // the accessorials picked and typed for the current thread
  myTemplates: [],
  multiStop: false,      // Multi-stop: one PDF per stop, named -1, -2… (for the current thread)
  order: null,           // file ids in the order you put them (null: as they came, oldest first)
  places: new Map(),     // each checked file's place in its PDF (1, 2, 3…), worked out by renderList
  messages: 0,
  failed: 0,
  seen: new Set(),       // the emails the list was read from (Keep adding skips them)
  keepWaiting: new Map(), // Keep adding: emails clicked that haven't gone in yet (itemId -> pick), so quick clicks all count
  fresh: false,          // the next load starts a new list even with Keep adding on (Start over)
  loadToken: 0,
  busy: false,
  reloadPending: false,
  built: new Map(),      // PDFs already built for the current selection, so Save then Email doesn't rebuild
  rcPending: false,      // the rate confirmation check is still going through the files
  previewIndex: -1,
  previewToken: 0,
  env: [],
  log: [],
};

// --------------------------------------------------------------------------- small helpers

function el(tag, className, text) {
  const node = document.createElement(tag);
  if (className) node.className = className;
  if (text !== undefined) node.textContent = text;
  return node;
}

/** A note under a file, where "pages 1–3" (or "page 2") stays on one line. */
function noteEl(className, text) {
  const node = el('span', className);
  String(text).split(/(pages? \d+(?:–\d+)?|\d+–\d+)/i).forEach((part, i) => {
    if (part) node.append(i % 2 ? el('span', 'nowrap', part) : part);
  });
  return node;
}

function userError(message) {
  const error = new Error(message);
  error.userMessage = message;
  return error;
}

/** Office.js callback API -> Promise. */
function call(start) {
  return new Promise((resolve, reject) => {
    try {
      start((result) => {
        if (result && result.status === Office.AsyncResultStatus.Failed) {
          reject(new Error((result.error && result.error.message) || 'Outlook reported an error'));
        } else {
          resolve(result ? result.value : undefined);
        }
      });
    } catch (error) {
      reject(error);
    }
  });
}

function base64ToBytes(base64) {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
  return bytes;
}

function bytesToBase64(bytes) {
  let binary = '';
  for (let i = 0; i < bytes.length; i += 0x8000) {
    binary += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
  }
  return btoa(binary);
}

/** Sizes in KB and MB of 1000, the same MB as the 10 MB limit, so a file shown as 9.8 MB isn't split. */
function humanSize(n) {
  if (n < 1000) return `${n} B`;
  if (n < 999500) return `${Math.round(n / 1000)} KB`;
  return `${(n / MB).toFixed(1)} MB`;
}

function plural(n, word, many) {
  return `${n} ${n === 1 ? word : (many || `${word}s`)}`;
}

function extOf(name) {
  const match = /\.([^.]+)$/.exec(name || '');
  return match ? match[1].toLowerCase() : '';
}

function stripPrefixes(subject) {
  return String(subject || '').replace(/^\s*((re|fw|fwd|aw|wg|sv|vs|tr)\s*(\[\d+\])?\s*:\s*)+/i, '').trim();
}

function safeName(text) {
  const name = String(text || '').replace(/[<>:"/\\|?*\u0000-\u001f]/g, '_').replace(/[. ]+$/, '').trim();
  return name.slice(0, 120) || 'Combined attachments';
}

/** Save PDF's file name: the name you typed for this thread, else the load number, else the subject. */
function pdfName() {
  return `${safeName(state.fileName || state.loadNumber || guessLoadNumber(state.topic) || state.topic || 'Combined attachments')}.pdf`;
}

/** What was typed in "Name the PDF", made safe for Windows. Blank means "use the default name". */
function cleanFileName(text) {
  const name = String(text || '').trim().replace(/\.pdf$/i, '').trim();
  return name ? safeName(name) : '';
}

function readSetting(key) {
  try {
    return localStorage.getItem(`${STORE_PREFIX}${key}`);
  } catch (error) {
    return null;
  }
}

function writeSetting(key, value) {
  try {
    if (value === null) localStorage.removeItem(`${STORE_PREFIX}${key}`);
    else localStorage.setItem(`${STORE_PREFIX}${key}`, value);
  } catch (error) {
    // not remembered; harmless
  }
}

/** "10/14 3:00 PM": short enough for the Details view's column. */
function shortDate(date) {
  if (!date || isNaN(date.getTime())) return '';
  const day = date.toLocaleDateString(undefined, { month: 'numeric', day: 'numeric' });
  const time = date.toLocaleTimeString(undefined, { hour: 'numeric', minute: '2-digit' });
  return `${day} ${time}`;
}

function fmtDate(date) {
  if (!date || isNaN(date.getTime())) return '';
  const day = date.toLocaleDateString(undefined, { month: 'short', day: 'numeric' });
  const time = date.toLocaleTimeString(undefined, { hour: 'numeric', minute: '2-digit' });
  return `${day}, ${time}`;
}

function debounce(fn, ms) {
  let timer;
  return (...args) => {
    clearTimeout(timer);
    timer = setTimeout(() => fn(...args), ms);
  };
}

function supports(version) {
  try {
    return Office.context.requirements.isSetSupported('Mailbox', version);
  } catch (error) {
    return false;
  }
}

function kindOf(name, contentType, attachmentType) {
  const type = String(attachmentType || '').toLowerCase();
  if (type === 'item') return 'Email';
  if (type === 'cloud') return 'Link';
  const ext = extOf(name);
  const mime = String(contentType || '').toLowerCase();
  if (ext === 'pdf' || mime === 'application/pdf') return 'PDF';
  if (ext === 'tif' || ext === 'tiff' || mime === 'image/tiff') return 'TIFF';
  if (IMAGE_EXT.has(ext) || /^image\/(jpeg|png|gif|bmp|webp)$/.test(mime)) return 'Image';
  if (ext === 'heic' || ext === 'heif' || /^image\/hei[cf]$/.test(mime)) return 'HEIC';
  if (OFFICE_EXT.has(ext)) return 'Office';
  if (ext === 'msg' || ext === 'eml') return 'Email';
  return 'Other';
}

function canCombine(file) {
  return COMBINABLE.has(file.kind) && !!file.bytes;
}

// --------------------------------------------------------------------------- status, report

function setSummary(text) {
  $('summary').textContent = text || '';
}

function setStatus(text, tone) {
  const node = $('status');
  node.textContent = text || '';
  node.className = `status${tone ? ` ${tone}` : ''}`;
  clearParts();
}

/** After a split save: a button per file, in case Outlook held back the later downloads. */
function showParts(files) {
  const box = $('parts');
  box.textContent = '';
  box.append(el('span', 'muted', "Didn't get them all? Click a file to download it:"));
  for (const file of files) {
    const button = el('button', 'link-btn', file.name);
    button.type = 'button';
    button.addEventListener('click', () => {
      try {
        downloadBytes(file.bytes, file.name);
        log(`Download: ${file.name} again`);
      } catch (error) {
        fail(error);
      }
    });
    box.append(button);
  }
  box.hidden = false;
}

function clearParts() {
  const box = $('parts');
  if (!box || box.hidden) return;
  box.hidden = true;
  box.textContent = '';
}

function log(text) {
  const stamp = new Date().toTimeString().slice(0, 8);
  state.log.push(`${stamp}  ${text}`);
  renderReport();
}

function renderReport() {
  $('report').value = [...state.env, '', ...state.log].join('\n');
}

function collectEnvironment() {
  const lines = [`Restack ${VERSION}${CONSOLE ? ' admin console' : ''} (test build)`];
  try {
    const diag = Office.context.diagnostics || {};
    const mailDiag = (Office.context.mailbox && Office.context.mailbox.diagnostics) || {};
    lines.push(`Outlook: ${mailDiag.hostName || diag.host || '?'} ${mailDiag.hostVersion || diag.version || ''} on ${diag.platform || Office.context.platform || '?'}`);
    lines.push(`Mailbox API 1.8 / 1.13 / 1.15: ${['1.8', '1.13', '1.15'].map((v) => (supports(v) ? 'yes' : 'no')).join(' / ')}`);
  } catch (error) {
    lines.push(`Outlook details unavailable: ${error.message}`);
  }
  let framed = 'unknown';
  try {
    framed = window.self !== window.top ? 'yes' : 'no';
  } catch (error) {
    framed = 'yes';
  }
  lines.push(`Inside a frame: ${framed} · Save dialog API: ${typeof window.showSaveFilePicker === 'function' ? 'present' : 'missing'}`);
  lines.push(`Browser: ${navigator.userAgent}`);
  state.env = lines;
  renderReport();
}

async function copyReport() {
  const text = $('report').value;
  try {
    await navigator.clipboard.writeText(text);
    flashCopy('Copied');
    return;
  } catch (error) {
    // fall back to selecting the text
  }
  const box = $('report');
  box.focus();
  box.select();
  let copied = false;
  try {
    copied = document.execCommand('copy');
  } catch (error) {
    copied = false;
  }
  flashCopy(copied ? 'Copied' : 'Press Ctrl+C to copy');
}

function flashCopy(text) {
  const button = $('btn-copy-report');
  button.textContent = text;
  setTimeout(() => { button.textContent = word('copyReport'); }, 2500);
}

function fail(error) {
  const message = (error && (error.userMessage || error.message)) || String(error);
  log(`Error: ${message}`);
  if (CONSOLE) consoleNote(message, 'error');
  else setStatus(message, 'error');
}

// --------------------------------------------------------------------------- views

function showView(name) {
  for (const id of ['read-view', 'compose-view', 'message-view']) $(id).hidden = id !== name;
  $('actions').hidden = name !== 'read-view';
}

function showMessage(text) {
  $('message-text').textContent = text;
  showView('message-view');
}

// --------------------------------------------------------------------------- only one email came through: tip and how-to

/**
 * When only one email came through, a tip under the summary. Outlook doesn't say how many emails
 * the conversation has, so it shows whenever there's just one. Its info icon (hover or click)
 * plays a short how-to for selecting every email, for new Outlook or classic Outlook.
 */
function renderOneEmailTip(messages) {
  const show = messages === 1 && !prefs.keepAdding; // with Keep adding on, its bar says what to do
  $('one-tip').hidden = !show;
  if (!show) closeHowto(false);
  else log('Tip: only 1 email came through');
}

const HOWTO = {
  new: {
    label: 'New Outlook',
    steps: [
      'Click › next to the conversation to open it.',
      'Tick the checkbox at the top of the conversation.',
      'Every email is selected, so Restack reads them all.',
    ],
    note: '',
    script: [ // what the pointer does, step by step (wait: ms before the next frame)
      { step: 0, state: 'collapsed', cursor: 'rest', wait: 900 },
      { cursor: 'chev', wait: 850 },
      { click: true, state: 'expanded', wait: 1000 },
      { step: 1, cursor: 'head-check', wait: 850 },
      { click: true, state: 'all', wait: 500 },
      { step: 2, cursor: 'rest', wait: 2800 },
    ],
  },
  classic: {
    label: 'Classic Outlook',
    steps: [
      'Click ▷ next to the conversation to open it.',
      'Click the first email under it.',
      'Hold Shift and click the last email.',
      'Every email is selected, so Restack reads them all.',
    ],
    note: 'To pick only some of them, hold Ctrl and click each one.',
    script: [
      { step: 0, state: 'collapsed', cursor: 'rest', wait: 900 },
      { cursor: 'chev', wait: 850 },
      { click: true, state: 'expanded', wait: 1000 },
      { step: 1, cursor: 'first', wait: 850 },
      { click: true, state: 'first', wait: 700 },
      { step: 2, shift: true, cursor: 'last', wait: 1100 },
      { click: true, state: 'range', wait: 500 },
      { step: 3, shift: false, cursor: 'rest', wait: 2800 },
    ],
  },
  flat: { // mail shown as individual messages, not conversations: Keep adding
    label: 'No conversations',
    steps: [
      'Pin Restack: click the pin at the top of its panel, so it stays open.',
      'Turn on Keep adding (under this tip, or in Settings).',
      'Click each email in the thread. Restack adds its files to the list.',
    ],
    note: 'Or search for the load number and press Ctrl+A to select every result at once. They have to be in the same folder.',
    script: [
      { step: 0, state: 'flat', cursor: 'rest', wait: 1300 },
      { step: 1, wait: 1300 },
      { step: 2, cursor: 'r1', wait: 850 },
      { click: true, mark: 'r1', wait: 900 },
      { cursor: 'r3', wait: 850 },
      { click: true, mark: 'r3', wait: 900 },
      { cursor: 'r5', wait: 850 },
      { click: true, mark: 'r5', wait: 700 },
      { cursor: 'rest', wait: 2600 },
    ],
  },
};
const HOWTO_TABS = [['howto-tab-new', 'new'], ['howto-tab-classic', 'classic'], ['howto-tab-flat', 'flat']];

// The made-up conversation the how-to plays with
const HOWTO_EMAILS = [
  { who: 'Dispatch', what: 'POD stop 1', clip: true },
  { who: 'You', what: 'Got it, thanks!', clip: false },
  { who: 'Driver', what: 'Lumper receipt', clip: true },
  { who: 'Dispatch', what: 'POD stop 2', clip: true },
];
// ...and the same load's emails among others, for mail that isn't shown as conversations
const HOWTO_FLAT = [
  { who: 'Dispatch', what: 'Load 3645493 PODs', files: 2 },
  { who: 'Billing', what: 'Invoice 88123', files: 0 },
  { who: 'Driver', what: 'RE: Load 3645493 PODs', files: 1 },
  { who: 'Broker', what: 'New load offer', files: 0 },
  { who: 'Dispatch', what: 'RE: Load 3645493 PODs', files: 1 },
];

const howto = { client: 'new', detected: '', pinned: false, token: 0, hoverTimer: 0, leaveTimer: 0 };

/** Which Outlook this is: 'classic', 'new' (new Outlook or the web) or '' when it doesn't say. */
function detectOutlook() {
  try {
    const host = String((Office.context.mailbox.diagnostics || {}).hostName || '');
    if (host === 'Outlook') return 'classic';
    if (host === 'newOutlookWindows' || host === 'OutlookWebApp') return 'new';
  } catch (error) {
    // not told
  }
  return '';
}

function hostLabel() {
  try {
    const host = String((Office.context.mailbox.diagnostics || {}).hostName || '');
    if (host === 'OutlookWebApp') return 'Outlook on the web, which works like New Outlook';
  } catch (error) {
    // not told
  }
  return howto.detected ? HOWTO[howto.detected].label : '';
}

function buildHowtoStage(client) {
  const stage = $('howto-stage');
  stage.textContent = '';
  stage.dataset.client = client;
  stage.dataset.state = 'collapsed';
  stage.classList.remove('shift');
  if (client === 'flat') {
    buildFlatStage(stage);
    return;
  }
  const list = el('div', 'ml');
  const head = el('div', 'ml-row ml-head');
  const chev = el('span', 'ml-chev');
  chev.dataset.target = 'chev';
  chev.innerHTML = client === 'classic' ? TRIANGLE_SVG : CHEVRON_SVG;
  head.append(chev);
  if (client === 'new') {
    const box = el('span', 'ml-check');
    box.dataset.target = 'head-check';
    head.append(box);
  }
  const title = el('span', 'ml-lines');
  title.append(el('b', '', 'Load 3645493 PODs'), el('i', '', `${HOWTO_EMAILS.length} emails`));
  head.append(title);
  const kids = el('div', 'ml-kids');
  HOWTO_EMAILS.forEach((email, i) => {
    const row = el('div', 'ml-row ml-kid');
    if (i === 0) row.dataset.target = 'first';
    if (i === HOWTO_EMAILS.length - 1) row.dataset.target = 'last';
    if (client === 'new') row.append(el('span', 'ml-check'));
    const text = el('span', 'ml-lines');
    text.append(el('b', '', email.who), el('i', '', email.what));
    row.append(text);
    if (email.clip) {
      const clip = el('span', 'ml-clip');
      clip.innerHTML = CLIP_SVG;
      row.append(clip);
    }
    kids.append(row);
  });
  list.append(head, kids);
  const ring = el('span', 'ml-ring');
  const cursor = el('span', 'ml-cursor');
  cursor.innerHTML = CURSOR_SVG;
  stage.append(list, ring, cursor, el('span', 'ml-key', 'Shift'));
}

/** The individual-messages picture: the load's emails among others, and what Restack has added so far. */
function buildFlatStage(stage) {
  stage.dataset.state = 'flat';
  const list = el('div', 'ml ml-flat');
  HOWTO_FLAT.forEach((email, i) => {
    const row = el('div', 'ml-row');
    row.dataset.target = `r${i + 1}`;
    row.dataset.files = String(email.files);
    const text = el('span', 'ml-lines');
    text.append(el('b', '', email.who), el('i', '', email.what));
    row.append(text);
    if (email.files) {
      const clip = el('span', 'ml-clip');
      clip.innerHTML = CLIP_SVG;
      row.append(clip, el('span', 'ml-add', `+${email.files}`));
    }
    list.append(row);
  });
  const ring = el('span', 'ml-ring');
  const cursor = el('span', 'ml-cursor');
  cursor.innerHTML = CURSOR_SVG;
  stage.append(list, el('span', 'ml-tally', ''), ring, cursor);
  markFlat(stage, null);
}

/** Marks an email as added in the individual-messages picture (null starts over), and counts its files. */
function markFlat(stage, target) {
  if (!target) for (const row of stage.querySelectorAll('.ml-row.added')) row.classList.remove('added');
  else {
    const row = stage.querySelector(`[data-target="${target}"]`);
    if (row) row.classList.add('added');
  }
  const rows = [...stage.querySelectorAll('.ml-row.added')];
  const files = rows.reduce((sum, row) => sum + Number(row.dataset.files || 0), 0);
  const tally = stage.querySelector('.ml-tally');
  if (tally) tally.textContent = rows.length ? `Restack: ${plural(files, 'file')} from ${plural(rows.length, 'email')}` : 'Restack: Keep adding is on';
}

/** Where the pointer goes for a target: the middle of a small box, or into a row's text. */
function howtoPoint(stage, target) {
  if (target === 'rest') return [stage.clientWidth - 40, stage.clientHeight - 30];
  const node = stage.querySelector(`[data-target="${target}"]`);
  if (!node) return [stage.clientWidth / 2, stage.clientHeight / 2];
  const s = stage.getBoundingClientRect();
  const r = node.getBoundingClientRect();
  const zoom = pageZoom(); // (positions on the page are zoomed with the text size; the stage's own aren't)
  const x = r.width < 40 * zoom ? r.left + r.width / 2 : r.left + Math.min(70 * zoom, r.width / 2);
  return [Math.round((x - s.left) / zoom), Math.round((r.top + r.height / 2 - s.top) / zoom)];
}

function moveHowtoCursor(stage, target, instant) {
  const cursor = stage.querySelector('.ml-cursor');
  const [x, y] = howtoPoint(stage, target);
  cursor.classList.toggle('instant', !!instant);
  cursor.style.transform = `translate(${x}px, ${y}px)`;
  stage.dataset.at = target;
  if (instant) void cursor.offsetWidth; // apply the jump before transitions come back
  cursor.classList.remove('instant');
}

function howtoClick(stage) {
  const ring = stage.querySelector('.ml-ring');
  const [x, y] = howtoPoint(stage, stage.dataset.at || 'rest');
  ring.style.left = `${x}px`;
  ring.style.top = `${y}px`;
  ring.classList.remove('go');
  void ring.offsetWidth; // restart the ripple
  ring.classList.add('go');
}

function markHowtoStep(index) {
  [...$('howto-steps').children].forEach((item, i) => {
    item.classList.toggle('on', i === index);
    item.classList.toggle('done', index >= 0 && i < index);
  });
}

function reducedMotion() {
  try {
    return window.matchMedia('(prefers-reduced-motion: reduce)').matches;
  } catch (error) {
    return false;
  }
}

/** Plays the how-to over and over until the box closes (or the other Outlook is picked). */
async function playHowto(token) {
  const stage = $('howto-stage');
  const plan = HOWTO[howto.client];
  if (reducedMotion()) { // just the end result, with every step listed
    if (howto.client === 'flat') {
      for (const frame of plan.script) if (frame.mark) markFlat(stage, frame.mark);
    } else {
      stage.dataset.state = howto.client === 'classic' ? 'range' : 'all';
    }
    markHowtoStep(-1);
    return;
  }
  moveHowtoCursor(stage, 'rest', true);
  while (token === howto.token) {
    if (howto.client === 'flat') markFlat(stage, null);
    for (const frame of plan.script) {
      if (token !== howto.token) return;
      if (frame.step !== undefined) markHowtoStep(frame.step);
      if (frame.shift !== undefined) stage.classList.toggle('shift', frame.shift);
      if (frame.cursor) moveHowtoCursor(stage, frame.cursor);
      if (frame.click) howtoClick(stage);
      if (frame.state) stage.dataset.state = frame.state;
      if (frame.mark) markFlat(stage, frame.mark);
      await new Promise((resolve) => setTimeout(resolve, frame.wait));
    }
  }
}

function showHowtoFor(client) {
  howto.client = client;
  for (const [id, which] of HOWTO_TABS) {
    $(id).setAttribute('aria-selected', String(which === client));
    $(id).tabIndex = which === client ? 0 : -1;
  }
  const plan = HOWTO[client];
  const steps = $('howto-steps');
  steps.textContent = '';
  for (const text of plan.steps) steps.append(el('li', '', text));
  $('howto-note').textContent = plan.note;
  $('howto-note').hidden = !plan.note;
  const label = client === 'flat' ? '' : hostLabel();
  $('howto-you').textContent = label ? `You're using ${label}.` : '';
  $('howto-you').hidden = !label;
  buildHowtoStage(client);
  const token = ++howto.token;
  requestAnimationFrame(() => {
    if (token === howto.token) playHowto(token).catch(() => {});
  });
}

function positionHowto() {
  const zoom = pageZoom(); // the tip's position is in zoomed pixels; the box's own style isn't
  const tip = $('one-tip').getBoundingClientRect();
  const top = Math.max(8, Math.round(Math.min(tip.bottom + 6, window.innerHeight - 160)));
  $('howto').style.top = `${Math.round(top / zoom)}px`;
  $('howto').style.maxHeight = `${Math.round(Math.max(150, window.innerHeight - top - 8) / zoom)}px`;
}

function openHowto(pin) {
  clearTimeout(howto.leaveTimer);
  clearTimeout(howto.hoverTimer);
  if (pin) howto.pinned = true;
  if (!$('howto').hidden) return;
  if ($('one-tip').hidden) return;
  if (!howto.detected) {
    howto.detected = detectOutlook();
    howto.client = howto.detected || 'new';
  }
  positionHowto();
  $('howto').hidden = false;
  $('tip-info').setAttribute('aria-expanded', 'true');
  showHowtoFor(howto.client);
  log(`Tip: how-to opened (${HOWTO[howto.client].label}${pin ? ', clicked' : ', hovered'})`);
}

function closeHowto(returnFocus) {
  clearTimeout(howto.hoverTimer);
  clearTimeout(howto.leaveTimer);
  howto.token += 1; // stops the animation
  howto.pinned = false;
  if ($('howto').hidden) return;
  $('howto').hidden = true;
  $('tip-info').setAttribute('aria-expanded', 'false');
  if (returnFocus) $('tip-info').focus();
}

/** Hovering opens the how-to; moving away closes it again, unless it was clicked open. */
function laterCloseHowto() {
  if (howto.pinned) return;
  clearTimeout(howto.leaveTimer);
  howto.leaveTimer = setTimeout(() => closeHowto(false), 350);
}

function wireHowto() {
  const info = $('tip-info');
  info.addEventListener('mouseenter', () => {
    clearTimeout(howto.leaveTimer);
    clearTimeout(howto.hoverTimer);
    howto.hoverTimer = setTimeout(() => openHowto(false), 200);
  });
  info.addEventListener('mouseleave', () => {
    clearTimeout(howto.hoverTimer);
    laterCloseHowto();
  });
  info.addEventListener('click', () => {
    if (!$('howto').hidden && howto.pinned) closeHowto(true);
    else openHowto(true);
  });
  $('howto').addEventListener('mouseenter', () => clearTimeout(howto.leaveTimer));
  $('howto').addEventListener('mouseleave', laterCloseHowto);
  $('howto-close').addEventListener('click', () => closeHowto(true));
  HOWTO_TABS.forEach(([id, client], i) => {
    $(id).addEventListener('click', () => {
      howto.pinned = true;
      if (client !== howto.client) showHowtoFor(client);
    });
    $(id).addEventListener('keydown', (event) => {
      if (event.key !== 'ArrowLeft' && event.key !== 'ArrowRight') return;
      event.preventDefault();
      howto.pinned = true;
      const [nextId, next] = HOWTO_TABS[(i + (event.key === 'ArrowRight' ? 1 : HOWTO_TABS.length - 1)) % HOWTO_TABS.length];
      showHowtoFor(next);
      $(nextId).focus();
    });
  });
  document.addEventListener('pointerdown', (event) => {
    if (!$('howto').hidden && !event.target.closest('#howto, #tip-info')) closeHowto(false);
  });
  window.addEventListener('resize', () => {
    if (!$('howto').hidden) positionHowto();
  });
}

// --------------------------------------------------------------------------- reading the thread

let loadChain = Promise.resolve();

/**
 * Reloads the list for the current selection. Runs one load at a time (Outlook lets an
 * add-in open only one selected email at a time), and the newest request wins.
 */
function loadThread() {
  if (state.busy) {
    state.reloadPending = true;
    return Promise.resolve();
  }
  const token = ++state.loadToken;
  const run = loadChain.then(() => (token === state.loadToken ? loadThreadNow(token) : undefined));
  loadChain = run.catch(() => {});
  return run;
}

async function loadThreadNow(token) {
  // Keep adding: once there's a list, each email clicked adds its files instead of replacing it
  if (prefs.keepAdding && !state.fresh && state.seen.size) {
    await addFromSelection(token);
    return;
  }
  // Outlook also says the selection changed when the same emails are still selected. The list, its ticks
  // and an open Create email step then stay as they are, instead of starting again (0.28.15)
  if (!state.fresh && state.seen.size && !state.failed) {
    const still = await selectedEmails();
    if (token !== state.loadToken) return;
    if (still && still.length === state.seen.size && still.every((pick) => state.seen.has(pick.itemId))) {
      log('Same emails still selected: the list stays as it is');
      resumeChecks(token); // this load stopped the ones that were running
      return;
    }
    // (for the Test report: why a Create email step that was open has closed)
    if (!$('load-form').hidden) log(`Create email step closed: Outlook's selection went from ${plural(state.seen.size, 'email')} to ${still ? still.length : 0}`);
  }
  state.fresh = false;
  state.seen = new Set(); // (until this load is done, so one that's cut short isn't taken for the list's)
  state.keepWaiting.clear();
  hideKeepAsk();
  closePreview();
  closeQuiz();
  hideNameForm();
  hideLoadForm();
  closeEmailMenu(false);
  renderOneEmailTip(0);
  state.fileName = '';
  state.loadNumber = '';
  state.bolNumber = '';
  state.noBol = false;
  state.accessorials = emptyAccessorials();
  state.multiStop = false; // a new thread starts as a single-stop load
  state.order = null;      // ...in the order its files came in
  state.built.clear();
  setStatus('');
  setSummary('Reading the selected emails…');

  const picks = await selectedEmails();
  if (token !== state.loadToken) return;
  if (!picks) {
    state.files = [];
    state.seen = new Set();
    setSummary('');
    renderKeepBar();
    showMessage('Select an email, or click a whole conversation, to see its attachments.');
    return;
  }
  const read = await readEmails(picks, token);
  if (!read) return;

  // Oldest first, so a file sent around several times is credited to whoever sent it first.
  read.found.sort(byDate);
  const files = await mergeDuplicates(read.found);
  if (token !== state.loadToken) return;
  files.forEach((file, index) => {
    file.id = index;
    file.smallLogo = looksLikeLogo(file);
  });

  state.files = files;
  state.messages = read.messages;
  state.failed = read.failed;
  state.seen = new Set(picks.map((pick) => pick.itemId).filter(Boolean));
  state.topic = stripPrefixes(read.subjects[0] || '');
  state.checked = new Set(); // nothing checked until you pick (or Select all)
  applyReceiptNames(false);
  $('title').textContent = state.topic || 'Restack';
  renderSummary();
  renderOneEmailTip(read.messages);
  renderKeepBar();

  if (!files.length) {
    showMessage(`No attachments in ${read.messages === 1 ? 'this email' : `these ${read.messages} emails`}.`);
    return;
  }
  showView('read-view');
  renderList();
  const dupes = files.reduce((sum, f) => sum + f.copies - 1, 0);
  log(`Found ${plural(files.length, 'file')}${dupes ? `, ${plural(dupes, 'duplicate')} merged` : ''}${read.failed ? `, ${read.failed} unreadable` : ''}`);
  logLogos(files);
  logScans(files);
  fillThumbs(token).catch((error) => log(`Pictures: stopped (${error.message})`));
  checkRateCons(token).catch((error) => log(`Rate con check: stopped (${error.message})`));
}

function byDate(a, b) {
  return (a.date ? a.date.getTime() : 0) - (b.date ? b.date.getTime() : 0);
}

/** The test report says which pictures are hidden as logos & icons, and how big they are. */
function logLogos(files) {
  const logos = files.filter((file) => file.smallLogo);
  if (logos.length) log(`Hidden as logos & icons: ${logos.map((file) => `"${file.name}"${file.dims ? ` (${file.dims[0]} × ${file.dims[1]})` : ''}`).join(', ')}`);
}

function logScans(files) {
  for (const file of files) {
    const scans = file.kind === 'PDF' && file.bytes ? scanFormats(file.bytes) : '';
    if (scans) log(`${file.name}: has ${scans} images`);
  }
}

/**
 * The selected emails ([{ itemId, subject, itemMode, hasAttachment }]), or the open one where
 * Outlook can't say what's selected ([{ itemId, subject, open }]), or null when nothing is.
 */
async function selectedEmails() {
  const mailbox = Office.context.mailbox;
  let selected = [];
  if (supports('1.13') && typeof mailbox.getSelectedItemsAsync === 'function') {
    try {
      selected = (await call((done) => mailbox.getSelectedItemsAsync(done))) || [];
    } catch (error) {
      log(`Couldn't read the selection: ${error.message}`);
    }
  }
  if (selected.length && supports('1.15') && typeof mailbox.loadItemByIdAsync === 'function') {
    return selected.map((pick) => ({ itemId: pick.itemId, subject: pick.subject, itemMode: pick.itemMode, hasAttachment: pick.hasAttachment, multi: true }));
  }
  if (mailbox.item) {
    if (selected.length > 1) log('Multi-select not available here: reading the open email');
    return [{ itemId: String(mailbox.item.itemId || ''), subject: mailbox.item.subject || '', open: mailbox.item }];
  }
  return null;
}

/** Reads the emails' attachments. Returns { found, subjects, failed, messages }, or null when a newer load took over. */
async function readEmails(picks, token) {
  const mailbox = Office.context.mailbox;
  const found = [];
  const subjects = [];
  let failed = 0;
  let messages = 0;
  for (let i = 0; i < picks.length; i++) {
    if (token !== state.loadToken) return null;
    const pick = picks[i];
    messages += 1;
    if (pick.subject) subjects.push(pick.subject);
    if (pick.open) {
      failed += await readAttachments(pick.open, found, token, 'Open email');
      continue;
    }
    if (String(pick.itemMode || '').toLowerCase() === 'compose') {
      log(`Skipped a draft: ${pick.subject || '(no subject)'}`);
      continue;
    }
    // No skipping on hasAttachment: classic Outlook reports false when the only
    // attachments are pictures pasted into the body.
    setSummary(`Reading email ${i + 1} of ${picks.length}…`);
    let item;
    try {
      item = await call((done) => mailbox.loadItemByIdAsync(pick.itemId, done));
    } catch (error) {
      failed += 1;
      log(`Couldn't open "${pick.subject || 'an email'}": ${error.message}`);
      continue;
    }
    try {
      failed += await readAttachments(item, found, token, `Email ${i + 1} (paperclip: ${pick.hasAttachment === false ? 'no' : pick.hasAttachment ? 'yes' : '?'})`);
    } finally {
      try {
        await call((done) => item.unloadAsync(done));
      } catch (error) {
        log(`Couldn't close an email after reading it: ${error.message}`);
      }
    }
  }
  if (token !== state.loadToken) return null;
  log(picks.some((pick) => pick.multi) ? `Read ${plural(picks.length, 'selected email')} (multi-select)` : 'Read the open email');
  return { found, subjects, failed, messages };
}

// ---- Keep adding: for people who don't show their mail as conversations. With the panel pinned,
// each email clicked adds its files to the list, until Start over (or another load's email).

/** Whether an email goes with the list's: the same load number, or else the same subject. */
function sameThread(subject) {
  if (!state.topic) return true;
  const ours = guessLoadNumber(state.topic);
  const theirs = guessLoadNumber(subject);
  if (ours && theirs) return ours.toLowerCase() === theirs.toLowerCase();
  const plain = (text) => stripPrefixes(text).toLowerCase().replace(/\s+/g, ' ').trim();
  return plain(subject) === plain(state.topic);
}

/** Keep adding: notes the emails selected right now, so a quick run of clicks adds every one of them. */
async function noteSelection() {
  if (!prefs.keepAdding || state.fresh || !state.seen.size) return;
  const picks = await selectedEmails();
  for (const pick of picks || []) {
    if (pick.itemId && !state.seen.has(pick.itemId) && !state.keepWaiting.has(pick.itemId)) state.keepWaiting.set(pick.itemId, pick);
  }
}

/** Starts the pictures and the rate con check again for files still without them (a newer load stopped them). */
function resumeChecks(token) {
  fillThumbs(token).catch((error) => log(`Pictures: stopped (${error.message})`));
  checkRateCons(token).catch((error) => log(`Rate con check: stopped (${error.message})`));
}

/** Keep adding: the clicked emails' files go into the list (asking first about one that looks like another load). */
async function addFromSelection(token, force = false) {
  const picks = (await selectedEmails()) || [];
  if (token !== state.loadToken) return;
  const current = new Set(picks.map((pick) => pick.itemId).filter(Boolean));
  for (const pick of picks) if (pick.itemId && !state.seen.has(pick.itemId)) state.keepWaiting.set(pick.itemId, pick);
  const waiting = [...state.keepWaiting.values(), ...picks.filter((pick) => !pick.itemId)];
  const fits = (pick) => force || sameThread(pick.subject || '');
  const fresh = waiting.filter(fits);
  const other = waiting.filter((pick) => !fits(pick));
  for (const pick of other) if (!current.has(pick.itemId)) state.keepWaiting.delete(pick.itemId); // clicked past it: skipped
  const asking = other.filter((pick) => current.has(pick.itemId));
  if (asking.length) askKeep(asking[0].subject || '');
  else hideKeepAsk();
  if (!fresh.length) {
    if (!asking.length && picks.length) keepFlash(picks.length > 1 ? 'Those emails are in the list already.' : 'That email is in the list already.');
    resumeChecks(token); // this load stopped the ones that were running
    return;
  }
  keepFlash(`Reading ${fresh.length > 1 ? `${fresh.length} emails` : 'the email'}…`);
  const read = await readEmails(fresh, token);
  if (!read) return; // a newer click took over: these stay waiting, and it adds them too
  const merged = await mergeInto(read.found, token);
  if (merged === null) return;
  const { added, shown } = merged;
  const appeared = [...added, ...shown]; // new files, and pictures that now show (the email they were pasted into)
  for (const pick of fresh) {
    if (!pick.itemId) continue;
    state.seen.add(pick.itemId);
    state.keepWaiting.delete(pick.itemId);
  }
  state.messages += read.messages;
  state.failed += read.failed;
  if (!state.topic) {
    state.topic = stripPrefixes(read.subjects[0] || '');
    $('title').textContent = state.topic || 'Restack';
  }
  applyReceiptNames(false);
  renderSummary();
  renderKeepBar();
  const showing = appeared.filter((file) => state.showLogos || !file.smallLogo); // (not counting logos it hides)
  const source = read.found.find((file) => showing.some((one) => one.fp === file.fp));
  const from = source && source.from ? ` from ${source.from}` : '';
  keepFlash(showing.length ? `Added ${plural(showing.length, 'file')}${from}.` : `Nothing new in ${read.messages > 1 ? 'those emails' : 'that email'}.`);
  log(`Keep adding: ${plural(read.messages, 'email')}, ${plural(added.length, 'new file')}${shown.length ? `, ${plural(shown.length, 'picture')} no longer hidden as a logo` : ''}`);
  if (!state.files.length) {
    showMessage(`No attachments in ${state.messages === 1 ? 'this email' : `these ${state.messages} emails`}.`);
    return;
  }
  showView('read-view');
  renderList();
  updateSelectionUi();
  for (const file of appeared) flashRow(file);
  logLogos(added);
  logScans(added);
  fillThumbs(token).catch((error) => log(`Pictures: stopped (${error.message})`));
  checkRateCons(token).catch((error) => log(`Rate con check: stopped (${error.message})`));
}

/**
 * Adds newly read files to the list. A copy of a file that's already there just counts as a copy
 * (and shows a picture that was hidden as a logo, if this is the email it was pasted into); the rest
 * go in by date, oldest first (or at the end, once you've put the list in your own order).
 * Returns { added, shown } (shown: pictures already in the list that now show), or null when a newer
 * load took over, with nothing changed, so the emails can be added again.
 */
async function mergeInto(found, token) {
  for (const file of state.files) {
    if (!file.fp) file.fp = file.bytes ? await fingerprint(file.bytes) : `${file.kind}:${file.name}`;
  }
  found.sort(byDate);
  for (const file of found) file.fp = file.bytes ? await fingerprint(file.bytes) : `${file.kind}:${file.name}`;
  if (token !== state.loadToken) return null;
  const byKey = new Map(state.files.map((file) => [file.fp, file]));
  const added = [];
  const shown = [];
  for (const file of found) {
    const first = byKey.get(file.fp);
    if (first) {
      addCopy(first, file);
      if (added.includes(first)) {
        first.smallLogo = looksLikeLogo(first);
      } else if (first.smallLogo && !looksLikeLogo(first)) { // a file that's showing stays showing
        first.smallLogo = false;
        shown.push(first);
      }
      continue;
    }
    byKey.set(file.fp, file);
    file.smallLogo = looksLikeLogo(file);
    added.push(file);
  }
  if (!added.length) return { added, shown };
  const before = new Map(state.files.map((file) => [file, file.id]));
  const previewed = state.files[state.previewIndex];
  const all = [...state.files, ...added].sort(byDate);
  all.forEach((file, index) => { file.id = index; });
  const moved = new Map([...before].map(([file, old]) => [old, file.id]));
  state.checked = new Set([...state.checked].map((id) => moved.get(id)).filter((id) => id !== undefined));
  if (state.order) state.order = [...state.order.map((id) => moved.get(id)).filter((id) => id !== undefined), ...added.map((file) => file.id)];
  state.files = all;
  state.previewIndex = previewed ? all.indexOf(previewed) : -1;
  state.built.clear();
  return { added, shown };
}

/** The Keep adding bar under the header, while it's on. */
function renderKeepBar() {
  const bar = $('keep-bar');
  if (!bar) return;
  const on = prefs.keepAdding && readUiWired;
  bar.hidden = !on;
  if (!on) {
    hideKeepAsk();
    return;
  }
  $('keep-count').textContent = state.seen.size ? `· ${plural(state.seen.size, 'email')}` : '';
}

/** A moment's note in the Keep adding bar (what was just added), then back to the how-to line. */
function keepFlash(text) {
  const line = $('keep-text');
  if (!line) return;
  line.textContent = text;
  clearTimeout(keepFlash.timer);
  keepFlash.timer = setTimeout(() => { line.textContent = word('keepAddingNote'); }, 5000);
}

/** The clicked email looks like another load: add it anyway, or start over with it? */
function askKeep(subject) {
  $('keep-ask-text').textContent = `“${stripPrefixes(subject) || 'This email'}” looks like a different load from “${state.topic}”.`;
  $('keep-ask').hidden = false;
  log('Keep adding: the clicked email looks like another load, asked first');
}

function hideKeepAsk() {
  const box = $('keep-ask');
  if (box) box.hidden = true;
}

/** "Add its files": the asked-about email goes into the list after all. */
function keepAddAnyway() {
  if (state.busy) {
    keepFlash('Wait for the PDF to finish, then click Add its files again.');
    return Promise.resolve();
  }
  hideKeepAsk();
  const token = ++state.loadToken;
  const run = loadChain.then(() => (token === state.loadToken ? addFromSelection(token, true) : undefined));
  loadChain = run.catch(() => {});
  return run;
}

/** "Start over": a fresh list from the selected email(s), as if the panel had just opened on them. */
function keepStartOver() {
  hideKeepAsk();
  state.keepWaiting.clear();
  state.fresh = true;
  log('Keep adding: start over');
  return loadThread();
}

function setKeepAdding(on) {
  savePref('keepAdding', on);
  markSwitch('set-keep-adding', on);
  state.keepWaiting.clear();
  hideKeepAsk();
  renderKeepBar();
  renderOneEmailTip(state.messages);
  if (on) keepFlash(word('keepAddingNote'));
  log(`Keep adding: ${on ? 'on' : 'off'}`);
}

// ---- receipts by file name (a switch in Settings; the team admin sets the words)

/** Whether a file's name has one of the team's receipt words in it. */
function namedLikeReceipt(file) {
  const name = String(file.name || '').toLowerCase();
  const pod = name.replace(/delivery[\s_-]*receipt/g, ' '); // "Delivery Receipt" is a POD: its "receipt" doesn't count
  return receiptWords().some((w) => w && pod.includes(w));
}

/**
 * With Tag accessorials by file name on, files named like receipts start out tagged Lumper, and lose the
 * tag again when it's turned off. A tag set by hand stays as it was set.
 */
function applyReceiptNames(render = true) {
  let changed = false;
  for (const file of state.files) {
    if (file.accByHand || file.pageAcc || !canCombine(file)) continue;
    const want = prefs.tagReceipts && namedLikeReceipt(file) ? 'lum' : ''; // a receipt is Lumper's to start
    if ((file.accByName || '') === want) continue;
    file.accByName = want;
    file.accTag = want;
    changed = true;
  }
  if (!changed) return;
  state.built.clear();
  normalizeOrder();
  if (render && readUiWired && !$('read-view').hidden) renderList();
  addTaggedAccessorials();
}

function setTagReceipts(on) {
  savePref('tagReceipts', on);
  markSwitch('set-tag-receipts', on);
  log(`Tag accessorials by file name: ${on ? `on (${receiptWords().join(', ') || 'no words set'})` : 'off'}`);
  applyReceiptNames();
}

// --------------------------------------------------------------------------- picking pages

/**
 * 0-based pages of a PDF that go into the combined file, in the order they go in (as moved in the
 * preview), or null for "every page, as it came".
 */
function includedPages(file) {
  if (file.kind !== 'PDF') return null;
  const order = movedPages(file);
  if (!file.pageChoice) return order;
  return order ? order.filter((p) => file.pageChoice.has(p)) : [...file.pageChoice].sort((a, b) => a - b);
}

// ---- page order (moved in the preview, like Rotate: the attachment itself isn't changed)

/** How many pages a PDF or fax (TIFF) has, once it's known. */
function pageTotal(file) {
  return file.kind === 'TIFF' ? file.tiffPages || 0 : file.pages || 0;
}

/** The order a file's pages go into the PDF (0-based page numbers), as moved in the preview. */
function pageSeq(file) {
  const total = pageTotal(file);
  const order = file.pageOrder;
  if (order && order.length === total) return order.slice();
  return Array.from({ length: total }, (_, i) => i);
}

/** The pages in their new order, or null when they haven't been moved. */
function movedPages(file) {
  const order = file.pageOrder;
  return order && order.length === pageTotal(file) && order.some((p, i) => p !== i) ? order.slice() : null;
}

/** The page that goes in first (0-based): the list's picture shows it. */
function firstPage(file) {
  const order = movedPages(file);
  return order ? order[0] : 0;
}

/** Draws the list's picture again (after the first page changed). */
function refreshThumb(file) {
  makeThumb(file)
    .then((thumb) => { file.thumb = thumb; })
    .catch(() => { file.thumb = null; })
    .then(() => placeThumb(file));
}

/** "2, 1, 3" (the pages going in, in their new order), or '' when they haven't been moved. */
function orderText(file) {
  const order = movedPages(file);
  if (!order) return '';
  const going = file.kind === 'PDF' && file.pageChoice ? order.filter((p) => file.pageChoice.has(p)) : order;
  const shown = going.slice(0, 12).map((p) => p + 1).join(', ');
  return going.length > 12 ? `${shown}…` : shown;
}

/** [0, 1, 3] -> "Pages 1–2, 4" */
function pagesLabel(pages) {
  const sorted = [...pages].sort((a, b) => a - b).map((i) => i + 1);
  const parts = [];
  for (let i = 0; i < sorted.length; i++) {
    let j = i;
    while (j + 1 < sorted.length && sorted[j + 1] === sorted[j] + 1) j++;
    parts.push(j > i ? `${sorted[i]}–${sorted[j]}` : String(sorted[i]));
    i = j;
  }
  return `${sorted.length === 1 ? 'Page' : 'Pages'} ${parts.join(', ')}`;
}

function pageNote(file) {
  const order = orderText(file);
  const moved = order ? word('pageOrder', { pages: order }) : '';
  if (!file.pageChoice) return moved || null;
  const picked = `${pagesLabel([...file.pageChoice])} of ${file.pages} picked`;
  return moved ? `${picked} · ${moved}` : picked;
}

// --------------------------------------------------------------------------- Multi-stop: which stop each file (or page) is

/** Every page of a PDF the file contributes, 0-based, or null when its page count isn't known. */
function allIncludedPages(file) {
  const picked = includedPages(file);
  if (picked) return picked;
  return file.pages ? Array.from({ length: file.pages }, (_, i) => i) : null;
}

/** Stop -> pages (null = all picked pages) for one checked file. Pages can go to different stops. */
function stopsOfFile(file) {
  const map = new Map();
  const base = file.stop || 1;
  const pages = file.pageStops && file.pageStops.size ? allIncludedPages(file) : null;
  if (!pages) {
    map.set(base, includedPages(file));
    return map;
  }
  for (const p of pages) {
    const stop = file.pageStops.get(p) || base;
    if (!map.has(stop)) map.set(stop, []);
    map.get(stop).push(p);
  }
  return map;
}

/**
 * How one checked file is divided up: [{ stop, acc, pages }] (pages null = all its picked pages;
 * acc 'lum' or 'oth' for pages tagged Lumper or Other, '' for PODs). Stops count only with Multi-stop
 * on. Tagged pages are a part of their own, so they can go after the PODs, or into their accessorial's file.
 */
function partsOfFile(file) {
  const stopOf = (p) => (state.multiStop ? ((file.pageStops && file.pageStops.get(p)) || file.stop || 1) : 1);
  const byPage = file.kind === 'PDF' && ((state.multiStop && file.pageStops && file.pageStops.size) || (file.pageAcc && file.pageAcc.size));
  const pages = byPage ? allIncludedPages(file) : null;
  if (!pages) return [{ stop: state.multiStop ? (file.stop || 1) : 1, acc: file.accTag || '', pages: includedPages(file) }];
  const parts = new Map();
  for (const p of pages) {
    const stop = stopOf(p);
    const acc = pageAccOf(file, p);
    const key = `${stop}|${acc}`;
    if (!parts.has(key)) parts.set(key, { stop, acc, pages: [] });
    parts.get(key).pages.push(p);
  }
  return [...parts.values()];
}

/**
 * The PDFs to make, before building them: [{ stop, acc, entries: [{ file, only }] }], the PODs
 * first, then Lumper's file, then Other's. splitStops: one PDF per stop (stop 0 = all stops
 * together, in stop order). splitAcc: the files tagged Lumper and Other each in a PDF of their own
 * (a template's Accessorials in a separate file); otherwise they go after the PODs in the same file
 * (Save PDF, and the other templates). noAcc: just the PODs.
 * Within that, files go in the order of the list, which you can change.
 */
function fileGroups(splitStops, splitAcc, noAcc = false) {
  const groups = new Map();
  checkedFiles().forEach((file, index) => {
    for (const part of partsOfFile(file)) {
      if (noAcc && part.acc) continue; // the POD email, when the accessorial files go in the accessorial email
      const stop = splitStops ? part.stop : 0;
      const own = splitAcc ? part.acc : '';
      const key = `${own || 'P'}${stop}`;
      if (!groups.has(key)) groups.set(key, { stop, acc: own, items: [] });
      groups.get(key).items.push({ file, only: part.pages, tagged: !!part.acc, order: part.stop, index });
    }
  });
  return [...groups.values()]
    .sort((a, b) => (ACC_FILE_RANK[a.acc] - ACC_FILE_RANK[b.acc]) || (a.stop - b.stop))
    .map((group) => ({
      stop: group.stop,
      acc: group.acc,
      entries: group.items
        .sort((x, y) => (Number(x.tagged) - Number(y.tagged)) || (x.order - y.order) || (x.index - y.index))
        .map(({ file, only }) => ({ file, only })),
    }));
}

/** "Order in 3645493.pdf: pod1.pdf, pod2.pdf, scan.pdf (page 2)" for the test report. */
function logOrder(name, entries) {
  if (entries.length < 2) return;
  const parts = entries.map(({ file, only }) => (only && file.pages && only.length < file.pages ? `${file.name} (${pagesLabel(only).toLowerCase()})` : file.name));
  log(`Order in ${name}: ${parts.join(', ')}`);
}

/**
 * How an email's files are made (t null: Blank email): stops as the template says. With the template's
 * Accessorials in a separate file, each accessorial tagged (Lumper, Other) gets a file of its own;
 * without it, the tagged files go after the PODs in the same file.
 */
function layoutOf(t) {
  return {
    splitStops: state.multiStop && (!t || t.stopFiles !== false),
    splitAcc: !!(t && t.lumperSeparate),
  };
}

/** Stop numbers used by the checked files that have one (leaving out `except`). */
function stopsInUse(except) {
  const used = new Set();
  for (const file of checkedFiles()) {
    if (file === except || !file.stop) continue;
    for (const stop of stopsOfFile(file).keys()) used.add(stop);
  }
  return used;
}

/**
 * Gives a newly checked file the lowest stop number nobody has yet (1, then 2…). A file tagged Lumper or
 * Other isn't a stop of its own: it goes with the last stop the PODs use.
 */
function assignStop(file) {
  file.pageStops = null;
  if (wholeTag(file)) {
    file.stop = lastPodStop(file);
    return;
  }
  const used = stopsInUse(file);
  let stop = 1;
  while (used.has(stop)) stop += 1;
  file.stop = stop;
}

/** The highest stop the checked PODs (untagged files) use, leaving out `except`; 1 when there are none. */
function lastPodStop(except) {
  let last = 0;
  for (const file of checkedFiles()) {
    if (file === except || !file.stop || wholeTag(file)) continue;
    for (const stop of stopsOfFile(file).keys()) last = Math.max(last, stop);
  }
  return last || 1;
}

/** The highest stop the pickers should offer. */
function stopChoices() {
  return Math.max(STOP_CHOICES, ...[...stopsInUse()].map((s) => s + 1));
}

/** When every picked page of a file ends up in one stop, it's simply that file's stop again. */
function normalizePageStops(file) {
  if (!file.pageStops || !file.pageStops.size) {
    file.pageStops = null;
    return;
  }
  const stops = [...stopsOfFile(file).keys()];
  if (stops.length <= 1) {
    file.stop = stops[0] || file.stop;
    file.pageStops = null;
    return;
  }
  for (const [page, stop] of [...file.pageStops]) if (stop === file.stop) file.pageStops.delete(page);
}

/** "Stop 1: pages 1–2 · Stop 2: page 3" for a file split across stops, else null. */
function stopNote(file) {
  if (!state.multiStop || !state.checked.has(file.id) || !file.pageStops) return null;
  const map = stopsOfFile(file);
  if (map.size < 2) return null;
  return [...map.entries()].sort((a, b) => a[0] - b[0]).map(([stop, pages]) => `${word('stop', { n: stop })}: ${pagesLabel(pages).toLowerCase()}`).join(' · ');
}

/** A stop picker (Stop 1…n). `mixed` adds a "By page" choice for a file split across stops. */
function stopPicker(value, label, mixed, onPick) {
  const select = document.createElement('select');
  select.className = 'stop-pick';
  select.setAttribute('aria-label', label);
  if (mixed) {
    const option = new Option(word('byPage'), '', true, true);
    option.disabled = true;
    select.append(option);
  }
  for (let stop = 1; stop <= stopChoices(); stop++) select.append(new Option(word('stop', { n: stop }), String(stop), false, !mixed && stop === value));
  select.disabled = state.busy;
  select.addEventListener('change', () => onPick(Number(select.value)));
  return select;
}

/** Picking a stop for a whole file (this also undoes any page-by-page stops). */
function setFileStop(file, stop) {
  file.stop = stop;
  file.pageStops = null;
  state.built.clear();
  log(`Multi-stop: ${file.name} -> stop ${stop}`);
  refreshList();
  if (!$('preview').hidden && state.files[state.previewIndex] === file) syncPreviewPages();
}

/** Picking a stop for one page in the preview (for a PDF that holds more than one stop's POD). */
function setPageStop(file, page, stop) {
  if (!file.pageStops) file.pageStops = new Map();
  file.pageStops.set(page, stop);
  normalizePageStops(file);
  state.built.clear();
  refreshList();
  syncPreviewPages();
}

// --------------------------------------------------------------------------- the Accessorial tag: which files (or pages) are Lumper's or Other's
// Every checked file has an Accessorial tag (WORDS.accessorialTag): a drop-down for Lumper or Other,
// the accessorials with paperwork of their own (for Detention and Layover, the POD is it). Tagged files
// go below the PODs, and into a file of their own for each accessorial when an email is made.

const ACC_FILE_KINDS = ['lum', 'oth'];           // what a file can be tagged
const ACC_FILE_RANK = { '': 0, lum: 1, oth: 2 }; // the PODs' file first, then Lumper's, then Other's

/** What a page is tagged: 'lum', 'oth', or '' (a POD). */
function pageAccOf(file, page) {
  return file.pageAcc && file.pageAcc.has(page) ? file.pageAcc.get(page) : file.accTag || '';
}

/** When every picked page of a file is tagged the same, that's simply the file's tag again. */
function normalizePageAcc(file) {
  if (!file.pageAcc || !file.pageAcc.size) {
    file.pageAcc = null;
    return;
  }
  const pages = allIncludedPages(file);
  if (!pages) return;
  const values = new Set(pages.map((p) => pageAccOf(file, p)));
  if (values.size <= 1) {
    if (values.size) file.accTag = [...values][0];
    file.pageAcc = null;
    return;
  }
  for (const [page, value] of [...file.pageAcc]) if (value === (file.accTag || '')) file.pageAcc.delete(page);
}

/** "Lumper: page 2" (and "· Other: page 3") under a file tagged page by page, else null. */
function accNote(file) {
  if (!state.checked.has(file.id) || !file.pageAcc || !file.pageAcc.size) return null;
  const pages = allIncludedPages(file) || [];
  const notes = ACC_FILE_KINDS.map((kind) => {
    const tagged = pages.filter((p) => pageAccOf(file, p) === kind);
    return tagged.length ? word('taggedPages', { type: word(ACC_WORD[kind]), pages: pagesLabel(tagged).toLowerCase() }) : '';
  }).filter(Boolean);
  return notes.length ? notes.join(' · ') : null;
}

/**
 * The Accessorial tag's choices: it says Accessorial until it's tagged Lumper or Other (and By page
 * when a file's pages are tagged differently); once tagged, Not an accessorial takes it off.
 */
function fillAccTag(select, value, mixed) {
  select.textContent = '';
  const prompt = new Option(word(mixed ? 'byPage' : 'accessorialTag'), '', false, mixed || !value);
  prompt.disabled = true;
  prompt.hidden = true; // (shown on the tag, not offered in its list)
  select.append(prompt);
  for (const kind of ACC_FILE_KINDS) select.append(new Option(word(ACC_WORD[kind]), kind, false, !mixed && value === kind));
  if (value || mixed) select.append(new Option(word('notAccessorial'), 'none'));
  select.dataset.mixed = mixed ? 'yes' : '';
  select.disabled = state.busy;
  showAccTag(select);
}

/** The pill shows the drop-down's choice, in the tag's colors once it's tagged (or By page). */
function showAccTag(select) {
  const on = (!!select.value && select.value !== 'none') || select.dataset.mixed === 'yes';
  select.classList.toggle('on', on);
  const pill = select.parentElement;
  if (!pill || !pill.classList.contains('acc-pill')) return;
  pill.classList.toggle('on', on);
  pill.querySelector('.acc-pill-text').textContent = select.selectedIndex >= 0 ? select.options[select.selectedIndex].text : '';
}

/**
 * An Accessorial tag, on each checked file and on each page in the preview: a small pill that's as
 * wide as its choice, with the drop-down itself (a select, for the keyboard and screen readers) laid
 * over it, so a longer choice in its list doesn't widen it.
 */
function accTagPicker(value, mixed, label, onPick) {
  const pill = el('span', 'acc-pill');
  const text = el('span', 'acc-pill-text');
  text.setAttribute('aria-hidden', 'true');
  const select = document.createElement('select');
  select.className = 'acc-tag';
  select.setAttribute('aria-label', label);
  pill.append(text, select);
  fillAccTag(select, value, mixed);
  select.addEventListener('change', () => {
    showAccTag(select);
    onPick(select.value === 'none' ? '' : select.value);
  });
  return pill;
}

/** A file's tag when it's tagged all through (Lumper's or Other's), else '' (a POD, or tagged By page). */
function wholeTag(file) {
  return file.accTag && !(file.pageAcc && file.pageAcc.size) ? file.accTag : '';
}

/** Sends a checked file to the very bottom of the order, below the files tagged before it. True if it moved. */
function toBottom(file) {
  const checked = checkedFiles();
  if (!state.checked.has(file.id) || checked[checked.length - 1] === file) return false;
  setCheckedOrder([...checked.filter((f) => f !== file), file]);
  return true;
}

/**
 * After a file's pages are tagged (or ticked) in the preview: tagged all through now, it's a tagged
 * file, and goes to the very bottom like one tagged in the list. `before` is its wholeTag() before.
 */
function settleAccOrder(file, before) {
  const after = wholeTag(file);
  const moved = after && after !== before ? toBottom(file) : false;
  return normalizeOrder() || moved;
}

/** Tagging a whole file Lumper or Other (or neither). This also undoes any page-by-page tags. */
function setFileAcc(file, kind) {
  file.accTag = kind;
  file.accByHand = true; // Tag accessorials by file name leaves it as you set it
  file.pageAcc = null;
  state.built.clear();
  log(`Accessorial: ${file.name} ${kind ? word(ACC_WORD[kind]) : 'none'}`);
  // On a Multi-stop load, a receipt that was given a stop of its own goes with the PODs' last stop
  if (kind && state.multiStop && state.checked.has(file.id) && !file.pageStops && !stopsInUse(file).has(file.stop || 1)) file.stop = lastPodStop(file);
  // Tagged (Lumper or Other), it goes to the bottom of the order, whichever is picked; untagged, back above the tagged ones
  const last = kind ? toBottom(file) : false;
  const moved = normalizeOrder() || last;
  if (moved) glide(file, refreshList); // and slides there, so it's easy to see where it went
  else refreshList();
  if (moved) flashRow(file);
  if (!$('preview').hidden && state.files[state.previewIndex] === file) syncPreviewPages();
  addTaggedAccessorials();
}

/** Tagging one page in the preview (a PDF with the POD and a lumper receipt in it, say). */
function setPageAcc(file, page, kind) {
  const before = wholeTag(file);
  file.accByHand = true;
  if (!file.pageAcc) file.pageAcc = new Map();
  file.pageAcc.set(page, kind);
  normalizePageAcc(file);
  state.built.clear();
  settleAccOrder(file, before); // every page tagged makes it a tagged file
  refreshList();
  syncPreviewPages();
  addTaggedAccessorials();
}

/** The accessorials the checked files (and pages) are tagged for, in their order. */
function taggedKinds() {
  const kinds = new Set();
  for (const file of checkedFiles()) for (const part of partsOfFile(file)) if (part.acc) kinds.add(part.acc);
  return ACC_FILE_KINDS.filter((kind) => kinds.has(kind));
}

/** The first checked file with something tagged for an accessorial (for a message), or null. */
function taggedFile(kind) {
  return checkedFiles().find((file) => partsOfFile(file).some((part) => part.acc === kind)) || null;
}

/**
 * An open Create email step gets a box for each accessorial a checked file (or page) is tagged for. A
 * box a tag brought goes again when nothing's tagged for it any more, if it's still empty (Lumper
 * picked by mistake and changed to Other, say). Anything Create email said before is cleared: it's
 * checked again on the next click.
 */
function addTaggedAccessorials() {
  if (!emailDraft || $('load-form').hidden) return;
  const tagged = taggedKinds();
  for (const kind of ACC_FILE_KINDS) {
    const box = $(`acc-${kind}-box`);
    if (tagged.includes(kind)) {
      if (box.hidden) emailDraft.byTag.add(kind);
      box.hidden = false;
    } else if (emailDraft.byTag.has(kind) && accBoxEmpty(kind)) {
      box.hidden = true;
      emailDraft.byTag.delete(kind);
    }
  }
  $('acc-error').textContent = '';
  syncAccessorialBoxes();
  updateLoadHint();
}

/** Whether an accessorial's boxes are all still empty (nothing picked or typed). */
function accBoxEmpty(kind) {
  return ACC_FIELDS[kind].every((field) => !accInput(kind, field).value.trim());
}

function onMultiStopToggle(on) {
  state.multiStop = on;
  state.built.clear();
  if (on) {
    for (const file of checkedFiles()) {
      file.stop = 0;
      file.pageStops = null;
    }
    for (const file of checkedFiles()) assignStop(file); // in list order: 1, 2, 3…
  }
  log(`Multi-stop: ${on ? 'on' : 'off'}`);
  renderList();
  if (!$('preview').hidden) syncPreviewPages();
  if (!$('name-form').hidden) updateNameHint();
  updateLoadHint();
}

/**
 * Signature logos and icons: pictures in an email's signature, whatever their size (0.28.6), and
 * small pictures elsewhere in the body. Judged by pixel size, so a photo of a mostly white page
 * (which can be a very small file) still counts as a photo. A picture pasted into the message itself
 * (not its signature), like a screenshot of a receipt, stays in the list whatever its size, unless
 * it's icon-sized (0.25.3).
 */
function looksLikeLogo(file) {
  if (!file.inline || (file.kind !== 'Image' && file.kind !== 'TIFF')) return false;
  if (String(file.name).toLowerCase() === SENT_WITH.file) return true; // Restack's own sent with restack line
  const dims = file.dims || (file.kind === 'Image' && file.bytes ? imageSize(file.bytes) : null);
  if (dims) file.dims = dims;
  if (dims && (Math.max(dims[0], dims[1]) <= ICON_SIDE || Math.min(dims[0], dims[1]) <= LINE_SIDE)) return true;
  // In a signature (as its email marks it), whatever its size: a banner with someone's name and company, say (0.28.6)
  if (file.place === 'signature') return true;
  // Pasted into one email's message (other copies only quote it): a picture someone sent. The same
  // picture in the message of several emails is more like a logo a mail server adds to every email.
  if (file.place === 'message' && (file.pasted || 0) < 2) return false;
  if (dims) return Math.max(dims[0], dims[1]) <= LOGO_MAX_SIDE || Math.min(dims[0], dims[1]) <= LOGO_THIN_SIDE;
  return file.size < SMALL_INLINE_BYTES;
}

/**
 * Where a picture is, from two copies of it: in a signature anywhere, it's a logo; otherwise pasted
 * into a message anywhere (not just quoted from one), it's a picture someone sent.
 */
function bothPlaces(a, b) {
  if (a === 'signature' || b === 'signature') return 'signature';
  if (a === 'message' || b === 'message') return 'message';
  return '';
}

/** A copy of a file that's already in the list: where it is, and in how many emails' messages. */
function addCopy(first, file) {
  first.copies += 1;
  first.inline = first.inline && file.inline; // a real attachment anywhere wins
  first.place = bothPlaces(first.place, file.place);
  first.pasted = (first.pasted || 0) + (file.pasted || 0);
}

// ---- Where each picture in an email's body sits (0.25.3, #51): in the sender's signature, pasted
// into the message itself, or in the quoted part (an earlier email). Outlook, new Outlook, Gmail,
// iPhone and Thunderbird mark the signature in the email's HTML; new Outlook adds x_ to the names.

/** Where the quoted part (earlier emails) starts: everything from one of these on. */
const QUOTE_BREAKS = '[id$="appendonsend" i], [id$="divRplyFwdMsg" i], [id*="mail-editor-reference-message-container" i]';
/**
 * Quoted parts that are blocks of their own (Gmail, Yahoo, iPhone, Thunderbird). A plain blockquote
 * is only indented text (Gmail's Indent more), so it has to look like a quote.
 */
const QUOTE_BLOCKS = 'blockquote[type="cite" i], blockquote[class*="quote" i], blockquote[style*="border-left" i], [class*="gmail_quote" i], [class*="yahoo_quoted" i], [id*="yahoo_quoted" i]';

/** Outlook's line above a reply's From: block, in any language: classic Outlook's grey (or blue) rule, new Outlook's <hr>. */
function outlookSeparator(node) {
  if (node.tagName === 'HR') return node.getAttribute('tabindex') === '-1';
  const style = String(node.getAttribute('style') || '').toLowerCase().replace(/\s+/g, '');
  return style.includes('border-top') && /#e1e1e1|#b5c4df|rgb\(225,225,225\)|rgb\(181,196,223\)/.test(style);
}
/** Signatures as blocks: new Outlook's Signature, Gmail's gmail_signature, iPhone's AppleMailSignature, moz-signature… */
const SIGNATURE_BLOCKS = '[id*="signature" i], [class*="signature" i]';
/** Signatures marked where they start: classic Outlook's _MailAutoSig bookmark, the iPhone's line break. */
const SIGNATURE_STARTS = 'a[name$="_MailAutoSig" i], a[id$="_MailAutoSig" i], br[id*="signature" i]';

/** The cid (lower case, without "cid:") an <img> in the body shows, or ''. */
function imgCid(img) {
  for (const name of ['src', 'originalsrc', 'data-src']) {
    const value = String(img.getAttribute(name) || '').trim();
    if (/^cid:/i.test(value)) {
      try {
        return decodeURIComponent(value.slice(4)).toLowerCase();
      } catch (error) {
        return value.slice(4).toLowerCase();
      }
    }
  }
  return '';
}

/** Whether an <img> in the body shows one of the email's own attachments (rather than a picture on a website). */
function showsAttachment(img) {
  if (imgCid(img)) return true;
  if (/attachmentbycid/i.test(img.getAttribute('data-imagetype') || '')) return true;
  return /attachments(-\w+)?\.office\.net|getfileattachment|getattachment/i.test(img.getAttribute('src') || '');
}

/**
 * The attachment id an <img> names, if it does: new Outlook and Outlook on the web put it in the
 * picture's address (until November 2025; since then the address is cid:, matched by contentId).
 */
function imgAttachmentId(img) {
  const custom = img.getAttribute('data-custom');
  if (custom) return custom;
  const src = String(img.getAttribute('src') || '');
  if (!/^https?:/i.test(src)) return '';
  try {
    return new URL(src).searchParams.get('id') || '';
  } catch (error) {
    return '';
  }
}

/** A number from an <img>'s width or height (pixels), or 0. */
function imgSide(img, name) {
  const value = parseFloat(img.getAttribute(name) || '');
  return Number.isFinite(value) && value > 0 ? Math.round(value) : 0;
}

/**
 * The email's own pictures in its HTML, in order: [{ cid, id, alt, w, h, place }], place being
 * 'signature', 'message', 'quoted' or 'unsure' (a mail app that doesn't mark its signature).
 */
function bodyPictures(html) {
  if (!html || typeof DOMParser === 'undefined') return [];
  const doc = new DOMParser().parseFromString(html, 'text/html');
  if (!doc.body) return [];
  const all = [...doc.body.querySelectorAll('*')];
  const order = new Map(all.map((node, i) => [node, i]));
  const at = (node) => (order.has(node) ? order.get(node) : -1);
  const breaks = [...doc.body.querySelectorAll(`${QUOTE_BREAKS}, ${QUOTE_BLOCKS}`)].map(at);
  for (const node of doc.body.querySelectorAll('hr, div[style], p[style]')) if (outlookSeparator(node)) breaks.push(at(node));
  // A reply's header, however it's laid out (one line, or a line each): From: … Sent: (or Date:) … Subject:,
  // within one block of under 2000 characters. The quoted part starts at its From:
  const header = new Map(); // block → whether it's a header (each block's text read once)
  const isHeader = (node) => {
    if (!header.has(node)) {
      const words = node.textContent;
      header.set(node, words.length < 2000 ? (/(Sent|Date):/.test(words) && /Subject:/.test(words)) : null);
    }
    return header.get(node);
  };
  const walker = doc.createTreeWalker(doc.body, NodeFilter.SHOW_TEXT);
  for (let text = walker.nextNode(); text; text = walker.nextNode()) {
    if (!/^\s*From:/.test(text.nodeValue) || !text.parentElement) continue;
    for (let node = text.parentElement; node && node !== doc.body; node = node.parentElement) {
      const yes = isHeader(node);
      if (yes === null) break; // too big to be a header
      if (yes) {
        breaks.push(at(text.parentElement));
        break;
      }
    }
  }
  const firstBreak = Math.min(Infinity, ...breaks.filter((i) => i >= 0));
  const nextBreak = (i) => Math.min(Infinity, ...breaks.filter((b) => b > i));
  const starts = [...doc.body.querySelectorAll(SIGNATURE_STARTS)].map(at).filter((i) => i >= 0);
  const blocks = [...doc.body.querySelectorAll(SIGNATURE_BLOCKS)].filter((node) => node.tagName !== 'BR' && node.tagName !== 'A');
  const quoted = (node, i) => i > firstBreak || !!node.closest(QUOTE_BLOCKS);
  // Whether the new message marks its signature (so a picture outside it was pasted in), or came from Gmail,
  // which never puts signature pictures in the email as attachments
  const marked = starts.some((i) => i < firstBreak) || blocks.some((node) => !quoted(node, at(node)));
  const gmail = [...doc.body.querySelectorAll('[class*="gmail_" i]')].some((node) => !quoted(node, at(node)));
  const found = [];
  const byKey = new Map();
  for (const img of doc.body.querySelectorAll('img')) {
    if (!showsAttachment(img)) continue;
    const i = at(img);
    const cid = imgCid(img);
    let place;
    if (blocks.some((node) => node.contains(img))) place = 'signature';
    else if (starts.some((s) => i > s && i < nextBreak(s))) place = 'signature';
    else if (quoted(img, i)) place = /^ii_/.test(cid) ? 'quoted-message' : 'quoted'; // Gmail's ii_: pasted into the quoted email
    else place = marked || gmail || /^ii_/.test(cid) ? 'message' : 'unsure';
    const picture = {
      cid,
      id: imgAttachmentId(img),
      alt: String(img.getAttribute('alt') || '').trim(),
      w: imgSide(img, 'width'),
      h: imgSide(img, 'height'),
      size: imgSide(img, 'size'), // new Outlook: the attachment's size in bytes
      place,
    };
    const key = cid || picture.id || String(img.getAttribute('src') || '');
    const seen = key && byKey.get(key);
    if (seen) { // the same picture twice: in a signature anywhere wins, then in the message
      const rank = { signature: 4, message: 3, 'quoted-message': 2, quoted: 1, unsure: 0 };
      if (rank[place] > rank[seen.place]) seen.place = place;
      continue;
    }
    if (key) byKey.set(key, picture);
    found.push(picture);
  }
  return found;
}

/** Office attachment ids, compared loosely (new Outlook's pages can write them URL-safe, without the = at the end). */
function sameAttachmentId(a, b) {
  const plain = (id) => {
    let text = String(id || '');
    try {
      text = decodeURIComponent(text);
    } catch (error) { /* as it is */ }
    return text.replace(/ /g, '+').replace(/-/g, '+').replace(/_/g, '/').replace(/=+$/, ''); // (a + read from an address is a space)
  };
  return !!a && !!b && plain(a) === plain(b);
}

const PLACE_WORDS = {
  signature: 'in the signature',
  message: 'pasted into the message',
  'quoted-message': 'pasted into an earlier email (quoted)',
  quoted: 'quoted from an earlier email',
  unsure: "can't tell (the email doesn't mark its signature)",
};

/**
 * Pairs an email's pictures ([{ file, att }]) with where they are in its HTML (bodyPictures), and
 * notes each one's place on its file: 'signature', 'message' or '' (quoted, or can't tell).
 * Returns what it found, for the test report.
 */
function placePictures(pairs, pictures) {
  const matched = new Map();
  const places = new Set(pictures.map((picture) => picture.place));
  if (pictures.length >= pairs.length && places.size === 1) {
    for (const pair of pairs) matched.set(pair, pictures[0].place); // all in one place, the usual case
  } else {
    const left = pictures.slice();
    // Pairs up by something only one picture on each side has
    const matchBy = (pairKey, fits) => {
      const free = pairs.filter((pair) => !matched.has(pair));
      for (const pair of free) {
        const key = pairKey(pair);
        if (!key || free.filter((other) => pairKey(other) === key).length !== 1) continue;
        const hits = left.filter((picture) => fits(picture, key));
        if (hits.length !== 1) continue;
        matched.set(pair, hits[0].place);
        left.splice(left.indexOf(hits[0]), 1);
      }
    };
    matchBy((pair) => String(pair.att.contentId || '').trim().replace(/^<|>$/g, '').toLowerCase(), (picture, cid) => picture.cid === cid); // new Outlook: the content id
    matchBy((pair) => pair.att.id, (picture, id) => !!picture.id && sameAttachmentId(picture.id, id)); // new Outlook before November 2025: the attachment's id
    matchBy((pair) => String(pair.att.size || ''), (picture, size) => !!picture.size && String(picture.size) === size); // new Outlook: its size in bytes
    matchBy((pair) => String(pair.file.name).toLowerCase(), (picture, name) => picture.cid === name || picture.cid.startsWith(`${name}@`)); // classic Outlook: cid:image001.png@…
    matchBy((pair) => pair.file.name, (picture, name) => picture.alt === name); // Gmail: alt="image.png"
    matchBy((pair) => (pair.file.dims ? pair.file.dims.join('x') : ''), (picture, size) => !!picture.w && `${picture.w}x${picture.h}` === size);
    // The rest, in order, only when they're all in one place (so the order can't put a logo in the message)
    const rest = pairs.filter((pair) => !matched.has(pair));
    if (rest.length && rest.length === left.length && new Set(left.map((picture) => picture.place)).size === 1) {
      rest.forEach((pair) => matched.set(pair, left[0].place));
    }
  }
  return pairs.map((pair) => {
    const place = matched.get(pair);
    pair.file.place = place === 'signature' ? 'signature' : place === 'message' || place === 'quoted-message' ? 'message' : '';
    pair.file.pasted = place === 'message' ? 1 : 0; // (in the message of more than one email, it's more like a logo; see looksLikeLogo)
    return `"${pair.file.name}" ${place ? PLACE_WORDS[place] : 'not found in the email'}`;
  });
}

/** Reads an email's HTML to see where its pictures are (see placePictures). */
async function findPicturePlaces(item, pairs, label) {
  let html = '';
  try {
    html = await call((done) => item.body.getAsync(Office.CoercionType ? Office.CoercionType.Html : 'html', done));
  } catch (error) {
    log(`${label}: couldn't read the email to see where its pictures are (${error.message})`);
    return;
  }
  let pictures = [];
  try {
    pictures = bodyPictures(String(html || ''));
  } catch (error) {
    log(`${label}: couldn't read the email's HTML (${error.message})`);
    return;
  }
  log(`${label}: ${placePictures(pairs, pictures).join('; ')}`);
}

/** [width, height] from a PNG, GIF, JPEG, BMP or WebP header, or null. */
function imageSize(b) {
  if (!b || b.length < 30) return null;
  const be16 = (i) => (b[i] << 8) | b[i + 1];
  const le16 = (i) => b[i] | (b[i + 1] << 8);
  const be32 = (i) => b[i] * 0x1000000 + ((b[i + 1] << 16) | (b[i + 2] << 8) | b[i + 3]);
  const le32s = (i) => b[i] | (b[i + 1] << 8) | (b[i + 2] << 16) | (b[i + 3] << 24);
  const ok = (w, h) => (w > 0 && h > 0 ? [w, h] : null);
  if (b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47) return ok(be32(16), be32(20)); // PNG
  if (b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46) return ok(le16(6), le16(8)); // GIF
  if (b[0] === 0x42 && b[1] === 0x4d) return ok(Math.abs(le32s(18)), Math.abs(le32s(22))); // BMP
  if (b[0] === 0x52 && b[1] === 0x49 && b[2] === 0x46 && b[3] === 0x46 && b[8] === 0x57 && b[9] === 0x45) { // WebP
    const chunk = String.fromCharCode(b[12], b[13], b[14], b[15]);
    if (chunk === 'VP8X') return ok(1 + (b[24] | (b[25] << 8) | (b[26] << 16)), 1 + (b[27] | (b[28] << 8) | (b[29] << 16)));
    if (chunk === 'VP8 ') return ok(le16(26) & 0x3fff, le16(28) & 0x3fff);
    if (chunk === 'VP8L') {
      const bits = le32s(21);
      return ok(1 + (bits & 0x3fff), 1 + ((bits >> 14) & 0x3fff));
    }
    return null;
  }
  if (b[0] === 0xff && b[1] === 0xd8) { // JPEG: find the frame header
    let i = 2;
    while (i + 9 < b.length) {
      if (b[i] !== 0xff) { i += 1; continue; }
      const marker = b[i + 1];
      if (marker === 0xff) { i += 1; continue; }
      if (marker === 0x01 || (marker >= 0xd0 && marker <= 0xd8)) { i += 2; continue; }
      if (marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc) {
        return ok(be16(i + 7), be16(i + 5));
      }
      i += 2 + be16(i + 2);
    }
  }
  return null;
}

/** Reads one email's attachments into `found`. Returns how many couldn't be read. */
async function readAttachments(item, found, token, label) {
  let failed = 0;
  const from = item.from ? (item.from.displayName || item.from.emailAddress || '') : '';
  const date = item.dateTimeCreated ? new Date(item.dateTimeCreated) : null;
  let attachments = item.attachments;
  if (!attachments && typeof item.getAttachmentsAsync === 'function') {
    try {
      attachments = await call((done) => item.getAttachmentsAsync(done));
    } catch (error) {
      attachments = [];
    }
  }
  const list = attachments || [];
  const inBody = list.filter((att) => att.isInline).length;
  log(`${label || 'Email'}: Outlook listed ${plural(list.length, 'attachment')}${inBody ? ` (${inBody} in the body)` : ''}`);
  const pictures = []; // pictures in the body: [{ file, att }], to see where each one is
  for (const att of list) {
    if (token !== state.loadToken) return failed;
    const file = {
      name: att.name || 'attachment',
      contentType: att.contentType || '',
      size: att.size || 0,
      inline: !!att.isInline,
      from,
      date,
      kind: kindOf(att.name, att.contentType, att.attachmentType),
      bytes: null,
      copies: 1,
    };
    if (file.kind === 'Link') {
      found.push(file);
      continue;
    }
    try {
      const content = await call((done) => item.getAttachmentContentAsync(att.id, done));
      const format = String(content.format || '').toLowerCase();
      if (format === 'base64') {
        file.bytes = base64ToBytes(content.content);
      } else if (format === 'eml' || format === 'icalendar') {
        file.bytes = new TextEncoder().encode(content.content);
        if (format === 'eml') {
          file.kind = 'Email';
          if (!/\.(eml|msg)$/i.test(file.name)) file.name += '.eml';
        }
      } else if (format === 'url') {
        file.kind = 'Link';
      }
      if (file.bytes) file.size = file.bytes.length;
      found.push(file);
      if (file.inline && (file.kind === 'Image' || file.kind === 'TIFF')) {
        if (file.kind === 'Image' && file.bytes) file.dims = imageSize(file.bytes);
        pictures.push({ file, att });
      }
    } catch (error) {
      failed += 1;
      log(`Couldn't read "${file.name}": ${error.message}`);
    }
  }
  if (pictures.length && token === state.loadToken && item.body && typeof item.body.getAsync === 'function') {
    await findPicturePlaces(item, pictures, label || 'Email');
  }
  return failed;
}

async function fingerprint(bytes) {
  try {
    const digest = await crypto.subtle.digest('SHA-256', bytes);
    return Array.from(new Uint8Array(digest), (b) => b.toString(16).padStart(2, '0')).join('');
  } catch (error) {
    const n = bytes.length;
    return `${n}:${bytes[0]}:${bytes[n >> 1]}:${bytes[n - 1]}`;
  }
}

/** One entry per identical file. Keeps the first copy's sender and date. */
async function mergeDuplicates(found) {
  const unique = [];
  const byKey = new Map();
  for (const file of found) {
    const key = file.bytes ? await fingerprint(file.bytes) : `${file.kind}:${file.name}`;
    file.fp = key;
    const first = byKey.get(key);
    if (!first) {
      byKey.set(key, file);
      unique.push(file);
    } else {
      addCopy(first, file);
    }
  }
  return unique;
}

// --------------------------------------------------------------------------- the list

/** Every file, in the list's order: as they came (oldest first) until you move one. */
function orderedFiles() {
  if (!state.order) return state.files;
  const rank = new Map(state.order.map((id, i) => [id, i]));
  return [...state.files].sort((a, b) => (rank.has(a.id) ? rank.get(a.id) : 1e9) - (rank.has(b.id) ? rank.get(b.id) : 1e9));
}

function visibleFiles() {
  return orderedFiles().filter((f) => state.showLogos || !f.smallLogo);
}

function checkedFiles() {
  return visibleFiles().filter((f) => canCombine(f) && state.checked.has(f.id));
}

function metaLine(file) {
  const parts = [KIND_LABEL[file.kind] || 'File', humanSize(file.size)];
  if (file.from) parts.push(file.from);
  const when = fmtDate(file.date);
  if (when) parts.push(when);
  return parts.join(' · ');
}

function renderSummary() {
  const parts = [`${plural(state.files.length, 'file')} from ${plural(state.messages, 'email')}`];
  const dupes = state.files.reduce((sum, f) => sum + f.copies - 1, 0);
  if (dupes) parts.push(`${plural(dupes, 'duplicate')} merged`);
  if (state.failed) parts.push(`${state.failed} couldn't be read`);
  setSummary(parts.join(' · '));
}

function renderList() {
  if (drag) return; // redrawn when the drag ends
  const spot = focusedSpot();
  state.places = orderPlaces();
  const list = $('file-list');
  list.textContent = '';
  for (const file of visibleFiles()) list.append(fileRow(file));
  const logos = state.files.filter((f) => f.smallLogo).length;
  $('logos-toggle').hidden = logos === 0;
  $('logo-count').textContent = String(logos);
  $('show-logos').checked = state.showLogos;
  updateSelectionUi();
  restoreFocus(spot);
}

// Redrawing the list keeps focus on the same control of the same file
const ROW_CONTROLS = ['.order-grip', '.order-up', '.order-down', '.stop-pick', '.acc-tag', '.file-label > input', '.eye'];

function focusedSpot() {
  const node = document.activeElement;
  const row = node && node.closest ? node.closest('#file-list .file') : null;
  if (!row) return null;
  return { id: row.dataset.id, control: ROW_CONTROLS.find((s) => node.matches(s)) || '.file-label > input' };
}

function restoreFocus(spot) {
  if (!spot) return;
  const row = document.querySelector(`#file-list .file[data-id="${spot.id}"]`);
  if (!row) return;
  const target = [spot.control, '.order-grip', '.file-label > input'].map((s) => row.querySelector(s)).find((n) => n && !n.disabled);
  if (target) target.focus(gliding ? { preventScroll: true } : undefined); // a sliding file: glide() scrolls along smoothly
}

// --------------------------------------------------------------------------- the order files go into the PDF

/** 1st, 2nd, 3rd, 4th… */
function ordinal(n) {
  const tens = n % 100;
  const suffix = tens >= 11 && tens <= 13 ? 'th' : ({ 1: 'st', 2: 'nd', 3: 'rd' }[n % 10] || 'th');
  return `${n}${suffix}`;
}

/**
 * Each checked file's place in its PDF (1, 2, 3…, counted per stop with Multi-stop on), or none
 * when fewer than two files are checked. The list keeps tagged files below the PODs, so these
 * are simply the list's order.
 */
function orderPlaces() {
  const places = new Map();
  const checked = checkedFiles();
  if (checked.length < 2) return places;
  const counts = new Map();
  for (const file of checked) {
    const key = state.multiStop ? (file.stop || 1) : 0;
    counts.set(key, (counts.get(key) || 0) + 1);
    places.set(file.id, counts.get(key));
  }
  return places;
}

/** Puts the checked files in this order, in the places checked files have now (the others stay put). */
function setCheckedOrder(sorted) {
  const ids = new Set(sorted.map((f) => f.id));
  let k = 0;
  state.order = orderedFiles().map((f) => (ids.has(f.id) ? sorted[k++].id : f.id));
  state.built.clear();
}

/** Tagged files (Lumper's or Other's) go below the other checked files, keeping their own order. */
function normalizeOrder() {
  const checked = checkedFiles();
  const sorted = [...checked.filter((f) => !wholeTag(f)), ...checked.filter((f) => wholeTag(f))];
  if (sorted.every((f, i) => f === checked[i])) return false;
  setCheckedOrder(sorted);
  return true;
}

/** The checked file a step up (-1) or down (1) that `file` can swap with: same stop, both PODs or both tagged. */
function neighbor(file, step) {
  const checked = checkedFiles();
  const same = (f) => !!wholeTag(f) === !!wholeTag(file) && (!state.multiStop || (f.stop || 1) === (file.stop || 1));
  for (let i = checked.indexOf(file) + step; i >= 0 && i < checked.length; i += step) {
    if (same(checked[i])) return checked[i];
  }
  return null;
}

/** The up and down arrows (and the arrow keys on a file's handle). */
function moveFile(file, step) {
  const target = neighbor(file, step);
  if (!target || state.busy) return;
  const others = checkedFiles().filter((f) => f !== file);
  others.splice(others.indexOf(target) + (step > 0 ? 1 : 0), 0, file);
  setCheckedOrder(others);
  log(`Order: ${file.name} ${step < 0 ? 'up' : 'down'}`);
  glide(file, renderList);
  flashRow(file);
  if (!$('name-form').hidden) updateNameHint();
}

/** A moment's highlight on a file that just moved, so it's easy to see where it went. */
function flashRow(file) {
  const row = document.querySelector(`#file-list .file[data-id="${file.id}"]`);
  if (!row) return;
  row.classList.remove('moved');
  void row.offsetWidth; // restart the highlight
  row.classList.add('moved');
}

// ---- files sliding to their new place (the up / down arrows, an Accessorial tag, a drop)
// The list is drawn again from scratch, so each file's spot is measured before and after, and every file
// that changed places slides from its old spot to its new one: the moved file on top and highlighted, the
// files it passes going the other way. Nothing slides for people who've asked their computer for less motion.

let gliding = false; // while a move is being drawn: focus goes back to the file without jumping the list

function motionOk() {
  return typeof Element.prototype.animate === 'function'
    && !(window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches);
}

/** Where each file is in the list (measured from the list's corner, so scrolling doesn't count as moving). */
function fileSpots() {
  const list = $('file-list');
  const base = list.getBoundingClientRect();
  const spots = new Map();
  for (const row of list.querySelectorAll('.file')) {
    const r = row.getBoundingClientRect();
    spots.set(row.dataset.id, { x: r.left - base.left, y: r.top - base.top });
  }
  return spots;
}

/** Draws the list again with `redraw`, sliding the files that changed places. `mover` is the file that was moved. */
function glide(mover, redraw) {
  if (!motionOk() || $('read-view').hidden) {
    redraw();
    return;
  }
  const before = fileSpots(); // (mid-slide, that's where a file is on screen, so a quick second click carries on from there)
  gliding = true;
  try {
    redraw();
  } finally {
    gliding = false;
  }
  const list = $('file-list');
  const base = list.getBoundingClientRect();
  const zoom = pageZoom(); // spots are in the page's zoomed pixels; a slide is in the file's own
  let lead = null;
  let leadBox = null;
  const slides = [];
  for (const row of list.querySelectorAll('.file')) {
    const from = before.get(row.dataset.id);
    if (!from) continue;
    const box = row.getBoundingClientRect();
    const dx = (from.x - (box.left - base.left)) / zoom;
    const dy = (from.y - (box.top - base.top)) / zoom;
    if (Math.abs(dx) < 1 && Math.abs(dy) < 1) continue;
    if (mover && row.dataset.id === String(mover.id)) {
      lead = row;
      leadBox = box;
    }
    slides.push({ row, dx, dy });
  }
  for (const { row, dx, dy } of slides) { // (measured first, then started: a slide doesn't move the files after it)
    // Slow enough to follow: 0.56 s for the next spot, up to 0.9 s for a long way, moving evenly rather than all at the start
    const ms = Math.round(Math.min(900, Math.max(560, 480 + Math.hypot(dx, dy) * 0.5)));
    const run = row.animate([{ transform: `translate(${dx}px, ${dy}px)` }, { transform: 'translate(0, 0)' }],
      { id: 'slide', duration: ms, easing: 'cubic-bezier(.45, 0, .25, 1)' });
    if (row === lead) {
      row.classList.add('gliding'); // rides above the files it passes
      run.addEventListener('finish', () => row.classList.remove('gliding'));
    }
  }
  // The list scrolls along to the moved file's new spot, if that's out of sight. (Not by focus: a click
  // doesn't focus a button in Outlook on a Mac. Every move is made in the list, so not with the preview open.)
  if (lead && $('preview').hidden) {
    const view = $('read-view');
    const top = view.querySelector('.list-tools').getBoundingClientRect().bottom + 6;
    const bottom = view.getBoundingClientRect().bottom - 6;
    let by = 0;
    if (leadBox.bottom > bottom) by = leadBox.bottom - bottom;
    if (leadBox.top - by < top) by = leadBox.top - top; // (taller than the space: its top)
    if (Math.abs(by) >= 1) view.scrollBy({ top: by / zoom, behavior: 'smooth' });
  }
}

/** Puts every file that's still sliding straight into its place (picking one up to drag: it follows the pointer, and the others are where they look). */
function settleSlides() {
  if (typeof Element.prototype.getAnimations !== 'function') return; // (no slides there either)
  for (const row of document.querySelectorAll('#file-list .file')) {
    for (const run of row.getAnimations()) if (run.id === 'slide') run.finish();
  }
}

/** A checked file's place in the PDF, its handle for dragging, and up / down arrows. */
function orderControl(file, place) {
  const wrap = el('span', 'order-ctl');
  const where = state.multiStop ? `in stop ${file.stop || 1}'s PDF` : 'in the PDF';
  const grip = el('button', 'order-grip');
  grip.type = 'button';
  grip.innerHTML = GRIP_SVG;
  grip.append(el('span', 'order-n', String(place)));
  grip.title = `${ordinal(place)} ${where}. Drag to move it.`;
  grip.setAttribute('aria-label', `${file.name}, ${ordinal(place)} ${where}. Drag to move it, or press the up or down arrow key.`);
  grip.disabled = state.busy;
  grip.addEventListener('pointerdown', (event) => startDrag(event, file, grip));
  grip.addEventListener('keydown', (event) => {
    if (event.key !== 'ArrowUp' && event.key !== 'ArrowDown') return;
    event.preventDefault();
    moveFile(file, event.key === 'ArrowUp' ? -1 : 1);
  });
  const arrow = (cls, svg, step, label) => {
    const button = el('button', `order-step ${cls}`);
    button.type = 'button';
    button.innerHTML = svg;
    button.title = label;
    button.setAttribute('aria-label', `${label}: ${file.name}`);
    button.dataset.edge = neighbor(file, step) ? 'no' : 'yes'; // nothing to swap with that way
    button.disabled = state.busy || button.dataset.edge === 'yes';
    button.addEventListener('click', () => moveFile(file, step));
    return button;
  };
  wrap.append(grip, arrow('order-up', UP_SVG, -1, 'Move up'), arrow('order-down', DOWN_SVG, 1, 'Move down'));
  return wrap;
}

// ---- dragging a file by its handle

let drag = null; // { file, grip, row, rows, startY, scroll0, moved, index } while a handle is held

function startDrag(event, file, grip) {
  if (event.button !== 0 || state.busy || drag) return;
  event.preventDefault(); // no text selection while dragging
  grip.focus();
  settleSlides();
  const row = grip.closest('.file');
  drag = {
    file, grip, row,
    rows: [...document.querySelectorAll('#file-list .file.ordered')].filter((r) => r !== row),
    startX: event.clientX,
    startY: event.clientY,
    scroll0: $('read-view').scrollTop,
    moved: false,
    index: null,
    tiles: $('file-list').dataset.view === 'tiles', // cards side by side: across as well as down
  };
  try { grip.setPointerCapture(event.pointerId); } catch (error) { /* moves still arrive */ }
  grip.addEventListener('pointermove', onDragMove);
  grip.addEventListener('pointerup', endDrag);
  grip.addEventListener('pointercancel', endDrag);
}

function onDragMove(event) {
  if (!drag) return;
  const view = $('read-view');
  const box = view.getBoundingClientRect();
  if (event.clientY < box.top + 30) view.scrollTop -= 12; // keep going past the visible part of a long list
  else if (event.clientY > box.bottom - 30) view.scrollTop += 12;
  // (The pointer and the rows' positions are in the page's zoomed pixels; a row's own position isn't.)
  const zoom = pageZoom();
  const dy = (event.clientY - drag.startY) / zoom + (view.scrollTop - drag.scroll0);
  const dx = drag.tiles ? (event.clientX - drag.startX) / zoom : 0;
  if (!drag.moved && Math.abs(dy) < 4 && Math.abs(dx) < 4) return;
  if (!drag.moved) {
    drag.moved = true;
    drag.row.classList.add('dragging');
  }
  drag.row.style.transform = `translate(${dx}px, ${dy}px)`;
  // It lands before the first file whose middle is below the pointer (in Tiles: past the pointer, reading across)
  let index = drag.rows.length;
  for (let i = 0; i < drag.rows.length; i++) {
    const r = drag.rows[i].getBoundingClientRect();
    const before = drag.tiles
      ? event.clientY < r.top || (event.clientY <= r.bottom && event.clientX < r.left + r.width / 2)
      : event.clientY < r.top + r.height / 2;
    if (before) {
      index = i;
      break;
    }
  }
  drag.index = index;
  const line = $('drop-line');
  const wrap = line.parentElement.getBoundingClientRect();
  if (drag.tiles) { // a line down the side of the card it lands before
    const r = (drag.rows[index] || drag.rows[drag.rows.length - 1]).getBoundingClientRect();
    const x = index < drag.rows.length ? r.left - 6 : r.right + 3;
    line.classList.add('vertical');
    line.style.left = `${Math.round((x - wrap.left) / zoom)}px`;
    line.style.top = `${Math.round((r.top - wrap.top) / zoom)}px`;
    line.style.height = `${Math.round(r.height / zoom)}px`;
  } else {
    line.classList.remove('vertical');
    line.style.left = '';
    line.style.height = '';
    const edge = index < drag.rows.length ? drag.rows[index].getBoundingClientRect().top : drag.rows[drag.rows.length - 1].getBoundingClientRect().bottom;
    line.style.top = `${Math.round((edge - wrap.top) / zoom) - 1}px`;
  }
  line.hidden = false;
}

function endDrag(event) {
  if (!drag) return;
  const { file, grip, row, rows, moved, index } = drag;
  drag = null;
  grip.removeEventListener('pointermove', onDragMove);
  grip.removeEventListener('pointerup', endDrag);
  grip.removeEventListener('pointercancel', endDrag);
  try { grip.releasePointerCapture(event.pointerId); } catch (error) { /* already released */ }
  $('drop-line').hidden = true;
  const redraw = () => {
    row.classList.remove('dragging');
    row.style.transform = '';
    if (moved && index !== null && event.type === 'pointerup') {
      const others = rows.map((r) => state.files.find((f) => f.id === Number(r.dataset.id))).filter(Boolean);
      others.splice(index, 0, file);
      setCheckedOrder(others);
      normalizeOrder(); // receipts stay below the PODs
      log(`Order: moved ${file.name}`);
      if (!$('name-form').hidden) updateNameHint();
    }
    renderList();
    const handle = document.querySelector(`#file-list .file[data-id="${file.id}"] .order-grip`);
    if (handle) handle.focus(gliding ? { preventScroll: true } : undefined);
  };
  if (moved) glide(file, redraw); // it settles from where it was let go (or slides back, if the drag was called off)
  else redraw();
  if (moved) flashRow(file);
}

function fileRow(file) {
  const row = el('li', `file${canCombine(file) ? '' : ' locked'}`);
  row.dataset.id = String(file.id);
  const label = el('label', 'file-label');
  const box = document.createElement('input');
  box.type = 'checkbox';
  box.checked = state.checked.has(file.id);
  box.disabled = !canCombine(file) || state.busy;
  box.setAttribute('aria-label', `Include ${file.name}`);
  box.addEventListener('change', () => onRowToggle(file, box.checked));

  const text = el('span', 'file-text');
  const nameRow = el('span', 'file-name-row');
  const name = el('span', 'file-name', file.name);
  name.title = file.name;
  nameRow.append(name);
  if (file.copies > 1) nameRow.append(el('span', 'chip', `×${file.copies}`));
  text.append(nameRow, el('span', 'file-meta', metaLine(file)));
  if (!canCombine(file)) text.append(el('span', 'file-note', WHY_NOT[file.kind] || "Can't go into the PDF"));
  const note = stopNote(file) || pageNote(file);
  if (note) text.append(noteEl('file-note picked', note));
  const accLine = accNote(file);
  if (accLine) text.append(noteEl('file-note lumper', accLine));
  const rcLine = rcNote(file);
  if (rcLine) text.append(noteEl(`file-note rc${rcLine.going ? '' : ' out'}`, rcLine.text)); // grey once it's not going in

  // A small picture of the file, so a POD scan and a photo of the truck look different at a glance
  const thumb = el('span', 'thumb');
  thumb.setAttribute('aria-hidden', 'true'); // the eye button is the accessible way to preview
  fillThumbSlot(thumb, file);
  if (canCombine(file)) {
    thumb.title = 'Preview';
    thumb.addEventListener('click', (event) => {
      event.preventDefault(); // previews instead of ticking the file
      openPreview(file.id);
    });
  }
  // The Details view's columns (the other views hide them)
  const cell = (cls, value) => {
    const node = el('span', `cell ${cls}`, value);
    if (value) node.title = value;
    return node;
  };
  label.append(box, thumb, text, cell('c-from', file.from || ''), cell('c-date', shortDate(file.date)), cell('c-size', humanSize(file.size)));

  const preview = document.createElement('button');
  preview.type = 'button';
  preview.className = 'icon-btn eye';
  preview.title = 'Preview';
  preview.setAttribute('aria-label', `Preview ${file.name}`);
  preview.innerHTML = EYE_SVG;
  preview.addEventListener('click', () => openPreview(file.id));
  row.append(label);
  // Its place in the PDF, which stop it is, and its Accessorial tag (outside the label,
  // so using them doesn't tick the file's own box)
  if (canCombine(file) && state.checked.has(file.id)) {
    const tags = el('div', 'row-tags');
    const place = state.places.get(file.id);
    if (place) {
      row.classList.add('ordered');
      tags.append(orderControl(file, place));
    }
    if (state.multiStop) {
      const mixed = !!(file.pageStops && file.pageStops.size);
      tags.append(stopPicker(file.stop || 1, `Stop for ${file.name}`, mixed, (stop) => setFileStop(file, stop)));
    }
    const mixed = !!(file.pageAcc && file.pageAcc.size);
    tags.append(accTagPicker(file.accTag || '', mixed, `${file.name}: ${word('accessorialTag')}`, (kind) => setFileAcc(file, kind)));
    row.append(tags);
  }
  row.append(preview);
  return row;
}

/** Files "Select all" works on. */
function selectableFiles() {
  return visibleFiles().filter(canCombine);
}

function updateSelectionUi() {
  const selectable = selectableFiles();
  const count = selectable.filter((f) => state.checked.has(f.id)).length;
  const all = $('check-all');
  all.disabled = state.busy || selectable.length === 0;
  all.checked = count > 0 && count === selectable.length;
  all.indeterminate = count > 0 && count < selectable.length;
  const stops = state.multiStop ? stopsInUse().size : 0;
  $('selected-count').textContent = selectable.length
    ? `${word('selected', { n: count, total: selectable.length })}${stops ? ` · ${plural(stops, 'stop')}` : ''}`
    : 'Nothing here can go into a PDF';
  $('multi-stop').checked = state.multiStop;
  $('multi-stop').disabled = state.busy;
  const anyChecked = checkedFiles().length > 0;
  const problems = teamRateCon() ? rcProblems() : [];
  renderRcBanner(problems);
  for (const id of ['btn-save', 'name-save']) $(id).disabled = state.busy || !anyChecked || problems.length > 0;
  syncLoadGo(problems);
  $('btn-save').title = !anyChecked ? 'Check the files to save first.' : problems.length ? 'Leave out the rate confirmation first.' : '';
  $('btn-email').disabled = state.busy; // still opens, to reach My templates
  for (const id of ['keep-add-anyway', 'keep-ask-restart']) if ($(id)) $(id).disabled = state.busy;
  for (const box of document.querySelectorAll('#file-list .file-label > input[type="checkbox"]')) {
    const file = state.files[Number(box.closest('.file').dataset.id)];
    box.disabled = state.busy || !canCombine(file);
    box.checked = state.checked.has(file.id);
  }
  for (const pick of document.querySelectorAll('#file-list .stop-pick, #pv-body .stop-pick, #file-list .acc-tag, #pv-body .acc-tag, #file-list .order-grip')) pick.disabled = state.busy;
  for (const button of document.querySelectorAll('#file-list .order-step')) button.disabled = state.busy || button.dataset.edge === 'yes';
  if (!$('preview').hidden) {
    syncPreviewInclude();
    syncMoveButtons();
    syncPreviewOrder();
  }
  // The open name box or create-email step lists the files it will make
  if (!$('name-form').hidden) updateNameHint();
  if (emailDraft) syncAtChoices(); // the stops in the Shipper/Receiver drop-downs follow the files
  if (emailDraft && !$('load-hint').classList.contains('error')) updateLoadHint();
}

function setChecked(id, on) {
  const file = state.files.find((f) => f.id === id);
  if (on) state.checked.add(id);
  else state.checked.delete(id);
  if (on && state.multiStop && file) assignStop(file);
  state.built.clear();
  normalizeOrder(); // an accessorial file that's checked again goes back below the PODs
  updateSelectionUi();
}

/** Ticking a file by hand (in the list or the preview). Page picks are kept. */
function onRowToggle(file, on) {
  setChecked(file.id, on);
  refreshList();
  if (!$('preview').hidden && state.files[state.previewIndex] === file) syncPreviewPages();
  addTaggedAccessorials(); // a tagged file brings its accessorial to an open Create email step
}

/** Redraws the list after a file changes: that can move other files or change their places. */
function refreshList() {
  renderList();
}

// --------------------------------------------------------------------------- rate confirmation check

/** The team's sample rate confirmation (set by the team admin), or null when the check is off. */
function teamRateCon() {
  const settings = teamSettings();
  return settings && settings.rateCon ? settings.rateCon : null;
}

/** Words of 4+ letters on a page, lower case. */
function wordSet(text) {
  return new Set(String(text || '').toLowerCase().match(/[a-z]{4,}/g) || []);
}

async function pageText(page) {
  const content = await page.getTextContent();
  return content.items.map((item) => item.str || '').join(' ');
}

/**
 * A page's layout: how much ink is in each cell of a grid laid over its printed area (margins
 * trimmed, so a scan that's shifted or a little smaller still lines up), and where that printed
 * area is on the page: { grid, box: [top, left, bottom, right] as shares of the page }. Null for a
 * blank page.
 */
function layoutGrid(canvas) {
  const w = canvas.width;
  const h = canvas.height;
  const px = canvas.getContext('2d', { willReadFrequently: true }).getImageData(0, 0, w, h).data;
  const n = w * h;
  const lum = new Uint8Array(n);
  const hist = new Uint32Array(256);
  for (let i = 0, j = 0; i < n; i++, j += 4) {
    const v = (px[j] * 77 + px[j + 1] * 150 + px[j + 2] * 29) >> 8;
    lum[i] = v;
    hist[v] += 1;
  }
  let seen = 0;
  let paper = 255;
  for (let v = 0; v < 256; v++) {
    seen += hist[v];
    if (seen >= n * 0.9) { paper = v; break; } // the paper's brightness
  }
  const cut = Math.max(40, paper * 0.72);
  const ink = new Uint8Array(n);
  const rows = new Uint32Array(h);
  const cols = new Uint32Array(w);
  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) {
      const i = y * w + x;
      if (lum[i] < cut) {
        ink[i] = 1;
        rows[y] += 1;
        cols[x] += 1;
      }
    }
  }
  const rowMin = Math.max(2, w * 0.01);
  const colMin = Math.max(2, h * 0.01);
  let top = 0;
  while (top < h && rows[top] < rowMin) top++;
  let bottom = h - 1;
  while (bottom > top && rows[bottom] < rowMin) bottom--;
  let left = 0;
  while (left < w && cols[left] < colMin) left++;
  let right = w - 1;
  while (right > left && cols[right] < colMin) right--;
  if (bottom - top < 10 || right - left < 10) return null;
  const { gridW: gw, gridH: gh } = RC;
  const bw = right - left + 1;
  const bh = bottom - top + 1;
  const cells = new Float32Array(gw * gh);
  for (let gy = 0; gy < gh; gy++) {
    const y0 = top + Math.floor((gy * bh) / gh);
    const y1 = Math.max(y0 + 1, top + Math.floor(((gy + 1) * bh) / gh));
    for (let gx = 0; gx < gw; gx++) {
      const x0 = left + Math.floor((gx * bw) / gw);
      const x1 = Math.max(x0 + 1, left + Math.floor(((gx + 1) * bw) / gw));
      let sum = 0;
      for (let y = y0; y < y1; y++) for (let x = x0; x < x1; x++) sum += ink[y * w + x];
      cells[gy * gw + gx] = sum / ((y1 - y0) * (x1 - x0));
    }
  }
  const out = new Uint8Array(gw * gh); // softened, so neighbouring cells blend a little
  for (let gy = 0; gy < gh; gy++) {
    for (let gx = 0; gx < gw; gx++) {
      let sum = 0;
      let count = 0;
      for (let dy = -1; dy <= 1; dy++) {
        for (let dx = -1; dx <= 1; dx++) {
          const yy = gy + dy;
          const xx = gx + dx;
          if (yy < 0 || xx < 0 || yy >= gh || xx >= gw) continue;
          sum += cells[yy * gw + xx];
          count += 1;
        }
      }
      out[gy * gw + gx] = Math.min(255, Math.round((sum / count) * 510));
    }
  }
  const share = (v, total) => Math.round((v / total) * 100) / 100;
  return { grid: out, box: [share(top, h), share(left, w), share(bottom + 1, h), share(right + 1, w)] };
}

/** Draws a picture (photo, fax page) at the check's size and measures its layout. */
function gridFromSource(source, w, h) {
  const canvas = document.createElement('canvas');
  canvas.width = RC.renderW;
  canvas.height = Math.max(1, Math.round((RC.renderW * h) / Math.max(1, w)));
  const ctx = canvas.getContext('2d', { willReadFrequently: true });
  ctx.fillStyle = '#fff';
  ctx.fillRect(0, 0, canvas.width, canvas.height);
  ctx.imageSmoothingQuality = 'high';
  ctx.drawImage(source, 0, 0, canvas.width, canvas.height);
  return layoutGrid(canvas);
}

async function pageGrid(page) {
  const base = page.getViewport({ scale: 1 });
  const viewport = page.getViewport({ scale: RC.renderW / base.width });
  const canvas = document.createElement('canvas');
  canvas.width = Math.max(1, Math.floor(viewport.width));
  canvas.height = Math.max(1, Math.floor(viewport.height));
  await page.render({ canvas, viewport }).promise;
  return layoutGrid(canvas);
}

/** How alike two grids are: correlation, from -1 to 1. */
function likeness(a, b) {
  if (!a || !b || a.length !== b.length) return 0;
  const n = a.length;
  let ma = 0;
  let mb = 0;
  for (let i = 0; i < n; i++) {
    ma += a[i];
    mb += b[i];
  }
  ma /= n;
  mb /= n;
  let num = 0;
  let da = 0;
  let db = 0;
  for (let i = 0; i < n; i++) {
    const x = a[i] - ma;
    const y = b[i] - mb;
    num += x * y;
    da += x * x;
    db += y * y;
  }
  return da && db ? num / Math.sqrt(da * db) : 0;
}

const sampleGrids = new Map(); // base64 -> bytes
function sampleGrid(base64) {
  if (!base64) return null;
  if (!sampleGrids.has(base64)) sampleGrids.set(base64, base64ToBytes(base64));
  return sampleGrids.get(base64);
}

/** Share of a sample page's words found on this page: the best sample page counts. { score, at: that page } */
function textLikeness(words, sample) {
  let best = { score: 0, at: -1 };
  sample.pages.forEach((page, at) => {
    const list = page.words ? page.words.split(' ') : [];
    if (list.length < 10) return;
    let hits = 0;
    for (const word of list) if (words.has(word)) hits += 1;
    if (hits / list.length > best.score) best = { score: hits / list.length, at };
  });
  return best;
}

/**
 * How alike a scanned page's layout is to the sample's pages (the best one counts). A page whose
 * printed area is a different size (say, two lines at the top of the page) doesn't count, since
 * its few lines would otherwise be stretched to fill the grid.
 */
function layoutLikeness(layout, sample) {
  let best = { score: -1, at: -1 };
  if (!layout) return best;
  sample.pages.forEach((page, at) => {
    const box = page.box || [0, 0, 1, 1];
    const tall = Math.abs((layout.box[2] - layout.box[0]) - (box[2] - box[0]));
    const wide = Math.abs((layout.box[3] - layout.box[1]) - (box[3] - box[1]));
    if (tall > RC.boxSlack || wide > RC.boxSlack) return;
    const score = likeness(layout.grid, sampleGrid(page.grid));
    if (score > best.score) best = { score, at };
  });
  return best;
}

/** Which of the check's rate confirmations a sample page came from (its name), for the test report. */
function rcFileName(sample, at) {
  let from = 0;
  for (const file of sample.files || []) {
    if (at < from + file.pages) return file.name;
    from += file.pages;
  }
  return sample.name || 'the sample';
}

/** Reads one of your rate confirmations (a PDF) for the check: its first pages' words and layout. */
async function rateConSample(file) {
  const doc = await openPdf(file.bytes);
  try {
    const pages = [];
    for (let p = 1; p <= Math.min(doc.numPages, RC.samplePages); p++) {
      const page = await doc.getPage(p);
      const words = [...wordSet(await pageText(page))].slice(0, RC.sampleWords);
      const layout = await pageGrid(page);
      page.cleanup();
      pages.push({ words: words.join(' '), grid: layout ? bytesToBase64(layout.grid) : '', box: layout ? layout.box : null });
    }
    return { v: 1, name: file.name.slice(0, 120), saved: Date.now(), pages };
  } finally {
    closePdf(doc);
  }
}

function cleanRcPage(page) {
  const grid = /^[A-Za-z0-9+/=]+$/.test(String((page && page.grid) || '')) && base64ToBytes(page.grid).length === RC.gridW * RC.gridH ? page.grid : '';
  const box = page && Array.isArray(page.box) && page.box.length === 4 && page.box.every((v) => typeof v === 'number' && v >= 0 && v <= 1) ? page.box : [0, 0, 1, 1];
  return {
    words: String((page && page.words) || '').split(' ').filter((w) => /^[a-z]{4,}$/.test(w)).slice(0, RC.sampleWords).join(' '),
    grid,
    box: grid ? box : null,
  };
}

/**
 * The check's setting: every rate confirmation's pages in one list (pages), and which came from which
 * file (files: { id, name, saved, pages: how many }). Before 0.25.1 it held one file, with its name and
 * when it was set beside its pages; that reads as a list of one. The first file's name and date stay
 * beside the pages too, so an older version still checks against the first file's pages.
 */
function cleanRateCon(value) {
  if (!value || typeof value !== 'object' || !Array.isArray(value.pages)) return null;
  const listed = Array.isArray(value.files) && value.files.length
    ? value.files
    : [{ id: 'rc1', name: value.name, saved: value.saved, pages: Math.min(value.pages.length, RC.samplePages) }];
  const files = [];
  let at = 0;
  for (const entry of listed) {
    const count = Math.max(0, Math.min(RC.samplePages, Math.floor(Number(entry && entry.pages) || 0)));
    const pages = value.pages.slice(at, at + count).map(cleanRcPage).filter((page) => page.words || page.grid);
    at += count;
    if (!pages.length || files.length >= RC.sampleFiles) continue;
    const id = String((entry && entry.id) || '').replace(/[^\w-]/g, '').slice(0, 40) || `rc${files.length + 1}`;
    files.push({ id: files.some((f) => f.id === id) ? `${id}-${files.length + 1}` : id, name: String((entry && entry.name) || 'rate confirmation').slice(0, 120), saved: Number(entry && entry.saved) || 0, pages });
  }
  return rcSetting(files);
}

/** The setting from a list of files, each { id, name, saved, pages: [...] } (null when there are none). */
function rcSetting(files) {
  if (!files.length) return null;
  return {
    v: 2,
    name: files[0].name,
    saved: files[0].saved,
    pages: files.flatMap((f) => f.pages),
    files: files.map(({ id, name, saved, pages }) => ({ id, name, saved, pages: pages.length })),
  };
}

/** The check's rate confirmations, each with its pages: [{ id, name, saved, pages: [...] }]. */
function rcFiles(setting) {
  if (!setting) return [];
  let at = 0;
  return setting.files.map((file) => {
    const pages = setting.pages.slice(at, at + file.pages);
    at += file.pages;
    return { ...file, pages };
  });
}

/** The numbers printed under barcodes on a page, like *AXLL-3668149* (the text between the asterisks). */
function barcodeNumbers(text) {
  const found = new Set();
  for (const match of String(text || '').matchAll(/\*\s?([A-Z0-9][A-Z0-9.\/-]{4,30}[A-Z0-9])\s?\*/gi)) {
    const code = match[1].toUpperCase();
    if (!/\d{4}/.test(code)) continue;
    if (/^\d{1,4}[\/.-]\d{1,2}[\/.-]\d{1,4}$/.test(code)) continue; // a date, like *10/16/2026*
    if (/^\d{3}[.-]\d{3}[.-]\d{4}$/.test(code)) continue;          // a phone number
    found.add(code);
  }
  return [...found];
}

/** Checks one file's pages against the sample. Marks file.rcPages (0-based pages that look like it). */
async function checkFileForRateCon(file, sample, token) {
  const found = new Set();
  const scores = [];
  const judge = (label, best, limit) => { // (best: a likeness, { score, at }, or a plain score)
    const score = typeof best === 'number' ? best : best.score;
    const hit = score >= limit;
    scores.push(`${label} ${score.toFixed(2)}${hit ? ` ⚑${typeof best === 'number' ? '' : ` (like ${rcFileName(sample, best.at)})`}` : ''}`);
    return hit;
  };
  if (file.kind === 'PDF') {
    let doc;
    try {
      doc = await openPdf(file.bytes);
    } catch (error) {
      return; // password-protected or damaged: it can't be read, so it can't be sent either
    }
    try {
      file.pages = doc.numPages;
      const codes = []; // the numbers printed under barcodes on each page
      for (let p = 1; p <= Math.min(doc.numPages, RC.maxPages); p++) {
        if (token !== state.loadToken) return;
        const page = await doc.getPage(p);
        const text = await pageText(page);
        const words = wordSet(text);
        codes.push(barcodeNumbers(text));
        let hit;
        const named = /\b(rate|load)\s+confirmation\b/i.exec(text); // not "Download confirmation"
        if (named) {
          hit = judge(`p${p} says "${named[0].toLowerCase().replace(/\s+/, ' ')}"`, 1, 0.5);
        } else {
          // Words and layout both count, whichever is closer: a sample made from pictures of pages has
          // no words to compare, and the words a scanner app reads off a page often come out garbled
          const byText = words.size >= RC.minWords ? textLikeness(words, sample) : { score: 0, at: -1 };
          let byLayout = { score: -1, at: -1 };
          try {
            byLayout = layoutLikeness(await pageGrid(page), sample);
          } catch (error) {
            scores.push(`p${p} couldn't be drawn (${error.message})`); // its words still count
          }
          hit = byText.score >= RC.textMatch || byLayout.score >= RC.layoutMatch;
          const like = hit ? ` (like ${rcFileName(sample, byText.score >= RC.textMatch ? byText.at : byLayout.at)})` : '';
          scores.push(`p${p} text ${byText.score.toFixed(2)} layout ${byLayout.score.toFixed(2)}${hit ? ` ⚑${like}` : ''}`);
        }
        page.cleanup();
        if (hit) found.add(p - 1);
      }
      // A page with the same barcode number as a flagged page is part of the same rate con
      const flagged = new Set();
      for (const i of found) for (const code of codes[i]) flagged.add(code);
      codes.forEach((list, i) => {
        if (found.has(i)) return;
        const shared = list.find((code) => flagged.has(code));
        if (!shared) return;
        found.add(i);
        scores.push(`p${i + 1} has the same barcode as a flagged page (${shared}) ⚑`);
      });
    } finally {
      closePdf(doc);
    }
  } else if (file.kind === 'Image') {
    const image = await decodeImage(file);
    try {
      const [w, h] = sizeOf(image);
      if (judge('layout', layoutLikeness(gridFromSource(image, w, h), sample), RC.layoutMatch)) found.add(0);
    } finally {
      if (typeof image.close === 'function') image.close();
    }
  } else if (file.kind === 'TIFF') {
    decodeTiffPages(file.bytes, 10).forEach((page, i) => {
      const stretch = page.xres > 0 && page.yres > 0 ? page.yres / page.xres : 1;
      if (judge(`p${i + 1} layout`, layoutLikeness(gridFromSource(page.canvas, page.w * stretch, page.h), sample), RC.layoutMatch)) found.add(0);
    });
  }
  if (token !== state.loadToken) return;
  file.rcPages = found;
  if (scores.length) log(`Rate con check: ${file.name}: ${scores.join(', ')}`);
}

/** Runs the check over the thread's files in the background (only when the team has a sample). */
async function checkRateCons(token) {
  const sample = teamRateCon();
  if (!sample) return;
  state.rcPending = true;
  try {
    for (const file of state.files) {
      if (token !== state.loadToken) return;
      if (file.rcPages || !canCombine(file)) continue;
      try {
        await checkFileForRateCon(file, sample, token);
      } catch (error) {
        log(`Rate con check: couldn't check ${file.name} (${error.message})`);
      }
      if (token !== state.loadToken) return;
      if (file.rcPages && file.rcPages.size) refreshList();
      else updateSelectionUi();
      if (!$('preview').hidden && state.files[state.previewIndex] === file) syncPreviewPages();
      await new Promise((resolve) => setTimeout(resolve, 0));
    }
  } finally {
    if (token === state.loadToken) {
      state.rcPending = false;
      updateSelectionUi();
    }
  }
}

/** Starts the check over (after the sample changes). */
function recheckRateCons() {
  for (const file of state.files) {
    file.rcPages = null;
    file.rcOk = false;
  }
  state.rcPending = false;
  renderList();
  checkRateCons(state.loadToken).catch((error) => log(`Rate con check: stopped (${error.message})`));
}

/** Pages that look like a rate confirmation, for the list and the preview (null when none). */
function rcFlags(file) {
  return teamRateCon() && file.rcPages && file.rcPages.size && !file.rcOk ? file.rcPages : null;
}

/** Checked files with pages that look like a rate confirmation and are still going in: [{ file, pages }]. */
function rcProblems() {
  const out = [];
  for (const file of checkedFiles()) {
    const flags = rcFlags(file);
    if (!flags) continue;
    if (file.kind !== 'PDF') {
      out.push({ file, pages: null });
      continue;
    }
    const pages = (allIncludedPages(file) || [...flags]).filter((p) => flags.has(p));
    if (pages.length) out.push({ file, pages });
  }
  return out;
}

/** "(pages 2–3)" when only some of a PDF's pages are flagged, else '' (the whole file is). */
function rcPagesText(file, pages) {
  return pages && file.kind === 'PDF' && pages.length < file.pages ? pagesLabel(pages).toLowerCase() : '';
}

/** The list's note for a file with rate-con-like pages: { text, going } (going: those pages are checked to go in). */
function rcNote(file) {
  const flags = rcFlags(file);
  if (!flags) return null;
  const which = rcPagesText(file, [...flags]);
  const going = state.checked.has(file.id) && (file.kind !== 'PDF' || (allIncludedPages(file) || [...flags]).some((p) => flags.has(p)));
  return { text: `${word('looksLikeRateCon')}${which ? `: ${which}` : ''}`, going };
}

/** Shows (or hides) the warning above the buttons. */
function renderRcBanner(problems) {
  const banner = $('rc-banner');
  banner.hidden = !problems.length;
  if (!problems.length) return;
  const list = problems.slice(0, 3).map(({ file, pages }) => {
    const which = rcPagesText(file, pages);
    return which ? `${file.name} (${which})` : file.name;
  });
  if (problems.length > 3) list.push(`${problems.length - 3} more`);
  const many = problems.length > 1;
  $('rc-banner-text').textContent = many
    ? `These look like rate confirmations: ${list.join(', ')}. They have to come out before you email or save.`
    : `This looks like a rate confirmation: ${list[0]}. It has to come out before you email or save.`;
  $('rc-leave-out').textContent = word(many ? 'leaveThemOut' : 'leaveItOut');
}

/** "Leave it out": unticks the flagged pages (or the whole file). */
function onRcLeaveOut() {
  const problems = rcProblems();
  for (const { file, pages } of problems) {
    if (!pages) {
      state.checked.delete(file.id);
      continue;
    }
    const keep = (allIncludedPages(file) || []).filter((p) => !file.rcPages.has(p));
    if (!keep.length) {
      file.pageChoice = null;
      state.checked.delete(file.id);
    } else {
      const before = wholeTag(file);
      file.pageChoice = new Set(keep);
      normalizePageStops(file);
      normalizePageAcc(file);
      settleAccOrder(file, before); // (the receipt page left on its own: a tagged file now)
    }
  }
  state.built.clear();
  log(`Rate con check: left out ${problems.map(({ file, pages }) => (pages ? `${file.name} ${pagesLabel(pages).toLowerCase()}` : file.name)).join(', ')}`);
  countUsage('rateCon', { pages: problems.reduce((sum, { file, pages }) => sum + (pages ? pages.length : (file.pages || 1)), 0), files: problems.length });
  renderList();
  if (!$('preview').hidden) syncPreviewPages();
  addTaggedAccessorials();
  setStatus('Rate confirmation left out.', 'ok');
}

/** "Not a rate con": stops warning about these files for this thread. */
function onRcKeep() {
  const problems = rcProblems();
  for (const { file } of problems) file.rcOk = true;
  log(`Rate con check: kept ${problems.map(({ file }) => file.name).join(', ')} (not a rate con)`);
  renderList();
  if (!$('preview').hidden) syncPreviewPages();
}

/** Why sending or saving has to wait, or ''. */
function rcBlock() {
  if (!teamRateCon()) return '';
  if (rcProblems().length) return 'Leave out the rate confirmation first, or tell the add-in it isn\'t one.';
  if (state.rcPending) return 'Still checking the files for rate confirmations. Try again in a moment.';
  return '';
}

// --------------------------------------------------------------------------- list pictures

/** A page with a coloured label (PDF, DOCX, TIF…), or a picture frame for photos. */
function typeIcon(file) {
  if (file.kind === 'Email') return ENVELOPE_SVG;
  if (file.kind === 'Link') return CLOUD_SVG;
  const ext = extOf(file.name);
  const badge = (label, color) => (label
    ? `<rect x="2" y="14.5" width="19" height="8" rx="1.5" fill="${color}"/><text x="11.5" y="20.6" fill="#fff" font-size="${label.length > 3 ? 5.2 : 6.2}" font-weight="700" text-anchor="middle" font-family="Segoe UI, Arial, sans-serif">${label}</text>`
    : '');
  if (file.kind === 'Image' || file.kind === 'HEIC') {
    const label = file.kind === 'HEIC' ? 'HEIC' : '';
    return `<svg viewBox="0 0 28 28" aria-hidden="true"><rect x="3.5" y="5.5" width="21" height="17" rx="2" fill="#fff" stroke="${ICON_LINE}" stroke-width="1.2"/><circle cx="10" cy="10.5" r="2" fill="${ICON_LINE}"/><path d="M4.5 21 11 14.5l4 4 3-3 5.5 5.5" fill="none" stroke="${ICON_LINE}" stroke-width="1.2" stroke-linejoin="round"/>${badge(label, '#5c2e91')}</svg>`;
  }
  let label = ext.toUpperCase().replace(/[^A-Z0-9]/g, '').slice(0, 4);
  let color = '#616161';
  if (file.kind === 'PDF') { label = 'PDF'; color = '#c4314b'; }
  else if (file.kind === 'TIFF') { label = 'TIF'; color = '#5c2e91'; }
  else if (file.kind === 'Office') color = OFFICE_COLOR[ext] || '#616161';
  return `<svg viewBox="0 0 28 28" aria-hidden="true"><path d="M7.5 2.5h9.2l5.3 5.3v17.7H7.5Z" fill="#fff" stroke="${ICON_LINE}" stroke-width="1.2" stroke-linejoin="round"/><path d="M16.5 2.7v5.3h5.3" fill="none" stroke="${ICON_LINE}" stroke-width="1.2" stroke-linejoin="round"/>${badge(label, color)}</svg>`;
}

function fillThumbSlot(slot, file) {
  slot.textContent = '';
  slot.classList.toggle('pic', !!file.thumb);
  if (file.thumb) {
    const img = document.createElement('img');
    img.alt = '';
    img.src = file.thumb;
    const turn = rotationOf(file, firstPage(file));
    if (turn) img.style.transform = `rotate(${turn}deg)`; // as turned in the preview
    slot.append(img);
  } else {
    slot.innerHTML = typeIcon(file);
  }
}

/** Swaps a row's type icon for the file's picture once it's ready. */
function placeThumb(file) {
  const slot = document.querySelector(`#file-list .file[data-id="${file.id}"] .thumb`);
  if (slot) fillThumbSlot(slot, file);
}

/** Draws a picture into a thumbnail, keeping its shape, and returns it as a data URL. */
function thumbFrom(source, w, h) {
  const scale = THUMB_PX / Math.max(w, h, 1);
  const canvas = document.createElement('canvas');
  canvas.width = Math.max(1, Math.round(w * scale));
  canvas.height = Math.max(1, Math.round(h * scale));
  const ctx = canvas.getContext('2d');
  ctx.fillStyle = '#fff';
  ctx.fillRect(0, 0, canvas.width, canvas.height);
  ctx.imageSmoothingQuality = 'high';
  ctx.drawImage(source, 0, 0, canvas.width, canvas.height);
  return canvas.toDataURL('image/jpeg', 0.85);
}

/** Page 1 of a PDF as a thumbnail. */
async function pdfThumb(file) {
  const doc = await openPdf(file.bytes);
  try {
    file.pages = doc.numPages;
    const page = await doc.getPage(Math.min(firstPage(file) + 1, doc.numPages)); // the page that goes in first
    const base = page.getViewport({ scale: 1 });
    const viewport = page.getViewport({ scale: THUMB_PX / Math.max(base.width, base.height) });
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.floor(viewport.width));
    canvas.height = Math.max(1, Math.floor(viewport.height));
    await page.render({ canvas, viewport }).promise;
    page.cleanup();
    return canvas.toDataURL('image/jpeg', 0.85);
  } finally {
    closePdf(doc);
  }
}

/** The file's thumbnail (page 1 of a PDF or fax, or the photo, turned the right way up), or null. */
async function makeThumb(file) {
  if (!file.bytes) return null;
  if (file.kind === 'PDF') return pdfThumb(file);
  if (file.kind === 'Image') {
    const image = await decodeImage(file);
    try {
      const [w, h] = sizeOf(image);
      return thumbFrom(image, w, h);
    } finally {
      if (typeof image.close === 'function') image.close(); // free the full-size photo
    }
  }
  if (file.kind === 'TIFF') {
    const first = firstPage(file);
    const page = decodeTiffPages(file.bytes, first + 1)[first] || decodeTiffPages(file.bytes, 1)[0];
    if (!page) return null;
    // Fax pages are often 204 x 98 dpi: draw them at their real shape, not their pixel shape
    const stretch = page.xres > 0 && page.yres > 0 ? page.yres / page.xres : 1;
    return thumbFrom(page.canvas, page.w * stretch, page.h);
  }
  return null;
}

/**
 * Makes the list pictures in the background, one file at a time, files on show first. Stops
 * when another thread is opened. Files with no picture keep their type icon.
 */
async function fillThumbs(token) {
  const shown = visibleFiles();
  const order = [...shown, ...state.files.filter((f) => !shown.includes(f))];
  let made = 0;
  for (const file of order) {
    if (token !== state.loadToken) return;
    if (file.thumb !== undefined) continue;
    let thumb = null;
    try {
      thumb = await makeThumb(file);
    } catch (error) {
      thumb = null;
    }
    if (token !== state.loadToken) return;
    file.thumb = thumb;
    if (thumb) made += 1;
    placeThumb(file);
    await new Promise((resolve) => setTimeout(resolve, 0)); // let clicks and typing in between files
  }
  log(`Pictures: ${made} of ${plural(order.length, 'file')}`);
}

// --------------------------------------------------------------------------- preview

async function openPreview(id) {
  const file = state.files.find((f) => f.id === id);
  if (!file) return;
  state.previewIndex = state.files.indexOf(file);
  const token = ++state.previewToken;
  if ($('preview').hidden) { // (not when stepping to the next file)
    previewOpener = document.activeElement;
    $('preview').hidden = false;
    $('app').inert = true; // the list behind can't be tabbed to
    $('pv-close').focus();
  }
  $('pv-name').textContent = file.name;
  $('pv-name').title = file.name;
  $('pv-meta').textContent = metaLine(file);
  $('pv-pages').textContent = '';
  syncPreviewInclude();
  updatePreviewNav();
  $('pv-order-reset').hidden = true;

  const body = $('pv-body');
  body.textContent = '';
  body.scrollTop = 0;
  const waiting = el('p', 'notice', 'Loading preview…');
  body.append(waiting);
  try {
    if (!file.bytes) throw userError(file.kind === 'Link' ? 'This is a link to a file in the cloud, not a file in the email.' : "This file couldn't be read from the email.");
    if (file.kind === 'PDF') await previewPdf(file, body, token, waiting);
    else if (file.kind === 'Image') await previewImage(file, body, token, waiting);
    else if (file.kind === 'TIFF') await previewTiff(file, body, token, waiting);
    else throw userError(`There's no preview for this kind of file yet. ${WHY_NOT[file.kind] || ''}`.trim());
  } catch (error) {
    if (token !== state.previewToken) return;
    const reason = error.userMessage;
    waiting.textContent = reason
      ? (/^[a-z]/.test(reason) ? `This file ${reason}.` : reason)
      : `Couldn't preview this file (${error.message}).`;
    if (!reason) log(`Preview failed for ${file.name}: ${error.message}`);
  }
}

let previewOpener = null; // what had the focus when the preview opened, for focus after

function closePreview() {
  state.previewToken += 1;
  if ($('preview').hidden) return;
  $('preview').hidden = true;
  $('pv-body').textContent = '';
  $('app').inert = false;
  // back to where it was opened from, or that file's Preview button if the list was redrawn since
  const file = state.files[state.previewIndex];
  const back = previewOpener && previewOpener.isConnected ? previewOpener
    : file && document.querySelector(`#file-list .file[data-id="${file.id}"] .eye`);
  previewOpener = null;
  if (back) back.focus();
}

function stepPreview(step) {
  const shown = visibleFiles();
  const at = shown.findIndex((f) => f === state.files[state.previewIndex]);
  const next = shown[at + step];
  if (next) openPreview(next.id);
}

function updatePreviewNav() {
  const shown = visibleFiles();
  const at = shown.findIndex((f) => f === state.files[state.previewIndex]);
  $('pv-prev').disabled = at <= 0;
  $('pv-next').disabled = at < 0 || at >= shown.length - 1;
}

function syncPreviewInclude() {
  const file = state.files[state.previewIndex];
  if (!file) return;
  const box = $('pv-include');
  box.disabled = state.busy || !canCombine(file);
  box.checked = state.checked.has(file.id);
  $('pv-include-label').textContent = canCombine(file) ? word('includeInPdf') : (WHY_NOT[file.kind] || "Can't go into the PDF");
}

async function previewPdf(file, body, token, waiting) {
  const doc = await openPdf(file.bytes);
  try {
    if (token !== state.previewToken) return;
    waiting.remove();
    const total = doc.numPages;
    file.pages = total;
    $('pv-pages').textContent = plural(total, 'page');
    const width = Math.max(200, body.clientWidth - 20);
    const ratio = Math.min(window.devicePixelRatio || 1, 2);
    const count = Math.min(total, PREVIEW_PAGE_LIMIT);
    const seq = pageSeq(file).slice(0, count); // in the order they go into the PDF
    for (const index of seq) {
      const p = index + 1;
      if (token !== state.previewToken) return;
      const page = await doc.getPage(p);
      const rotation = (((page.rotate || 0) + rotationOf(file, p - 1)) % 360 + 360) % 360; // as turned in the preview
      const base = page.getViewport({ scale: 1, rotation });
      const viewport = page.getViewport({ scale: (width * ratio) / base.width, rotation });
      const canvas = document.createElement('canvas');
      canvas.width = Math.floor(viewport.width);
      canvas.height = Math.floor(viewport.height);
      canvas.setAttribute('role', 'img');
      canvas.setAttribute('aria-label', `Page ${p}`);
      body.append(pageHolder(file, p - 1, canvas));
      syncMoveButtons();
      await page.render({ canvas, viewport }).promise;
      page.cleanup();
    }
    if (total > count) body.append(el('p', 'notice', `Showing the first ${count} of ${total} pages.`));
    syncPreviewPages();
    syncPreviewOrder();
  } finally {
    closePdf(doc);
  }
}

// ---- turning pages and photos (a quarter turn clockwise per click, for the PDF; the attachment stays as it is)

const ROTATE_SVG = '<svg viewBox="0 0 24 24" width="16" height="16" aria-hidden="true" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 4v6h-6"/><path d="M19.4 15a8.5 8.5 0 1 1-2-8.8L21 10"/></svg>';

/** How far a page (or the photo, index 0) has been turned in the preview: 0, 90, 180 or 270 degrees clockwise. */
function rotationOf(file, index) {
  return (file.rotations && file.rotations.get(index)) || 0;
}

/** One more quarter turn for a page; returns its new rotation. */
function turnPage(file, index) {
  if (!file.rotations) file.rotations = new Map();
  const next = (rotationOf(file, index) + 90) % 360;
  if (next) file.rotations.set(index, next);
  else file.rotations.delete(index);
  state.built.clear();
  log(`Rotate: ${file.name}${file.kind === 'Image' ? '' : ` page ${index + 1}`} now turned ${next}°`);
  if (index === firstPage(file)) placeThumb(file);
  return next;
}

/** A copy of a canvas turned clockwise by 90, 180 or 270 degrees (the same canvas for 0). */
function turnCanvas(source, deg) {
  if (!deg) return source;
  const canvas = document.createElement('canvas');
  const quarter = deg % 180 !== 0;
  canvas.width = quarter ? source.height : source.width;
  canvas.height = quarter ? source.width : source.height;
  const ctx = canvas.getContext('2d');
  ctx.translate(canvas.width / 2, canvas.height / 2);
  ctx.rotate((deg * Math.PI) / 180);
  ctx.drawImage(source, -source.width / 2, -source.height / 2);
  const label = source.getAttribute('aria-label');
  if (label) { canvas.setAttribute('role', 'img'); canvas.setAttribute('aria-label', label); }
  if (source.style.aspectRatio) {
    const [w, h] = source.style.aspectRatio.split('/').map((v) => v.trim());
    canvas.style.aspectRatio = quarter ? `${h} / ${w}` : `${w} / ${h}`;
  }
  return canvas;
}

/** The Rotate button for a page or photo in the preview. It turns the picture there straight away. */
function rotateButton(file, index, holder) {
  const button = el('button', 'icon-btn pv-rotate');
  button.type = 'button';
  const what = file.kind === 'Image' ? 'the photo' : `page ${index + 1}`;
  button.setAttribute('aria-label', `${word('rotate')} ${what}`);
  button.title = word('rotate');
  button.innerHTML = ROTATE_SVG;
  button.addEventListener('click', () => {
    turnPage(file, index);
    const canvas = holder.querySelector('canvas');
    if (canvas) canvas.replaceWith(turnCanvas(canvas, 90));
  });
  return button;
}

/** A photo or fax page in the preview: its label and Rotate button above the picture. */
function turnHolder(file, index, canvas, label) {
  const holder = el('div', 'pv-page');
  holder.dataset.page = String(index);
  const top = el('div', 'pv-page-top');
  top.append(el('span', 'pv-page-label', label));
  if (file.kind === 'TIFF') top.append(moveButtons(file, index, holder));
  top.append(rotateButton(file, index, holder));
  holder.append(top, turnCanvas(canvas, rotationOf(file, index)));
  return holder;
}

/** Turns the pages just added to `out` for a file the way they were turned in the preview. */
function applyTurns(out, file, from, only) {
  if (!file.rotations || !file.rotations.size) return;
  const pages = out.getPages().slice(from);
  const sources = file.kind === 'PDF' && only ? only : file.kind === 'TIFF' ? pageSeq(file) : pages.map((_, i) => i);
  pages.forEach((page, i) => {
    const turn = rotationOf(file, sources[i]);
    if (!turn) return;
    const now = ((page.getRotation().angle % 360) + 360) % 360;
    page.setRotation(PDFLib.degrees((now + turn) % 360));
  });
}

/** A previewed PDF page with its own "include this page" checkbox (and, with Multi-stop, its stop). */
function pageHolder(file, index, canvas) {
  const holder = el('div', 'pv-page');
  holder.dataset.page = String(index);
  const top = el('div', 'pv-page-top');
  const bar = el('label', 'pv-page-bar');
  const box = document.createElement('input');
  box.type = 'checkbox';
  box.setAttribute('aria-label', `Include page ${index + 1}`);
  box.addEventListener('change', () => onPreviewPageToggle(file));
  bar.append(box, el('span', '', `Page ${index + 1}`));
  const pick = document.createElement('select');
  pick.className = 'stop-pick';
  pick.setAttribute('aria-label', `Stop for page ${index + 1}`);
  pick.addEventListener('change', () => setPageStop(file, index, Number(pick.value)));
  const tag = accTagPicker('', false, `Page ${index + 1}: ${word('accessorialTag')}`, (kind) => setPageAcc(file, index, kind));
  const tags = el('div', 'pv-page-tags');
  const badge = el('span', 'rc-badge', word('rateConBadge'));
  badge.title = 'This page looks like a rate confirmation';
  tags.append(badge, pick, tag, rotateButton(file, index, holder));
  top.append(bar, moveButtons(file, index, holder), tags);
  holder.append(top, canvas);
  syncPageHolder(holder, file); // right from the start, while later pages still render
  return holder;
}

/** Up and down arrows that move a page of a PDF or fax within the file (shown when it has 2 pages or more). */
function moveButtons(file, index, holder) {
  const box = el('span', 'pv-move');
  const arrow = (svg, step, key) => {
    const button = el('button', 'icon-btn pv-move-btn');
    button.type = 'button';
    button.innerHTML = svg;
    button.dataset.step = String(step);
    button.title = word(key);
    button.setAttribute('aria-label', `${word(key)}: page ${index + 1}`);
    button.addEventListener('click', () => movePage(file, holder, step, button));
    return button;
  };
  box.append(arrow(UP_SVG, -1, 'movePageUp'), arrow(DOWN_SVG, 1, 'movePageDown'));
  box.hidden = pageTotal(file) < 2;
  return box;
}

/** Turns each page's arrows off at the top and bottom (and while Restack is busy). */
function syncMoveButtons() {
  const holders = [...document.querySelectorAll('#pv-body .pv-page')];
  holders.forEach((holder, i) => {
    for (const button of holder.querySelectorAll('.pv-move-btn')) {
      const step = Number(button.dataset.step);
      button.disabled = state.busy || (step < 0 ? i === 0 : i === holders.length - 1);
    }
  });
}

/** Moves a page up (-1) or down (1) in the preview, and in the PDF. */
function movePage(file, holder, step, button) {
  const holders = [...document.querySelectorAll('#pv-body .pv-page')];
  const at = holders.indexOf(holder);
  const other = holders[at + step];
  if (at < 0 || !other) return;
  const seq = pageSeq(file);
  const a = seq.indexOf(Number(holder.dataset.page));
  const b = seq.indexOf(Number(other.dataset.page));
  if (a < 0 || b < 0) return;
  const first = firstPage(file);
  [seq[a], seq[b]] = [seq[b], seq[a]];
  file.pageOrder = seq.some((p, i) => p !== i) ? seq : null;
  if (firstPage(file) !== first) refreshThumb(file);
  if (step < 0) other.before(holder);
  else other.after(holder);
  state.built.clear();
  log(`Page order: ${file.name} ${file.pageOrder ? `now ${seq.map((p) => p + 1).join(', ')}` : 'back as it came'}`);
  syncMoveButtons();
  syncPreviewOrder();
  refreshList();
  (button && !button.disabled ? button : holder.querySelector('.pv-move-btn:not(:disabled)') || holder.querySelector('.pv-rotate')).focus();
  holder.scrollIntoView({ block: 'nearest' });
}

/** Puts a file's pages back as they came. */
function resetPageOrder() {
  const file = state.files[state.previewIndex];
  if (!file || !file.pageOrder) return;
  const first = firstPage(file);
  file.pageOrder = null;
  if (first !== 0) refreshThumb(file);
  state.built.clear();
  log(`Page order: ${file.name} back as it came`);
  const body = $('pv-body');
  const holders = [...body.querySelectorAll('.pv-page')].sort((x, y) => Number(x.dataset.page) - Number(y.dataset.page));
  const notice = body.querySelector(':scope > .notice');
  for (const holder of holders) body.insertBefore(holder, notice);
  syncMoveButtons();
  syncPreviewOrder();
  refreshList();
  $('pv-include').focus();
}

/** The preview's "Reset page order" link: there once a page has been moved. */
function syncPreviewOrder() {
  const file = state.files[state.previewIndex];
  $('pv-order-reset').hidden = !(file && movedPages(file));
  $('pv-order-reset').disabled = state.busy;
}

function pageStopOf(file, index) {
  return (file.pageStops && file.pageStops.get(index)) || file.stop || 1;
}

function syncPageHolder(holder, file) {
  const index = Number(holder.dataset.page);
  const box = holder.querySelector('.pv-page-bar input');
  if (!box) return; // (a photo's or a fax page's holder: nothing to tick or tag on it)
  box.checked = isPageIncluded(file, index);
  box.disabled = state.busy || !canCombine(file);
  holder.classList.toggle('excluded', !box.checked);
  const pick = holder.querySelector('.stop-pick');
  pick.hidden = !(state.multiStop && box.checked);
  pick.disabled = state.busy;
  if (!pick.hidden) {
    const choices = stopChoices();
    if (pick.options.length !== choices) {
      pick.textContent = '';
      for (let stop = 1; stop <= choices; stop++) pick.append(new Option(word('stop', { n: stop }), String(stop)));
    }
    pick.value = String(pageStopOf(file, index));
  }
  const flags = rcFlags(file);
  holder.querySelector('.rc-badge').hidden = !(flags && flags.has(index));
  holder.querySelector('.acc-pill').hidden = !box.checked;
  fillAccTag(holder.querySelector('.acc-tag'), pageAccOf(file, index), false);
}

function isPageIncluded(file, index) {
  if (!state.checked.has(file.id)) return false;
  const pages = includedPages(file);
  return pages === null || pages.includes(index);
}

/** Brings the preview's page checkboxes (and stop pickers) in line with the file. */
function syncPreviewPages() {
  const file = state.files[state.previewIndex];
  if (!file) return;
  for (const holder of document.querySelectorAll('#pv-body .pv-page')) syncPageHolder(holder, file);
}

/** Ticking pages in the preview: those exact pages go in (the file goes in if any are ticked). */
function onPreviewPageToggle(file) {
  const before = wholeTag(file);
  const holders = [...document.querySelectorAll('#pv-body .pv-page')];
  const shown = new Set(holders.map((h) => Number(h.dataset.page)));
  const pages = new Set();
  for (const holder of holders) {
    if (holder.querySelector('.pv-page-bar input').checked) pages.add(Number(holder.dataset.page));
  }
  // Pages past the preview limit keep whatever they had.
  const total = file.pages || holders.length;
  for (let i = 0; i < total; i++) {
    if (!shown.has(i) && isPageIncluded(file, i)) pages.add(i);
  }
  if (pages.size === 0) {
    file.pageChoice = null; // nothing ticked: the file is simply left out
    setChecked(file.id, false);
  } else {
    file.pageChoice = pages.size === total ? null : pages; // every page ticked = no special pick
    if (!state.checked.has(file.id)) setChecked(file.id, true);
  }
  normalizePageStops(file);
  normalizePageAcc(file);
  state.built.clear();
  settleAccOrder(file, before); // the pages left may all be tagged now (or none)
  refreshList();
  syncPreviewPages();
  addTaggedAccessorials();
}

async function previewImage(file, body, token, waiting) {
  const image = await decodeImage(file);
  if (token !== state.previewToken) return;
  const canvas = rasterize(image, PHOTO_MAX_SIDE); // as it goes into the PDF
  waiting.remove();
  body.append(turnHolder(file, 0, canvas, 'Photo'));
  const [w, h] = sizeOf(image);
  $('pv-pages').textContent = `${w} × ${h}`;
}

async function previewTiff(file, body, token, waiting) {
  const pages = decodeTiffPages(file.bytes);
  if (token !== state.previewToken) return;
  if (!pages.length) throw userError('This TIFF file has no pages.');
  waiting.remove();
  file.tiffPages = pages.length;
  $('pv-pages').textContent = plural(pages.length, 'page');
  for (const i of pageSeq(file).slice(0, PREVIEW_PAGE_LIMIT)) { // in the order they go into the PDF
    const page = pages[i];
    page.canvas.style.aspectRatio = `${page.w / page.xresOr1} / ${page.h / page.yresOr1}`;
    body.append(turnHolder(file, i, page.canvas, `Page ${i + 1}`));
  }
  if (pages.length > PREVIEW_PAGE_LIMIT) body.append(el('p', 'notice', `Showing the first ${PREVIEW_PAGE_LIMIT} of ${pages.length} pages.`));
  syncMoveButtons();
  syncPreviewOrder();
}

// --------------------------------------------------------------------------- decoding

let pdfjsPromise = null;

function loadPdfJs() {
  if (!pdfjsPromise) {
    pdfjsPromise = import('./pdf.min.js')
      .then((pdfjs) => {
        pdfjs.GlobalWorkerOptions.workerSrc = new URL('./pdf.worker.min.js', import.meta.url).href;
        return pdfjs;
      })
      .catch((error) => {
        pdfjsPromise = null;
        log(`The PDF reader didn't load: ${error.message}`);
        throw userError("The PDF reader didn't load. Close and reopen the panel.");
      });
  }
  return pdfjsPromise;
}

async function openPdf(bytes) {
  const pdfjs = await loadPdfJs();
  // PDF.js takes ownership of the buffer it's given, so hand it a copy. wasmUrl is where its
  // decoders for fax/JBIG2 and JPEG 2000 scans are: without them those pages draw blank.
  const task = pdfjs.getDocument({ data: bytes.slice(), isEvalSupported: false, wasmUrl: new URL('./wasm/', import.meta.url).href });
  try {
    return await task.promise;
  } catch (error) {
    try { task.destroy(); } catch (ignored) { /* already gone */ }
    if (error && error.name === 'PasswordException') throw userError('needs a password to open');
    throw userError("couldn't be read - the file may be damaged");
  }
}

/**
 * How a PDF's page images are compressed, for the test report: "fax (CCITT), JPEG 2000"…, or ''
 * for none of the scanner formats. Image dictionaries are never inside compressed object
 * streams, so their /Filter names can be found in the raw bytes.
 */
function scanFormats(bytes) {
  const text = new TextDecoder('latin1').decode(bytes.length > 40 * MB ? bytes.subarray(0, 40 * MB) : bytes);
  const found = [];
  if (/\/CCITTFaxDecode\b/.test(text)) found.push('fax (CCITT)');
  if (/\/JBIG2Decode\b/.test(text)) found.push('JBIG2');
  if (/\/JPXDecode\b/.test(text)) found.push('JPEG 2000');
  if (/\/DCTDecode\b/.test(text)) found.push('JPEG');
  return found.join(', ');
}

function closePdf(doc) {
  try {
    doc.loadingTask.destroy();
  } catch (error) {
    // nothing left to free
  }
}

async function decodeImage(file) {
  const type = MIME[extOf(file.name)] || file.contentType || 'application/octet-stream';
  const blob = new Blob([file.bytes], { type });
  if (typeof createImageBitmap === 'function') {
    try {
      return await createImageBitmap(blob, { imageOrientation: 'from-image' }); // phone photos: honour rotation
    } catch (error) {
      // fall back to an <img> below
    }
  }
  const url = URL.createObjectURL(blob);
  try {
    const img = new Image();
    img.src = url;
    await img.decode();
    return img;
  } catch (error) {
    throw userError("couldn't be opened as an image");
  } finally {
    URL.revokeObjectURL(url);
  }
}

function sizeOf(image) {
  return [image.naturalWidth || image.width, image.naturalHeight || image.height];
}

/** Draws an image on a white canvas, scaled down to maxSide if needed. */
function rasterize(image, maxSide) {
  const [w0, h0] = sizeOf(image);
  const scale = Math.min(1, maxSide / Math.max(w0, h0));
  const w = Math.max(1, Math.round(w0 * scale));
  const h = Math.max(1, Math.round(h0 * scale));
  const canvas = document.createElement('canvas');
  canvas.width = w;
  canvas.height = h;
  const ctx = canvas.getContext('2d');
  ctx.fillStyle = '#fff';
  ctx.fillRect(0, 0, w, h);
  ctx.drawImage(image, 0, 0, w, h);
  return canvas;
}

function firstNumber(value) {
  const n = Array.isArray(value) ? value[0] : value;
  return typeof n === 'number' && Number.isFinite(n) ? n : 0;
}

/** Every page of a TIFF (fax scans are usually multi-page), or the first `maxPages`, as canvases plus resolution. */
function decodeTiffPages(bytes, maxPages = Infinity) {
  if (typeof UTIF === 'undefined') throw userError("The TIFF reader didn't load.");
  const buffer = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
  let ifds;
  try {
    ifds = UTIF.decode(buffer);
  } catch (error) {
    throw userError("couldn't be read - the file may be damaged");
  }
  const pages = [];
  for (const ifd of ifds) {
    if (pages.length >= maxPages) break;
    if (!ifd.t256 || !ifd.t257) continue;
    try {
      UTIF.decodeImage(buffer, ifd);
    } catch (error) {
      continue;
    }
    const w = ifd.width;
    const h = ifd.height;
    if (!w || !h) continue;
    const rgba = UTIF.toRGBA8(ifd);
    const canvas = document.createElement('canvas');
    canvas.width = w;
    canvas.height = h;
    const ctx = canvas.getContext('2d');
    const data = ctx.createImageData(w, h);
    data.data.set(rgba);
    ctx.putImageData(data, 0, 0);
    const perCm = ifd.t296 && ifd.t296[0] === 3;
    const xres = firstNumber(ifd.t282) * (perCm ? 2.54 : 1);
    const yres = firstNumber(ifd.t283) * (perCm ? 2.54 : 1);
    pages.push({
      canvas, w, h, xres, yres,
      xresOr1: xres || 1,
      yresOr1: yres || 1,
      bilevel: !!(ifd.t258 && ifd.t258[0] === 1),
    });
  }
  return pages;
}

// --------------------------------------------------------------------------- building the PDF

function canvasToBlob(canvas, type, quality) {
  return new Promise((resolve, reject) => {
    canvas.toBlob((blob) => (blob ? resolve(blob) : reject(new Error('image encoding failed'))), type, quality);
  });
}

async function canvasToBytes(canvas, type, quality) {
  const blob = await canvasToBlob(canvas, type, quality);
  return new Uint8Array(await blob.arrayBuffer());
}

/** Page size in points for an image with no trustworthy DPI: fit it on a letter page. */
function fitPage(w, h) {
  const [pageW, pageH] = w > h ? [11, 8.5] : [8.5, 11];
  const dpi = Math.max(w / pageW, h / pageH, 72);
  return [(w * 72) / dpi, (h * 72) / dpi];
}

/**
 * Making an email's files smaller, only when they'd take it over the team's email size limit: scanned
 * pages and photos are redrawn at about 150 dpi, then 120 if that isn't enough. A PDF page is redrawn
 * only if its pictures take more than `heavy` bytes (scans do; typed pages don't, and stay as they are),
 * and only if that makes it smaller.
 */
const SHRINK = [
  null,
  { dpi: 150, side: 1650, quality: 0.72, heavy: 300 * 1000 },
  { dpi: 120, side: 1320, quality: 0.6, heavy: 120 * 1000 },
];

/** How many bytes of pictures a PDF page draws (its own, and those inside the forms it uses). */
function pageImageBytes(page) {
  const { PDFName, PDFDict, PDFStream } = PDFLib;
  const seen = new Set();
  const weigh = (resources, depth) => {
    if (!(resources instanceof PDFDict) || depth > 3) return 0;
    const xobjects = resources.lookupMaybe(PDFName.of('XObject'), PDFDict);
    if (!xobjects) return 0;
    let bytes = 0;
    for (const [, value] of xobjects.entries()) {
      const stream = xobjects.context.lookup(value);
      if (!(stream instanceof PDFStream) || seen.has(stream)) continue;
      seen.add(stream);
      const subtype = stream.dict.get(PDFName.of('Subtype'));
      if (subtype === PDFName.of('Image')) bytes += stream.getContentsSize();
      else if (subtype === PDFName.of('Form')) bytes += weigh(stream.dict.lookupMaybe(PDFName.of('Resources'), PDFDict), depth + 1);
    }
    return bytes;
  };
  try {
    return weigh(page.node.Resources(), 0);
  } catch (error) {
    return 0;
  }
}

/** Draws page `number` (1-based) of a PDF.js document as a JPEG at about `dpi`, with its size in points. */
async function renderPage(doc, number, dpi, quality) {
  const page = await doc.getPage(number);
  const base = page.getViewport({ scale: 1 });
  const scale = Math.min(dpi / 72, MAX_IMAGE_SIDE / Math.max(base.width, base.height));
  const viewport = page.getViewport({ scale });
  const canvas = document.createElement('canvas');
  canvas.width = Math.floor(viewport.width);
  canvas.height = Math.floor(viewport.height);
  try {
    await page.render({ canvas, viewport }).promise;
  } finally {
    page.cleanup();
  }
  return { jpg: await canvasToBytes(canvas, 'image/jpeg', quality), width: base.width, height: base.height };
}

/** Adds a PDF's pages (only `only`, 0-based, when given) to `out`; with `shrink`, its scanned pages smaller. */
async function addPdf(out, file, only, shrink = 0) {
  let source = null;
  try {
    source = await PDFLib.PDFDocument.load(file.bytes, { ignoreEncryption: true, updateMetadata: false });
  } catch (error) {
    source = null; // let PDF.js have a go below; it's more forgiving
  }
  if (source && !source.isEncrypted) {
    const wanted = only ? only.filter((i) => i < source.getPageCount()) : source.getPageIndices();
    if (shrink) {
      const how = await addPdfSmaller(out, file, source, wanted, SHRINK[shrink]);
      if (how) return how;
    }
    let pages = null;
    try {
      pages = await out.copyPages(source, wanted);
    } catch (error) {
      pages = null; // the file's structure is broken; PDF.js below may still read it
    }
    if (pages) {
      pages.forEach((page) => out.addPage(page));
      return 'copied';
    }
  }
  await addPdfAsImages(out, file, only, SHRINK[shrink]);
  return source && source.isEncrypted ? 'locked PDF, added as page images' : 'repaired, added as page images';
}

/**
 * Shrinking: redraws a PDF's heavy pages (scans) smaller and copies the rest as they are, in their order.
 * Null when no page is heavy, or the file can't be drawn (it's then copied as it is).
 */
async function addPdfSmaller(out, file, source, wanted, level) {
  const weights = wanted.map((i) => pageImageBytes(source.getPage(i)));
  if (!weights.some((bytes) => bytes > level.heavy)) return null;
  const plan = []; // for each page: { copy: index } or the redrawn picture
  let doc = null;
  try {
    doc = await openPdf(file.bytes);
    for (let k = 0; k < wanted.length; k++) {
      if (weights[k] <= level.heavy) {
        plan.push({ copy: wanted[k] });
        continue;
      }
      const drawn = await renderPage(doc, wanted[k] + 1, level.dpi, level.quality);
      plan.push(drawn.jpg.length < weights[k] ? drawn : { copy: wanted[k] });
    }
  } catch (error) {
    return null;
  } finally {
    if (doc) closePdf(doc);
  }
  let copied = [];
  try {
    const copies = plan.filter((p) => 'copy' in p).map((p) => p.copy);
    if (copies.length) copied = await out.copyPages(source, copies);
  } catch (error) {
    return null;
  }
  let next = 0;
  let redrawn = 0;
  for (const p of plan) {
    if ('copy' in p) {
      out.addPage(copied[next++]);
      continue;
    }
    const image = await out.embedJpg(p.jpg);
    out.addPage([p.width, p.height]).drawImage(image, { x: 0, y: 0, width: p.width, height: p.height });
    redrawn += 1;
  }
  return redrawn ? `${plural(redrawn, 'scanned page')} made smaller (${level.dpi} dpi)` : 'copied';
}

/** For locked (owner-password) or slightly broken PDFs: render each page and add it as an image (smaller when shrinking). */
async function addPdfAsImages(out, file, only, level = null) {
  const doc = await openPdf(file.bytes);
  const rendered = [];
  try {
    const numbers = only ? only.map((i) => i + 1).filter((p) => p <= doc.numPages) : Array.from({ length: doc.numPages }, (_, i) => i + 1);
    for (const p of numbers) rendered.push(await renderPage(doc, p, level ? level.dpi : LOCKED_PDF_DPI, level ? level.quality : 0.9));
  } catch (error) {
    throw userError("couldn't be read - the file may be damaged");
  } finally {
    closePdf(doc);
  }
  if (!rendered.length) throw userError('has no pages');
  // Only add pages once every page rendered, so a file is either all in or all out.
  for (const page of rendered) {
    const image = await out.embedJpg(page.jpg);
    out.addPage([page.width, page.height]).drawImage(image, { x: 0, y: 0, width: page.width, height: page.height });
  }
}

async function addImage(out, file, shrink = 0) {
  const level = SHRINK[shrink];
  const canvas = rasterize(await decodeImage(file), level ? Math.min(PHOTO_MAX_SIDE, level.side) : PHOTO_MAX_SIDE); // the whole photo, scaled (never cropped)
  const image = await out.embedJpg(await canvasToBytes(canvas, 'image/jpeg', level ? level.quality : 0.9));
  const [w, h] = fitPage(canvas.width, canvas.height);
  out.addPage([w, h]).drawImage(image, { x: 0, y: 0, width: w, height: h });
}

async function addTiff(out, file, shrink = 0) {
  const level = SHRINK[shrink];
  const pages = decodeTiffPages(file.bytes);
  if (!pages.length) throw userError('has no pages');
  file.tiffPages = pages.length;
  for (const index of pageSeq(file)) { // as moved in the preview
    const page = pages[index];
    let canvas = page.canvas;
    let trustDpi = page.xres >= 50 && page.yres >= 50 && page.w / page.xres <= 17 && page.h / page.yres <= 17;
    let image;
    if (page.bilevel) {
      image = await out.embedPng(await canvasToBytes(canvas, 'image/png')); // crisp black and white (and small already)
    } else {
      if (Math.max(page.w, page.h) > MAX_IMAGE_SIDE) trustDpi = false;
      canvas = rasterize(canvas, level ? Math.min(MAX_IMAGE_SIDE, level.side) : MAX_IMAGE_SIDE);
      image = await out.embedJpg(await canvasToBytes(canvas, 'image/jpeg', level ? level.quality : 0.9));
    }
    const [w, h] = trustDpi ? [(page.w / page.xres) * 72, (page.h / page.yres) * 72] : fitPage(canvas.width, canvas.height);
    out.addPage([w, h]).drawImage(image, { x: 0, y: 0, width: w, height: h });
  }
}

/**
 * Builds one PDF from [{ file, only }] in that order (only: the 0-based pages of a PDF to use,
 * or null for its picked pages), its scanned pages and photos smaller with `shrink` (1 or 2).
 * Cached until the selection changes.
 */
async function buildPdf(entries, label, shrink = 0) {
  const turns = (file) => (file.rotations ? [...file.rotations].map(([i, d]) => `${i}r${d}`).join('.') : '');
  const key = entries.map(({ file, only }) => `${file.fp || file.id}:${(only || includedPages(file) || ['all']).join('.')}:${turns(file)}:${file.pageOrder ? file.pageOrder.join('.') : ''}`).join(',')
    + (shrink ? `|smaller${shrink}` : '');
  if (state.built.has(key)) return state.built.get(key);
  const out = await PDFLib.PDFDocument.create();
  const skipped = [];
  for (let i = 0; i < entries.length; i++) {
    const { file } = entries[i];
    const only = entries[i].only || includedPages(file);
    setStatus(`${label ? `${label}: ` : ''}${shrink ? 'Making the scans smaller' : 'Adding'} ${i + 1} of ${entries.length}: ${file.name}`);
    const before = out.getPageCount();
    try {
      if (file.kind === 'PDF') {
        if (only && !only.length) continue;
        const how = await addPdf(out, file, only, shrink);
        if (how !== 'copied') log(`${file.name}: ${how}`);
      } else if (file.kind === 'Image') {
        await addImage(out, file, shrink);
      } else if (file.kind === 'TIFF') {
        await addTiff(out, file, shrink);
      }
      applyTurns(out, file, before, only);
    } catch (error) {
      const reason = error.userMessage || `couldn't be converted (${error.message})`;
      skipped.push({ name: file.name, reason });
      log(`Left out ${file.name}: ${reason}`);
    }
  }
  const pages = out.getPageCount();
  let bytes = null;
  if (pages) {
    if (state.topic) out.setTitle(state.topic);
    out.setCreator('Restack');
    out.setProducer(`Restack ${VERSION}`);
    bytes = await out.save();
  }
  const result = { bytes, pages, skipped };
  state.built.set(key, result);
  return result;
}

function leftOutText(result) {
  const seen = new Map();
  for (const s of result.skipped) seen.set(`${s.name}\n${s.reason}`, s);
  if (!seen.size) return '';
  return ` Left out: ${[...seen.values()].map((s) => `${s.name} (${s.reason})`).join('; ')}.`;
}

async function withBusy(task) {
  state.busy = true;
  updateSelectionUi();
  try {
    return await task();
  } catch (error) {
    fail(error);
    return null;
  } finally {
    state.busy = false;
    updateSelectionUi();
    if (state.reloadPending) {
      state.reloadPending = false;
      loadThread().catch(fail);
    }
  }
}

/** Save PDF's one file: the checked files in the list's order, tagged files last. */
async function combineChecked() {
  const [group] = fileGroups(false, false);
  if (!group) return null;
  logOrder(pdfName(), group.entries);
  const result = await buildPdf(group.entries);
  if (!result.pages) {
    setStatus(`None of the checked files could go into a PDF.${leftOutText(result)}`, 'error');
    return null;
  }
  return result;
}

/** Save PDF's files: one per stop with Multi-stop on, otherwise one, with the tagged files after the PODs. */
function saveLayout() {
  return { splitStops: state.multiStop, splitAcc: false };
}

/**
 * The files to email or save. `layout` says whether stops get files of their own (base-1.pdf,
 * base-2.pdf… per stop, whatever their size) and whether the files tagged Lumper and Other do (one
 * each, named stems.lum and stems.oth, with -1, -2… per stop). A single POD PDF over 10 MB is split
 * into -1, -2… instead (over layout.partLimit, when an email can take less). layout.shrink (1 or 2)
 * makes the scanned pages and photos smaller; layout.whole leaves every PDF whole, to see how big they
 * are. Returns { files, skipped, pages, partLimit } or null (after saying why) when nothing could be built.
 */
async function makeFiles(base, layout = saveLayout(), stems = {}) {
  const files = [];
  const skipped = [];
  const partLimit = layout.partLimit || SPLIT_LIMIT;
  for (const group of fileGroups(layout.splitStops, layout.splitAcc, layout.noAcc)) {
    const label = [group.acc ? word(ACC_WORD[group.acc]) : '', group.stop ? word('stop', { n: group.stop }) : ''].filter(Boolean).join(', ');
    const result = await buildPdf(group.entries, label, layout.shrink || 0);
    skipped.push(...result.skipped);
    if (!result.pages) continue;
    const stem = `${group.acc ? stems[group.acc] || `${base} ${word(ACC_WORD[group.acc])}` : base}${group.stop ? `-${group.stop}` : ''}`;
    if (layout.whole) { // (only to see how big they are: not split, and nothing in the test report)
      files.push({ name: `${stem}.pdf`, bytes: result.bytes, pages: result.pages, stop: group.stop, acc: group.acc, over: false });
      continue;
    }
    logOrder(`${stem}.pdf`, group.entries);
    if (!group.stop) { // over 10 MB: split, into 3645493-1, -2… (or 3645493 Lumper-1, -2…)
      for (const part of await splitIntoFiles(result.bytes, stem, partLimit)) files.push({ ...part, pages: part.pages || result.pages, acc: group.acc });
    } else {
      files.push({ name: `${stem}.pdf`, bytes: result.bytes, pages: result.pages, stop: group.stop, acc: group.acc, over: false });
    }
  }
  if (!files.length) {
    setStatus(`None of the checked files could go into a PDF.${leftOutText({ skipped })}`, 'error');
    return null;
  }
  for (const file of files) if (file.stop) file.over = file.bytes.length > partLimit; // stop files aren't split by size
  if (!layout.whole && (layout.splitStops || files.some((f) => f.acc))) log(`Files: ${files.map((f) => `${f.name} ${mbText(f.bytes.length)} (${plural(f.pages, 'page')})`).join(', ')}`);
  return { files, skipped, pages: files.reduce((sum, f) => sum + (f.pages || 0), 0), partLimit };
}

// --------------------------------------------------------------------------- save, new email

/**
 * Save PDF. Where Outlook allows Windows' own Save As window, that opens straight away (you can
 * name the file and pick the folder there). Everywhere else, you name the file in the panel first.
 */
async function onSave() {
  if (!checkedFiles().length) return;
  const blocked = rcBlock();
  if (blocked) {
    setStatus(blocked, 'error');
    return;
  }
  if (typeof window.showSaveFilePicker === 'function' && readSetting('saveDialog') === 'works' && !state.multiStop && likelyOneFile()) {
    const picked = await pickSaveLocation(pdfName());
    if (picked.cancelled) return;
    if (picked.handle) {
      await finishSave(picked.handle, pdfName());
      return;
    }
    writeSetting('saveDialog', null); // it stopped working here; name it in the panel instead
  }
  showNameForm();
}

function showNameForm() {
  $('save-actions').hidden = true;
  $('name-form').hidden = false;
  setStatus('');
  updateSelectionUi();
  const input = $('file-name');
  input.value = pdfName().replace(/\.pdf$/i, '');
  updateNameHint();
  input.focus();
  input.select();
}

/** With Multi-stop on, the name box says which files it will save. */
function updateNameHint() {
  const hint = $('name-hint');
  hint.hidden = !state.multiStop;
  if (!state.multiStop) return;
  const base = cleanFileName($('file-name').value) || pdfName().replace(/\.pdf$/i, '');
  const stops = [...stopsInUse()].sort((a, b) => a - b);
  hint.textContent = stops.length ? 'One file per stop: ' : 'One file per stop, named -1, -2…';
  if (stops.length) hint.append(namesFragment(stops.map((stop) => `${base}-${stop}.pdf`)));
}

function hideNameForm() {
  $('name-form').hidden = true;
  $('save-actions').hidden = false;
}

function onNameSubmit(event) {
  event.preventDefault();
  if (state.busy || !checkedFiles().length) return;
  const blocked = rcBlock();
  if (blocked) {
    setStatus(blocked, 'error');
    return;
  }
  state.fileName = cleanFileName($('file-name').value);
  hideNameForm();
  const name = pdfName();
  log(`Save: named ${name}${state.multiStop ? ', one file per stop' : ''}`);
  if (state.multiStop || !likelyOneFile()) {
    saveFiles(name).catch(fail); // downloads: one file per stop, or -1, -2… over 10 MB
    return;
  }
  // Straight from the click, so the browser lets Windows' Save As window open if it can.
  pickSaveLocation(name)
    .then((picked) => (picked.cancelled ? null : finishSave(picked.handle || null, name)))
    .catch(fail);
}

/**
 * Save PDF as downloads: one file per stop with Multi-stop on; otherwise one file, or name-1.pdf,
 * name-2.pdf… when it's over 10 MB.
 */
async function saveFiles(name) {
  const result = await withBusy(() => makeFiles(name.replace(/\.pdf$/i, '')));
  if (!result) return;
  await startDownloads(result.files, result);
}

/** Downloads the files (a short pause between them) and says so. `lead` goes before the message. */
async function startDownloads(files, result, lead = '') {
  try {
    for (let i = 0; i < files.length; i++) {
      downloadBytes(files[i].bytes, files[i].name);
      if (i < files.length - 1) await new Promise((resolve) => setTimeout(resolve, 700));
    }
  } catch (error) {
    log(`Download: failed (${error.name}: ${error.message})`);
    setStatus("Saving isn't possible here. Use Email instead.", 'error');
    return;
  }
  log(`Download: started ${files.map((f) => f.name).join(', ')}`);
  countUsage('save', usageFigures(files.map((f) => ({ ...f, pages: f.pages || (files.length === 1 ? result.pages : 0) }))));
  const what = files.length === 1
    ? `Downloading ${files[0].name} (${plural(files[0].pages || result.pages, 'page')}) to your Downloads folder.`
    : `Downloading ${files.length} files to your Downloads folder: ${files.map((f) => f.name).join(', ')}. If Outlook asks about downloading multiple files, choose Allow.`;
  setStatus(`${lead}${what}${oversizeNote(files)}${leftOutText(result)}`, 'ok');
  if (files.length > 1) showParts(files);
}

function onNameCancel() {
  hideNameForm();
  setStatus('Save cancelled.');
  $('btn-save').focus();
}

/** Opens Windows' Save As window when Outlook allows it. Must be called straight from a click. */
async function pickSaveLocation(name) {
  if (typeof window.showSaveFilePicker !== 'function') {
    log('Save dialog: not available in this Outlook');
    return {};
  }
  try {
    const handle = await window.showSaveFilePicker({ suggestedName: name, types: PDF_TYPES });
    log('Save dialog: opened');
    return { handle };
  } catch (error) {
    if (error && error.name === 'AbortError') {
      log('Save dialog: opened, then cancelled');
      setStatus('Save cancelled.');
      return { cancelled: true };
    }
    log(`Save dialog: blocked (${error && error.name}: ${error && error.message})`);
    return {};
  }
}

/**
 * Whether Save PDF will most likely make one file (under 10 MB), judging by the checked files' sizes,
 * so Windows' Save As window can be used. Fax scans grow when they become PDF pages, so they count extra.
 */
function likelyOneFile(limit = SPLIT_LIMIT) {
  let bytes = 0;
  for (const file of checkedFiles()) bytes += (file.size || 0) * (file.kind === 'TIFF' ? 8 : 1);
  return bytes < limit * 0.8;
}

/** Builds the PDF and writes it: into the file picked in Save As, or as a download (split if over 10 MB). */
async function finishSave(handle, name) {
  const result = await withBusy(combineChecked);
  if (!result) return;
  if (result.bytes.length > SPLIT_LIMIT) {
    // Over 10 MB: Save As can only make the one file, so the parts go to Downloads instead
    let lead = '';
    if (handle) {
      const picked = handle.name || name;
      name = picked;
      lead = `It came out at ${mbText(result.bytes.length)}, over ${SPLIT_MB} MB, so it's in parts in Downloads instead of where you picked. `;
      try {
        // Save As may have made an empty file there already (it's left alone: it could be one you had)
        if ((await handle.getFile()).size === 0) lead += `You can delete the empty ${picked} there. `;
      } catch (error) {
        // can't tell; say nothing
      }
      log(`Save dialog: ${picked} came out at ${mbText(result.bytes.length)}, saving it in parts instead`);
    }
    await downloadParts(result, name, lead);
    return;
  }

  if (handle) {
    try {
      const writable = await handle.createWritable();
      await writable.write(result.bytes);
      await writable.close();
      writeSetting('saveDialog', 'works');
      const saved = handle.name || name;
      state.fileName = cleanFileName(saved); // reuse the name chosen in Save As
      log(`Save dialog: saved ${saved} (${humanSize(result.bytes.length)}) ✔`);
      setStatus(`Saved ${saved} (${plural(result.pages, 'page')}).${leftOutText(result)}`, 'ok');
      countUsage('save', usageFigures([{ name: saved, pages: result.pages }]));
      return;
    } catch (error) {
      writeSetting('saveDialog', null);
      log(`Save dialog: couldn't write the file (${error.name}: ${error.message})`);
    }
  }
  try {
    downloadBytes(result.bytes, name); // (under 10 MB: bigger ones were split above)
    log(`Download: started as ${name}. Check whether it showed up in Downloads.`);
    setStatus(`Downloading ${name} (${plural(result.pages, 'page')}) to your Downloads folder.${leftOutText(result)}`, 'ok');
    countUsage('save', usageFigures([{ name, pages: result.pages }]));
  } catch (error) {
    log(`Download: failed (${error.name}: ${error.message})`);
    setStatus("Saving isn't possible here. Use Email instead.", 'error');
  }
}

/** A built PDF over 10 MB, saved as name-1.pdf, name-2.pdf… downloads. */
async function downloadParts(result, name, lead = '') {
  const files = await withBusy(() => splitIntoFiles(result.bytes, name.replace(/\.pdf$/i, '')));
  if (!files) return;
  await startDownloads(files, result, lead);
}

function downloadBytes(bytes, name) {
  const url = URL.createObjectURL(new Blob([bytes], { type: 'application/pdf' }));
  const link = document.createElement('a');
  link.href = url;
  link.download = name;
  link.rel = 'noopener';
  document.body.append(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 60000);
}

// --------------------------------------------------------------------------- Email ▾ and templates

/** Replaces {load} with the load number. */
function fill(text, load) {
  return String(text || '').replace(/\{load\}/gi, load);
}

function parseAddresses(text) {
  return String(text || '').split(/[;,\s]+/).map((part) => part.trim()).filter(Boolean);
}

function recipientsText(t, load = '') {
  return parseAddresses(fill(t.to, load)).join(', ');
}

/**
 * "pods@example.com · 4 questions" under a template's name (in Email ▾ and the template lists), with
 * "Accessorial Only" for those (but not in the Email menu's own Accessorial Only section).
 */
function templateSub(t, accOnlyNote = true) {
  const n = questionCount(t);
  const notes = [recipientsText(t) || 'No recipients set'];
  if (n) notes.push(plural(n, 'question'));
  if (accOnlyNote && t.accOnly) notes.push(word('accessorialOnly'));
  return notes.join(' · ');
}

/** An email's subject: "3645493 // 7720418 POD(s)" (WORDS.subject; the BOL is in it from 0.28.5). Accessorial Only templates, and a blank email with accessorials: accessorialSubject. */
function emailSubject(load, bol, pods, types = '') {
  const b = String(bol || '').trim();
  // A template's email with accessorials in it names them after POD(s); a blank email has no POD(s), nor has
  // an Accessorial Only template's with no accessorial picked (0.28.14)
  const key = pods ? (types ? 'subjectAcc' : 'subject') : 'blankSubject';
  return word(b ? key : `${key}NoBol`, { load: String(load || '').trim(), bol: b, types }).trim().slice(0, 255); // (No BOL: "3645493 POD(s)", 0.28.6)
}

/** The PDF's name for an email, without .pdf: the template's PDF name, or just the load number. */
function emailFileBase(t, load) {
  const base = fill((t && t.file) || '{load}', load).trim().replace(/\.pdf$/i, '');
  return safeName(base || load || state.topic || 'Combined attachments');
}

/** The files an email will get, named before anything is built (for the hint under the load number). */
function plannedFiles(base, layout, stems = {}) {
  const groups = fileGroups(layout.splitStops, layout.splitAcc, layout.noAcc);
  if (!groups.length) return { names: [`${base}${layout.splitStops ? '-1' : ''}.pdf`], note: layout.splitStops ? '…' : '' };
  const names = groups.map((g) => `${g.acc ? stems[g.acc] : base}${g.stop ? `-${g.stop}` : ''}.pdf`);
  let note = '';
  const part = layout.partLimit || SPLIT_LIMIT;
  if (groups.some((g) => !g.stop) && !likelyOneFile(part)) note += ` (${names.length > 1 ? 'each ' : ''}split into -1, -2… if it's over ${limitText(part)})`;
  return { names, note };
}

/** File names for a hint, each kept on one line ("5550123-2.pdf" doesn't break at its dash). */
function namesFragment(names) {
  const fragment = document.createDocumentFragment();
  names.forEach((name, i) => {
    if (i) fragment.append(', ');
    fragment.append(el('span', 'nowrap', name));
  });
  return fragment;
}

/** A likely load number in a subject or file name, e.g. "Load 4471023 Knoxville" -> 4471023. */
function guessLoadNumber(text) {
  const s = String(text || '');
  const tagged = /\b(?:load|ld|order|pro)\b\s*(?:#|no\.?|number)?\s*[:-]?\s*([a-z0-9-]*\d[a-z0-9-]{3,})/i.exec(s);
  if (tagged) return tagged[1];
  const digits = /\b\d{5,}\b/.exec(s);
  return digits ? digits[0] : '';
}

function escapeHtml(text) {
  return String(text).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/** The new email's message: the template's text, then any accessorials. '' when there's neither. */
function bodyHtml(text, acc, t, lines = true) {
  const parts = [];
  if (String(text || '').trim()) parts.push(escapeHtml(String(text).slice(0, 30000)).replace(/\r?\n/g, '<br>'));
  const extra = accessorialHtml(acc, t, lines);
  if (extra) parts.push(extra);
  if (!parts.length) return '';
  return `<div style="font-family: Aptos, Calibri, Arial, sans-serif; font-size: 11pt;">${parts.join('<br><br>')}</div>`;
}

/**
 * The new email's To, CC, subject and message from a template (or a blank email when t is null).
 * lines false: the accessorials are left out (they go in their own email).
 */
function emailFields(t, load, acc, lines = true, bol = '') {
  // Accessorial Only (0.28.8): the email with the accessorials in it is named for them, like the separate
  // accessorial email ("3645493 // 7720418 - Lumper"). With that email on too, this one keeps POD(s).
  // A blank email with accessorials is named the same way; any other template's adds them after POD(s) (0.28.14).
  const types = lines ? accessorialTypes(acc).join('/') : '';
  const named = types && (!t || t.accOnly);
  const pods = t && !(t.accOnly && !accessorialTypes(acc).length); // (Accessorial Only with none picked: just the load and BOL)
  const form = { subject: named ? accessorialSubject(load, acc, bol) : emailSubject(load, bol, pods, types) };
  if (t) {
    const to = parseAddresses(fill(t.to, load));
    const cc = parseAddresses(fill(t.cc, load));
    if (to.length) form.toRecipients = to.slice(0, 100);
    if (cc.length) form.ccRecipients = cc.slice(0, 100);
  }
  const html = bodyHtml(t ? fill(t.body, load) : '', acc, t, lines);
  if (html) form.htmlBody = html;
  return form;
}

// ---- the separate accessorial email (a template setting)

/** The picked accessorials' names, in their order: Lumper, Detention, Layover, then Other's typed type. */
function accessorialTypes(acc) {
  if (!acc) return [];
  return ACC_KINDS.filter((kind) => acc[kind] && acc[kind].on)
    .map((kind) => (kind === 'oth' ? String(acc.oth.type || '').trim() || word('other') : word(ACC_WORD[kind])));
}

/** Whether Create email makes two emails: the template says so and an accessorial is picked. */
function separateAccessorials(t, acc) {
  return !!(t && t.accSeparate && accessorialTypes(acc).length);
}

/** "3645493 // 7720418 - Lumper/Detention" (WORDS.accessorialSubject) */
function accessorialSubject(load, acc, bol) {
  const b = String(bol || '').trim();
  return word(b ? 'accessorialSubject' : 'accessorialSubjectNoBol', { load: String(load || '').trim(), bol: b, types: accessorialTypes(acc).join('/') }).trim().slice(0, 255);
}

/** The accessorial email's To and CC: the template's own. A blank To uses the POD email's; a blank CC means no CC. */
function accessorialRecipients(t, load) {
  const to = parseAddresses(fill(t.accTo, load));
  return {
    to: (to.length ? to : parseAddresses(fill(t.to, load))).slice(0, 100),
    cc: parseAddresses(fill(t.accCc, load)).slice(0, 100),
  };
}

/** The accessorial email: its To, CC, subject, and a message with the accessorials' details. */
function accessorialFields(t, load, acc, bol = '') {
  const form = { subject: accessorialSubject(load, acc, bol) };
  const { to, cc } = accessorialRecipients(t, load);
  if (to.length) form.toRecipients = to;
  if (cc.length) form.ccRecipients = cc;
  const types = accessorialTypes(acc).join('/');
  const intro = String(t.accBody || '').trim()
    ? fill(t.accBody, load).replace(/\{types\}/gi, types)
    : word('accessorialIntro', { types, load: String(load || '').trim() });
  form.htmlBody = bodyHtml(intro, acc, null); // (No Lumper stays with the POD email)
  return form;
}

/** Whether any checked file (or page) is tagged Lumper or Other, and whether anything else is. */
function accMix() {
  let tagged = false;
  let pods = false;
  for (const file of checkedFiles()) {
    for (const part of partsOfFile(file)) {
      if (part.acc) tagged = true;
      else pods = true;
    }
  }
  return { tagged, pods };
}

// ---- accessorials (Lumper, Detention, Layover, Other): each one picked with Add an accessorial, several on one load

/** A field's box on the Create email step: lay + inDate -> #lay-in-date. */
function accInput(kind, field) {
  return $(`${kind}-${field.replace(/[A-Z]/g, (c) => `-${c.toLowerCase()}`)}`);
}

function emptyAccessorials() {
  const acc = {};
  for (const kind of ACC_KINDS) {
    acc[kind] = { on: false };
    for (const field of ACC_FIELDS[kind]) acc[kind][field] = '';
  }
  return acc;
}

/** What's on the Create email step: each accessorial (on once it's been added) and its boxes, as typed. */
function readAccessorials() {
  const acc = {};
  for (const kind of ACC_KINDS) {
    acc[kind] = { on: !$(`acc-${kind}-box`).hidden };
    for (const field of ACC_FIELDS[kind]) acc[kind][field] = accInput(kind, field).value.trim();
  }
  return acc;
}

function fillAccessorials(acc) {
  for (const kind of ACC_KINDS) {
    const saved = (acc && acc[kind]) || {};
    $(`acc-${kind}-box`).hidden = !saved.on;
    for (const field of ACC_FIELDS[kind]) {
      const box = accInput(kind, field);
      box.value = saved[field] || '';
      markBad(box, false);
    }
  }
  resetDetention();
  syncAccessorialBoxes();
}

/**
 * Add an accessorial goes once all four are on the load; the legend says whether one is needed (an
 * Accessorial Only template); a Shipper/Receiver drop-down with nothing picked shows its prompt in grey.
 */
function syncAccessorialBoxes() {
  let on = 0;
  for (const kind of ACC_KINDS) {
    if (!$(`acc-${kind}-box`).hidden) on++;
    $(`${kind}-at`).classList.toggle('empty', !$(`${kind}-at`).value);
  }
  $('acc-add-row').hidden = on === ACC_KINDS.length;
  $('acc-need').textContent = '(optional)'; // (for Accessorial Only templates too, from 0.28.14)
}

/**
 * Where an accessorial was: Shipper or Receiver. With Multi-stop on, the receiver at each stop in
 * use instead, as "Receiver (Stop 2)", which is also how the email body says it.
 */
function atChoices() {
  if (!state.multiStop) return [word('shipper'), word('receiver')];
  const stops = [...stopsInUse()].sort((a, b) => a - b);
  return [word('shipper'), ...(stops.length ? stops.map((stop) => word('receiverAtStop', { n: stop })) : [word('receiver')])];
}

/** Brings the Shipper/Receiver drop-downs in line with the stops, keeping each pick that's still there. */
function syncAtChoices() {
  const choices = atChoices();
  for (const kind of ACC_KINDS) {
    const select = $(`${kind}-at`);
    const current = select.value;
    const offered = [...select.options].slice(1).map((option) => option.value);
    if (offered.join('\n') !== choices.join('\n')) {
      select.length = 1; // keep the "Shipper or receiver?" prompt
      for (const choice of choices) select.append(new Option(choice, choice));
    }
    select.options[0].textContent = word(state.multiStop ? 'shipperOrStop' : 'shipperOrReceiver');
    select.value = choices.includes(current) ? current : '';
    select.classList.toggle('empty', !select.value);
  }
}

/** "350" -> "$350.00", "1,234.5" -> "$1,234.50", "" -> "". Null when it isn't an amount. */
function money(text) {
  const raw = String(text || '').replace(/[$,\s]/g, '');
  if (!raw) return '';
  if (!/^(\d+(\.\d{0,2})?|\.\d{1,2})$/.test(raw)) return null;
  return `$${Number(raw).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
}

/** How a time or date field is named in a message: "IN time", "APPT time", "OUT date". */
function accFieldName(field) {
  const which = /^in/.test(field) ? 'timeIn' : /^out/.test(field) ? 'timeOut' : 'appointment';
  return `${word(which)} ${ACC_DATE_FIELDS.has(field) ? 'date' : 'time'}`;
}

/**
 * [field id, message] for the first thing to fix, or null. An Accessorial Only template needs one
 * picked, and so does a file tagged Lumper or Other; each one picked needs Shipper or Receiver, and its
 * times, dates and amounts have to read as such.
 */
function accessorialProblem(acc, t) {
  for (const kind of taggedKinds()) { // a file tagged Lumper (or Other) needs that accessorial on the email
    if (!acc[kind].on) return ['acc-add', `${taggedFile(kind).name} is tagged ${word(ACC_WORD[kind])}. Add ${word(ACC_WORD[kind])}, or change its tag.`];
  }
  const where = state.multiStop ? `${word('shipper')} or a stop` : `${word('shipper')} or ${word('receiver')}`;
  for (const kind of ACC_KINDS) {
    const a = acc[kind];
    if (!a.on) continue;
    const name = word(ACC_WORD[kind]);
    if (!a.at) return [`${kind}-at`, `Pick ${where} for ${name}.`];
    for (const field of ACC_FIELDS[kind]) {
      const id = accInput(kind, field).id;
      // Detention's hours are worked out from its times, so all four are needed (0.28.12)
      if (kind === 'det' && ACC_TIME_FIELDS.has(field) && !a[field]) return [id, `Type ${name}'s ${accFieldName(field)}${field === 'apptEnd' ? ' in the second box too (the same time again for a set appointment)' : ''}.`];
      if (ACC_TIME_FIELDS.has(field) && parseTime(a[field]) === null) return [id, `${name}'s ${accFieldName(field)} should be a time, like 14:30.`];
      if (ACC_DATE_FIELDS.has(field) && parseDate(a[field]) === null) return [id, `${name}'s ${accFieldName(field)} should be a date, like 10/19/26.`];
    }
    if (kind === 'oth' && !a.type) return ['oth-type', `Type what the ${word('other').toLowerCase()} accessorial is.`];
    if ((kind === 'lum' || kind === 'oth') && money(a.total) === null) {
      return [`${kind}-total`, `The ${kind === 'lum' ? name : a.type || name} ${word('total').toLowerCase()} should be an amount, like ${kind === 'lum' ? '350.00' : '75.00'}.`];
    }
  }
  return null;
}

/**
 * The picked accessorials as lines for the email body (blank entries are left out). Other goes under
 * its typed type, with the explanation as typed. A template set to say "No Lumper" gets that line when
 * Lumper isn't picked.
 */
function accessorialHtml(acc, t, lines = true) {
  if (!acc) acc = emptyAccessorials();
  const blocks = [];
  const add = (title, at, entries, text = '') => {
    const out = [`<b>${escapeHtml(title)}</b> – ${escapeHtml(at)}`];
    if (text.trim()) out.push(escapeHtml(text.trim()).replace(/\r?\n/g, '<br>'));
    for (const [name, value] of entries) if (value) out.push(`${escapeHtml(name)}: ${escapeHtml(value)}`);
    blocks.push(out.join('<br>'));
  };
  const time = (text) => parseTime(text) || text;
  const when = (date, at) => [parseDate(date) || date, time(at)].filter(Boolean).join(' '); // "10/19/26 18:00"
  if (acc.lum.on) {
    if (lines) add(word('lumper'), acc.lum.at, [[word('total'), money(acc.lum.total)]]);
  } else if (t && t.noLumper) blocks.push(`<b>No ${escapeHtml(word('lumper'))}</b>`);
  // A set appointment (the same time twice) reads "13:00"; an FCFS window "13:00 - 14:00" (0.28.12)
  const detAppt = [...new Set([time(acc.det.appt), time(acc.det.apptEnd)])].filter(Boolean).join(' - ');
  if (lines && acc.det.on) add(word('detention'), acc.det.at, [[word('timeIn'), time(acc.det.in)], [word('appointment'), detAppt], [word('timeOut'), time(acc.det.out)], [word('hoursRequested'), acc.det.hours]]);
  if (lines && acc.lay.on) add(word('layover'), acc.lay.at, [[word('timeIn'), when(acc.lay.inDate, acc.lay.inTime)], [word('appointment'), time(acc.lay.appt)], [word('timeOut'), when(acc.lay.outDate, acc.lay.outTime)]]);
  if (lines && acc.oth.on) add(String(acc.oth.type || '').trim() || word('other'), acc.oth.at, [[word('total'), money(acc.oth.total)]], String(acc.oth.explain || ''));
  return blocks.join('<br><br>');
}

/** "Lumper at Receiver $350.00, Detention at Receiver (2.5 h)" for the status line and the report. */
function accessorialSummary(acc) {
  if (!acc) return '';
  const parts = [];
  if (acc.lum.on) parts.push(`${word('lumper')} at ${acc.lum.at}${money(acc.lum.total) ? ` ${money(acc.lum.total)}` : ''}`);
  if (acc.det.on) parts.push(`${word('detention')} at ${acc.det.at}${acc.det.hours ? ` (${acc.det.hours} h)` : ''}`);
  if (acc.lay.on) parts.push(`${word('layover')} at ${acc.lay.at}`);
  if (acc.oth.on) parts.push(`${acc.oth.type} at ${acc.oth.at}${money(acc.oth.total) ? ` ${money(acc.oth.total)}` : ''}`);
  return parts.join(', ');
}

/**
 * The accessorial files' names, without .pdf: the load number and the accessorial, like "3645493
 * Lumper", and for Other its type, like "3645493 Driver Assist". Never the same as the POD file's
 * name, or as each other's. { lum, oth }
 */
function accessorialStems(load, acc, base) {
  const name = { lum: word('lumper'), oth: String((acc && acc.oth.type) || '').trim() || word('other') };
  const stems = {};
  for (const kind of ACC_FILE_KINDS) {
    let stem = safeName(`${String(load || '').trim()} ${name[kind]}`.trim());
    if (base && stem.toLowerCase() === String(base).toLowerCase()) stem = safeName(`${stem} ${word('accessorialTag')}`);
    stems[kind] = stem;
  }
  if (stems.oth.toLowerCase() === stems.lum.toLowerCase()) stems.oth = safeName(`${stems.oth} (${word('other')})`);
  return stems;
}

// ---- the menu

/** Templates in A to Z order by name (numbers in order too: Store 9 before Store 10). */
function byName(list) {
  return list.slice().sort((a, b) => a.name.localeCompare(b.name, undefined, { sensitivity: 'base', numeric: true }));
}

function renderEmailMenu() {
  const menu = $('email-menu');
  // Remember what had focus, so pinning, moving or unpinning keeps your place
  const active = document.activeElement && document.activeElement.closest('#email-menu') ? document.activeElement : null;
  const focusedRow = active && active.closest('.menu-row');
  const focusedId = focusedRow ? focusedRow.dataset.id : '';
  const focusedKind = active ? active.dataset.pin || active.dataset.kind || '' : '';
  const shownPins = [...menu.querySelectorAll('.pin-btn')].filter((b) => !b.closest('[hidden]'));
  const focusedAt = active ? shownPins.indexOf(active) : -1;
  menu.textContent = '';
  const nothing = checkedFiles().length === 0;
  const blocked = !nothing && teamRateCon() && rcProblems().length > 0;
  const ready = !state.busy && !nothing && !blocked;
  if (nothing) menu.append(el('div', 'menu-note', 'Check the files to send first.'));
  if (blocked) menu.append(el('div', 'menu-note', 'Leave out the rate confirmation first.'));
  const teamList = byName(teamTemplates());
  const mine = canMakeOwn() ? byName(state.myTemplates) : []; // a rep's own templates stay saved, just unused, while it's off
  const all = [...teamList, ...mine];
  const pinned = pinnedTemplates();
  const isPinned = new Set(pinned.map((t) => t.id));
  const groups = (box, list, accOnlyNote = true) => { // the templates under their Team and Mine headings
    const team = list.filter((t) => teamList.includes(t));
    const own = list.filter((t) => mine.includes(t));
    if (team.length) {
      box.append(el('div', 'menu-group', word('team')));
      for (const t of team) box.append(templateRow(t, ready, null, accOnlyNote));
    }
    if (own.length) {
      box.append(el('div', 'menu-group', word('mine')));
      for (const t of own) box.append(templateRow(t, ready, null, accOnlyNote));
    }
  };
  // A folded-up section: Other templates, or Accessorial Only (which stays closed when Other templates opens)
  const section = (kind, label, list, open) => {
    const toggle = el('button', 'menu-item menu-other-toggle');
    toggle.type = 'button';
    toggle.setAttribute('role', 'menuitem');
    toggle.setAttribute('aria-expanded', String(!!state[open]));
    toggle.dataset.kind = kind;
    toggle.append(el('span', 'mi-name', `${label} (${list.length})`));
    toggle.insertAdjacentHTML('beforeend', '<svg class="chev" viewBox="0 0 20 20" width="14" height="14" aria-hidden="true"><path d="M5 7.5 10 12.5l5-5" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/></svg>');
    const box = el('div', 'menu-other');
    box.id = kind === 'other' ? 'menu-other' : 'menu-acc-only';
    box.hidden = !state[open];
    groups(box, list, kind !== 'acc-only');
    toggle.addEventListener('click', () => {
      state[open] = !state[open];
      toggle.setAttribute('aria-expanded', String(state[open]));
      box.hidden = !state[open];
      if (state[open]) (box.querySelector('.menu-item:not(:disabled)') || box.querySelector('.menu-item') || toggle).scrollIntoView({ block: 'nearest' });
    });
    menu.append(toggle, box);
  };
  // Accessorial Only templates (unless they're pinned) wait in their own section, after the rest
  const accOnly = all.filter((t) => t.accOnly && !isPinned.has(t.id));
  const usual = all.filter((t) => !t.accOnly);
  if (pinned.length) {
    // Pinned templates first, in your order; the rest wait under Other templates
    menu.append(el('div', 'menu-group', word('pinned')));
    pinned.forEach((t, i) => menu.append(templateRow(t, ready, { at: i, of: pinned.length })));
    const rest = usual.filter((t) => !isPinned.has(t.id));
    if (rest.length) section('other', word('otherTemplates'), rest, 'otherOpen');
  } else {
    groups(menu, usual);
  }
  if (accOnly.length) section('acc-only', word('accessorialOnly'), accOnly, 'accOnlyOpen');
  if (all.length) menu.append(el('div', 'menu-sep'));
  menu.append(menuItem(word('blankEmail'), word('blankEmailNote'), () => startEmail(null), !ready));
  if (canMakeOwn()) menu.append(menuItem(word('manageTemplates'), '', openTemplates, false)); // your own; the team's are made in the admin console
  // After pinning, moving or unpinning, focus stays with that template (or, once it's tucked away
  // under Other templates, with the pin now in its place)
  if (focusedId) {
    const row = menu.querySelector(`.menu-row[data-id="${CSS.escape(focusedId)}"]`);
    let target = row && !row.closest('[hidden]') ? row.querySelector(focusedKind ? `[data-pin="${focusedKind}"]` : '.menu-item') : null;
    if (target && target.disabled) target = row.querySelector('.pin-move:not(:disabled)') || row.querySelector('.pin-btn');
    if (!target && focusedAt >= 0) {
      const pins = [...menu.querySelectorAll('.pin-btn')].filter((b) => !b.closest('[hidden]'));
      target = pins[Math.min(focusedAt, pins.length - 1)] || menu.querySelector('.menu-other-toggle');
    }
    if (target) target.focus();
  } else if (focusedKind === 'other' || focusedKind === 'acc-only') {
    const toggle = menu.querySelector(`.menu-other-toggle[data-kind="${focusedKind}"]`);
    if (toggle) toggle.focus();
  }
}

/** Your pinned templates that still exist (and that you can use), in your order. */
function pinnedTemplates() {
  const all = [...teamTemplates(), ...(canMakeOwn() ? state.myTemplates : [])];
  return prefs.pins.map((id) => all.find((t) => t.id === id)).filter(Boolean);
}

/** A template in Email ▾: its name and recipients, and its pin (with up and down arrows once it's pinned). */
function templateRow(t, ready, place, accOnlyNote = true) {
  const row = el('div', 'menu-row');
  row.dataset.id = t.id;
  row.setAttribute('role', 'none');
  const item = menuItem(t.name, templateSub(t, accOnlyNote), () => startEmail(t), !ready);
  row.append(item);
  if (place) {
    const arrow = (svg, step, label) => {
      const button = el('button', 'pin-move');
      button.type = 'button';
      button.innerHTML = svg;
      button.title = label;
      button.dataset.pin = step < 0 ? 'up' : 'down';
      button.setAttribute('aria-label', `${label}: ${t.name}`);
      button.disabled = step < 0 ? place.at === 0 : place.at === place.of - 1;
      button.addEventListener('click', () => movePin(t.id, step));
      return button;
    };
    row.classList.add('pinned');
    row.append(arrow(UP_SVG, -1, 'Move up'), arrow(DOWN_SVG, 1, 'Move down'));
  }
  const pin = el('button', 'pin-btn');
  pin.type = 'button';
  pin.dataset.pin = 'pin';
  pin.innerHTML = PIN_SVG;
  pin.setAttribute('aria-pressed', String(!!place));
  pin.title = word(place ? 'unpin' : 'pin');
  pin.setAttribute('aria-label', `${word(place ? 'unpin' : 'pin')}: ${t.name}`);
  pin.addEventListener('click', () => togglePin(t.id));
  row.append(pin);
  return row;
}

/** Pins a template to the top of Email ▾ (last among the pinned ones), or unpins it. Saved per person. */
function togglePin(id) {
  const on = !prefs.pins.includes(id);
  if (on && !pinnedTemplates().length) state.otherOpen = true; // the first pin: the rest stay in view, to pin more
  savePref('pins', on ? [...prefs.pins, id] : prefs.pins.filter((x) => x !== id));
  const t = [...teamTemplates(), ...state.myTemplates].find((x) => x.id === id);
  log(`Templates: ${on ? 'pinned' : 'unpinned'} "${t ? t.name : id}"`);
  renderEmailMenu();
}

/** Moves a pinned template up (-1) or down (1) among the pinned ones. */
function movePin(id, step) {
  const pins = pinnedTemplates().map((t) => t.id); // the ones you can see, in order
  const at = pins.indexOf(id);
  const to = at + step;
  if (at < 0 || to < 0 || to >= pins.length) return;
  [pins[at], pins[to]] = [pins[to], pins[at]];
  savePref('pins', [...pins, ...prefs.pins.filter((x) => !pins.includes(x))]); // pins you can't use right now keep their place at the end
  renderEmailMenu();
}

function menuItem(title, sub, action, disabled) {
  const button = el('button', 'menu-item');
  button.type = 'button';
  button.setAttribute('role', 'menuitem');
  button.disabled = !!disabled;
  button.append(el('span', 'mi-name', title));
  if (sub) button.append(el('span', 'mi-sub', sub));
  button.addEventListener('click', () => {
    closeEmailMenu(false);
    action();
  });
  return button;
}

function openEmailMenu() {
  state.otherOpen = false;   // pinned templates first; Other templates opens the rest
  state.accOnlyOpen = false; // and Accessorial Only stays closed until it's opened itself
  renderEmailMenu();
  $('email-menu').hidden = false;
  $('btn-email').setAttribute('aria-expanded', 'true');
  const first = $('email-menu').querySelector('.menu-item:not(:disabled)');
  if (first) first.focus();
}

function closeEmailMenu(returnFocus) {
  if ($('email-menu').hidden) return;
  $('email-menu').hidden = true;
  $('btn-email').setAttribute('aria-expanded', 'false');
  if (returnFocus) $('btn-email').focus();
}

function onMenuKeys(event) {
  // Right arrow on a template reaches its pin (and arrows); left goes back
  const inRow = document.activeElement && document.activeElement.closest('.menu-row');
  if (inRow && (event.key === 'ArrowRight' || event.key === 'ArrowLeft')) {
    const parts = [...inRow.querySelectorAll('button:not(:disabled)')];
    const at = parts.indexOf(document.activeElement);
    const next = parts[at + (event.key === 'ArrowRight' ? 1 : -1)];
    if (next) next.focus();
    event.preventDefault();
    return;
  }
  if (event.key !== 'ArrowDown' && event.key !== 'ArrowUp') return;
  event.preventDefault();
  // Alt+Up / Alt+Down on a pinned template moves it
  const row = document.activeElement && document.activeElement.closest('.menu-row.pinned');
  if (event.altKey && row) {
    movePin(row.dataset.id, event.key === 'ArrowUp' ? -1 : 1);
    const again = $('email-menu').querySelector(`.menu-row[data-id="${CSS.escape(row.dataset.id)}"] .menu-item`);
    if (again) again.focus();
    return;
  }
  const items = [...$('email-menu').querySelectorAll('.menu-item:not(:disabled)')].filter((b) => !b.closest('[hidden]'));
  if (!items.length) return;
  const at = items.indexOf(document.activeElement);
  const step = event.key === 'ArrowDown' ? 1 : -1;
  items[(at + step + items.length) % items.length].focus();
}

// ---- the create-email step: load number (every email's subject has it) and accessorials

let emailDraft = null; // { template, byTag } while the step is open; template is null for a blank email

/** Picking a template (or Blank email) from Email ▾: its questions first, if it has any, then the step. */
function startEmail(t) {
  const blocked = rcBlock();
  if (blocked) {
    setStatus(blocked, 'error');
    return;
  }
  if (questionCount(t)) {
    hideNameForm();
    setStatus('');
    askQuestions(t);
    return;
  }
  openLoadForm(t);
}

function openLoadForm(t) {
  emailDraft = { template: t, byTag: new Set() }; // byTag: the accessorials a tagged file brought
  hideNameForm();
  $('save-actions').hidden = true;
  $('load-form').hidden = false;
  setStatus('');
  $('load-number').value = state.loadNumber || guessLoadNumber(state.fileName) || guessLoadNumber(state.topic) || '';
  $('bol-number').value = state.noBol ? '' : state.bolNumber || '';
  $('no-bol').checked = state.noBol;
  syncNoBol();
  syncAtChoices(); // before the remembered picks go back in, so a stop picked earlier can be found
  fillAccessorials(state.accessorials);
  addTaggedAccessorials(); // a file tagged Lumper (or Other) brings its box
  $('acc-error').textContent = '';
  updateLoadHint();
  updateSelectionUi();
  // The first box to fill in: the load number, or once it's there (from the thread's subject, say) and the BOL isn't, the BOL
  const first = !$('load-number').value.trim() || bolReady() ? 'load-number' : 'bol-number';
  $(first).focus();
  $(first).select();
}

function hideLoadForm() {
  closePopup(false);
  if (!$('load-form').hidden) {
    state.bolNumber = $('bol-number').value.trim(); // (kept for this thread, like the accessorials)
    state.noBol = $('no-bol').checked;
    state.accessorials = readAccessorials(); // kept for this thread
    // (but not a box a tag brought and that's still empty: the tag brings it again)
    for (const kind of emailDraft ? emailDraft.byTag : []) if (accBoxEmpty(kind)) state.accessorials[kind].on = false;
  }
  $('load-form').hidden = true;
  if ($('name-form').hidden) $('save-actions').hidden = false;
  emailDraft = null;
}

function updateLoadHint() {
  if (!emailDraft) return;
  const t = emailDraft.template;
  const hint = $('load-hint');
  hint.classList.remove('error');
  for (const id of ['load-number', 'bol-number']) $(id).removeAttribute('aria-invalid');
  const load = $('load-number').value.trim();
  const acc = readAccessorials();
  const separate = separateAccessorials(t, acc);
  const layout = { ...layoutOf(t), partLimit: emailPartLimit() };
  const base = emailFileBase(t, load || '…');
  const stems = accessorialStems(load || '…', acc, base);
  const { names, note } = plannedFiles(base, separate ? { ...layout, noAcc: true } : layout, stems);
  const to = t ? recipientsText(t, load) : '';
  // Lumper (or Other) picked without a file tagged for it, when each has a file of its own: worth a word, in case its receipt was missed
  const tagged = taggedKinds();
  const untagged = layout.splitAcc ? ACC_FILE_KINDS.filter((kind) => acc[kind].on && !tagged.includes(kind)).map((kind) => ` · no file tagged ${word(ACC_WORD[kind])}`).join('') : '';
  hint.textContent = '';
  const podEmail = !separate || accMix().pods; // only accessorial files checked: just the request
  if (podEmail) hint.append(`${t ? t.name : word('blankEmail')}: attaches `, namesFragment(names), `${note}${separate ? '' : untagged}${to ? ` · to ${to}` : ''}`);
  if (separate) {
    // The second email: the PODs and the accessorial files, with the accessorials' details
    const request = plannedFiles(base, layout, stems);
    const requestTo = accessorialRecipients(t, load).to.join(', ');
    const both = !layout.splitAcc && accMix().tagged ? ' (PODs and accessorials)' : ''; // (the same name as the POD email's file)
    if (podEmail) hint.append(el('br'));
    hint.append(`${accessorialSubject(load || '…', acc, $('no-bol').checked ? '' : $('bol-number').value.trim() || '…')}: attaches `, namesFragment(request.names), `${both}${request.note}${untagged}${requestTo ? ` · to ${requestTo}` : ''}`);
  } else if (t && t.accSeparate) {
    hint.append(' · accessorials get their own email');
  }
}

/** Whether the BOL is settled for Create email: typed, or No BOL ticked (0.28.6). */
function bolReady() {
  return $('no-bol').checked || !!$('bol-number').value.trim();
}

/** No BOL ticked: its box is emptied and greyed out; unticked, it's back to type in. */
function syncNoBol() {
  const off = $('no-bol').checked;
  if (off) $('bol-number').value = '';
  $('bol-number').disabled = off;
  $('bol-number').closest('.name-field').classList.toggle('off', off);
}

function onNoBolChange() {
  syncNoBol();
  if (!$('no-bol').checked) $('bol-number').focus();
  syncLoadGo();
}

/** Create email: greyed out while it's busy, nothing's checked, a rate con's flagged, or there's no BOL yet (typed, or No BOL ticked). */
function syncLoadGo(problems = teamRateCon() ? rcProblems() : []) {
  $('load-go').disabled = state.busy || !checkedFiles().length || problems.length > 0 || !bolReady();
}

function onLoadSubmit(event) {
  event.preventDefault();
  if (!emailDraft || state.busy || !checkedFiles().length) return;
  const t = emailDraft.template;
  const load = $('load-number').value.trim();
  const noBol = $('no-bol').checked;
  const bol = noBol ? '' : $('bol-number').value.trim();
  if (!load || (!bol && !noBol)) { // (both go in the subject; Create email waits for the BOL anyway)
    const hint = $('load-hint');
    hint.textContent = !load ? 'Type the load number.' : `Type the BOL number, or tick ${word('noBol')}.`;
    hint.classList.add('error');
    const missing = $(!load ? 'load-number' : 'bol-number');
    missing.setAttribute('aria-invalid', 'true'); // (the hint is its description, so it's read out with the focus)
    missing.focus();
    return;
  }
  // Typed times and dates as they'll be written (dates first: n there also fills its time)
  for (const input of $('load-form').querySelectorAll('.acc-box:not([hidden]) .date-in')) commitDate(input);
  for (const input of $('load-form').querySelectorAll('.acc-box:not([hidden]) .time-in')) commitTime(input);
  const acc = readAccessorials();
  const problem = accessorialProblem(acc, t);
  if (problem) {
    $('acc-error').textContent = problem[1];
    $(problem[0]).focus();
    return;
  }
  const blocked = rcBlock();
  if (blocked) {
    $('acc-error').textContent = blocked;
    return;
  }
  state.loadNumber = load;
  state.bolNumber = bol;
  state.noBol = noBol;
  hideLoadForm();
  createEmail(t, load, acc, bol).catch(fail);
}

/** Tidies a typed amount when you leave the box: 350 -> 350.00 */
function onMoneyChange(event) {
  const value = money(event.target.value);
  if (value) event.target.value = value.slice(1);
}

function onLoadCancel() {
  hideLoadForm();
  setStatus('');
  $('btn-email').focus();
}

// ---- Add an accessorial, and the × that takes one off again

/** Adds an accessorial's box (from Add an accessorial) and goes to its Shipper/Receiver drop-down. */
function addAccessorial(kind) {
  $(`acc-${kind}-box`).hidden = false;
  syncAccessorialBoxes();
  $('acc-error').textContent = '';
  updateLoadHint();
  $(`${kind}-at`).focus();
}

/** Takes an accessorial off this load, emptying its boxes, and goes back to Add an accessorial. */
function removeAccessorial(kind) {
  closePopup(false);
  $(`acc-${kind}-box`).hidden = true;
  if (emailDraft) emailDraft.byTag.delete(kind);
  for (const field of ACC_FIELDS[kind]) {
    const box = accInput(kind, field);
    box.value = '';
    markBad(box, false);
  }
  if (kind === 'det') resetDetention();
  syncAccessorialBoxes();
  $('acc-error').textContent = '';
  updateLoadHint();
  $('acc-add').focus();
}

// ---- Detention's hours: worked out from IN, APPT and OUT, and still the rep's to change (0.28.12)

const DET_FREE_MINUTES = 120; // the free time before detention starts
const DET_STEP_MINUTES = 15;  // customers approve it a quarter hour at a time

/**
 * Hours of detention as text, like "1.5". The free two hours start at the appointment (the first APPT
 * box: a set time, or the start of the FCFS window), or at the arrival when that's later. Only whole
 * quarter hours count. Times are 24-hour "14:30".
 */
function detentionHours(timeIn, appt, out) {
  const mins = (time) => Number(time.slice(0, 2)) * 60 + Number(time.slice(3));
  const arrived = mins(timeIn);
  let at = mins(appt);
  // shortcut: Detention has no dates, so an APPT over 12 hours from IN is read as the day before or after, and OUT before IN as the next day; give it dates like Layover's if waits run past 24 hours
  if (at - arrived > 720) at -= 1440;
  else if (arrived - at > 720) at += 1440;
  const from = Math.max(arrived, at);
  let left = mins(out);
  if (left < arrived) left += 1440;
  return String(Math.max(0, Math.floor((left - from - DET_FREE_MINUTES) / DET_STEP_MINUTES)) * DET_STEP_MINUTES / 60);
}
console.assert(detentionHours('12:30', '13:00', '16:30') === '1.5' // before the window: from its start
  && detentionHours('13:20', '13:00', '16:30') === '1'             // in the window (or late): from the arrival
  && detentionHours('12:30', '13:00', '16:44') === '1.5'           // part quarters don't count
  && detentionHours('22:00', '23:00', '02:15') === '1.25'          // out after midnight
  && detentionHours('12:30', '13:00', '14:00') === '0', 'detentionHours');

/** The Detention times as typed, to tell when one has changed. */
function detentionTimes() {
  return ['det-in', 'det-appt', 'det-out'].map((id) => $(id).value.trim()).join('|');
}

/** A fresh Detention box (just filled or emptied): nothing to work out yet. */
function resetDetention() {
  $('det-hours').dataset.times = detentionTimes();
}

/**
 * Fills Hours requested once IN, the first APPT box and OUT are in, and again whenever one of them
 * changes (so hours typed over it stay until then).
 */
function syncDetention() {
  const hours = $('det-hours');
  const times = detentionTimes();
  if (times === hours.dataset.times) return;
  hours.dataset.times = times;
  const [timeIn, appt, out] = times.split('|').map((time) => parseTime(time));
  if (timeIn && appt && out) hours.value = detentionHours(timeIn, appt, out);
}

/** Add an accessorial's list: the ones not on this load yet, in their usual order. */
function openAccMenu() {
  closePopup(false);
  const menu = $('acc-menu');
  menu.textContent = '';
  for (const kind of ACC_KINDS) {
    if (!$(`acc-${kind}-box`).hidden) continue;
    const item = el('button', 'menu-item');
    item.type = 'button';
    item.setAttribute('role', 'menuitem');
    item.append(el('span', 'mi-name', word(ACC_WORD[kind])));
    item.addEventListener('click', () => {
      closePopup(false);
      addAccessorial(kind);
    });
    menu.append(item);
  }
  if (!menu.children.length) return;
  const button = $('acc-add');
  openPopup(menu, button, (back) => {
    button.setAttribute('aria-expanded', 'false');
    if (back) button.focus();
  });
  button.setAttribute('aria-expanded', 'true');
  menu.querySelector('.menu-item').focus();
}

function onAccMenuKeys(event) {
  const items = [...$('acc-menu').querySelectorAll('.menu-item')];
  const at = items.indexOf(document.activeElement);
  if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
    event.preventDefault();
    items[(at + (event.key === 'ArrowDown' ? 1 : -1) + items.length) % items.length].focus();
  } else if (event.key === 'Home' || event.key === 'End') {
    event.preventDefault();
    items[event.key === 'Home' ? 0 : items.length - 1].focus();
  } else if (event.key === 'Escape') {
    event.preventDefault();
    event.stopPropagation();
    closePopup(true);
  } else if (event.key === 'Tab') {
    closePopup(true); // back on Add an accessorial, so Tab carries on from there
  }
}

// ---- pop-ups (Add an accessorial's list, the times, the calendar): one at a time, fixed to the window
// so the Create email step's scrolling can't clip them

let popup = null; // { node, anchor, onClose } while one is open

function openPopup(node, anchor, onClose) {
  closePopup(false);
  popup = { node, anchor, onClose };
  node.hidden = false;
  placePopup();
}

/** Under its box, or over it when there's no room below; always inside the panel. */
function placePopup() {
  if (!popup) return;
  const zoom = pageZoom(); // (where things are on the page is in zoomed pixels, with the text size; the pop-up's own style isn't)
  const { node, anchor } = popup;
  const box = anchor.getBoundingClientRect();
  node.style.minWidth = `${Math.round(box.width / zoom)}px`;
  const { width: w, height: h } = node.getBoundingClientRect();
  const width = window.innerWidth;
  const height = window.innerHeight;
  let top = box.bottom + 4;
  if (top + h > height - 6) top = box.top - 4 - h >= 6 ? box.top - 4 - h : Math.max(6, height - 6 - h);
  const left = Math.max(6, Math.min(box.left, width - 6 - w));
  node.style.top = `${Math.round(top / zoom)}px`;
  node.style.left = `${Math.round(left / zoom)}px`;
}

/** Closes the open pop-up; back: focus goes back to what opened it. */
function closePopup(back) {
  if (!popup) return;
  const { node, onClose } = popup;
  popup = null;
  node.hidden = true;
  if (onClose) onClose(back);
}

/** Inside the pop-up or the box it belongs to (its button, or the time box's input). */
function inPopupArea(target) {
  return !!popup && !!target && (popup.node.contains(target) || popup.anchor.contains(target));
}

function wirePopups() {
  document.addEventListener('pointerdown', (event) => {
    if (popup && !inPopupArea(event.target)) closePopup(false);
  }, true);
  document.addEventListener('focusin', (event) => {
    if (popup && !inPopupArea(event.target)) closePopup(false);
  });
  // The step scrolls under it: the pop-up follows its box, and closes once the box scrolls out of sight
  $('load-form').addEventListener('scroll', () => {
    if (!popup) return;
    const form = $('load-form').getBoundingClientRect();
    const box = popup.anchor.getBoundingClientRect();
    if (box.bottom < form.top || box.top > form.bottom) closePopup(false);
    else placePopup();
  });
  window.addEventListener('resize', () => closePopup(false));
  $('acc-add').addEventListener('click', () => (popup && popup.node === $('acc-menu') ? closePopup(true) : openAccMenu()));
  $('acc-add').addEventListener('keydown', (event) => {
    if (event.key !== 'ArrowDown' && event.key !== 'ArrowUp') return;
    event.preventDefault();
    openAccMenu();
  });
  $('acc-menu').addEventListener('keydown', onAccMenuKeys);
  for (const button of document.querySelectorAll('.acc-remove')) button.addEventListener('click', () => removeAccessorial(button.dataset.remove));
  for (const input of document.querySelectorAll('#load-form .time-in')) wireTimeBox(input);
  for (const input of document.querySelectorAll('#load-form .date-in')) wireDateBox(input);
  wireCalendar();
}

/** Marks a box (and its time or date box's frame) as not right, or right again. */
function markBad(input, bad) {
  if (bad) input.setAttribute('aria-invalid', 'true');
  else input.removeAttribute('aria-invalid');
  const frame = input.closest('.tbox, .dbox');
  if (frame) frame.classList.toggle('bad', bad);
}

/** Accessorial boxes' names for screen readers, from WORDS: "Layover IN date" */
function nameAccessorialBoxes() {
  for (const kind of ACC_KINDS) {
    for (const field of ACC_FIELDS[kind]) {
      if (!ACC_TIME_FIELDS.has(field) && !ACC_DATE_FIELDS.has(field)) continue;
      const label = kind === 'lay' ? accFieldName(field) : word(field === 'in' ? 'timeIn' : field === 'out' ? 'timeOut' : 'appointment');
      accInput(kind, field).setAttribute('aria-label', `${word(ACC_WORD[kind])} ${label}${field === 'apptEnd' ? ' window end' : ''}`);
    }
  }
}

// ---- times: 24-hour, from a list every 15 minutes or typed (830, 0830, 8:30a, 2:37 pm, 1430; n is now)

const TIME_STEP = 15; // minutes between the times in the list

function pad2(n) {
  return String(n).padStart(2, '0');
}

function hhmm(hours, minutes) {
  return `${pad2(hours)}:${pad2(minutes)}`;
}

/** A typed time as 24-hour "14:30", '' when it's blank, or null when it isn't a time. */
function parseTime(text, now = new Date()) {
  const s = String(text || '').trim().toLowerCase().replace(/\s+/g, ' ');
  if (!s) return '';
  if (s === 'n' || s === 'now') return hhmm(now.getHours(), now.getMinutes());
  if (s === 'noon') return '12:00';
  if (s === 'midnight') return '00:00';
  const m = /^(\d{1,2})(?:\s*[:.h]?\s*(\d{2}))?(?::\d{2})?\s*(?:([ap])\.?\s*(?:m\.?)?)?$/.exec(s);
  if (!m) return null;
  let hours = Number(m[1]);
  const minutes = m[2] === undefined ? 0 : Number(m[2]);
  if (minutes > 59) return null;
  if (m[3]) { // 12-hour, with a or p (or am, pm, a.m.)
    if (hours > 12) return null;
    if (m[3] === 'p' && hours > 0 && hours < 12) hours += 12;
    if (m[3] === 'a' && hours === 12) hours = 0;
  } else if (hours > 23) return null;
  return hhmm(hours, minutes);
}

/** The list's time nearest to "14:37" (as its place in the list). */
function nearestSlot(time) {
  const [h, m] = time.split(':').map(Number);
  const slots = (24 * 60) / TIME_STEP;
  return Math.round((h * 60 + m) / TIME_STEP) % slots;
}

let timeBox = null; // { input, nav } while a time list is open; nav: moved with the arrows (Enter then picks it)

function wireTimeBox(input) {
  const frame = input.closest('.tbox');
  const button = el('button', 'tbox-btn');
  button.type = 'button';
  button.tabIndex = -1; // (the down arrow in the box opens the list too)
  button.setAttribute('aria-label', 'Times');
  button.innerHTML = '<svg viewBox="0 0 20 20" width="14" height="14" aria-hidden="true"><path d="M5 7.5 10 12.5l5-5" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/></svg>';
  frame.append(button);
  input.setAttribute('role', 'combobox');
  input.setAttribute('aria-autocomplete', 'none');
  input.setAttribute('aria-expanded', 'false');
  input.setAttribute('aria-controls', 'time-list');
  button.addEventListener('mousedown', (event) => event.preventDefault()); // the box keeps the focus
  button.addEventListener('click', () => {
    if (timeBox && timeBox.input === input) closePopup(false);
    else openTimeList(input);
    input.focus();
  });
  input.addEventListener('keydown', (event) => onTimeKeys(event, input));
  input.addEventListener('input', () => {
    markBad(input, false);
    if (!timeBox || timeBox.input !== input) return;
    timeBox.nav = false; // typing: Enter keeps what's typed
    const typed = parseTime(input.value);
    if (typed) highlightTime(nearestSlot(typed), true);
  });
  input.addEventListener('change', () => commitTime(input));
}

/** Tidies a typed time into 14:30 (n becomes the time now); marks it when it isn't a time. */
function commitTime(input) {
  const time = parseTime(input.value);
  if (time === null) {
    markBad(input, true);
    return;
  }
  input.value = time;
  markBad(input, false);
  if (input.id.startsWith('det-')) syncDetention();
}

function buildTimeList() {
  const list = $('time-list');
  if (list.children.length) return list;
  const slots = (24 * 60) / TIME_STEP;
  for (let i = 0; i < slots; i++) {
    const item = el('li', '', hhmm(Math.floor((i * TIME_STEP) / 60), (i * TIME_STEP) % 60));
    item.id = `time-${i}`;
    item.setAttribute('role', 'option');
    item.setAttribute('aria-selected', 'false');
    list.append(item);
  }
  list.addEventListener('mousedown', (event) => event.preventDefault()); // the time box keeps the focus
  list.addEventListener('click', (event) => {
    const item = event.target.closest('li');
    if (item && timeBox) pickTime(timeBox.input, item.textContent);
  });
  list.addEventListener('mousemove', (event) => {
    const item = event.target.closest('li');
    if (item && timeBox) highlightTime(Number(item.id.slice(5)), false);
  });
  return list;
}

/** Opens the list under a time box, at the time typed in it (or the time now), so it's a click away. */
function openTimeList(input) {
  closePopup(false); // (first, so another box's list closing can't undo this one)
  const list = buildTimeList();
  const typed = parseTime(input.value);
  for (const item of list.children) item.setAttribute('aria-selected', String(!!typed && item.textContent === typed));
  timeBox = { input, nav: false };
  openPopup(list, input.closest('.tbox'), () => {
    input.setAttribute('aria-expanded', 'false');
    input.removeAttribute('aria-activedescendant');
    for (const item of list.querySelectorAll('.active')) item.classList.remove('active');
    timeBox = null;
  });
  input.setAttribute('aria-expanded', 'true');
  const now = new Date();
  highlightTime(nearestSlot(typed || hhmm(now.getHours(), now.getMinutes())), true);
}

/** Highlights a time in the open list (scroll: bring it to the middle). */
function highlightTime(i, scroll) {
  const list = $('time-list');
  const item = list.children[i];
  if (!item || !timeBox) return;
  for (const other of list.querySelectorAll('.active')) if (other !== item) other.classList.remove('active');
  item.classList.add('active');
  timeBox.input.setAttribute('aria-activedescendant', item.id);
  if (scroll) list.scrollTop = item.offsetTop - list.clientHeight / 2 + item.offsetHeight / 2;
  else if (item.offsetTop < list.scrollTop) list.scrollTop = item.offsetTop;
  else if (item.offsetTop + item.offsetHeight > list.scrollTop + list.clientHeight) list.scrollTop = item.offsetTop + item.offsetHeight - list.clientHeight;
}

function pickTime(input, time) {
  input.value = time;
  markBad(input, false);
  $('acc-error').textContent = '';
  closePopup(false);
  input.focus();
  updateLoadHint();
  if (input.id.startsWith('det-')) syncDetention();
}

function onTimeKeys(event, input) {
  const open = !!timeBox && timeBox.input === input;
  const list = $('time-list');
  const active = open ? list.querySelector('.active') : null;
  const at = active ? Number(active.id.slice(5)) : -1;
  if (event.key === 'ArrowDown' || event.key === 'ArrowUp' || ((event.key === 'PageDown' || event.key === 'PageUp') && open)) {
    event.preventDefault();
    if (!open) {
      openTimeList(input);
      const active = list.querySelector('.active');
      timeBox.nav = !input.value.trim() || (!!active && active.textContent === parseTime(input.value)); // Enter then picks it
      return;
    }
    const step = { ArrowDown: 1, ArrowUp: -1, PageDown: 4, PageUp: -4 }[event.key]; // a page is an hour
    timeBox.nav = true;
    highlightTime(Math.max(0, Math.min(list.children.length - 1, at + step)), false);
  } else if (event.key === 'Enter' && open) {
    event.preventDefault(); // (not Create email)
    if (timeBox.nav && active) pickTime(input, active.textContent);
    else {
      closePopup(false);
      commitTime(input);
    }
  } else if (event.key === 'Escape' && open) {
    event.preventDefault();
    event.stopPropagation(); // just the list, not the whole step
    closePopup(false);
  } else if (event.key === 'Tab' && open) {
    if (timeBox.nav && active) input.value = active.textContent;
    closePopup(false);
    commitTime(input);
  }
}

// ---- dates: a calendar, or typed in most ways (10/19, 10-19-2026, 2026-10-19, Oct 19, 19 October),
// shown as MM/DD/YY. No year is this year; t or today is today; n is today, and the time now in its time box

const MONTH_NAMES = ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'];

function mdy(date) {
  return `${pad2(date.getMonth() + 1)}/${pad2(date.getDate())}/${pad2(date.getFullYear() % 100)}`;
}

function daysInMonth(year, month) {
  return new Date(year, month, 0).getDate(); // month 1-12
}

/** "oct", "october", "sept" -> 10, 10, 9; null for anything else. */
function monthNumber(text) {
  if (text.length < 3) return null;
  const at = MONTH_NAMES.findIndex((name) => name.startsWith(text));
  return at < 0 ? null : at + 1;
}

/** A typed date as "10/19/26", '' when it's blank, or null when it isn't a date. */
function parseDate(text, now = new Date()) {
  let s = String(text || '').trim().toLowerCase();
  if (!s) return '';
  if (['t', 'today', 'n', 'now'].includes(s)) return mdy(now);
  s = s.replace(/^(?:sun|mon|tue|wed|thu|fri|sat)[a-z]*\.?,?\s*/, '')  // "Mon, Oct 19"
    .replace(/(\d)(?:st|nd|rd|th)\b/g, '$1')                            // "19th"
    .replace(/\bof\b/g, ' ')                                            // "19th of October"
    .replace(/,/g, ' ').replace(/\s+/g, ' ').trim();
  let year = null;
  let month = null;
  let day = null;
  let m;
  if ((m = /^(\d{4})[-/. ](\d{1,2})[-/. ](\d{1,2})$/.exec(s))) [year, month, day] = [m[1], m[2], m[3]].map(Number);
  else if ((m = /^(\d{1,2})[-/. ](\d{1,2})(?:[-/. ](\d{2}|\d{4}))?$/.exec(s))) [month, day, year] = [Number(m[1]), Number(m[2]), m[3] ? Number(m[3]) : null];
  else if (/^\d{4}$|^\d{6}$/.test(s)) [month, day, year] = [Number(s.slice(0, 2)), Number(s.slice(2, 4)), s.length === 6 ? Number(s.slice(4)) : null];
  else if (/^\d{8}$/.test(s)) {
    const [mo, d, y] = [Number(s.slice(0, 2)), Number(s.slice(2, 4)), Number(s.slice(4))]; // MMDDYYYY, else YYYYMMDD
    [month, day, year] = mo >= 1 && mo <= 12 && d >= 1 && d <= daysInMonth(y, mo) ? [mo, d, y] : [Number(s.slice(4, 6)), Number(s.slice(6)), Number(s.slice(0, 4))];
  } else if ((m = /^([a-z]+)\.? ?(\d{1,2})(?: (\d{2}|\d{4}))?$/.exec(s))) [month, day, year] = [monthNumber(m[1]), Number(m[2]), m[3] ? Number(m[3]) : null];
  else if ((m = /^(\d{1,2})[ -]?([a-z]+)\.?(?:[ -](\d{2}|\d{4}))?$/.exec(s))) [month, day, year] = [monthNumber(m[2]), Number(m[1]), m[3] ? Number(m[3]) : null];
  else return null;
  if (year === null) year = now.getFullYear();
  else if (year < 100) year += 2000;
  if (!month || month < 1 || month > 12 || !day || day < 1 || day > daysInMonth(year, month)) return null;
  return mdy(new Date(year, month - 1, day));
}

/** "10/19/26" -> that day (a Date); null for anything else. */
function dateOf(text) {
  const m = /^(\d{2})\/(\d{2})\/(\d{2})$/.exec(String(text || ''));
  return m ? new Date(2000 + Number(m[3]), Number(m[1]) - 1, Number(m[2])) : null;
}

function wireDateBox(input) {
  const frame = input.closest('.dbox');
  const button = el('button', 'dbox-btn');
  button.type = 'button';
  button.setAttribute('aria-label', `Calendar: ${input.getAttribute('aria-label') || 'date'}`);
  button.setAttribute('aria-haspopup', 'dialog');
  button.setAttribute('aria-expanded', 'false');
  button.innerHTML = '<svg viewBox="0 0 20 20" width="15" height="15" aria-hidden="true"><rect x="3" y="4.5" width="14" height="12.5" rx="1.6" fill="none" stroke="currentColor" stroke-width="1.4"/><path d="M3 8.5h14M7 2.8v3.2M13 2.8v3.2" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round"/></svg>';
  frame.append(button);
  button.addEventListener('click', () => {
    if (calBox && calBox.input === input) closePopup(true);
    else openCalendar(input);
  });
  input.addEventListener('keydown', (event) => {
    if (event.key === 'ArrowDown' && event.altKey) {
      event.preventDefault();
      openCalendar(input);
    }
  });
  input.addEventListener('input', () => markBad(input, false));
  input.addEventListener('change', () => commitDate(input));
}

/** Tidies a typed date into 10/19/26; n also puts the time now in its time box. Marks it when it isn't a date. */
function commitDate(input) {
  const raw = input.value.trim().toLowerCase();
  const date = parseDate(raw);
  if (date === null) {
    markBad(input, true);
    return;
  }
  input.value = date;
  markBad(input, false);
  const time = input.dataset.time && $(input.dataset.time);
  if (time && (raw === 'n' || raw === 'now')) {
    const now = new Date();
    time.value = hhmm(now.getHours(), now.getMinutes());
    markBad(time, false);
  }
}

// ---- the calendar

let calBox = null; // { input, month, focus, picked } while it's open: month is the 1st of the month shown

function sameDay(a, b) {
  return !!a && !!b && a.getFullYear() === b.getFullYear() && a.getMonth() === b.getMonth() && a.getDate() === b.getDate();
}

function startOfToday() {
  const now = new Date();
  return new Date(now.getFullYear(), now.getMonth(), now.getDate());
}

/** Opens the calendar on the box's date (or today), with that day ready for the arrow keys. */
function openCalendar(input) {
  closePopup(false); // (first, so another box's calendar closing can't undo this one)
  const picked = dateOf(parseDate(input.value) || '');
  const focus = picked || startOfToday();
  const button = input.closest('.dbox').querySelector('.dbox-btn');
  calBox = { input, month: new Date(focus.getFullYear(), focus.getMonth(), 1), focus, picked };
  renderCalendar();
  openPopup($('cal'), input.closest('.dbox'), (back) => {
    calBox = null;
    button.setAttribute('aria-expanded', 'false');
    if (back) input.focus();
  });
  button.setAttribute('aria-expanded', 'true');
  focusCalDay();
}

function renderCalendar() {
  const { month, focus, picked } = calBox;
  const today = startOfToday();
  $('cal-title').textContent = month.toLocaleDateString('en-US', { month: 'long', year: 'numeric' });
  const grid = $('cal-grid');
  grid.textContent = '';
  const head = el('tr');
  for (const name of ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday']) {
    const cell = el('th', 'cal-dow', name.slice(0, 2));
    cell.scope = 'col';
    cell.abbr = name;
    head.append(cell);
  }
  const thead = el('thead');
  thead.append(head);
  const body = el('tbody');
  const first = new Date(month.getFullYear(), month.getMonth(), 1 - month.getDay()); // the Sunday on or before the 1st
  for (let week = 0; week < 6; week++) {
    const row = el('tr');
    for (let i = 0; i < 7; i++) {
      const day = new Date(first.getFullYear(), first.getMonth(), first.getDate() + week * 7 + i);
      const cell = el('td');
      const button = el('button', 'cal-day', String(day.getDate()));
      button.type = 'button';
      button.tabIndex = sameDay(day, focus) ? 0 : -1;
      button.dataset.day = String(day.getTime());
      button.setAttribute('aria-label', day.toLocaleDateString('en-US', { weekday: 'long', month: 'long', day: 'numeric', year: 'numeric' }));
      if (day.getMonth() !== month.getMonth()) button.classList.add('out');
      if (sameDay(day, today)) {
        button.classList.add('today');
        button.setAttribute('aria-current', 'date');
      }
      if (sameDay(day, picked)) {
        button.classList.add('picked');
        cell.setAttribute('aria-selected', 'true');
      }
      cell.append(button);
      row.append(cell);
    }
    body.append(row);
  }
  grid.append(thead, body);
}

function focusCalDay() {
  const button = $('cal-grid').querySelector('.cal-day[tabindex="0"]');
  if (button) button.focus();
}

/** Moves the calendar's focus to a day, turning the month when it's in another one. */
function moveCalFocus(day) {
  calBox.focus = day;
  if (day.getMonth() !== calBox.month.getMonth() || day.getFullYear() !== calBox.month.getFullYear()) {
    calBox.month = new Date(day.getFullYear(), day.getMonth(), 1);
  }
  renderCalendar();
  focusCalDay();
}

/** Turns the month (prev and next), keeping the same day where it can. */
function turnCalMonth(step) {
  const { month, focus } = calBox;
  const next = new Date(month.getFullYear(), month.getMonth() + step, 1);
  calBox.month = next;
  calBox.focus = new Date(next.getFullYear(), next.getMonth(), Math.min(focus.getDate(), daysInMonth(next.getFullYear(), next.getMonth() + 1)));
  renderCalendar();
}

function pickDate(day) {
  const { input } = calBox;
  input.value = mdy(day);
  markBad(input, false);
  $('acc-error').textContent = '';
  closePopup(true);
  updateLoadHint();
}

function wireCalendar() {
  $('cal-prev').addEventListener('click', () => turnCalMonth(-1));
  $('cal-next').addEventListener('click', () => turnCalMonth(1));
  $('cal-today').addEventListener('click', () => pickDate(startOfToday()));
  $('cal-grid').addEventListener('click', (event) => {
    const button = event.target.closest('.cal-day');
    if (button && calBox) pickDate(new Date(Number(button.dataset.day)));
  });
  $('cal').addEventListener('keydown', (event) => {
    if (!calBox) return;
    if (event.key === 'Escape') {
      event.preventDefault();
      event.stopPropagation(); // just the calendar, not the whole step
      closePopup(true);
      return;
    }
    if (event.key === 'Tab') { // Tab goes round the calendar's buttons: prev, next, the day, Today
      const stops = [$('cal-prev'), $('cal-next'), $('cal-grid').querySelector('.cal-day[tabindex="0"]'), $('cal-today')].filter(Boolean);
      const at = stops.indexOf(document.activeElement);
      event.preventDefault();
      stops[(at + (event.shiftKey ? -1 : 1) + stops.length) % stops.length].focus();
      return;
    }
    if (!event.target.closest('.cal-day')) return;
    const { focus } = calBox;
    const shift = (days) => new Date(focus.getFullYear(), focus.getMonth(), focus.getDate() + days);
    const months = (n) => {
      const target = new Date(focus.getFullYear(), focus.getMonth() + n, 1);
      return new Date(target.getFullYear(), target.getMonth(), Math.min(focus.getDate(), daysInMonth(target.getFullYear(), target.getMonth() + 1)));
    };
    const moves = {
      ArrowLeft: () => shift(-1),
      ArrowRight: () => shift(1),
      ArrowUp: () => shift(-7),
      ArrowDown: () => shift(7),
      Home: () => shift(-focus.getDay()),
      End: () => shift(6 - focus.getDay()),
      PageUp: () => months(event.shiftKey ? -12 : -1),
      PageDown: () => months(event.shiftKey ? 12 : 1),
    };
    if (!moves[event.key]) return;
    event.preventDefault();
    moveCalFocus(moves[event.key]());
  });
}

// ---- a template's questions: a pop-up before the create-email step

let quiz = null; // { template, at, path: [{ at, answer }], stopped } while the pop-up is open

function questionCount(t) {
  return t && t.questions ? t.questions.items.length : 0;
}

/** Fills in {company}: the template's name. (Templates had a Customer name for this until 0.18; it's no longer used.) */
function withCompany(text, t) {
  const company = String((t && t.name) || '').trim();
  return String(text || '').replace(/\{company\}/gi, company);
}

function askQuestions(t) {
  quiz = { template: t, at: 0, path: [], stopped: null };
  $('quiz').hidden = false;
  renderQuiz();
}

function renderQuiz() {
  const t = quiz.template;
  const items = t.questions.items;
  const intro = withCompany(t.questions.intro, t).trim();
  $('quiz-intro').hidden = !intro;
  $('quiz-intro-text').textContent = intro;
  const body = $('quiz-body');
  body.textContent = '';
  if (quiz.path.length) { // the answers so far, so going back makes sense
    const trail = el('ul', 'quiz-trail');
    for (const step of quiz.path) {
      const q = items[step.at];
      const line = el('li');
      line.append(el('span', '', withCompany(q.text, t)), ' ', el('b', '', q.answers[step.answer].label));
      trail.append(line);
    }
    body.append(trail);
  }
  if (quiz.stopped !== null) {
    const box = el('div', 'quiz-stop');
    box.setAttribute('role', 'alert');
    box.innerHTML = STOP_SVG;
    box.append(el('p', '', withCompany(quiz.stopped, t).trim() || "You can't continue with this answer."));
    const row = el('div', 'btn-row');
    const change = el('button', 'btn', 'Change my answer');
    change.type = 'button';
    change.addEventListener('click', quizBack);
    const close = el('button', 'btn primary', 'Close');
    close.type = 'button';
    close.id = 'quiz-close';
    close.addEventListener('click', cancelQuiz);
    row.append(change, close);
    body.append(box, row);
    $('quiz-foot').hidden = true;
    close.focus();
    return;
  }
  const q = items[quiz.at];
  body.append(el('p', 'quiz-q', withCompany(q.text, t)));
  const answers = el('div', 'quiz-answers');
  q.answers.forEach((a, j) => {
    const button = el('button', 'btn quiz-ans', a.label);
    button.type = 'button';
    button.addEventListener('click', () => answerQuiz(j));
    answers.append(button);
  });
  body.append(answers);
  $('quiz-foot').hidden = false;
  $('quiz-back').hidden = !quiz.path.length;
  const first = answers.querySelector('button');
  if (first) first.focus();
}

/** What an answer does: on to the next question, ahead to a later one, on to the email, or stop. */
function answerQuiz(j) {
  if (!quiz) return;
  const t = quiz.template;
  const items = t.questions.items;
  const a = items[quiz.at].answers[j];
  quiz.path.push({ at: quiz.at, answer: j });
  if (a.go === 'stop') {
    quiz.stopped = a.message || '';
    log(`Questions for "${t.name}": ${quizTrail()} -> stopped`);
    renderQuiz();
    return;
  }
  let next = -1;
  if (a.go === 'next') next = quiz.at + 1;
  else if (a.go !== 'continue') next = items.findIndex((q) => q.id === a.go);
  if (next > quiz.at && next < items.length) {
    quiz.at = next;
    renderQuiz();
    return;
  }
  log(`Questions for "${t.name}": ${quizTrail()} -> continue`);
  closeQuiz();
  openLoadForm(t);
}

function quizTrail() {
  const items = quiz.template.questions.items;
  return quiz.path.map((step) => `${items[step.at].text} ${items[step.at].answers[step.answer].label}`).join(' · ');
}

function quizBack() {
  if (!quiz || !quiz.path.length) return;
  quiz.at = quiz.path.pop().at;
  quiz.stopped = null;
  renderQuiz();
}

function closeQuiz() {
  $('quiz').hidden = true;
  $('quiz-body').textContent = '';
  quiz = null;
}

/** Cancel (or Close after a stop): no email. A stop's message stays in the status line as a reminder. */
function cancelQuiz() {
  if (!quiz) return;
  const { template, stopped } = quiz;
  closeQuiz();
  if (stopped !== null) {
    setStatus(`Stopped: ${withCompany(stopped, template).trim() || "this load's answers don't allow an email yet"}`, 'error');
  } else {
    log(`Questions for "${template.name}": cancelled`);
    setStatus('');
  }
  $('btn-email').focus();
}

/** Keeps Tab inside the pop-up while it's open. */
function onQuizKeys(event) {
  if (event.key !== 'Tab') return;
  const buttons = [...$('quiz').querySelectorAll('button')].filter((b) => !b.disabled && b.offsetParent !== null);
  if (!buttons.length) return;
  const first = buttons[0];
  const last = buttons[buttons.length - 1];
  if (event.shiftKey && document.activeElement === first) {
    event.preventDefault();
    last.focus();
  } else if (!event.shiftKey && document.activeElement === last) {
    event.preventDefault();
    first.focus();
  }
}

// ---- creating the email

/**
 * Builds the PDF (one per stop with Multi-stop on, otherwise one, split into -1, -2… over 10 MB),
 * then opens the new email. With the team's Azure function set up, the files are uploaded so
 * Outlook attaches them itself; otherwise (or if the upload fails) they wait for the new email's
 * Attach PDF button.
 */
async function createEmail(template, load, acc, bol = '') {
  const base = emailFileBase(template, load);
  const layout = layoutOf(template);
  const stems = accessorialStems(load, acc, base);
  const separate = separateAccessorials(template, acc);
  const mix = accMix();
  const partLimit = emailPartLimit();

  // The emails to open, each with its files: the usual one, or with the accessorials in a separate
  // email, the PODs in one and the request (with the PODs and the accessorial files) in the other.
  // shrink: 0 as they came; 1 or 2 with the scanned pages and photos smaller, to fit the email size limit
  // (whole: each PDF in one piece, only to see how big the emails would be).
  const assemble = async (shrink, whole) => {
    const result = await makeFiles(base, { ...layout, shrink, partLimit, whole }, stems);
    if (!result) return null;
    const list = [];
    if (!separate) {
      list.push({ form: emailFields(template, load, acc, true, bol), files: result.files });
    } else {
      let podFiles = result.files.filter((f) => !f.acc);
      if (mix.tagged && mix.pods && !layout.splitAcc) {
        // The tagged files are in with the PODs (no file of their own): the POD email gets a file made without them
        const pods = await makeFiles(base, { ...layout, noAcc: true, shrink, partLimit, whole }, stems);
        if (!pods) return null;
        podFiles = pods.files;
      }
      // Only accessorial files checked (a lumper request on its own): just the request, no empty POD email
      if (mix.pods) list.push({ form: emailFields(template, load, acc, false, bol), files: podFiles });
      list.push({ form: accessorialFields(template, load, acc, bol), files: result.files });
    }
    return { result, emails: list, shrink };
  };
  const built = await withBusy(() => fitEmails(assemble));
  if (!built) return;
  const { result, emails } = built;
  const parted = emails.some((e) => e.part); // over the size limit even with the scans smaller: in several emails
  const namesOf = (files) => files.map((f) => f.name).join(', ');
  // The request's file has the same name as the POD email's when the accessorial files go in it, so say so
  const both = separate && !layout.splitAcc && mix.tagged ? ' (PODs and accessorials)' : '';
  const toOf = (form) => (form.toRecipients || []).join(', ');
  const allFiles = [...new Set(emails.flatMap((e) => e.files))];

  let links = null; // file -> { type, name, url } once uploaded
  let azureProblem = '';
  const azure = teamAzure();
  if (azure && allFiles.length) {
    links = await withBusy(async () => {
      try {
        const list = new Map();
        for (let i = 0; i < allFiles.length; i++) {
          const file = allFiles[i];
          setStatus(`Uploading ${allFiles.length > 1 ? `${i + 1} of ${allFiles.length}: ` : ''}${file.name}…`);
          list.set(file, { type: 'file', name: file.name, url: await uploadToAzure(azure, file.bytes, file.name) });
        }
        log(`Azure: uploaded ${namesOf(allFiles)}`);
        return list;
      } catch (error) {
        azureProblem = error.userMessage || error.message;
        log(`Azure: upload failed (${azureProblem})`);
        return null;
      }
    });
  }

  // For Attach PDF in each new email (it finds its files by the subject)
  const stored = emails.map((e) => ({ subject: e.form.subject || '', files: e.files.map((f) => ({ name: f.name, bytes: f.bytes, pages: f.pages })) }));
  try {
    await idbSet(PENDING_KEY, { emails: stored, files: stored[0].files, subject: stored[0].subject, created: Date.now(), viaLink: !!links });
  } catch (error) {
    log(`New email: couldn't store the PDF (${error.name}: ${error.message})`);
    if (!links) {
      setStatus("Couldn't hand the PDF over to a new email here.", 'error');
      return;
    }
  }
  if (links) for (const e of emails) if (e.files.length) e.form.attachments = e.files.map((f) => links.get(f));
  // The sent with restack line (a team setting), under each email's message
  if (sentWithOn()) for (const e of emails) e.plain = addSentWith(e.form);

  let secondProblem = '';
  for (let i = 0; i < emails.length; i++) {
    if (i) await new Promise((resolve) => setTimeout(resolve, 800)); // a moment between them, so Outlook opens each one
    try {
      await openEmail(emails[i]);
    } catch (error) {
      log(`New email: couldn't open ${i ? (emails[i].part ? `"${emails[i].form.subject}"` : 'the accessorial email') : 'one'} (${error.message})`);
      if (!i) {
        setStatus(`Couldn't open a new email: ${error.message}`, 'error');
        return;
      }
      emails[i].failed = true;
      secondProblem = secondProblem || error.message;
    }
  }

  // An email for the same load and template counts once a day, however many times it's created
  if (teamUsage() && !firstEmailToday(load, template)) {
    log("Usage counts: this load's email with this template was counted already today, so this one isn't");
  } else countUsage('email', {
    ...usageFigures(allFiles),
    template: template ? template.name : '',
    templateId: template ? template.id : '',
    emails: emails.filter((e) => !e.failed).length,
    accessorials: accessorialTypes(acc).join('/'),
    separate,
    azure: !!links,
  });
  const summary = accessorialSummary(acc);
  const noLumper = acc && !acc.lum.on && template && template.noLumper ? `No ${word('lumper')}` : '';
  for (const e of emails) {
    if (e.failed) continue;
    log(`New email: opened "${e.form.subject}" (${template ? `template "${template.name}"` : 'blank'}; ${namesOf(e.files) || 'no files'}${toOf(e.form) ? `; to ${toOf(e.form)}` : ''}${links ? '; attached through Azure' : ''}${e.plain ? '; sent with restack line' : ''}; ${mbText(emailBytes(e.files))})`);
  }
  if (summary || noLumper) log(`New email: ${[summary, noLumper].filter(Boolean).join(', ')}${separate ? ' (accessorials in their own email)' : ''}`);
  // The email size limit: what was done to stay under it
  const limitMb = emailLimitMb();
  let sizeNote = '';
  if (parted) sizeNote = ` Even with the scanned pages and photos smaller, it was over the ${limitMb} MB email size limit, so it's in ${emails.length} emails.`;
  else if (built.shrink) sizeNote = ` To keep ${emails.length > 1 ? 'each email' : 'the email'} under ${limitMb} MB, the scanned pages and photos are smaller (${emails.length > 1 ? 'the bigger one' : 'it'} would have been ${Math.round(built.before / MB)} MB).`;
  const still = emails.filter((e) => !fitsInEmail(e.files));
  if (still.length) sizeNote += ` The email with ${still.map((e) => namesOf(e.files)).join(' and the one with ')} is still over ${limitMb} MB, so it may not go through.`;
  const tail = `${sizeNote}${oversizeNote(allFiles, result.partLimit)}${leftOutText(result)}`;
  const why = azureProblem ? ` (Couldn't attach automatically: ${azureProblem}.)` : '';
  const tone = azureProblem || secondProblem ? 'error' : 'ok';
  const describe = (e) => `${e.form.subject}${toOf(e.form) ? ` to ${toOf(e.form)}` : ''}`;

  if (parted) {
    // Several emails (over the size limit): each with its files
    const opened = emails.filter((e) => !e.failed);
    const missed = emails.filter((e) => e.failed);
    let text = links
      ? `Opened ${plural(opened.length, 'email')}: ${opened.map((e) => `${describe(e)} with ${namesOf(e.files)} attached`).join('; ')}.`
      : `Opened ${plural(opened.length, 'email')}: ${opened.map(describe).join('; ')}. Click ${word('attachPdf')} on each one's ribbon: ${opened.map((e) => `${e.form.subject} gets ${namesOf(e.files)}`).join('; ')}.${why}`;
    if (missed.length) text += ` Couldn't open ${missed.map((e) => e.form.subject).join(', ')}: ${secondProblem}.`;
    const extras = separate ? summary : [summary, noLumper].filter(Boolean).join(', ');
    setStatus(`${text}${extras ? ` In the ${separate ? 'request' : 'message'}: ${extras}.` : ''}${tail}`, tone);
    showReopenAll(emails.slice(1).map((e) => ({ form: e.form, label: e.part && !separate ? e.part : e.form.subject, failed: !!e.failed })));
    return;
  }

  if (emails.length === 1) {
    const [only] = emails;
    const to = toOf(only.form);
    // (with the accessorials in a separate email, this is the request: only accessorial files were checked)
    const what = separate ? `: ${only.form.subject}` : '';
    const extras = separate ? summary : [summary, noLumper].filter(Boolean).join(', ');
    const extra = `${extras ? ` In the message: ${extras}.` : ''}${tail}`;
    if (links) setStatus(`New email opened${what}${to ? ` to ${to}` : ''} with ${namesOf(only.files)} attached.${extra}`, 'ok');
    else setStatus(`New email opened${what}${to ? ` to ${to}` : ''}. Click ${word('attachPdf')} on its ribbon to add ${namesOf(only.files)}.${why}${extra}`, tone);
    return;
  }

  const [pod, request] = emails;
  const extra = ` In the request: ${summary}.${noLumper ? ` The POD email says ${noLumper}.` : ''}${tail}`;
  let text;
  if (secondProblem) {
    text = `Opened ${describe(pod)}, but couldn't open the accessorial email: ${secondProblem}.${links ? '' : ` Click ${word('attachPdf')} on the POD email's ribbon to add ${namesOf(pod.files) || 'its files'}.`}`;
  } else if (links) {
    text = `Opened 2 emails: ${describe(pod)} with ${namesOf(pod.files) || 'nothing'} attached, and ${describe(request)} with ${namesOf(request.files)}${both} attached.`;
  } else {
    text = `Opened 2 emails: ${describe(pod)}, and ${describe(request)}. Click ${word('attachPdf')} on each one's ribbon: the POD email gets ${namesOf(pod.files) || 'nothing'}, the request gets ${namesOf(request.files)}${both}.${why}`;
  }
  setStatus(`${text}${extra}`, tone);
  showReopen(request.form, !!secondProblem);
}

/** Whether new emails get the sent with restack line: the team's setting (off to start). */
function sentWithOn() {
  const settings = teamSettings();
  return !!(settings && settings.sentWith);
}

/**
 * Puts the sent with restack line under a new email's message: the picture, which Outlook attaches
 * inside the email from this site, after a blank line. Returns the fields as they were, to open the
 * email without it if Outlook can't add the picture.
 */
function addSentWith(form) {
  const plain = { ...form };
  if (form.attachments) plain.attachments = form.attachments.slice();
  const { file, width, height, alt } = SENT_WITH;
  const picture = `<img src="cid:${file}" width="${width}" height="${height}" alt="${alt}" style="display: block; width: ${width}px; height: ${height}px; border: 0;">`;
  form.htmlBody = `${form.htmlBody || ''}<div style="font-family: Aptos, Calibri, Arial, sans-serif; font-size: 11pt;"><br>${picture}</div>`;
  form.attachments = [...(form.attachments || []), { type: 'file', name: file, url: new URL(`${file}?v=${VERSION}`, window.location.href).href, isInline: true }];
  return plain;
}

/** Opens one of Create email's emails. If Outlook can't add the sent with restack line, it opens without it. */
async function openEmail(email) {
  try {
    await openNewEmail(email.form);
  } catch (error) {
    if (!email.plain) throw error;
    log(`New email: Outlook couldn't add the sent with restack line (${error.message}), so it opens without it`);
    email.form = email.plain;
    email.plain = null;
    await openNewEmail(email.form);
  }
}

/** Opens a new email in Outlook with these fields. */
async function openNewEmail(form) {
  const mailbox = Office.context.mailbox;
  if (typeof mailbox.displayNewMessageFormAsync === 'function') {
    await call((done) => mailbox.displayNewMessageFormAsync(form, done));
  } else {
    mailbox.displayNewMessageForm(form);
  }
}

/** Under the status, when the files went in several emails: a button for each after the first, in case Outlook didn't show it. */
function showReopenAll(list) {
  const box = $('parts');
  box.textContent = '';
  box.append(el('span', 'muted', list.some((e) => e.failed) ? 'Try opening again:' : "Didn't see them all? Open again:"));
  for (const { form, label } of list) {
    const button = el('button', 'link-btn', label);
    button.type = 'button';
    button.addEventListener('click', () => {
      openNewEmail(form)
        .then(() => log(`New email: opened "${form.subject}" again`))
        .catch((error) => setStatus(`Couldn't open ${form.subject}: ${error.message}`, 'error'));
    });
    box.append(button);
  }
  box.hidden = false;
}

/** Under the status: a button for the accessorial email, in case Outlook didn't show it. */
function showReopen(form, failed) {
  const box = $('parts');
  box.textContent = '';
  box.append(el('span', 'muted', failed ? '' : "Didn't see the accessorial email?"));
  const button = el('button', 'link-btn', failed ? 'Try opening the accessorial email again' : 'Open it again');
  button.type = 'button';
  button.addEventListener('click', () => {
    openNewEmail(form)
      .then(() => log(`New email: opened "${form.subject}" again`))
      .catch((error) => setStatus(`Couldn't open the accessorial email: ${error.message}`, 'error'));
  });
  box.append(button);
  box.hidden = false;
}

// ---- splitting by size

function mbText(bytes) {
  return `${(bytes / MB).toFixed(1)} MB`;
}

/** Copies pages [from, to) of a loaded PDF into a new PDF and returns its bytes. */
async function pagesToPdf(src, from, to) {
  const out = await PDFLib.PDFDocument.create();
  const pages = await out.copyPages(src, Array.from({ length: to - from }, (_, i) => from + i));
  pages.forEach((page) => out.addPage(page));
  if (state.topic) out.setTitle(state.topic);
  out.setCreator('Restack');
  out.setProducer(`Restack ${VERSION}`);
  return out.save();
}

/**
 * Splits a PDF into as few parts as possible, each at most `limit` bytes, keeping page order.
 * Grows each part by doubling, then narrows it down, so it only saves a handful of times.
 * A single page bigger than the limit becomes a part of its own (marked `over`).
 */
async function splitPdfBySize(bytes, limit) {
  const src = await PDFLib.PDFDocument.load(bytes, { updateMetadata: false });
  const total = src.getPageCount();
  const parts = [];
  let from = 0;
  while (from < total) {
    setStatus(`Splitting the PDF: part ${parts.length + 1}…`);
    let good = from + 1;
    let goodBytes = await pagesToPdf(src, from, good);
    if (goodBytes.length > limit) {
      parts.push({ bytes: goodBytes, pages: 1, over: true });
      from = good;
      continue;
    }
    let bad = null;
    let step = 1;
    while (good < total) {
      const next = Math.min(total, good + step);
      const candidate = await pagesToPdf(src, from, next);
      if (candidate.length > limit) {
        bad = next;
        break;
      }
      good = next;
      goodBytes = candidate;
      step *= 2;
    }
    while (bad !== null && bad - good > 1) {
      const mid = Math.floor((good + bad) / 2);
      const candidate = await pagesToPdf(src, from, mid);
      if (candidate.length > limit) bad = mid;
      else {
        good = mid;
        goodBytes = candidate;
      }
    }
    parts.push({ bytes: goodBytes, pages: good - from, over: false });
    from = good;
  }
  return parts;
}

/** A size limit in MB the way people say it: 10 MB, 3.5 MB. */
function limitText(limit) {
  return `${Math.round(((limit + 1) / MB) * 10) / 10} MB`;
}

/** The files to send or save: base.pdf, or base-1.pdf, base-2.pdf… when it's over 10 MB (or `limit`). */
async function splitIntoFiles(bytes, base, limit = SPLIT_LIMIT) {
  if (bytes.length <= limit) return [{ name: `${base}.pdf`, bytes, pages: null, over: false }];
  const parts = await splitPdfBySize(bytes, limit);
  if (parts.length === 1) return [{ name: `${base}.pdf`, bytes: parts[0].bytes, pages: parts[0].pages, over: parts[0].over }];
  const files = parts.map((part, i) => ({ name: `${base}-${i + 1}.pdf`, bytes: part.bytes, pages: part.pages, over: part.over }));
  log(`Split (over ${limitText(limit)}): ${files.map((f) => `${f.name} ${mbText(f.bytes.length)} (${plural(f.pages, 'page')})`).join(', ')}`);
  return files;
}

function oversizeNote(files, limit = SPLIT_LIMIT) {
  const over = files.filter((f) => f.over);
  if (!over.length) return '';
  const why = over[0].stop ? ' (stop files aren\'t split by size)' : ', because a single page is that big';
  return ` ${over.map((f) => `${f.name} is ${mbText(f.bytes.length)}`).join('; ')}: over ${limitText(limit)}${why}.`;
}

// ---- the email size limit (a team setting): Create email keeps every email under it

function cleanEmailLimit(value) {
  const mb = Math.round(Number(value));
  return value !== null && value !== '' && Number.isFinite(mb) && mb >= 5 && mb <= 150 ? mb : null;
}

/** The largest email Restack creates, in MB: the team's setting, or 35. */
function emailLimitMb() {
  const settings = teamSettings();
  return (settings && cleanEmailLimit(settings.emailLimit)) || EMAIL_MB;
}

/** How big an email with these files will be, as mail servers count it (files go as text, a third bigger). */
function emailBytes(files) {
  return Math.ceil(files.reduce((sum, f) => sum + f.bytes.length, 0) * MIME_GROWTH) + EMAIL_EXTRA;
}

/** How many bytes of files fit in one email under the limit. */
function emailRoom() {
  return Math.floor((emailLimitMb() * MB - EMAIL_EXTRA) / MIME_GROWTH);
}

/** The size a PDF is split at for an email: 10 MB, or less when the email size limit is under about 14 MB. */
function emailPartLimit() {
  return Math.min(SPLIT_LIMIT, emailRoom());
}

function fitsInEmail(files) {
  return emailBytes(files) <= emailLimitMb() * MB;
}

/**
 * Builds Create email's emails (assemble(shrink, whole) makes them, with their files) and keeps each one
 * under the email size limit: as they came when they fit; otherwise with the scanned pages and photos
 * smaller (then smaller still); and when even that isn't enough, an email that's over goes out as
 * several (1 of 2, 2 of 2), with as many of its files in each as fit. Each size is first tried with its
 * PDFs whole (splitting doesn't make them smaller), so only the one that's kept is split.
 */
async function fitEmails(assemble) {
  const allFit = (built) => built.emails.every((e) => fitsInEmail(e.files));
  let built = null;
  let before = 0;
  for (const shrink of [0, 1, 2]) {
    if (shrink < 2) {
      const whole = await assemble(shrink, true);
      if (!whole) return null;
      if (!shrink) before = Math.max(...whole.emails.map((e) => emailBytes(e.files)));
      if (!allFit(whole)) continue;
    }
    built = await assemble(shrink, false);
    if (!built) return null;
    if (allFit(built)) break;
  }
  if (!built.shrink) return built;
  built.before = before;
  log(`Email size: ${mbText(before)}, over the ${emailLimitMb()} MB limit, so the scanned pages and photos were made smaller (${SHRINK[built.shrink].dpi} dpi): ${built.emails.map((e) => mbText(emailBytes(e.files))).join(', ')}`);
  if (!allFit(built)) {
    built.emails = built.emails.flatMap((e) => (fitsInEmail(e.files) ? [e] : splitEmail(e)));
    log(`Email size: still over at the smallest, so it goes as ${plural(built.emails.length, 'email')}: ${built.emails.map((e) => `"${e.form.subject}" ${mbText(emailBytes(e.files))}`).join(', ')}`);
  }
  return built;
}

/** An email that's over the limit, as several: its files in order, as many in each as fit, "(1 of 2)" on each subject. */
function splitEmail(email) {
  const room = emailRoom();
  const groups = [];
  for (const file of email.files) {
    const last = groups[groups.length - 1];
    if (last && last.reduce((sum, f) => sum + f.bytes.length, 0) + file.bytes.length <= room) last.push(file);
    else groups.push([file]);
  }
  if (groups.length < 2) return [email];
  return groups.map((files, i) => ({
    ...email,
    form: { ...email.form, subject: `${email.form.subject} (${i + 1} of ${groups.length})`.slice(0, 255) },
    files,
    part: `${i + 1} of ${groups.length}`,
  }));
}

// ---- Azure (the team admin's function app)

function randomB64url(bytes) {
  return bytesToBase64(crypto.getRandomValues(new Uint8Array(bytes))).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}

/** https only (plain http just for testing on this computer). */
function okAzureUrl(url) {
  return /^https:\/\/[^\s/]+\/\S+$/i.test(url) || /^http:\/\/(localhost|127\.0\.0\.1)(:\d+)?\/\S+$/i.test(url);
}

/**
 * The function address as typed or pasted: the Function App's domain alone (as the portal's
 * Overview shows it), .../api, or the function's own URL all become
 * https://<app>.azurewebsites.net/api/PdfEmails.
 */
function azureBaseUrl(text) {
  let url = String(text || '').trim().replace(/[?#].*$/, '').replace(/\/+$/, '');
  if (url && !/^[a-z][a-z0-9+.-]*:\/\//i.test(url) && /^[^\s/:]+\.[^\s/:]+(:\d+)?(\/\S*)?$/.test(url)) url = `https://${url}`;
  if (/^https?:\/\/[^/\s]+$/i.test(url)) url += `/api/${AZURE_FUNCTION}`;
  else if (/^https?:\/\/[^/\s]+\/api$/i.test(url)) url += `/${AZURE_FUNCTION}`;
  return url;
}

function cleanAzure(value) {
  if (!value || typeof value !== 'object') return null;
  const url = String(value.url || '').trim().replace(/\/+$/, '');
  const key = String(value.key || '').trim();
  return okAzureUrl(url) && key.length >= 16 ? { url, key } : null;
}

function teamAzure() {
  const source = teamSettings();
  return source ? source.azure || null : null;
}

/** Turns a failed call to the PDF Emails function into a plain-language reason. */
async function azureProblem(response) {
  let detail = '';
  try {
    const body = await response.json();
    detail = body && body.error ? String(body.error).replace(/\.$/, '') : '';
  } catch (error) {
    detail = '';
  }
  if (response.status === 401) return userError("the upload key doesn't match the Function App's THREAD_ATTACHMENTS_UPLOAD_KEY setting");
  if (response.status === 503) return userError("THREAD_ATTACHMENTS_UPLOAD_KEY isn't set in the Function App yet");
  if (response.status === 404) return userError(`there's no ${AZURE_FUNCTION} function at that address`);
  return userError(`Azure answered ${response.status}${detail ? `: ${detail}` : ''}`);
}

function unreachable() {
  return userError(`couldn't reach the Azure function (check its address, and that its CORS settings list ${window.location.origin})`);
}

/** Uploads one PDF to the team's Azure function; returns the link Outlook downloads it from. */
async function uploadToAzure(azure, bytes, name) {
  let response;
  try {
    response = await fetch(`${azure.url}?name=${encodeURIComponent(name)}`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/octet-stream', 'x-upload-key': azure.key },
      body: bytes,
    });
  } catch (error) {
    throw unreachable();
  }
  if (!response.ok) throw await azureProblem(response);
  let link = '';
  try {
    link = String((await response.json()).url || '');
  } catch (error) {
    link = '';
  }
  if (!okAzureUrl(link)) throw userError("the Azure function didn't send back a download link");
  return link;
}

function downloadText(text, name, type) {
  const url = URL.createObjectURL(new Blob([text], { type }));
  const link = document.createElement('a');
  link.href = url;
  link.download = name;
  link.rel = 'noopener';
  document.body.append(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 60000);
}

// --------------------------------------------------------------------------- template storage

function newId() {
  return `${Date.now().toString(36)}${Math.random().toString(36).slice(2, 8)}`;
}

/**
 * A template's receipt file name: what it says, or {load} Receipt. Templates saved before 0.16 that
 * were still on the old default ({load} Lumper) get the new one; one saved since keeps whatever was typed.
 */
function receiptName(t) {
  const name = String((t && t.lumperName) || '').trim();
  if (!name || (name === OLD_RECEIPT_NAME && !(t && t.receiptNamed))) return NEW_TEMPLATE.lumperName;
  return name;
}

function cleanTemplates(list) {
  if (!Array.isArray(list)) return [];
  return list
    .filter((t) => t && typeof t === 'object' && String(t.name || '').trim())
    .map((t) => ({
      id: String(t.id || newId()),
      name: String(t.name).trim().slice(0, 60),
      to: String(t.to || ''),
      cc: String(t.cc || ''),
      body: String(t.body || ''),
      file: String(t.file || ''),
      stopFiles: t.stopFiles !== false,             // Multi-stop: each stop its own file (else all stops in one)
      lumperSeparate: !!t.lumperSeparate,           // Accessorials in a separate file: each one tagged (Lumper, Other) in a file of its own
      lumperName: receiptName(t),                   // (that file's own name until 0.23: kept for older panels)
      receiptNamed: !!t.receiptNamed,             // saved in 0.16 or later: its receipt name is what was typed
      accOnly: !!t.accOnly,                         // Accessorial Only: for customers that get the POD only with an accessorial
      noLumper: !!t.noLumper,                       // say "No Lumper" when Lumper isn't picked
      accSeparate: !!t.accSeparate,                 // accessorials in a separate email, when one is picked
      accTo: String(t.accTo || ''),                 // that email's To (blank: the POD email's) and CC (blank: none)
      accCc: String(t.accCc || ''),
      accBody: String(t.accBody || ''),             // its message (blank: WORDS.accessorialIntro)
      questions: cleanQuestions(t.questions),       // asked in a pop-up before the create-email step
      // (a checklist and a customer name saved before 0.18 are dropped here: neither is used any more; so is
      // Image POD?, from 0.28.7 to 0.28.8: new Outlook opened its print page in an Outlook window)
    }));
}

/**
 * A template's questions: { intro, items: [{ id, text, answers: [{ label, go, message }] }] }, or
 * null. An answer's `go` is 'next', 'continue', 'stop' (with a message), or the id of a LATER
 * question, so the questions always come to an end.
 */
function cleanQuestions(value) {
  if (!value || typeof value !== 'object' || !Array.isArray(value.items)) return null;
  const items = value.items
    .filter((q) => q && typeof q === 'object')
    .slice(0, QUIZ.maxQuestions)
    .map((q) => ({
      id: /^[A-Za-z0-9_-]{1,24}$/.test(String(q.id || '')) ? String(q.id) : newId(),
      text: oneLine(q.text).slice(0, 200),
      answers: (Array.isArray(q.answers) ? q.answers : [])
        .filter((a) => a && typeof a === 'object' && oneLine(a.label))
        .slice(0, QUIZ.maxAnswers)
        .map((a) => ({ label: oneLine(a.label).slice(0, 60), go: String(a.go || 'next'), message: oneLine(a.message).slice(0, 300) })),
    }))
    .filter((q) => q.text && q.answers.length);
  const seen = new Set();
  for (const q of items) {
    while (seen.has(q.id)) q.id = newId();
    seen.add(q.id);
  }
  items.forEach((q, i) => {
    for (const a of q.answers) {
      if (!['next', 'continue', 'stop'].includes(a.go) && !(items.findIndex((x) => x.id === a.go) > i)) a.go = 'next';
      if (a.go !== 'stop') a.message = '';
    }
  });
  return items.length ? { intro: oneLine(value.intro).slice(0, 300), items } : null;
}

/** Text with its line breaks and runs of spaces turned into single spaces. */
function oneLine(text) {
  return String(text || '').replace(/\s+/g, ' ').trim();
}

/** Outlook's roaming settings follow the person's mailbox (classic, new Outlook and the web). */
function roamingSettings() {
  try {
    const rs = Office.context.roamingSettings;
    return rs && typeof rs.get === 'function' ? rs : null;
  } catch (error) {
    return null;
  }
}

function readRoaming(name) {
  const rs = roamingSettings();
  try {
    if (rs) return rs.get(name) ?? null;
    const raw = localStorage.getItem(`${STORE_PREFIX}${name}`);
    return raw ? JSON.parse(raw) : null;
  } catch (error) {
    return null;
  }
}

const ROAMING_FULL = "Outlook only keeps about 32 KB of Restack's settings for each person, and this goes over. Deleting templates you don't use makes room.";

/** Outlook's error for roaming settings over 32 KB (code 9057). */
function roamingFull(error) {
  return !!error && (error.code === 9057 || /\b9057\b|exceed|maximum size|size limit|too large/i.test(String(error.message || '')));
}

function roomError(message) {
  const error = new Error(message);
  error.tooBig = true;
  return error;
}

async function writeRoaming(name, value) {
  const rs = roamingSettings();
  if (rs && typeof rs.saveAsync === 'function') {
    const before = rs.get(name);
    try {
      if (value === null) rs.remove(name);
      else {
        if (JSON.stringify(value).length > ROAMING_ROOM) throw roomError(ROAMING_FULL);
        rs.set(name, value);
      }
      await call((done) => rs.saveAsync(done));
    } catch (error) {
      if (!error.tooBig && !roamingFull(error)) throw error;
      try { // put back what was there, so what didn't fit doesn't stop later changes from saving
        if (before === undefined || before === null) rs.remove(name);
        else rs.set(name, before);
      } catch (ignored) {
        // nothing more to do
      }
      throw roomError(ROAMING_FULL);
    }
    return;
  }
  if (value === null) localStorage.removeItem(`${STORE_PREFIX}${name}`);
  else localStorage.setItem(`${STORE_PREFIX}${name}`, JSON.stringify(value));
}

// --------------------------------------------------------------------------- team: install-file key + encrypted team.json

function b64urlToBytes(text) {
  let s = String(text).replace(/-/g, '+').replace(/_/g, '/');
  while (s.length % 4) s += '=';
  return base64ToBytes(s);
}

function teamCryptoKey(key) {
  return crypto.subtle.importKey('raw', b64urlToBytes(key), 'AES-GCM', false, ['encrypt', 'decrypt']);
}

async function encryptTeam(data, key) {
  const iv = crypto.getRandomValues(new Uint8Array(12));
  const plain = new TextEncoder().encode(JSON.stringify(data));
  const sealed = new Uint8Array(await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, await teamCryptoKey(key), plain));
  return JSON.stringify({ format: 'thread-attachments-team', v: 1, iv: bytesToBase64(iv), data: bytesToBase64(sealed) });
}

async function decryptTeam(text, key) {
  const box = JSON.parse(text);
  if (!box || box.format !== 'thread-attachments-team') throw new Error('not a team file');
  const plain = await crypto.subtle.decrypt({ name: 'AES-GCM', iv: base64ToBytes(box.iv) }, await teamCryptoKey(key), base64ToBytes(box.data));
  return JSON.parse(new TextDecoder().decode(plain));
}

const MINUTES_START = { email: 3, pdf: 1 }; // Time saved's minutes per email created and per PDF saved, until a Full admin changes them

/** Time saved's minutes as team.json keeps them ({ email, pdf }, 0 to 60 each), or null for the ones it starts with (0.28.3). */
function cleanTimeSaved(value) {
  if (!value || typeof value !== 'object') return null;
  const minutes = (n, start) => {
    const x = n === null || n === undefined || n === '' ? NaN : Number(n);
    return Number.isFinite(x) ? Math.min(60, Math.max(0, Math.round(x * 10) / 10)) : start;
  };
  const email = minutes(value.email, MINUTES_START.email);
  const pdf = minutes(value.pdf, MINUTES_START.pdf);
  return email === MINUTES_START.email && pdf === MINUTES_START.pdf ? null : { email, pdf };
}

function cleanTeam(data) {
  const admins = Array.isArray(data && data.admins) ? data.admins.map((a) => String(a).toLowerCase().trim()).filter(Boolean) : [];
  return {
    v: 1,
    updated: Number(data && data.updated) || 0,
    by: String((data && data.by) || ''),
    admins,                                       // Full admins (their addresses)
    editors: cleanEditors(data && data.editors, admins), // template admins: { email, hash } (0.28)
    templates: cleanTemplates(data && data.templates),
    azure: cleanAzure(data && data.azure),
    repTemplates: !!(data && data.repTemplates), // reps may make their own templates (off to start)
    rateCon: cleanRateCon(data && data.rateCon),  // the sample rate confirmation (null: check is off)
    receiptWords: cleanReceiptWords(data && data.receiptWords), // file names that start out tagged Lumper (null: lumper, receipt)
    usage: cleanUsage(data && data.usage),       // the Restack Usage function (null: nothing is counted)
    sentWith: !!(data && data.sentWith),         // the sent with restack line on every email (off to start)
    emailLimit: cleanEmailLimit(data && data.emailLimit), // the largest email Create email makes, in MB (null: 35)
    timeSaved: cleanTimeSaved(data && data.timeSaved), // the Usage tab's minutes for Time saved, set by Full admins (null: 3 and 1) (0.28.3)
    history: cleanHistory(data && data.history),  // this version's time, then the versions it was built on (0.26)
  };
}

async function loadTeam() {
  try {
    const profile = Office.context.mailbox.userProfile;
    team.me = String((profile && profile.emailAddress) || '').toLowerCase().trim();
  } catch (error) {
    team.me = '';
  }
  if (!team.key) {
    team.status = 'nokey';
  } else {
    let response = null;
    try {
      response = await fetch(new URL(`${TEAM_FILE}?t=${Date.now()}`, SITE_ROOT).href, { cache: 'no-store' });
    } catch (error) {
      team.status = 'error';
      team.error = error.message;
    }
    if (response && response.status === 404) {
      team.status = 'nofile';
    } else if (response && !response.ok) {
      team.status = 'error';
      team.error = `the site answered ${response.status}`;
    } else if (response) {
      try {
        team.published = cleanTeam(await decryptTeam(await response.text(), team.key));
        team.status = 'ok';
      } catch (error) {
        team.status = 'wrongkey';
      }
    }
  }
  const draft = readRoaming(DRAFT_KEY);
  team.draft = draft && Array.isArray(draft.templates) ? cleanTeam(draft) : null;
  team.draftBase = team.draft ? cleanBase(draft.base) : null;
  team.sent = cleanSent(readRoaming(SENT_KEY));
  team.merged = null;
  team.replaced = null;
  let changed = false;
  if (team.draft && !team.draftBase) { // from before 0.26: no note of what it started from
    if (team.published && team.published.updated >= team.draft.updated) {
      team.draft = null; // already published
      writeRoaming(DRAFT_KEY, null).catch(() => {});
    } else {
      team.draftBase = draftBase(team.published);
    }
  }
  const sent = team.sent;
  if (sent && !team.published && team.status === 'nofile' && sent.team) team.published = sent.team; // (a new team: the site hasn't got it yet)
  if (sent && team.published) {
    if (builtOn(team.published, sent.base)) {
      // The site has your last publish (or a newer version built on it): your changes since count from it
      if (team.draft) team.draftBase = sent.base;
      if (team.published.updated !== sent.base.updated) team.sent = null; // (someone built on it, so it can't be lost now)
      else if (!sent.team) sent.team = team.published; // (a downloaded file that's up now: it's live)
      changed = true;
    } else if (isSameOrEarlier(team.published, sent.base)) {
      // The site hasn't caught up with it yet: show it, if it went straight to GitHub (a downloaded file may not be up yet)
      if (sent.team) team.published = sent.team;
    } else {
      // A version that wasn't built on it replaced it: what you published goes back on top of that
      if (sent.team) {
        if (!team.draft) team.draft = sent.team;
        team.draftBase = sent.parent;
        team.replaced = { by: team.published.by, updated: team.published.updated };
      }
      team.sent = null;
      changed = true;
    }
  }
  if (team.draft && team.published && team.draftBase && !isSameOrEarlier(team.published, team.draftBase)) {
    // Published since these changes began (by another admin, or by you): yours go on top of it
    const result = rebaseTeam(team.draft, team.draftBase, team.published);
    if (!result.conflicts.length && !teamDiffers(result.team, team.published)) {
      team.draft = null; // nothing of yours left that isn't published
      team.draftBase = null;
      team.replaced = null;
    } else {
      team.draft = result.team;
      team.draftBase = result.base;
      if (!team.replaced) team.merged = { by: team.published.by, updated: team.published.updated, conflicts: result.conflicts.length };
    }
    changed = true;
  } else if (team.draft && team.published && team.draftBase && team.published.updated === team.draftBase.updated && !teamDiffers(team.draft, team.published)) {
    team.draft = null; // the same as what's published (say, the file you downloaded is up now)
    team.draftBase = null;
    changed = true;
  }
  if (changed) storeDraft();
  const what = {
    nokey: 'no team key in this install',
    nofile: 'no team templates published yet',
    ok: `${plural(team.published ? team.published.templates.length : 0, 'team template')}`,
    wrongkey: "this install's key doesn't open team.json",
    error: `couldn't load team.json (${team.error})`,
  }[team.status];
  log(`Team: ${what}${isAdmin() ? ' · you manage them' : isTemplateAdmin() ? ' · you make the templates' : ''}${team.draft && isAdmin() ? ' · unpublished changes' : ''}`);
  if (!CONSOLE && team.status === 'ok' && team.me && !isTemplateAdmin() && readRoaming(TEMPLATE_KEY_SETTING)) {
    writeRoaming(TEMPLATE_KEY_SETTING, null).catch(() => {}); // (taken off the template admins: their key is no use now)
  }
}

/** The console opens on the published team, or on a new one (nothing published yet) when it knows who's setting it up. */
function consoleOpens() {
  return team.status === 'ok' || (team.status === 'nofile' && !!team.me);
}

/** The first person to set up a team manages it; after that, whoever team.json lists. */
function isAdmin() {
  if (CONSOLE) return consoleOpens(); // only someone with the team key gets this far
  if (team.status === 'nofile') return true;
  return team.status === 'ok' && !!team.me && team.published.admins.includes(team.me);
}

/**
 * A template admin (0.28): in Outlook they get Settings → Admin console and their own templates, like
 * a Full admin; in the console, the Templates and Usage tabs.
 */
function isTemplateAdmin() {
  if (CONSOLE) return team.level === 'templates';
  return team.status === 'ok' && !!team.me && team.published.editors.some((e) => e.email === team.me);
}

/** The console of a template admin. */
function templatesOnly() {
  return CONSOLE && team.level === 'templates';
}

/** The team's template admins, as they'll be published: { email, hash } each. */
function teamEditors() {
  const settings = teamSettings();
  return settings && Array.isArray(settings.editors) ? settings.editors : [];
}

/** Template admins as team.json lists them: a real address and their key's SHA-256, once each (Full admins left out). */
function cleanEditors(value, admins = []) {
  if (!Array.isArray(value)) return [];
  const seen = new Set(admins);
  const editors = [];
  for (const entry of value) {
    if (!entry || typeof entry !== 'object') continue;
    const email = String(entry.email || '').toLowerCase().trim();
    const hash = String(entry.hash || '');
    if (!email || seen.has(email) || !/^[A-Za-z0-9_-]{43}$/.test(hash)) continue;
    seen.add(email);
    editors.push({ email, hash });
    if (editors.length >= MAX_ADMINS) break;
  }
  return editors;
}

/** A new key for a template admin: shown once to the Full admin who makes it, never kept. */
function newTemplateKey() {
  return `${TEMPLATE_KEY_PREFIX}${randomB64url(24)}`;
}

/** A key's SHA-256 (base64url), the way team.json lists template admins' keys. */
async function keyHash(key) {
  const digest = new Uint8Array(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(String(key))));
  return bytesToBase64(digest).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}

/** The template admin a key belongs to, in a version of the team: { email, hash }, or null. */
async function editorForKey(data, key) {
  if (!data || !key || !Array.isArray(data.editors) || !data.editors.length) return null;
  const hash = await keyHash(String(key).trim());
  return data.editors.find((e) => e.hash === hash) || null;
}

/**
 * A template admin's key: in Outlook, the one kept in their Outlook account (0.28.1: pasted once, when
 * Settings → Admin console asks for it); in the console, this browser's (it comes with the link from Outlook).
 */
function templateKey() {
  return String((CONSOLE ? readSetting(TEMPLATE_KEY_SETTING) : readRoaming(TEMPLATE_KEY_SETTING)) || '');
}

/** Whether the key kept here is the one on the team's list for this person. */
async function ownKeyFits() {
  const mine = await editorForKey(team.published, templateKey());
  return !!mine && !!team.me && mine.email === team.me;
}

/** Whether text looks like a template admin's key (as the admin console makes them). */
function looksLikeTemplateKey(text) {
  return new RegExp(`^${TEMPLATE_KEY_PREFIX}[A-Za-z0-9_-]{32}$`).test(String(text || ''));
}

/** The team settings in force for this person: the admin's unpublished changes, else what's published. */
function teamSettings() {
  return (isAdmin() && team.draft) || team.published || null;
}

/** Making your own templates: always for admins (either level); for reps only once an admin turns it on. */
function canMakeOwn() {
  if (isAdmin() || isTemplateAdmin()) return true;
  const settings = teamSettings();
  return !!(settings && settings.repTemplates);
}

function teamTemplates() {
  if (isAdmin() && team.draft) return team.draft.templates;
  return team.published ? team.published.templates : [];
}

function showLocked() {
  const site = SITE_ROOT;
  const [title, body] = {
    nokey: ["This copy of Restack isn't set up for a team.",
      'Install it from the team install file you were sent. If you manage the add-in, make a team install file on its page:'],
    wrongkey: ["This install file doesn't match your team.",
      'Ask whoever sent it to you for the current install file.'],
    error: ["Couldn't load your team's settings.",
      `Check your internet connection, then close and reopen this panel. (${team.error})`],
  }[team.status];
  const card = el('div', 'lock-card');
  card.append(el('p', '', title), el('p', 'muted', body));
  if (team.status === 'nokey') card.append(el('code', '', site));
  const view = $('message-view');
  view.textContent = '';
  view.append(card);
  setSummary('');
  showView('message-view');
}

// --------------------------------------------------------------------------- managing templates

let editing = null; // { scope: 'team' | 'mine', id }
let deleteArmed = 0;

let templatesOpener = null; // the button that opened My templates (Email or Settings), for focus after

function openTemplates() {
  closeEmailMenu(false);
  if (!canMakeOwn()) return;
  editing = null;
  $('templates').hidden = false;
  $('app').inert = true; // the list behind can't be tabbed to
  renderTemplateSheet();
  $('tpl-back').focus();
}

function closeTemplates() {
  $('templates').hidden = true;
  $('app').inert = false;
  editing = null;
  if (!$('read-view').hidden) renderList(); // a template may have turned lumper receipt tags on or off
  const back = templatesOpener || $('btn-email');
  templatesOpener = null;
  back.focus();
}

function cancelEdit() {
  editing = null;
  formSnapshot = '';
  customersDraft = [];
  renderTemplateSheet();
}

function renderTemplateSheet() {
  const formOpen = !!editing;
  $('tpl-list-view').hidden = formOpen && !CONSOLE; // the console keeps the list next to the form
  $('tpl-form').hidden = !formOpen;
  $('tpl-pick').hidden = !CONSOLE || formOpen;
  $('con-tpl-tools').hidden = !CONSOLE;
  if (formOpen && !CONSOLE) return;
  // Outlook has each person's own templates; the team's are made in the admin console
  if (!formOpen) $('tpl-title').textContent = CONSOLE ? 'Email templates' : 'My templates';
  $('team-section').hidden = !CONSOLE;
  if (CONSOLE) {
    const teamList = teamTemplates();
    $('team-note').textContent = '';
    $('team-count').textContent = teamList.length ? `(${teamList.length})` : '';
    const query = consoleSearch.trim().toLowerCase();
    const shown = query ? teamList.filter((t) => [t.name, t.to, t.cc, t.accTo].some((v) => String(v || '').toLowerCase().includes(query))) : teamList;
    fillTemplateList($('team-list'), byName(shown), 'team');
    $('team-empty').hidden = shown.length > 0;
    $('team-empty').textContent = query ? `No templates match "${consoleSearch.trim()}".` : 'Add the templates your reps should use, then publish them.';
    renderPublishBox();
  }
  $('mine-section').hidden = !canMakeOwn();
  fillTemplateList($('mine-list'), byName(state.myTemplates), 'mine');
  $('mine-empty').hidden = state.myTemplates.length > 0;
}

/** The rate confirmation check, for the team admin: its rate confirmations, each with Remove, and Add. */
function renderRcBox(message) {
  const sample = teamRateCon();
  const files = rcFiles(sample);
  teamSubtitle('rc', files.length ? plural(files.length, 'file') : 'Off');
  $('rc-choose').hidden = !CONSOLE;
  $('rc-choose').disabled = files.length >= RC.sampleFiles;
  $('rc-text').textContent = message || (files.length
    ? `Checking against ${files.length > 1 ? `these ${files.length} rate confirmations` : 'this rate confirmation'}. Pages that look like ${files.length > 1 ? 'any of them' : 'it'} are flagged, as are pages that say "Rate Confirmation" or "Load Confirmation" and pages with the same barcode as a flagged one. They have to be left out before anyone emails or saves.`
    : 'Off. To turn it on, add one of your rate confirmations (a PDF). Its first 3 pages are kept.');
  const list = $('rc-list');
  list.textContent = '';
  for (const file of files) {
    const row = el('li', 'rc-row');
    const about = el('span', 'rc-file');
    const added = file.saved ? `, added ${new Date(file.saved).toLocaleDateString(undefined, { month: 'short', day: 'numeric' })}` : '';
    const pictures = file.pages.some((page) => page.words) ? '' : ', pictures of pages (matched by layout)';
    about.append(el('span', 'rc-name', file.name), el('span', 'rc-meta', `${plural(file.pages.length, 'page')}${pictures}${added}`));
    row.append(about);
    if (CONSOLE) {
      const remove = el('button', 'link-btn', 'Remove');
      remove.type = 'button';
      remove.setAttribute('aria-label', `Remove ${file.name}`);
      remove.addEventListener('click', () => onRcRemoveFile(file.id).catch(fail));
      row.append(remove);
    }
    list.append(row);
  }
  list.hidden = !files.length;
  $('rc-more').hidden = !CONSOLE || !files.length;
  $('rc-more').textContent = files.length >= RC.sampleFiles
    ? `The check holds up to ${RC.sampleFiles} rate confirmations. Remove one to add another.`
    : 'If one gets through, add it here: a PDF of just its pages (in Restack, pick them in the preview and Save PDF). The first 3 pages of each file are kept.';
}

/** Takes one rate confirmation out of the check (the last one turns the check off). */
async function onRcRemoveFile(id) {
  const files = rcFiles(teamRateCon());
  const gone = files.find((f) => f.id === id);
  if (!gone) return;
  const left = files.filter((f) => f.id !== id);
  try {
    await saveTeamDraft({ rateCon: rcSetting(left) });
  } catch (error) {
    renderRcBox(`Couldn't remove it: ${error.message}`);
    return;
  }
  log(`Rate con check: removed ${gone.name}${left.length ? `, ${plural(left.length, 'file')} left` : ', so the check is off'} (not published yet)`);
  renderPublishBox();
  renderRcBox();
  consoleNote(left.length
    ? `Removed ${gone.name} from the rate con check. ${publishWhere()} to share it with your reps.`
    : `Removed ${gone.name}, the last one, so the rate con check is off. ${publishWhere()} to turn it off for your reps.`, 'ok');
  recheckRateCons();
}

/** The admin's switch for the sent with restack line on every email Restack creates. Published with the templates. */
async function onSentWithToggle(on) {
  markSwitch('con-sent-with', on);
  try {
    await saveTeamDraft({ sentWith: on });
  } catch (error) {
    markSwitch('con-sent-with', !on);
    teamNote(`Couldn't save it: ${error.message}`, 'error');
    return;
  }
  log(`Team: sent with restack line ${on ? 'on' : 'off'} (not published yet)`);
  renderPublishBox();
  teamNote(on ? 'Every email Restack creates gets the sent with restack line once you publish.' : 'Emails stop getting the sent with restack line once you publish.');
}

/** The admin's switch for letting reps make their own templates. Published with the team templates. */
async function onRepTemplatesToggle(on) {
  markSwitch('con-rep-templates', on);
  try {
    await saveTeamDraft({ repTemplates: on });
  } catch (error) {
    markSwitch('con-rep-templates', !on);
    teamNote(`Couldn't save it: ${error.message}`, 'error');
    return;
  }
  log(`Team: reps ${on ? 'can' : "can't"} make their own templates (not published yet)`);
  renderPublishBox();
  teamNote(`Reps ${on ? 'can' : "can't"} make their own templates once you publish.`);
}

function fillTemplateList(list, templates, scope) {
  list.textContent = '';
  for (const t of templates) {
    const row = el('li', 'tpl-row');
    const text = el('div', 'tpl-text');
    text.append(el('div', 'tpl-name', t.name), el('div', 'tpl-sub', templateSub(t)));
    row.append(text);
    const open = !!(editing && editing.scope === scope && editing.id === t.id);
    row.classList.toggle('editing', open);
    if (open) row.setAttribute('aria-current', 'true');
    if (scope) {
      const edit = el('button', 'btn', open ? 'Editing' : 'Edit');
      edit.type = 'button';
      edit.setAttribute('aria-label', `Edit ${t.name}`);
      edit.addEventListener('click', () => openTemplateEditor(scope, t.id));
      row.append(edit);
      if (CONSOLE) row.addEventListener('click', (event) => {
        if (!event.target.closest('button')) openTemplateEditor(scope, t.id);
      });
    }
    list.append(row);
  }
}

/** After a team change: the admin console's header says whether there's something to publish. */
function renderPublishBox() {
  renderTeamMenu();
}

/** Opens a template in the editor (in the console, after asking about unsaved changes to another). */
function openTemplateEditor(scope, id) {
  if (CONSOLE && editing && !(editing.scope === scope && editing.id === id) && templateFormChanged()
    && !window.confirm("You haven't saved your changes to this template. Leave them?")) return;
  editTemplate(scope, id);
}

function editTemplate(scope, id) {
  const list = scope === 'team' ? teamTemplates() : state.myTemplates;
  const t = id ? list.find((x) => x.id === id) : null;
  editing = { scope, id: t ? t.id : null };
  deleteArmed = 0;
  $('tpl-name').value = t ? t.name : '';
  $('tpl-to').value = t ? t.to : '';
  $('tpl-cc').value = t ? t.cc : '';
  $('tpl-message').value = t ? t.body : NEW_TEMPLATE.body;
  $('tpl-file').value = t ? (t.file || '{load}') : NEW_TEMPLATE.file;
  $('tpl-no-lumper').checked = !!(t && t.noLumper);
  $('tpl-stop-files').checked = !!t && t.stopFiles !== false; // a new template starts with every box unticked
  $('tpl-lumper-sep').checked = !!(t && t.lumperSeparate);
  syncAccFilesHint();
  $('tpl-acc-only').checked = !!(t && t.accOnly);
  syncAccOnlyHint();
  $('tpl-acc-sep').checked = !!(t && t.accSeparate);
  $('tpl-acc-to').value = t ? t.accTo || '' : '';
  $('tpl-acc-cc').value = t ? t.accCc || '' : '';
  $('tpl-acc-message').value = t ? t.accBody || '' : '';
  $('tpl-acc-message').placeholder = word('accessorialIntro');
  syncAccRow();
  qDraft = t && t.questions ? JSON.parse(JSON.stringify(t.questions)) : { intro: '', items: [] };
  renderQuestionBuilder();
  $('tpl-delete').hidden = !t;
  $('tpl-delete').textContent = 'Delete this template';
  $('tpl-duplicate').hidden = !t;
  clearTplError();
  customersDraft = [];
  renderCustomers();
  renderTemplateSheet();
  fitQuestionBoxes(); // now that the form is showing, the question boxes can be measured
  setTemplateTitle(t ? t.name : '');
  formSnapshot = templateFormState();
  $('tpl-name').focus();
}

function setTemplateTitle(name) {
  const scope = editing ? editing.scope : 'team';
  const several = !!editing && !editing.id && customersDraft.length > 0; // Add Customer
  const kind = `${scope === 'team' ? 'team template' : 'template'}${several ? 's' : ''}`;
  $('tpl-title').textContent = `${editing && editing.id ? 'Edit' : 'New'} ${kind}`;
  $('tpl-form-title').hidden = !CONSOLE;
  $('tpl-form-title').textContent = editing && editing.id ? name : `New ${kind}`;
}

/** Make a copy: the form becomes a new template with the same settings, named "… (copy)". */
function onTemplateDuplicate() {
  if (!editing || !editing.id) return;
  const name = $('tpl-name').value.trim();
  editing = { scope: editing.scope, id: null };
  $('tpl-name').value = `${name} (copy)`.slice(0, 60);
  $('tpl-delete').hidden = true;
  $('tpl-duplicate').hidden = true;
  clearTplError();
  customersDraft = [];
  renderCustomers(); // a copy can become several (Add Customer)
  if (qDraft && Array.isArray(qDraft.items)) qDraft = JSON.parse(JSON.stringify(qDraft));
  renderTemplateSheet();
  setTemplateTitle('');
  formSnapshot = 'copy'; // not saved yet: leaving it asks first
  $('tpl-name').focus();
  $('tpl-name').select();
  log(`Templates: copying "${name}"`);
}

/** Says how the accessorial files are named, once Accessorials in a separate file is ticked. */
function syncAccFilesHint() {
  $('tpl-lumper-row').hidden = !$('tpl-lumper-sep').checked;
}

/** Says what Accessorial Only does, once it's ticked. */
function syncAccOnlyHint() {
  $('tpl-acc-only-hint').hidden = !$('tpl-acc-only').checked;
}

/** Shows the accessorial email's To, CC and message only when the template sends one. */
function syncAccRow() {
  $('tpl-acc-row').hidden = !$('tpl-acc-sep').checked;
}

// ---- the question builder (in the template form)

let qDraft = { intro: '', items: [] }; // the questions of the template being edited

function clearTplError() {
  $('tpl-error').textContent = '';
  for (const node of document.querySelectorAll('#tpl-form [aria-invalid="true"]')) node.removeAttribute('aria-invalid');
}

function iconButton(svg, label, onClick) {
  const button = el('button', 'icon-btn');
  button.type = 'button';
  button.innerHTML = svg;
  button.title = label;
  button.setAttribute('aria-label', label);
  button.addEventListener('click', onClick);
  return button;
}

/** [value, text] choices for what an answer to question i does. Jumps only go forward. */
function goChoices(i) {
  const items = qDraft.items;
  const choices = [['next', i < items.length - 1 ? `Next question (Q${i + 2})` : 'Next question (or the email)']];
  for (let k = i + 2; k < items.length; k++) choices.push([items[k].id, `Go to Q${k + 1}`]);
  choices.push(['continue', 'Continue to the email'], ['stop', 'Stop with a message']);
  return choices;
}

/** Redraws the builder from qDraft (after adding or removing something), focusing `focus` if given. */
function renderQuestionBuilder(focus) {
  const items = qDraft.items;
  $('q-intro-row').hidden = !items.length;
  $('q-intro').value = qDraft.intro;
  const list = $('q-list');
  list.textContent = '';
  items.forEach((q, i) => list.append(questionEditor(q, i)));
  $('q-add').disabled = items.length >= QUIZ.maxQuestions;
  $('q-add').textContent = items.length ? 'Add another question' : 'Add a question';
  fitQuestionBoxes();
  const target = focus ? document.querySelector(focus) : null;
  if (target) target.focus();
}

/** Grows a builder text box to fit what's in it (one line to start). Hidden boxes wait until shown. */
function fitHeight(area) {
  if (!area.offsetParent) return;
  area.style.height = 'auto';
  area.style.height = `${area.scrollHeight + 2}px`;
}

function fitQuestionBoxes() {
  for (const area of document.querySelectorAll('#q-list textarea')) fitHeight(area);
}

function questionEditor(q, i) {
  const item = el('li', 'q-item');
  item.dataset.qid = q.id;
  const head = el('div', 'q-item-head');
  const text = document.createElement('textarea');
  text.className = 'q-text';
  text.rows = 1;
  text.maxLength = 200;
  text.value = q.text;
  text.placeholder = i === 0 ? 'Did the driver sign the POD?' : 'Type the question';
  text.setAttribute('aria-label', `Question ${i + 1}`);
  text.addEventListener('input', () => {
    q.text = text.value;
    fitHeight(text);
    clearTplError();
  });
  head.append(el('span', 'q-num', `Q${i + 1}`), text, iconButton(X_SVG, `Remove question ${i + 1}`, () => removeQuestion(i)));
  const answers = el('div', 'q-answers');
  q.answers.forEach((a, j) => answers.append(answerEditor(q, i, a, j)));
  const add = el('button', 'link-btn q-ans-add', 'Add an answer');
  add.type = 'button';
  add.disabled = q.answers.length >= QUIZ.maxAnswers;
  add.addEventListener('click', () => {
    q.answers.push({ label: '', go: 'next', message: '' });
    renderQuestionBuilder(`[data-qid="${q.id}"] .q-ans:last-child .q-ans-label`);
  });
  item.append(head, answers, add);
  return item;
}

function answerEditor(q, i, a, j) {
  const row = el('div', 'q-ans');
  const label = document.createElement('input');
  label.type = 'text';
  label.className = 'q-ans-label';
  label.maxLength = 60;
  label.value = a.label;
  label.placeholder = 'Answer';
  label.setAttribute('aria-label', `Question ${i + 1}, answer ${j + 1}`);
  label.addEventListener('input', () => {
    a.label = label.value;
    clearTplError();
  });
  const go = document.createElement('select');
  go.className = 'q-ans-go';
  go.setAttribute('aria-label', `What answer ${j + 1} to question ${i + 1} does`);
  const choices = goChoices(i);
  for (const [value, text] of choices) go.append(new Option(text, value));
  if (!choices.some(([value]) => value === a.go)) a.go = 'next'; // its question was removed
  go.value = a.go;
  const message = document.createElement('textarea');
  message.className = 'q-ans-msg';
  message.rows = 1;
  message.maxLength = 300;
  message.value = a.message || '';
  message.placeholder = 'Message to show, e.g. Please get the exit slip from the carrier before continuing';
  message.setAttribute('aria-label', `Stop message for answer ${j + 1} to question ${i + 1}`);
  message.hidden = a.go !== 'stop';
  message.addEventListener('input', () => {
    a.message = message.value;
    fitHeight(message);
    clearTplError();
  });
  go.addEventListener('change', () => {
    a.go = go.value;
    message.hidden = a.go !== 'stop';
    if (!message.hidden) {
      fitHeight(message);
      message.focus();
    }
    clearTplError();
  });
  const remove = iconButton(X_SVG, `Remove answer ${j + 1} from question ${i + 1}`, () => {
    q.answers.splice(j, 1);
    renderQuestionBuilder(`[data-qid="${q.id}"] .q-ans-add`);
  });
  row.append(label, go, remove, message);
  return row;
}

function addQuestion() {
  if (qDraft.items.length >= QUIZ.maxQuestions) return;
  if (!qDraft.items.length && !qDraft.intro.trim()) qDraft.intro = QUIZ.intro;
  const q = { id: newId(), text: '', answers: [{ label: 'Yes', go: 'next', message: '' }, { label: 'No', go: 'stop', message: '' }] };
  qDraft.items.push(q);
  renderQuestionBuilder(`[data-qid="${q.id}"] .q-text`);
}

/** Removing a question: answers that jumped to it go to the next question instead. */
function removeQuestion(i) {
  const [gone] = qDraft.items.splice(i, 1);
  for (const q of qDraft.items) for (const a of q.answers) if (a.go === gone.id) a.go = 'next';
  const near = qDraft.items[i] || qDraft.items[i - 1];
  renderQuestionBuilder(near ? `[data-qid="${near.id}"] .q-text` : '#q-add');
  clearTplError();
}

/** What's wrong with the questions being edited, or ''. Blank answers are simply left out. */
function questionsProblem(draft) {
  for (let i = 0; i < draft.items.length; i++) {
    const q = draft.items[i];
    const n = `Q${i + 1}`;
    if (!q.text.trim()) return `${n}: type the question, or remove it.`;
    const answers = q.answers.filter((a) => a.label.trim());
    if (!answers.length) return `${n}: add at least one answer.`;
    const seen = new Set();
    for (const a of answers) {
      const name = a.label.trim();
      if (seen.has(name.toLowerCase())) return `${n}: two answers are called "${name}".`;
      seen.add(name.toLowerCase());
      if (a.go === 'stop' && !String(a.message || '').trim()) return `${n}: type the message to show when someone answers "${name}".`;
    }
  }
  return '';
}

const ADDRESS_LOOK = /^[^\s@<>()]+@[^\s@<>()]+\.[^\s@<>()]+$/; // something@somewhere.something

function templateProblem(t) {
  if (!t.name) return 'Give the template a name.';
  for (const [label, text] of [['To', t.to], ['CC', t.cc], ['Accessorial email To', t.accTo], ['Accessorial email CC', t.accCc]]) {
    const bad = badAddress(text);
    if (bad) return `${label}: "${bad}" doesn't look like an email address.`;
  }
  return '';
}

/** The first address in a To or CC box that doesn't look like one ({load} in an address is fine). */
function badAddress(text) {
  return parseAddresses(text).find((address) => !/\{load\}/i.test(address) && !ADDRESS_LOOK.test(address)) || '';
}

// ---- Add Customer: several templates at once, each with its own name and To and everything else the same

let customersDraft = []; // [{ name, to }]: customers 2 on, while a new template is open

/** Add Customer is on new templates (copies too): an existing template stays one template. */
function renderCustomers(focus) {
  const open = !!editing && !editing.id;
  if (!open) customersDraft = [];
  $('tpl-customers').hidden = !open;
  const list = $('cust-list');
  list.textContent = '';
  customersDraft.forEach((c, i) => list.append(customerEditor(c, i)));
  const total = 1 + customersDraft.length;
  $('cust-add').disabled = total >= MAX_CUSTOMERS;
  $('cust-note').hidden = total < 2;
  $('cust-note').textContent = total < 2 ? '' : `Everything below goes on ${total === 2 ? 'both' : `all ${total}`} templates.`;
  $('tpl-save').textContent = total > 1 ? `Save ${total} templates` : 'Save template';
  if (open) setTemplateTitle('');
  const target = focus ? document.querySelector(focus) : null;
  if (target) target.focus();
}

function customerEditor(c, i) {
  const n = i + 2; // the first customer is Template name and To, above
  const item = el('li', 'cust-item');
  const box = (key, placeholder, label) => {
    const input = document.createElement('input');
    input.type = 'text';
    input.className = `cust-${key}`;
    input.autocomplete = 'off';
    if (key === 'name') input.maxLength = 60;
    else input.spellcheck = false;
    input.placeholder = placeholder;
    input.value = c[key];
    input.dataset.at = String(i + 1);
    input.setAttribute('aria-label', label);
    input.addEventListener('input', () => {
      c[key] = input.value;
      clearTplError();
    });
    return input;
  };
  item.append(el('span', 'cust-num', String(n)), box('name', 'Template name', `Customer ${n}: template name`), box('to', 'To', `Customer ${n}: To`),
    iconButton(X_SVG, `Remove customer ${n}`, () => removeCustomer(i)));
  return item;
}

function addCustomer() {
  if (1 + customersDraft.length >= MAX_CUSTOMERS) return;
  customersDraft.push({ name: '', to: '' });
  clearTplError();
  renderCustomers('#cust-list .cust-item:last-child .cust-name');
}

function removeCustomer(i) {
  customersDraft.splice(i, 1);
  clearTplError();
  const left = customersDraft.length;
  renderCustomers(left ? `#cust-list .cust-item:nth-child(${Math.min(i, left - 1) + 1}) .cust-name` : '#cust-add');
}

/** Cells copied from Excel: a line for each customer (name, then To), or null for one ordinary value. */
function pastedRows(text) {
  const lines = String(text || '').replace(/\r\n?/g, '\n').split('\n');
  while (lines.length && !lines[lines.length - 1].trim()) lines.pop(); // Excel ends with a line break
  if (lines.length < 2 && !lines.some((line) => line.includes('\t'))) return null;
  const cell = (value) => {
    const v = value.trim();
    return /^"[\s\S]*"$/.test(v) ? v.slice(1, -1).replace(/""/g, '"').trim() : v;
  };
  return lines.filter((line) => line.trim()).map((line) => line.split('\t').map(cell));
}

/** Pasting several customers into a new template's name or To fills a row for each (Add Customer). */
function onCustomerPaste(event) {
  if (!editing || editing.id) return;
  const input = event.target;
  let key = input.id === 'tpl-name' || input.classList.contains('cust-name') ? 'name'
    : input.id === 'tpl-to' || input.classList.contains('cust-to') ? 'to' : '';
  if (!key) return;
  const rows = pastedRows(event.clipboardData ? event.clipboardData.getData('text/plain') : '');
  if (!rows || !rows.length) return;
  event.preventDefault();
  const has = (col) => rows.some((cells) => String(cells[col] || '').includes('@'));
  if (key === 'to' && rows.some((cells) => cells.length > 1) && has(1) && !has(0)) key = 'name'; // names and addresses, pasted into To
  const mail = key === 'name' ? 1 : 0; // the column with the addresses
  if (rows.length > 1 && rows[0][mail] && !rows[0][mail].includes('@') && rows.slice(1).some((cells) => String(cells[mail] || '').includes('@'))) {
    rows.shift(); // a heading, like Customer / Email
  }
  const start = Number(input.dataset.at || 0);
  let last = start;
  let cut = 0;
  rows.forEach((cells, i) => {
    const at = start + i;
    if (at >= MAX_CUSTOMERS) {
      cut += 1;
      return;
    }
    while (customersDraft.length < at) customersDraft.push({ name: '', to: '' });
    const name = key === 'name' ? String(cells[0] || '').slice(0, 60) : null;
    const to = key === 'name' ? (cells.length > 1 ? cells[1] : null) : String(cells[0] || '');
    if (at === 0) {
      if (name !== null) $('tpl-name').value = name;
      if (to !== null) $('tpl-to').value = to;
    } else {
      const c = customersDraft[at - 1];
      if (name !== null) c.name = name;
      if (to !== null) c.to = to;
    }
    last = at;
  });
  clearTplError();
  renderCustomers(last === 0 ? `#${input.id || 'tpl-name'}` : `#cust-list .cust-item:nth-child(${last}) .cust-${key}`);
  if (cut) $('tpl-error').textContent = `Up to ${MAX_CUSTOMERS} templates at a time, so the last ${plural(cut, 'line')} ${cut === 1 ? "wasn't" : "weren't"} added.`;
  log(`Templates: pasted ${plural(rows.length - cut, 'customer')}`);
}

/** Customers 2 on: each needs a name and addresses that look right, and no two can share a name. Marks the box to fix. */
function customersProblem(first) {
  const all = [{ name: first.name, to: first.to, at: 0 }, ...customersDraft.map((c, i) => ({ name: c.name.trim(), to: c.to.trim(), at: i + 1 }))];
  const mark = (at, key) => {
    const node = at ? document.querySelector(`#cust-list .cust-item:nth-child(${at}) .cust-${key}`) : $(key === 'name' ? 'tpl-name' : 'tpl-to');
    if (!node) return;
    node.setAttribute('aria-invalid', 'true');
    node.focus();
  };
  for (const c of all.slice(1)) {
    if (!c.name) {
      mark(c.at, 'name');
      return `Customer ${c.at + 1} needs a template name.`;
    }
    const bad = badAddress(c.to);
    if (bad) {
      mark(c.at, 'to');
      return `Customer ${c.at + 1}'s To: "${bad}" doesn't look like an email address.`;
    }
  }
  const seen = new Set();
  for (const c of all) {
    const same = c.name.toLowerCase();
    if (seen.has(same)) {
      mark(c.at, 'name');
      return `Two customers are named "${c.name}". Give each one its own name.`;
    }
    seen.add(same);
  }
  return '';
}

/** "A, B and C", or "A, B, C and 4 more" for a long list. */
function andList(names, most = 4) {
  if (names.length <= 1) return names.join('');
  if (names.length > most) return `${names.slice(0, most - 1).join(', ')} and ${names.length - most + 1} more`;
  return `${names.slice(0, -1).join(', ')} and ${names[names.length - 1]}`;
}

function upsert(list, item) {
  const at = list.findIndex((x) => x.id === item.id);
  if (at >= 0) list[at] = item;
  else list.push(item);
}

/** Saves the admin's unpublished team changes: { templates }, { azure }, { rateCon } and so on. The rest stays as it is. */
async function saveTeamDraft(changes) {
  if (!team.draft) team.draftBase = draftBase(team.published); // what these changes start from (0.26)
  const base = team.draft || team.published || cleanTeam({});
  const kept = base.admins && base.admins.length ? base.admins : [team.me].filter(Boolean);
  const admins = Array.isArray(changes.admins) && changes.admins.length ? changes.admins : kept; // Team admins changes them
  const draft = { ...cleanTeam(base), ...changes, v: 1, updated: Date.now(), by: team.me, admins };
  await writeRoaming(DRAFT_KEY, { ...draft, base: team.draftBase }); // (the console's are kept in the browser)
  team.draft = draft;
  team.justPublished = false;
  renderTeamMenu();
}

// ---- Two admins at once (0.26, #53). Unpublished changes are a whole copy of the team's templates and
// settings, kept in the browser they were made in, with what they started from (their base): a published
// version, and a fingerprint of each template and setting. Each team.json lists the versions it was built
// on (its history), so a console can tell an older copy of the site from a newer one, and its own last
// publish (sent) from someone else's. Publish to team, and opening the console, add your changes to
// whatever's been published since instead of replacing it; when you and another admin both changed the
// same template or setting, Publish to team asks which to keep.

const SENT_KEY = 'teamSent';  // what this browser last published, until the site has it
const HISTORY_MAX = 30;       // versions a team.json remembers it was built on

/** The settings taken one by one (templates go by their id; admins and rate cons by who's added and taken off). */
const MERGED_SETTINGS = ['azure', 'repTemplates', 'receiptWords', 'usage', 'sentWith', 'emailLimit', 'timeSaved'];

/** JSON with its keys in order, so the same template or setting always reads the same. */
function stableJson(value) {
  if (Array.isArray(value)) return `[${value.map(stableJson).join(',')}]`;
  if (value && typeof value === 'object') {
    return `{${Object.keys(value).sort().map((key) => `${JSON.stringify(key)}:${stableJson(value[key])}`).join(',')}}`;
  }
  return JSON.stringify(value === undefined ? null : value);
}

/** A short fingerprint of a template or setting ('' for none): FNV-1a of its JSON, and its length. */
function itemPrint(value) {
  if (value === undefined || value === null) return '';
  const text = stableJson(value);
  let hash = 0x811c9dc5;
  for (let i = 0; i < text.length; i++) {
    hash ^= text.charCodeAt(i);
    hash = Math.imul(hash, 0x01000193);
  }
  return `${(hash >>> 0).toString(36)}.${text.length.toString(36)}`;
}

/** A version's own time, then the times of the versions it was built on, newest first. */
function lineage(version) {
  if (!version) return [];
  if (version.history && version.history.length) return version.history;
  return version.updated ? [version.updated] : [];
}

/** Whether version `a` was built on version `b` (or is it). */
function builtOn(a, b) {
  return !!a && !!b && (a.updated === b.updated || lineage(a).includes(b.updated));
}

/**
 * Whether version `a` is `b` or one `b` was built on. Two versions where neither was built on the other
 * are on different lines (say, a file made from an older copy and uploaded later), so neither is earlier;
 * only for `b` from before 0.26 (no history) do their times decide.
 */
function isSameOrEarlier(a, b) {
  if (!a || !b) return false;
  if (builtOn(b, a)) return true;
  if (builtOn(a, b)) return false;
  const known = b.history && b.history.length ? b.history : null;
  if (known) return known.length >= HISTORY_MAX && a.updated < known[known.length - 1]; // (older than all b remembers)
  return a.updated < b.updated;
}

/** What unpublished changes start from: a published version, and each template's and setting's fingerprint. */
function draftBase(from) {
  const data = from || cleanTeam({});
  const prints = {};
  for (const t of data.templates) prints[`t:${t.id}`] = itemPrint(t);
  for (const name of MERGED_SETTINGS) prints[`s:${name}`] = itemPrint(data[name]);
  for (const e of data.editors || []) prints[`e:${e.email}`] = itemPrint(e); // template admins, by address (0.28)
  return {
    updated: data.updated || 0,
    by: data.by || '',
    history: (data.history || []).slice(0, HISTORY_MAX), // (none for versions from before 0.26)
    prints,
    admins: data.admins.slice(),
    rateCons: rcFiles(data.rateCon).map((file) => file.id),
  };
}

function cleanHistory(value) {
  return Array.isArray(value) ? value.map(Number).filter((n) => Number.isFinite(n) && n > 0).slice(0, HISTORY_MAX) : [];
}

function cleanBase(value) {
  if (!value || typeof value !== 'object' || !value.prints || typeof value.prints !== 'object') return null;
  return {
    updated: Number(value.updated) || 0,
    by: String(value.by || ''),
    history: cleanHistory(value.history),
    prints: Object.fromEntries(Object.entries(value.prints).map(([key, print]) => [String(key), String(print || '')])),
    admins: Array.isArray(value.admins) ? value.admins.map((a) => String(a).toLowerCase().trim()).filter(Boolean) : [],
    rateCons: Array.isArray(value.rateCons) ? value.rateCons.map(String) : [],
  };
}

/**
 * What this browser last published: { base (that version), parent (the version it was built on),
 * team (that version itself, when it went straight to GitHub, so it's live) }.
 */
function cleanSent(value) {
  if (!value || typeof value !== 'object') return null;
  const base = cleanBase(value.base);
  if (!base) return null;
  return { base, parent: cleanBase(value.parent) || draftBase(null), team: value.team && Array.isArray(value.team.templates) ? cleanTeam(value.team) : null };
}

/** Keeps this browser's unpublished changes (with their base) and what it last published. */
async function storeDraft() {
  try {
    await writeRoaming(DRAFT_KEY, team.draft ? { ...team.draft, base: team.draftBase } : null);
    await writeRoaming(SENT_KEY, team.sent || null);
  } catch (error) {
    log(`Team: couldn't keep the changes in this browser (${error.message})`);
  }
}

/** Whether two versions of the team differ anywhere (templates, settings, admins or rate cons). */
function teamDiffers(a, b) {
  const one = draftBase(a);
  const two = draftBase(b);
  const keys = new Set([...Object.keys(one.prints), ...Object.keys(two.prints)]);
  for (const key of keys) if ((one.prints[key] || '') !== (two.prints[key] || '')) return true;
  const same = (x, y) => x.length === y.length && x.every((item) => y.includes(item));
  return !same(one.admins, two.admins) || !same(one.rateCons, two.rateCons);
}

/**
 * Adds the changes in `draft` (made from `base`) to `latest`, a version published since. Returns
 * { team, base, conflicts }: the team with both admins' changes (yours where you both changed the
 * same thing, until you pick), what it's based on now, and the things you both changed:
 * [{ key ('t:<id>' or 's:<setting>'), mine, theirs }] (null: deleted, or off). The things you both
 * changed keep their old fingerprints in the new base, so Publish to team still asks about them.
 */
function rebaseTeam(draft, base, latest) {
  const conflicts = [];
  const pick = (key, mine, theirs) => {
    const was = base.prints[key] || '';
    const my = itemPrint(mine);
    const their = itemPrint(theirs);
    if (my === was) return theirs;                    // you didn't change it: as published now
    if (their === was || their === my) return mine;  // only you changed it (or you both made the same change)
    conflicts.push({ key, mine, theirs });            // you both changed it
    return mine;
  };
  // Templates, by id: in the published order, then any of yours that are new
  const mine = new Map(draft.templates.map((t) => [t.id, t]));
  const theirs = new Map(latest.templates.map((t) => [t.id, t]));
  const inBase = Object.keys(base.prints).filter((key) => key.startsWith('t:')).map((key) => key.slice(2));
  const kept = new Map();
  for (const id of new Set([...theirs.keys(), ...mine.keys(), ...inBase])) {
    const result = pick(`t:${id}`, mine.get(id) || null, theirs.get(id) || null);
    if (result) kept.set(id, result);
  }
  const order = [...new Set([...theirs.keys(), ...mine.keys()])].filter((id) => kept.has(id));
  const merged = { ...cleanTeam(latest), templates: order.map((id) => kept.get(id)), updated: draft.updated, by: draft.by };
  for (const name of MERGED_SETTINGS) {
    const result = pick(`s:${name}`, draft[name], latest[name]);
    merged[name] = result === undefined ? null : result;
  }
  // Template admins (0.28), by address, like templates: added, taken off or given a new key
  const myEditors = new Map((draft.editors || []).map((e) => [e.email, e]));
  const theirEditors = new Map((latest.editors || []).map((e) => [e.email, e]));
  const editorsBefore = Object.keys(base.prints).filter((key) => key.startsWith('e:')).map((key) => key.slice(2));
  const keptEditors = new Map();
  for (const email of new Set([...theirEditors.keys(), ...myEditors.keys(), ...editorsBefore])) {
    const result = pick(`e:${email}`, myEditors.get(email) || null, theirEditors.get(email) || null);
    if (result) keptEditors.set(email, result);
  }
  merged.editors = [...new Set([...theirEditors.keys(), ...myEditors.keys()])].filter((email) => keptEditors.has(email)).map((email) => keptEditors.get(email));
  // Admins: the published list, less any you took off, plus any you added (never none)
  const added = draft.admins.filter((a) => !base.admins.includes(a));
  const removed = base.admins.filter((a) => !draft.admins.includes(a));
  const admins = [...new Set([...latest.admins.filter((a) => !removed.includes(a)), ...added])].slice(0, MAX_ADMINS);
  merged.admins = admins.length ? admins : latest.admins.length ? latest.admins : draft.admins;
  // Rate cons: the published ones, less any you removed, plus any you added
  const myFiles = rcFiles(draft.rateCon);
  const gone = base.rateCons.filter((id) => !myFiles.some((file) => file.id === id));
  const files = [...rcFiles(latest.rateCon).filter((file) => !gone.includes(file.id)), ...myFiles.filter((file) => !base.rateCons.includes(file.id))];
  merged.rateCon = rcSetting(files.filter((file, i) => files.findIndex((other) => other.id === file.id) === i).slice(0, RC.sampleFiles));
  const next = draftBase(latest);
  for (const conflict of conflicts) next.prints[conflict.key] = base.prints[conflict.key] || '';
  return { team: merged, base: next, conflicts };
}

/** Takes theirs for one of the things you both changed. */
function takeTheirs(merged, conflict) {
  const [kind, name] = [conflict.key.slice(0, 1), conflict.key.slice(2)];
  if (kind === 's') {
    merged[name] = conflict.theirs;
    return;
  }
  if (kind === 'e') { // a template admin
    const list = merged.editors || (merged.editors = []);
    const at = list.findIndex((e) => e.email === name);
    if (conflict.theirs && at >= 0) list[at] = conflict.theirs;
    else if (conflict.theirs) list.push(conflict.theirs);
    else if (at >= 0) list.splice(at, 1);
    return;
  }
  const at = merged.templates.findIndex((t) => t.id === name);
  if (conflict.theirs && at >= 0) merged.templates[at] = conflict.theirs;
  else if (conflict.theirs) merged.templates.push(conflict.theirs);
  else if (at >= 0) merged.templates.splice(at, 1);
}

const SETTING_NAMES = {
  azure: 'Attach automatically',
  repTemplates: "Reps' own templates",
  receiptWords: 'Accessorial file names',
  usage: 'Usage counts',
  sentWith: 'Sent with restack',
  emailLimit: 'Email size limit',
  timeSaved: 'Time saved minutes',
};

/** How one of the things you both changed reads in the dialog: { what, mine, theirs }. */
function describeConflict(conflict) {
  if (conflict.key.startsWith('t:')) {
    const t = conflict.mine || conflict.theirs;
    return { what: `Template "${t.name}"`, mine: conflict.mine ? 'edited' : 'deleted', theirs: conflict.theirs ? 'edited' : 'deleted' };
  }
  if (conflict.key.startsWith('e:')) { // (both of you changed a template admin: one key each, or taken off)
    const show = (entry, whose) => (entry ? `Templates only, with the key ${whose} made` : 'not a template admin');
    return { what: `Admin ${conflict.key.slice(2)}`, mine: show(conflict.mine, 'you'), theirs: show(conflict.theirs, 'they') };
  }
  const name = conflict.key.slice(2);
  const show = (value) => {
    if (name === 'emailLimit') return `${value || EMAIL_MB} MB`;
    if (name === 'timeSaved') return `${(value || MINUTES_START).email} min per email, ${(value || MINUTES_START).pdf} per saved PDF`;
    if (name === 'receiptWords') return (value || DEFAULT_RECEIPT_WORDS).join(', ') || 'no words';
    if (name === 'azure' || name === 'usage') return value ? `on (${String(value.url).replace(/^https?:\/\//, '').split('/')[0]})` : 'off';
    return value ? 'on' : 'off';
  };
  return { what: SETTING_NAMES[name] || name, mine: show(conflict.mine), theirs: show(conflict.theirs) };
}

/** Who published a version, for the console's words: their address, or "another admin". */
function whoPublished(data) {
  return data && data.by ? data.by : 'another admin';
}

/**
 * The dialog for the things two admins both changed: one choice each (yours or theirs). Resolves to
 * Map(key → 'mine' | 'theirs'), or null for Cancel (nothing's published).
 */
function askMergeChoices(conflicts, latest) {
  const dialog = $('merge-dialog');
  const who = whoPublished(latest);
  if (!dialog || typeof dialog.showModal !== 'function') { // (an old browser) yours, if you say so
    const ok = window.confirm(`${who} changed ${plural(conflicts.length, 'thing')} you changed too. OK publishes yours over theirs; Cancel publishes nothing.`);
    return Promise.resolve(ok ? new Map(conflicts.map((c) => [c.key, 'mine'])) : null);
  }
  const when = latest.updated ? new Date(latest.updated).toLocaleString(undefined, { month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit' }) : '';
  $('merge-title').textContent = conflicts.length === 1 ? 'You both changed this' : 'You both changed these';
  $('merge-text').textContent = `${who} published changes${when ? ` ${when}` : ''}, after you started yours. Everything else either of you changed goes in. For ${conflicts.length === 1 ? 'this' : 'these'}, pick which to keep.`;
  const list = $('merge-list');
  list.textContent = '';
  conflicts.forEach((conflict, i) => {
    const words = describeConflict(conflict);
    const row = el('li', 'merge-row');
    const what = el('span', 'merge-what', words.what);
    what.id = `merge-what-${i}`;
    const choices = el('span', 'merge-choices');
    choices.setAttribute('role', 'radiogroup');
    choices.setAttribute('aria-labelledby', what.id);
    for (const [value, label] of [['mine', `Yours: ${words.mine}`], ['theirs', `${who}'s: ${words.theirs}`]]) {
      const option = el('label', 'merge-choice');
      const radio = document.createElement('input');
      radio.type = 'radio';
      radio.name = `merge-${i}`;
      radio.value = value;
      radio.dataset.key = conflict.key;
      option.append(radio, el('span', '', label));
      choices.append(option);
    }
    row.append(what, choices);
    list.append(row);
  });
  const go = $('merge-publish');
  const picked = () => conflicts.every((c, i) => list.querySelector(`input[name="merge-${i}"]:checked`));
  go.disabled = true;
  return new Promise((resolve) => {
    const onChange = () => { go.disabled = !picked(); };
    const finish = (value) => {
      list.removeEventListener('change', onChange);
      go.removeEventListener('click', onGo);
      $('merge-cancel').removeEventListener('click', onCancel);
      dialog.removeEventListener('cancel', onCancel);
      if (dialog.open) dialog.close();
      resolve(value);
    };
    const onGo = (event) => {
      event.preventDefault();
      if (!picked()) return;
      finish(new Map([...list.querySelectorAll('input:checked')].map((radio) => [radio.dataset.key, radio.value])));
    };
    const onCancel = (event) => {
      event.preventDefault();
      finish(null);
    };
    list.addEventListener('change', onChange);
    go.addEventListener('click', onGo);
    $('merge-cancel').addEventListener('click', onCancel);
    dialog.addEventListener('cancel', onCancel); // Esc
    dialog.showModal();
    const first = list.querySelector('input');
    if (first) first.focus();
  });
}

/**
 * Which version your changes are counted from, against `latest` (the team as published now): your last
 * publish, if `latest` was built on it (only what you changed since is yours); the version that publish was
 * built on, if a version not built on it replaced it (so its changes are yours again); else their own base.
 */
function baseFor(latest) {
  const sent = team.sent;
  if (sent && latest) {
    if (builtOn(latest, sent.base)) return sent.base;
    if (sent.team && !isSameOrEarlier(latest, sent.base)) return sent.parent;
  }
  return team.draftBase || draftBase(team.published);
}

/**
 * Your changes added to `latest`, the team as it's published now: { team, parent (the version it's built
 * on), others (who else's changes went in, if anyone's) }, or null when you cancelled at the question.
 * `remembered` keeps your picks, so trying again (GitHub turned a try away) only asks about anything new.
 */
async function mergeWithLatest(latest, remembered, onlyTemplates = false) {
  const sent = team.sent;
  const replaced = !!(sent && sent.team && latest && !builtOn(latest, sent.base) && !isSameOrEarlier(latest, sent.base));
  let draft = team.draft || (replaced ? sent.team : null) || team.published;
  // A template admin publishes only templates: everything else is as published now, so nothing else is asked about
  if (onlyTemplates && latest) draft = { ...cleanTeam(latest), templates: draft.templates, updated: draft.updated, by: draft.by };
  const base = baseFor(latest);
  if (!latest) return { team: draft, parent: base, others: '' }; // nothing published yet
  if (latest.updated !== base.updated && isSameOrEarlier(latest, base)) return { team: draft, parent: base, others: '' }; // an older copy: yours as they are
  const result = rebaseTeam(draft, base, latest);
  if (result.conflicts.length) {
    const known = (conflict) => {
      const pick = remembered.get(conflict.key);
      return pick && pick.theirs === itemPrint(conflict.theirs) && pick.mine === itemPrint(conflict.mine) ? pick.choice : ''; // (ask again if either changed)
    };
    const ask = result.conflicts.filter((conflict) => !known(conflict));
    const choices = ask.length ? await askMergeChoices(ask, latest) : new Map();
    if (!choices) return null;
    for (const conflict of result.conflicts) {
      const choice = known(conflict) || choices.get(conflict.key) || 'mine';
      remembered.set(conflict.key, { theirs: itemPrint(conflict.theirs), mine: itemPrint(conflict.mine), choice });
      if (choice === 'theirs') takeTheirs(result.team, conflict);
    }
    log(`Publish: you both changed ${plural(result.conflicts.length, 'thing')}; kept yours for ${result.conflicts.filter((c) => remembered.get(c.key).choice === 'mine').length}`);
  }
  const others = latest.updated !== base.updated && latest.by && latest.by !== team.me ? latest.by : '';
  return { team: result.team, parent: latest, others };
}

/**
 * After Publish: what was published is remembered (sent) until the site has it. Published straight to
 * GitHub, it's live, so nothing's left to publish, unless you saved changes while it was publishing (they
 * go on top of it). Downloaded, it isn't live until you upload it, so the changes stay waiting to publish.
 */
async function afterPublish(payload, merged, snapshot, live) {
  const published = cleanTeam(payload);
  const parent = merged.parent && merged.parent.prints ? merged.parent : draftBase(merged.parent);
  team.sent = { base: draftBase(published), parent, team: live ? published : null };
  const later = team.draft && team.draft !== snapshot ? team.draft : null; // saved while it was publishing
  const onTop = later ? rebaseTeam(later, draftBase(snapshot || published), published).team : null;
  if (live) {
    team.published = published;
    team.draft = onTop;
    team.draftBase = onTop ? draftBase(published) : null;
  } else {
    team.draft = onTop || published;
    team.draftBase = parent;
  }
  team.justPublished = !later;
  await storeDraft();
}

/** After Publish added another admin's changes: the lists and cards show them, and an open template catches up (unless you're editing it). */
function showMergedTeam() {
  if (!CONSOLE) return;
  if (editing && editing.scope === 'team' && editing.id) {
    const now = teamTemplates().find((t) => t.id === editing.id);
    if (!now && !templateFormChanged()) {
      editing = null;
      formSnapshot = '';
    } else if (now && !templateFormChanged()) {
      editTemplate('team', now.id);
    }
  }
  renderConsole();
}

/** Another tab of the console saved or published: this one catches up. */
function watchOtherTabs() {
  window.addEventListener('storage', (event) => {
    if (![`${STORE_PREFIX}${DRAFT_KEY}`, `${STORE_PREFIX}${SENT_KEY}`].includes(event.key)) return;
    const stored = readRoaming(DRAFT_KEY);
    team.draft = stored && Array.isArray(stored.templates) ? cleanTeam(stored) : null;
    team.draftBase = team.draft ? cleanBase(stored.base) || draftBase(team.published) : null;
    team.sent = cleanSent(readRoaming(SENT_KEY));
    if (team.sent && team.sent.team && !isSameOrEarlier(team.sent.base, team.published)) team.published = team.sent.team;
    team.justPublished = false;
    log('Admin console: caught up with another tab');
    showMergedTeam();
    renderPublishBox();
  });
}

async function onTemplateSubmit(event) {
  event.preventDefault();
  if (!editing) return;
  const before = editing.id ? (editing.scope === 'team' ? teamTemplates() : state.myTemplates).find((x) => x.id === editing.id) : null;
  const data = {
    id: editing.id || newId(),
    name: $('tpl-name').value.trim(),
    to: $('tpl-to').value.trim(),
    cc: $('tpl-cc').value.trim(),
    body: $('tpl-message').value.replace(/\s+$/, ''),
    file: $('tpl-file').value.trim().replace(/\.pdf$/i, '') || '{load}',
    accOnly: $('tpl-acc-only').checked,
    noLumper: $('tpl-no-lumper').checked,
    accSeparate: $('tpl-acc-sep').checked,
    accTo: $('tpl-acc-to').value.trim(),
    accCc: $('tpl-acc-cc').value.trim(),
    accBody: $('tpl-acc-message').value.replace(/\s+$/, ''),
    stopFiles: $('tpl-stop-files').checked,
    lumperSeparate: $('tpl-lumper-sep').checked,
    lumperName: before ? receiptName(before) : NEW_TEMPLATE.lumperName, // (no longer asked: the accessorial file is named for the picks)
    receiptNamed: true,
    questions: null,
  };
  clearTplError();
  const problem = templateProblem(data) || (editing.id ? '' : customersProblem(data)) || questionsProblem(qDraft);
  if (problem) {
    $('tpl-error').textContent = problem;
    return;
  }
  data.questions = cleanQuestions(qDraft);
  // Add Customer: a template for each customer, each its own copy of everything but the name and To
  const made = [data];
  if (!editing.id) {
    const ids = new Set([data.id]);
    for (const c of customersDraft) {
      let id = newId();
      while (ids.has(id)) id = newId();
      ids.add(id);
      made.push({ ...data, id, name: c.name.trim().slice(0, 60), to: c.to.trim(), questions: data.questions ? JSON.parse(JSON.stringify(data.questions)) : data.questions });
    }
  }
  try {
    if (editing.scope === 'mine') {
      const list = state.myTemplates.slice();
      for (const t of made) upsert(list, t);
      await writeRoaming(MY_TEMPLATES_KEY, list);
      state.myTemplates = list;
    } else {
      const list = teamTemplates().slice();
      for (const t of made) upsert(list, t);
      await saveTeamDraft({ templates: list });
    }
  } catch (error) {
    $('tpl-error').textContent = `Couldn't save ${made.length > 1 ? 'them' : 'it'}: ${error.message}`;
    return;
  }
  const whose = editing.scope === 'team' ? 'team' : 'my';
  const names = made.map((t) => t.name);
  log(made.length > 1
    ? `Templates: saved ${made.length} ${whose} templates at once (${names.map((name) => `"${name}"`).join(', ')})`
    : `Templates: saved ${whose} template "${data.name}"`);
  customersDraft = [];
  if (CONSOLE) {
    editing = { scope: editing.scope, id: data.id }; // stays open (the first, if there were several), now saved
    $('tpl-delete').hidden = false;
    $('tpl-delete').textContent = 'Delete this template';
    $('tpl-duplicate').hidden = false;
    renderCustomers();
    setTemplateTitle(data.name);
    formSnapshot = templateFormState();
    renderTemplateSheet();
    consoleNote(made.length > 1
      ? `Saved ${made.length} templates: ${andList(names)}. ${publishWhere()} so your reps get them.`
      : `Saved "${data.name}". ${publishWhere()} so your reps get it.`, 'ok');
    return;
  }
  editing = null;
  formSnapshot = '';
  renderTemplateSheet();
}

async function onTemplateDelete() {
  if (!editing || !editing.id) return;
  if (Date.now() - deleteArmed > 4000) { // ask twice, since there's no undo
    deleteArmed = Date.now();
    $('tpl-delete').textContent = 'Click again to delete';
    return;
  }
  const { scope, id } = editing;
  try {
    if (scope === 'mine') {
      const list = state.myTemplates.filter((t) => t.id !== id);
      await writeRoaming(MY_TEMPLATES_KEY, list);
      state.myTemplates = list;
    } else {
      await saveTeamDraft({ templates: teamTemplates().filter((t) => t.id !== id) });
    }
  } catch (error) {
    $('tpl-error').textContent = `Couldn't delete it: ${error.message}`;
    return;
  }
  log(`Templates: deleted a ${scope === 'team' ? 'team' : 'personal'} template`);
  editing = null;
  formSnapshot = '';
  renderTemplateSheet();
  if (CONSOLE) consoleNote(`Deleted. ${publishWhere()} to take it away from your reps too.`, 'ok');
}

const PUBLISHED_NOTE_MS = 5000; // "Published to Restack." shows this long after publishing, then goes away on its own (0.28.4: it named the repository)
const PUBLISHED_TEXT = 'team.json downloaded. Upload it to your GitHub repository (Add file → Upload files → Commit changes). If it saved as "team (1).json", rename it to team.json first. Reps get the changes the next time they open the panel.';

/** Encrypts the team templates and settings with the team key and downloads team.json to upload to GitHub. */
let publishing = false; // Publish to team is reading, asking or committing

/**
 * Publish to team: reads what's published now, adds your changes to it (asking about anything another
 * admin changed too), then commits team.json to GitHub, or downloads it to upload.
 */
async function onPublish() {
  const source = team.draft || team.published;
  if (!source || !team.key || publishing) return;
  if (!team.me) {
    const why = "Couldn't read your email address from Outlook, so this can't be published.";
    renderPublishBox();
    teamNote(why, 'error');
    return;
  }
  publishing = true;
  if (CONSOLE) $('con-publish').disabled = true;
  try {
    await publishMerged();
  } finally {
    publishing = false;
    renderPublishBox();
  }
}

/**
 * How Publish to team gets team.json onto GitHub: 'github' (a token here), 'function' (Restack Usage, with the
 * admin key), 'download', or 'templates' (a template admin: Restack Usage, with their own key; 0.28).
 */
function publishRoute() {
  if (templatesOnly()) return 'templates';
  if (githubReady()) return 'github';
  return functionPublishReady() ? 'function' : 'download';
}

async function publishMerged() {
  if (templatesOnly()) {
    await publishTemplatesOnly();
    return;
  }
  const remembered = new Map(); // your picks, if GitHub turns a try away and it reads again
  let route = publishRoute();
  let fellBack = ''; // why Restack Usage couldn't publish, when it downloads instead
  for (let attempt = 1; ; attempt++) {
    let latest;
    try {
      latest = route === 'function' ? await readFunctionTeam() : await readLatestTeam();
    } catch (error) {
      if (route === 'function' && (error.notSetUp || error.unreachable)) { // (its Publish part isn't there yet): the file downloads as before
        const why = error.userMessage || error.message;
        fellBack = error.unreachable ? "Couldn't reach your Restack Usage function" : `Your Restack Usage function can't publish yet (${why})`;
        log(`Publish: Restack Usage can't publish (${why}); team.json downloads instead`);
        route = 'download';
        attempt -= 1;
        continue;
      }
      const where = route === 'function' ? ' (Team settings → Tokens/Keys → Usage counts has the admin key.)' : githubReady() ? ' (Team settings → Tokens/Keys → Publishing has the token.)' : '';
      consoleNote(`Couldn't check what's published now: ${error.userMessage || error.message}. Nothing changed for your team.${where}`, 'error');
      return;
    }
    const snapshot = team.draft; // (changes saved while it publishes go on top of what's published)
    const merged = await mergeWithLatest(latest.team, remembered);
    if (!merged) {
      consoleNote('Not published. Your changes are still here, and nothing changed for your team.');
      return;
    }
    const updated = Date.now();
    const admins = merged.team.admins.length ? merged.team.admins : [team.me];
    const history = [updated, ...lineage(merged.parent)].slice(0, HISTORY_MAX); // (what this version was built on)
    const payload = { ...cleanTeam(merged.team), v: 1, updated, by: team.me, admins, history };
    const text = await encryptTeam(payload, team.key);
    const others = merged.others ? ` It has the changes ${merged.others} published too.` : '';
    if (route === 'github' || route === 'function') {
      consoleNote('Publishing to Restack…');
      let where;
      try {
        where = route === 'github' ? await publishToGithub(text, latest) : await publishThroughFunction(text, latest);
      } catch (error) {
        if (error.conflict && attempt < 3) continue; // someone published at the same moment: again, with theirs
        const how = route === 'github' ? 'to GitHub' : 'through Restack Usage';
        const fix = route === 'github' ? 'Team settings → Tokens/Keys → Publishing has the token.' : 'Team settings → Tokens/Keys → Usage counts has the admin key.';
        consoleNote(`Couldn't publish ${how}: ${error.userMessage || error.message}. Nothing changed for your team. (${fix})`, 'error');
        return;
      }
      await afterPublish(payload, merged, snapshot, true);
      team.publishedVia = route;
      log(`Team: published ${plural(payload.templates.length, 'template')} ${route === 'github' ? 'to GitHub' : 'through Restack Usage'} (${where.repo}, ${where.branch})${merged.others ? `, with ${merged.others}'s changes` : ''}`);
      showMergedTeam();
      renderPublishBox();
      consoleNote(`Published to Restack.${others}`, 'ok', PUBLISHED_NOTE_MS);
      return;
    }
    downloadText(text, TEAM_FILE, 'application/json');
    await afterPublish(payload, merged, snapshot, false);
    team.publishedVia = 'download';
    log(`Team: published ${plural(payload.templates.length, 'template')} (team.json downloaded)${merged.others ? `, with ${merged.others}'s changes` : ''}`);
    showMergedTeam();
    renderPublishBox();
    teamNote(fellBack ? `${fellBack}, so ${PUBLISHED_TEXT.replace(/^team\.json/, 'team.json was')}${others}` : `${PUBLISHED_TEXT}${others}`, fellBack ? 'error' : 'ok');
    return;
  }
}

/**
 * Publish to team for a template admin (0.28): through the Restack Usage function, with their own key.
 * team.json goes up as it's published now with only the templates changed (theirs added to anyone else's),
 * since the function turns away anything more.
 */
async function publishTemplatesOnly() {
  if (!templateKey()) {
    consoleNote(keyNote(), 'error');
    return;
  }
  if (!publishFunctionUrl()) {
    consoleNote("Your team's Restack Usage function isn't set up yet, so template admins can't publish. A Full admin sets it up. Your changes are kept here.", 'error');
    return;
  }
  const leftOut = nonTemplateChanges() ? ' Only your templates went in: other changes need a Full admin.' : '';
  const remembered = new Map(); // your picks, if the function turns a try away and it reads again
  for (let attempt = 1; ; attempt++) {
    let latest;
    try {
      latest = await readFunctionTeam();
    } catch (error) {
      consoleNote(`Couldn't check what's published now: ${templatesProblem(error)}. Nothing changed for your team.`, 'error');
      return;
    }
    if (!latest.team) {
      consoleNote("Nothing's published yet. A Full admin publishes your team's first templates.", 'error');
      return;
    }
    const snapshot = team.draft;
    const merged = await mergeWithLatest(latest.team, remembered, true);
    if (!merged) {
      consoleNote('Not published. Your changes are still here, and nothing changed for your team.');
      return;
    }
    const updated = Math.max(Date.now(), (latest.team.updated || 0) + 1); // (after the copy published now, whatever this computer's clock says: the function checks)
    const history = [updated, ...lineage(latest.team)].slice(0, HISTORY_MAX); // (built on the copy published now)
    const payload = { ...latest.raw, templates: merged.team.templates, updated, by: team.me, history };
    const text = await encryptTeam(payload, team.key);
    consoleNote('Publishing to Restack…');
    let where;
    try {
      where = await publishThroughFunction(text, latest);
    } catch (error) {
      if (error.conflict && attempt < 3) continue; // someone published at the same moment: again, with theirs
      consoleNote(`Couldn't publish: ${templatesProblem(error)}. Nothing changed for your team.`, 'error');
      return;
    }
    await afterPublish(payload, { ...merged, parent: latest.team }, snapshot, true);
    team.publishedVia = 'function';
    log(`Team: published ${plural(payload.templates.length, 'template')} as a template admin, through Restack Usage (${where.repo}, ${where.branch})${merged.others ? `, with ${merged.others}'s changes` : ''}`);
    showMergedTeam();
    renderPublishBox();
    const others = merged.others ? ` It has the changes ${merged.others} published too.` : '';
    consoleNote(`Published to Restack.${others}${leftOut}`, 'ok', leftOut ? 0 : PUBLISHED_NOTE_MS);
    return;
  }
}

/** Why a template admin's publish or Usage didn't work, with what to do about it. */
function templatesProblem(error) {
  const reason = error.userMessage || error.message;
  if (error.keyRefused) return `${reason}. Get your new key from a Full admin, then open the console from Outlook (Settings → Admin console), which asks for it`;
  if (error.notSetUp) return `${reason}. A Full admin sets that up`;
  return reason;
}

/** Whether a template admin's unpublished changes have more than templates in them (say, from when they were a Full admin). */
function nonTemplateChanges() {
  if (!team.draft || !team.draftBase) return false;
  const now = draftBase(team.draft);
  const was = team.draftBase;
  const keys = [...new Set([...Object.keys(now.prints), ...Object.keys(was.prints)])].filter((key) => !key.startsWith('t:'));
  if (keys.some((key) => (now.prints[key] || '') !== (was.prints[key] || ''))) return true;
  const same = (x, y) => x.length === y.length && x.every((item) => y.includes(item));
  return !same(now.admins, was.admins) || !same(now.rateCons, was.rateCons);
}

// ---- the team's settings, each in its card on the admin console's Team settings tab

/** A card's chip (On, Off…). */
function teamSubtitle(which, text) {
  const node = $(`${which}-state`);
  if (node) node.textContent = text;
}

function setStatusIn(id, text, tone) {
  const node = $(id);
  node.textContent = text || '';
  node.className = `hint${tone ? ` ${tone}` : ''}`;
}

// ---- receipt file names (the team's words; each rep turns the tagging on in Settings)

const DEFAULT_RECEIPT_WORDS = ['lumper', 'receipt'];

function cleanReceiptWords(value) {
  if (!Array.isArray(value)) return null;
  const words = value.map((w) => String(w).toLowerCase().replace(/\s+/g, ' ').trim()).filter((w) => w && w.length <= 40);
  return [...new Set(words)].slice(0, 20);
}

/** The words that make a file start out tagged Lumper (the team's, else lumper and receipt). */
function receiptWords() {
  const settings = teamSettings();
  return settings && settings.receiptWords ? settings.receiptWords : DEFAULT_RECEIPT_WORDS;
}

function renderReceiptWords(message, tone) {
  $('rw-words').value = receiptWords().join(', ');
  teamSubtitle('receipts', receiptWords().length ? `${plural(receiptWords().length, 'word')}` : 'No words');
  setStatusIn('rw-status', message || '', tone);
}

async function onReceiptWordsSave(words) {
  const list = cleanReceiptWords(words) || [];
  try {
    await saveTeamDraft({ receiptWords: list });
  } catch (error) {
    setStatusIn('rw-status', `Couldn't save them: ${error.message}`, 'error');
    return;
  }
  log(`Accessorial file names: ${list.join(', ') || 'none'} (not published yet)`);
  renderPublishBox();
  renderReceiptWords(list.length ? `Saved. ${publishWhere()} to share them with your reps.` : 'Saved with no words, so nothing is tagged by its name. Publish to share it.', 'ok');
  applyReceiptNames();
}

// ---- the email size limit (Files page): Create email keeps every email under it

function renderEmailLimit(message, tone) {
  if (!CONSOLE || !$('size-mb')) return;
  const mb = emailLimitMb();
  $('size-mb').value = String(mb);
  teamSubtitle('size', `${mb} MB`);
  setStatusIn('size-status', message || '', tone);
}

async function onEmailLimitSave(value) {
  const mb = cleanEmailLimit(value);
  if (!mb) {
    setStatusIn('size-status', 'Type a size from 5 to 150 MB.', 'error');
    return;
  }
  try {
    await saveTeamDraft({ emailLimit: mb === EMAIL_MB ? null : mb });
  } catch (error) {
    setStatusIn('size-status', `Couldn't save it: ${error.message}`, 'error');
    return;
  }
  log(`Email size limit: ${mb} MB (not published yet)`);
  renderPublishBox();
  renderEmailLimit(`Saved. ${publishWhere()} so your reps' emails stay under ${mb} MB.`, 'ok');
}

// ---- team admins: who gets Settings → Admin console (published with the templates), at two levels (0.28):
// Full admins change everything; template admins make the team's templates and see Usage, each with a key of
// their own (team.json lists its SHA-256, and the Restack Usage function checks it)

const LEVEL_NAMES = { full: 'Full', templates: 'Templates only' };

/** The team's Full admins, as they'll be published: the admin's changes, else what's published, else you. */
function teamAdmins() {
  const settings = teamSettings();
  return settings && settings.admins && settings.admins.length ? settings.admins : [team.me].filter(Boolean);
}

let keyShown = null; // a template admin's new key, while this page is open: { email, key, hash } (it's never kept)

/**
 * The list: each admin with their level, New key for a template admin, and Remove (not for yourself, and never
 * the last Full admin); then the box to add one, and a template admin's new key.
 */
function renderAdminsBox(message, tone) {
  const admins = teamAdmins();
  const editors = teamEditors();
  teamSubtitle('admins', plural(admins.length + editors.length, 'admin'));
  const box = $('admin-list');
  box.textContent = '';
  const rows = [...admins.map((email) => ({ email, level: 'full' })), ...editors.map((e) => ({ email: e.email, level: 'templates' }))];
  for (const { email, level } of rows) {
    const row = el('li', 'admin-row');
    row.append(el('span', 'admin-email', email));
    const you = !CONSOLE && email === team.me; // (the console doesn't mark anyone)
    if (you) row.append(el('span', 'admin-you', 'you'));
    const lastFull = level === 'full' && admins.length < 2; // (there's always a Full admin)
    if (CONSOLE) {
      const pick = el('select', 'admin-level');
      pick.setAttribute('aria-label', `Level for ${email}`);
      for (const [value, label] of Object.entries(LEVEL_NAMES)) pick.append(new Option(label, value, value === level, value === level));
      pick.disabled = lastFull;
      if (lastFull) pick.title = "There's always at least one Full admin.";
      pick.addEventListener('change', () => onAdminLevel(email, pick.value).catch(fail));
      row.append(pick);
    }
    if (level === 'templates') {
      const rekey = el('button', 'link-btn admin-rekey', 'New key');
      rekey.type = 'button';
      rekey.setAttribute('aria-label', `New key for ${email}`);
      rekey.addEventListener('click', () => onAdminNewKey(email).catch(fail));
      row.append(rekey);
    } else if (CONSOLE && editors.length) {
      row.append(el('span', 'admin-rekey')); // (keeps the levels lined up with the template admins' rows)
    }
    const remove = el('button', 'link-btn', 'Remove');
    remove.type = 'button';
    remove.setAttribute('aria-label', `Remove ${email}`);
    remove.disabled = you || lastFull;
    remove.addEventListener('click', () => onAdminRemove(email).catch(fail));
    row.append(remove);
    box.append(row);
  }
  $('admin-self').hidden = CONSOLE;
  const full = admins.length >= MAX_ADMINS && editors.length >= MAX_ADMINS;
  $('admin-new').disabled = full;
  $('admin-add').disabled = full;
  setStatusIn('admin-status', message || (full ? `That's the most there can be (${MAX_ADMINS} of each).` : ''), tone);
  renderKeyShown();
}

/** A template admin's new key, shown while it's still theirs (not replaced, and they're still a template admin). */
function renderKeyShown() {
  const box = $('admin-key');
  if (!box) return;
  const entry = keyShown && teamEditors().find((e) => e.email === keyShown.email);
  if (!entry || entry.hash !== keyShown.hash) keyShown = null;
  box.hidden = !keyShown;
  $('admin-key-value').value = keyShown ? keyShown.key : '';
  $('admin-key-title').textContent = keyShown ? `${keyShown.email}'s key` : '';
  setStatusIn('admin-key-status', '');
}

/** A new key for a template admin: their entry for team.json ({ email, hash }). The key itself is only shown, once. */
async function makeTemplateKey(email) {
  const key = newTemplateKey();
  const hash = await keyHash(key);
  keyShown = { email, key, hash };
  return { email, hash };
}

async function onAdminAdd(event) {
  event.preventDefault();
  const input = $('admin-new');
  const address = input.value.trim().toLowerCase();
  const level = CONSOLE && $('admin-level').value === 'templates' ? 'templates' : 'full';
  const admins = teamAdmins();
  const editors = teamEditors();
  let problem = '';
  if (!address) problem = 'Type their email address first.';
  else if (!/^[^\s@<>()",;]+@[^\s@<>()",;]+\.[^\s@<>()",;]+$/.test(address)) problem = `"${address}" doesn't look like an email address.`;
  else if (admins.includes(address) || editors.some((e) => e.email === address)) problem = `${address} is already an admin.`;
  else if ((level === 'full' ? admins : editors).length >= MAX_ADMINS) problem = `That's the most ${level === 'full' ? 'Full' : 'template'} admins there can be (${MAX_ADMINS}).`;
  if (problem) {
    renderAdminsBox(problem, 'error');
    input.focus();
    return;
  }
  try {
    if (level === 'full') await saveTeamDraft({ admins: [...admins, address] });
    else await saveTeamDraft({ editors: [...editors, await makeTemplateKey(address)] });
  } catch (error) {
    keyShown = null;
    renderAdminsBox(`Couldn't save it: ${error.message}`, 'error');
    return;
  }
  input.value = '';
  log(`Team admins: added a ${level === 'full' ? 'Full' : 'template'} admin, ${admins.length + editors.length + 1} now (not published yet)`);
  renderPublishBox();
  if (level === 'full') {
    renderAdminsBox(`Added. ${publishWhere()} so ${address} gets the admin settings.`, 'ok');
    input.focus();
    return;
  }
  renderAdminsBox(`Added ${address} as Templates only. Copy their key below and send it to them, then ${publishWhere()}.`, 'ok');
  $('admin-key-copy').focus();
}

/** Full ↔ Templates only. A template admin gets a new key; a Full admin needs the admin key (or GitHub access) instead. */
async function onAdminLevel(email, level) {
  const admins = teamAdmins();
  const editors = teamEditors();
  try {
    if (level === 'templates' && admins.includes(email)) {
      if (admins.length < 2) {
        renderAdminsBox("There's always at least one Full admin.", 'error');
        return;
      }
      await saveTeamDraft({ admins: admins.filter((a) => a !== email), editors: [...editors, await makeTemplateKey(email)] });
    } else if (level === 'full' && editors.some((e) => e.email === email)) {
      if (admins.length >= MAX_ADMINS) {
        renderAdminsBox(`That's the most Full admins there can be (${MAX_ADMINS}).`, 'error');
        return;
      }
      await saveTeamDraft({ admins: [...admins, email], editors: editors.filter((e) => e.email !== email) });
    } else {
      return;
    }
  } catch (error) {
    keyShown = null;
    renderAdminsBox(`Couldn't change it: ${error.message}`, 'error');
    return;
  }
  log(`Team admins: one is ${LEVEL_NAMES[level]} now (not published yet)`);
  renderPublishBox();
  if (level === 'full') {
    renderAdminsBox(`${email} is a Full admin once you ${publishWhere().replace(/^P/, 'p')}. To publish themselves, they'll need the admin key or GitHub access.`, 'ok');
    return;
  }
  renderAdminsBox(`${email} is Templates only once you ${publishWhere().replace(/^P/, 'p')}. Copy their key below and send it to them. ${STILL_HAS_ADMIN_KEY}`, 'ok');
  $('admin-key-copy').focus();
}

/** A Full admin made Templates only, or taken off, still has the admin key (and any GitHub access) until it's changed. */
const STILL_HAS_ADMIN_KEY = 'They still have the admin key: if they shouldn\'t, make a new one under Tokens/Keys → Usage counts, put it in the Function App, and send it to your other Full admins (and take away any GitHub access they have).';

/** A template admin's new key (theirs was lost, or got out): the old one stops working once it's published. */
async function onAdminNewKey(email) {
  const editors = teamEditors();
  if (!editors.some((e) => e.email === email)) return;
  try {
    const entry = await makeTemplateKey(email);
    await saveTeamDraft({ editors: editors.map((e) => (e.email === email ? entry : e)) });
  } catch (error) {
    keyShown = null;
    renderAdminsBox(`Couldn't make a new key: ${error.message}`, 'error');
    return;
  }
  log('Team admins: a new key for a template admin (not published yet)');
  renderPublishBox();
  renderAdminsBox(`New key made for ${email}. Copy it below and send it to them, then ${publishWhere()}: their old key stops working once it's published.`, 'ok');
  $('admin-key-copy').focus();
}

async function onAdminRemove(address) {
  const admins = teamAdmins();
  const editors = teamEditors();
  const editor = editors.some((e) => e.email === address);
  if (!editor && (admins.length < 2 || (!CONSOLE && address === team.me) || !admins.includes(address))) return;
  try {
    if (editor) await saveTeamDraft({ editors: editors.filter((e) => e.email !== address) });
    else await saveTeamDraft({ admins: admins.filter((a) => a !== address) });
  } catch (error) {
    renderAdminsBox(`Couldn't remove them: ${error.message}`, 'error');
    return;
  }
  log(`Team admins: removed one, ${admins.length + editors.length - 1} now (not published yet)`);
  renderPublishBox();
  renderAdminsBox(`Removed. ${publishWhere()} to take the admin settings away from ${address}.${editor ? '' : ` ${STILL_HAS_ADMIN_KEY}`}`, 'ok');
  $('admin-new').focus();
}

// ---- a template admin's key in the console (0.28.2): it only comes from Outlook, with the console's link

/** What a template admin needs to do when this browser doesn't have their key, or has an old one. */
function keyNote() {
  return templateKey()
    ? 'Your key has changed. Get the new one from a Full admin, then open the console from Outlook (Settings → Admin console), which asks for it.'
    : "Your key isn't in this browser. To publish and see Usage, open the console from Outlook (Settings → Admin console): it brings your key.";
}

let forgetMineArmed = 0;

/** Remove my keys from this browser (a template admin's, at the bottom of the console): for a shared computer. */
function onForgetMine() {
  if (team.draft && !team.justPublished && Date.now() - forgetMineArmed > 8000) {
    forgetMineArmed = Date.now();
    consoleNote("Your changes that aren't published yet are kept in this browser too, and they'd go as well. Publish first, or click again to remove everything.", 'error');
    return;
  }
  forgetMineArmed = 0;
  forgetConsoleKeys();
  team.draft = null;
  usageReport.key = '';
  usageReport.events = null;
  log('Admin console: a template admin removed what it kept in this browser');
  consoleNote('Removed from this browser. To open the console again, use Settings → Admin console in Outlook.', 'ok');
}

// ---- usage counts: the Restack Usage function (its own Function App)

const USAGE_FUNCTION = 'usage'; // the function's name in the Restack Usage Function App
const PUBLISH_FUNCTION = 'publish'; // ...and its Publish function's (0.27): publishing for admins without GitHub

function cleanUsage(value) {
  if (!value || typeof value !== 'object') return null;
  const url = String(value.url || '').trim().replace(/\/+$/, '');
  const key = String(value.key || '').trim();
  return okAzureUrl(url) && key.length >= 16 ? { url, key } : null;
}

/** The team's Restack Usage function ({ url, key }), or null when nothing is counted. */
function teamUsage() {
  const settings = teamSettings();
  return settings ? settings.usage || null : null;
}

/** Restack Usage's Publish function, next to its usage function: https://<app>.azurewebsites.net/api/publish (0.27). */
function publishFunctionUrl() {
  const usage = teamUsage();
  return usage && usage.url ? usage.url.replace(/\/[^/]*$/, `/${PUBLISH_FUNCTION}`) : '';
}

/** Whether Publish to team goes through your Restack Usage function: no GitHub token here, and this browser has the admin key. */
function functionPublishReady() {
  return CONSOLE && !githubReady() && !!publishFunctionUrl() && usageAdminKey().length >= 16;
}

/** The key the console sends the Restack Usage function: a template admin's own (0.28), else the admin key. */
function functionKeyHeader() {
  return templatesOnly() ? { 'x-restack-key': templateKey() } : { 'x-usage-admin-key': usageAdminKey() };
}

/**
 * Calls the Publish function with the admin key (or a template admin's own key). A function without its
 * Publish part (or not set up for it yet) throws with notSetUp; team.json having changed on GitHub throws
 * with conflict; a key that isn't on the list (anymore), with keyRefused.
 */
async function publishFunction(method, body) {
  let response;
  try {
    response = await fetch(publishFunctionUrl(), {
      method,
      headers: { ...functionKeyHeader(), ...(body ? { 'Content-Type': 'application/json' } : {}) },
      body: body ? JSON.stringify(body) : undefined,
      cache: 'no-store',
    });
  } catch (error) {
    throw Object.assign(userError("couldn't reach your Restack Usage function (check your internet connection)"), { unreachable: true });
  }
  let data = null;
  try {
    data = await response.json();
  } catch (error) {
    data = null;
  }
  const reason = data && typeof data.error === 'string' ? data.error : `it answered ${response.status}`;
  if (response.status === 404) throw Object.assign(userError("your Restack Usage function doesn't have its Publish part yet"), { notSetUp: true });
  if (templatesOnly() && ((response.ok && method === 'GET' && data && data.service === 'restack-publish') || (response.status === 401 && /admin key/i.test(reason)))) {
    // (its Publish part is from before template admins: it took the key for the admin key, or answered as for Test connection)
    throw Object.assign(userError("your Restack Usage function is from before template admins and needs updating (its README has the steps)"), { notSetUp: true });
  }
  if (response.status === 503 && /publishing isn't set up|can't use the function yet/i.test(reason)) throw Object.assign(userError(reason), { notSetUp: true });
  if (response.status === 409 && !/nothing's published yet/i.test(reason)) throw Object.assign(userError('team.json changed on GitHub at the same moment; publish again'), { conflict: true });
  if (response.status === 401 && templatesOnly()) throw Object.assign(userError(reason), { keyRefused: true });
  if (!response.ok) throw userError(reason);
  return data || {};
}

/**
 * team.json as it is on GitHub now, through the Publish function: { team, raw (as it was published, for a
 * template admin's publish), sha, branch, repo, fromGithub }.
 */
async function readFunctionTeam() {
  const data = await publishFunction('GET');
  const at = { sha: String(data.sha || ''), branch: String(data.branch || ''), repo: String(data.repo || ''), fromGithub: true };
  if (data.missing) return { team: null, raw: null, ...at };
  const raw = await decryptTeam(String(data.text || ''), team.key);
  return { team: cleanTeam(raw), raw, ...at };
}

/** Commits team.json through the Publish function, in place of the copy read (latest.sha). */
async function publishThroughFunction(text, latest) {
  const data = await publishFunction('POST', { text, sha: latest.sha || '', by: team.me });
  return { repo: String(data.repo || latest.repo || ''), branch: String(data.branch || latest.branch || '') };
}

/** The function address as typed: the Function App's domain alone becomes https://<app>.azurewebsites.net/api/usage. */
function usageBaseUrl(text) {
  let url = String(text || '').trim().replace(/[?#].*$/, '').replace(/\/+$/, '');
  if (url && !/^[a-z][a-z0-9+.-]*:\/\//i.test(url) && /^[^\s/:]+\.[^\s/:]+(:\d+)?(\/\S*)?$/.test(url)) url = `https://${url}`;
  if (/^https?:\/\/[^/\s]+$/i.test(url)) url += `/api/${USAGE_FUNCTION}`;
  else if (/^https?:\/\/[^/\s]+\/api$/i.test(url)) url += `/${USAGE_FUNCTION}`;
  return url;
}

/** The admin key that reads everyone's counts: kept in the admin's own Outlook, never published. */
function usageAdminKey() {
  return String(readRoaming('usageAdmin') || '');
}

function renderUsageBox(message, tone) {
  const usage = teamUsage();
  $('us-url').value = usage ? usage.url : '';
  $('us-key').value = usage ? usage.key : '';
  $('us-admin').value = usageAdminKey();
  if ($('us-team')) $('us-team').value = CONSOLE && team.key ? team.key : ''; // (dots: Copy takes it for RESTACK_TEAM_KEY)
  teamSubtitle('usage', usage ? 'On' : 'Off');
  setStatusIn('us-status', message || (usage
    ? 'Counting. The admin console\'s Usage tab shows the numbers.'
    : 'Not set up. Nothing is counted.'), tone);
}

function usageFromFields() {
  const typed = $('us-url').value.trim();
  const key = $('us-key').value.trim();
  const admin = $('us-admin').value.trim();
  if (!typed && !key) return { off: true, admin };
  const url = usageBaseUrl(typed);
  if (!okAzureUrl(url)) return { problem: "The function address should be your Restack Usage Function App's Default domain, like yourusageapp.azurewebsites.net." };
  if (key.length < 16) return { problem: 'The counting key should be at least 16 characters. Click Generate to make one.' };
  if (admin && admin.length < 16) return { problem: 'The admin key should be at least 16 characters. Click Generate to make one.' };
  if (admin && admin === key) return { problem: 'The admin key has to be different from the counting key.' };
  return { usage: { url, key }, admin };
}

async function copyFrom(input, statusId) {
  const value = $(input).value.trim();
  if (!value) return;
  try {
    await navigator.clipboard.writeText(value);
    setStatusIn(statusId, 'Copied.');
  } catch (error) {
    $(input).select();
    let copied = false;
    try {
      copied = document.execCommand('copy');
    } catch (ignored) {
      copied = false;
    }
    setStatusIn(statusId, copied ? 'Copied.' : 'Press Ctrl+C to copy it.');
  }
}

/** Usage counts → Team key → Copy: the team key, for the Function App's RESTACK_TEAM_KEY (template admins, 0.28). */
async function copyTeamKey() {
  if (!team.key) return;
  const done = 'Team key copied. Paste it into the Function App as RESTACK_TEAM_KEY.';
  try {
    await navigator.clipboard.writeText(team.key);
    setStatusIn('us-status', done);
    return;
  } catch (error) {
    // the older way below
  }
  const input = $('us-team');
  input.type = 'text'; // (a password box can't be copied from)
  input.select();
  let copied = false;
  try {
    copied = document.execCommand('copy');
  } catch (ignored) {
    copied = false;
  }
  input.type = 'password';
  input.blur();
  setStatusIn('us-status', copied ? done : "Couldn't copy it. Your browser may not allow it on this page.", copied ? '' : 'error');
}

/**
 * For Test: whether template admins can publish and see Usage through the Restack Usage function: its Publish
 * part with the admin key, and RESTACK_TEAM_KEY. A sentence for Test's message (0.28).
 */
function templateAdminsLine(state) {
  if (state === undefined) return ' For template admins, update your Restack Usage function (its README has the steps).'; // (from before 0.28)
  return {
    works: ' Template admins can publish and see Usage.',
    unset: ' For template admins, add the team key (Copy, above) to the Function App as RESTACK_TEAM_KEY.',
    invalid: " RESTACK_TEAM_KEY in the Function App isn't a team key: copy it again (above).",
    wrong: " RESTACK_TEAM_KEY in the Function App isn't your team's key: copy it again (above).",
    nofile: ' Publish once, then Test again to check RESTACK_TEAM_KEY for template admins.',
  }[state] || '';
}

/** What Test says about template admins, with the admin key: from the Publish function (or why it can't say). */
async function templateAdminsCheck() {
  if (!publishFunctionUrl()) return '';
  try {
    const data = await publishFunction('POST', { check: true });
    return templateAdminsLine(data.teamKey);
  } catch (error) {
    if (error.notSetUp) return ' Template admins publish through its Publish part, which isn\'t set up yet (its README has the steps).';
    return ` Couldn't check it for template admins (${error.userMessage || error.message}).`;
  }
}

async function onUsageSave() {
  const { usage, admin, problem, off } = usageFromFields();
  if (problem) {
    setStatusIn('us-status', problem, 'error');
    return;
  }
  try {
    await saveTeamDraft({ usage: off ? null : usage });
    await writeRoaming('usageAdmin', admin || null);
  } catch (error) {
    setStatusIn('us-status', `Couldn't save it: ${error.message}`, 'error');
    return;
  }
  log(`Usage counts: settings ${off ? 'cleared' : 'saved'} (not published yet)`);
  renderPublishBox();
  if (CONSOLE) renderGithubBox(); // (the admin key can publish through Restack Usage)
  usageReport.key = ''; // the Usage tab reads again
  renderUsageBox(off ? `Turned off. ${publishWhere()} to stop the counting.` : `Saved. ${publishWhere()} so your reps' panels start counting.`, 'ok');
}

/** Checks the function is there and set up, then that both keys work (nothing is counted). */
async function onUsageTest() {
  const { usage, admin, problem } = usageFromFields();
  if (problem || !usage) {
    setStatusIn('us-status', problem || 'Fill in the function address and counting key first.', 'error');
    return;
  }
  $('us-test').disabled = true;
  setStatusIn('us-status', 'Testing… (the first call can take a few seconds while Azure starts the function)');
  try {
    const info = await usageHealth(usage.url);
    if (!info.keySet) throw userError("RESTACK_USAGE_KEY isn't set in the Function App yet");
    if (info.storage === false) throw userError(info.storageError || "the function can't reach its storage");
    await sendUsage(usage, { check: true });
    let read = '';
    let editors = '';
    if (admin) {
      if (!info.adminKeySet) throw userError("RESTACK_USAGE_ADMIN_KEY isn't set in the Function App yet");
      const today = new Date().toISOString().slice(0, 10);
      await readUsage(usage.url, admin, today, today);
      read = ' The admin key reads the numbers.';
      if (usage.url === (teamUsage() || {}).url && admin === usageAdminKey()) editors = await templateAdminsCheck(); // (once saved: it's checked with the saved ones)
    }
    log(`Usage counts: test connection worked (${info.version || 'version unknown'})`);
    setStatusIn('us-status', `Connection works.${read}${editors} Click Save, then Publish.`, 'ok');
  } catch (error) {
    const reason = error.userMessage || error.message;
    log(`Usage counts: test failed (${reason})`);
    setStatusIn('us-status', `Didn't work: ${reason}.`, 'error');
  } finally {
    $('us-test').disabled = false;
  }
}

// ---- the admin console: the team's templates and settings in a browser window

function consoleUrl() {
  const parts = [`k=${encodeURIComponent(team.key || '')}`];
  const admin = usageAdminKey();
  if (admin) parts.push(`u=${encodeURIComponent(admin)}`);
  if (team.me) parts.push(`m=${encodeURIComponent(team.me)}`); // who's opening it: for a team's first publish
  if (isTemplateAdmin() && looksLikeTemplateKey(templateKey())) parts.push(`t=${encodeURIComponent(templateKey())}`); // a template admin's key, from their Outlook (0.28.1)
  return `${new URL('console.html', window.location.href).href}#${parts.join('&')}`;
}

/**
 * Settings → Help: the Restack wiki (every feature, how to use it, and how to install), in the browser.
 * It's on this site, next to the panel; the team key
 * in the panel's address doesn't go with it.
 */
function openHelp() {
  closeSettings(false);
  const url = new URL('wiki.html', window.location.href).href;
  log('Help: the wiki');
  try {
    if (typeof Office !== 'undefined' && Office.context && Office.context.ui && typeof Office.context.ui.openBrowserWindow === 'function') {
      Office.context.ui.openBrowserWindow(url);
      return;
    }
  } catch (error) {
    // a new window below
  }
  window.open(url, '_blank', 'noopener');
}

/**
 * Settings → Admin console in Outlook, for a template admin without their key kept in Outlook (or with one
 * that's been replaced): the box to paste it in, once.
 */
function askForTemplateKey(why, tone) {
  const form = $('team-key-form');
  if (!form) return;
  form.hidden = false;
  teamNote(why, tone);
  $('team-key').focus();
}

/** Saves a template admin's key in their Outlook account, then opens the console with it. */
async function onTeamKeySave(event) {
  event.preventDefault();
  const input = $('team-key');
  const key = input.value.trim();
  let problem = '';
  if (!looksLikeTemplateKey(key)) problem = `That doesn't look like an admin key. It starts with ${TEMPLATE_KEY_PREFIX} and is 36 letters and numbers long: check you copied all of it.`;
  else {
    const mine = await editorForKey(team.published, key);
    if (!mine) problem = "That key isn't on your team's list. Check you copied all of it, or ask a Full admin for a new one.";
    else if (mine.email !== team.me) problem = "That key is someone else's. Ask a Full admin for yours.";
  }
  if (problem) {
    teamNote(problem, 'error');
    input.focus();
    return;
  }
  try {
    await writeRoaming(TEMPLATE_KEY_SETTING, key);
  } catch (error) {
    teamNote(`Couldn't keep it in your Outlook: ${error.message}`, 'error');
    return;
  }
  input.value = '';
  $('team-key-form').hidden = true;
  log('Team: a template admin kept their key in Outlook');
  await openConsole(true);
}

/** Settings → Admin console (team admins): the team's templates and settings, in a browser. */
async function openConsole(keySaved = false) {
  if (!CONSOLE && isTemplateAdmin() && !(await ownKeyFits())) { // a template admin's key goes with the link: pasted once, here
    if (templateKey()) askForTemplateKey('Your admin key has changed. Paste the new one a Full admin sent you.', 'error');
    else askForTemplateKey('Paste the admin key a Full admin sent you. Restack keeps it in your Outlook, so you only do this once.');
    return;
  }
  const url = consoleUrl();
  log('Team: admin console');
  const opened = (how) => teamNote(`${keySaved === true ? 'Your key is saved. ' : ''}The admin console opened ${how}.`, 'ok');
  try {
    if (typeof Office !== 'undefined' && Office.context && Office.context.ui && typeof Office.context.ui.openBrowserWindow === 'function') {
      Office.context.ui.openBrowserWindow(url);
      opened('in your browser');
      return;
    }
  } catch (error) {
    // try a window below
  }
  const win = window.open(url, '_blank');
  if (win) {
    opened('in a new window');
    return;
  }
  try {
    await navigator.clipboard.writeText(url);
    teamNote("Outlook didn't open your browser, so the console's link is copied: paste it into your browser's address bar. It has your keys in it, so don't share it.", 'error');
  } catch (error) {
    teamNote(`Outlook didn't open your browser. Open ${SITE_ROOT}console.html from Settings → Admin console on your computer's Outlook instead.`, 'error');
  }
}

// ---- Azure settings (team admin)

function renderAzureBox(message, tone) {
  const azure = teamAzure();
  $('az-url').value = azure ? azure.url : '';
  $('az-key').value = azure ? azure.key : '';
  teamSubtitle('azure', azure ? 'On' : 'Off');
  setAzureStatus(message || (azure
    ? 'Create email attaches PDFs through your Azure function.'
    : `Not set up. ${word('createEmail')} uses the ${word('attachPdf')} button instead.`), tone);
}

function setAzureStatus(text, tone) {
  const node = $('az-status');
  node.textContent = text;
  node.className = `hint${tone ? ` ${tone}` : ''}`;
}

function azureFromFields() {
  const typed = $('az-url').value.trim();
  const key = $('az-key').value.trim();
  if (!typed && !key) return { off: true };
  const url = azureBaseUrl(typed);
  if (!okAzureUrl(url)) {
    return { problem: "The function address should be your PDF Emails Function App's Default domain, like yourapp.azurewebsites.net." };
  }
  if (key.length < 16) return { problem: 'The upload key should be at least 16 characters. Click Generate to make one.' };
  return { azure: { url, key } };
}

function onAzureGenerate() {
  $('az-key').value = randomB64url(24);
  $('az-key').select();
  setAzureStatus("New key made. Click Copy, paste it into your Function App as the THREAD_ATTACHMENTS_UPLOAD_KEY setting, then come back and click Test connection.");
}

async function onAzureCopy() {
  const key = $('az-key').value.trim();
  if (!key) return;
  try {
    await navigator.clipboard.writeText(key);
    setAzureStatus('Key copied.');
  } catch (error) {
    $('az-key').select();
    let copied = false;
    try {
      copied = document.execCommand('copy');
    } catch (ignored) {
      copied = false;
    }
    setAzureStatus(copied ? 'Key copied.' : 'Press Ctrl+C to copy the key.');
  }
}

async function onAzureSave() {
  const { azure, problem, off } = azureFromFields();
  if (problem) {
    setAzureStatus(problem, 'error');
    return;
  }
  try {
    await saveTeamDraft({ azure: off ? null : azure });
  } catch (error) {
    setAzureStatus(`Couldn't save it: ${error.message}`, 'error');
    return;
  }
  log(`Azure: settings ${off ? 'cleared' : 'saved'} (not published yet)`);
  renderPublishBox();
  renderAzureBox(off
    ? `Turned off. ${publishWhere()} to update your team.`
    : `Saved. ${publishWhere()} to share it with your reps.`, 'ok');
}

/** Checks the function is there and set up, then uploads a one-page PDF and reads it back. */
async function onAzureTest() {
  const { azure, problem } = azureFromFields();
  if (problem || !azure) {
    setAzureStatus(problem || 'Fill in the function address and upload key first.', 'error');
    return;
  }
  $('az-test').disabled = true;
  setAzureStatus('Testing… (the first call can take a few seconds while Azure starts the function)');
  try {
    let health;
    try {
      health = await fetch(azure.url, { cache: 'no-store' });
    } catch (error) {
      throw unreachable();
    }
    if (!health.ok) throw await azureProblem(health);
    let info = {};
    try {
      info = await health.json();
    } catch (error) {
      info = {};
    }
    if (info.service !== 'thread-attachments-pdf-emails') throw userError(`that address answers, but it isn't the ${AZURE_FUNCTION} function`);
    if (!info.uploadKeySet) throw userError("THREAD_ATTACHMENTS_UPLOAD_KEY isn't set in the Function App yet");

    const doc = await PDFLib.PDFDocument.create();
    doc.addPage([200, 200]).drawText('Restack test', { x: 20, y: 100, size: 12 });
    const bytes = await doc.save();
    const link = await uploadToAzure(azure, bytes, 'test.pdf');
    let back;
    try {
      back = await fetch(link, { cache: 'no-store' });
    } catch (error) {
      throw userError(`the upload worked, but the file couldn't be read back (check that CORS lists ${window.location.origin})`);
    }
    if (!back.ok) throw userError(`the upload worked, but reading it back answered ${back.status}`);
    const got = new Uint8Array(await back.arrayBuffer());
    if (got.length !== bytes.length) throw userError('the file came back different from what was uploaded');
    log(`Azure: test connection worked (${info.version || 'version unknown'})`);
    setAzureStatus('Connection works. Click Save, then Publish to share it with your team.', 'ok');
  } catch (error) {
    const reason = error.userMessage || error.message;
    log(`Azure: test failed (${reason})`);
    setAzureStatus(`Didn't work: ${reason}.`, 'error');
  } finally {
    $('az-test').disabled = false;
  }
}

/** The add-in's manifest template. */
async function manifestTemplate() {
  const response = await fetch(new URL('manifest.template.xml', SITE_ROOT).href, { cache: 'no-store' });
  if (!response.ok) throw new Error(`the site answered ${response.status}`);
  return response.text();
}

/** The install file for reps: the add-in's manifest with this team's key in it. */
async function onShareInstall() {
  let xml;
  try {
    xml = (await manifestTemplate()).split('{{BASE}}').join(SITE_ROOT).split('{{QUERY}}').join(`?team=${team.key}`);
  } catch (error) {
    teamNote(`Couldn't make the install file: ${error.message}`, 'error');
    return;
  }
  downloadText(xml, 'restack-team.xml', 'application/xml');
  log('Team: install file downloaded');
  teamNote('restack-team.xml downloaded. Email it to a rep; they install it at aka.ms/olksideload (My add-ins → Add a custom add-in → Add from File). Anyone with this file can use the add-in and see the team templates, so keep it within your team.', 'ok');
}

// --------------------------------------------------------------------------- usage counts
// With the team's Restack Usage function set up, the panel counts what each rep makes: PDFs saved,
// emails created (with their template), rate cons left out. Only counts go: no files, file names, load
// numbers or customer addresses. They wait in this browser until they're sent, so none are lost offline.

const USAGE_QUEUE = 'usageQueue';

function usageUnreachable() {
  return userError(`couldn't reach the Restack Usage function (check its address, and that its CORS settings list ${window.location.origin})`);
}

async function usageProblem(response, editor = false) {
  let detail = '';
  try {
    const body = await response.json();
    detail = body && body.error ? String(body.error).replace(/\.$/, '') : '';
  } catch (error) {
    detail = '';
  }
  if (response.status === 401) return userError(editor && detail ? detail : "the key doesn't match the Function App's setting"); // (a template admin's: why it isn't on the list)
  if (response.status === 503) return userError(detail || "the Function App isn't set up yet (its keys or storage)");
  if (response.status === 404) return userError(`there's no ${USAGE_FUNCTION} function at that address`);
  return userError(`Azure answered ${response.status}${detail ? `: ${detail}` : ''}`);
}

/** The function's own report: { service, version, keySet, adminKeySet }. */
async function usageHealth(url) {
  let response;
  try {
    response = await fetch(url, { cache: 'no-store' });
  } catch (error) {
    throw usageUnreachable();
  }
  if (!response.ok) throw await usageProblem(response);
  let info = {};
  try {
    info = await response.json();
  } catch (error) {
    info = {};
  }
  if (info.service !== 'restack-usage') throw userError("that address answers, but it isn't the Restack Usage function");
  return info;
}

/** Sends counts ({ events }) or a key check ({ check: true }) with the counting key. */
async function sendUsage(usage, body) {
  let response;
  try {
    response = await fetch(usage.url, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', 'x-usage-key': usage.key },
      body: JSON.stringify(body),
      keepalive: true,
    });
  } catch (error) {
    throw usageUnreachable();
  }
  if (!response.ok) throw await usageProblem(response);
  try {
    return await response.json();
  } catch (error) {
    return {};
  }
}

/** Everyone's counts from `from` to `to` (YYYY-MM-DD), with the admin key (or with editor, a template admin's own key, 0.28). */
async function readUsage(url, key, from, to, editor = false) {
  let response;
  try {
    response = await fetch(`${url}?from=${encodeURIComponent(from)}&to=${encodeURIComponent(to)}`, { headers: { [editor ? 'x-restack-key' : 'x-usage-admin-key']: key }, cache: 'no-store' });
  } catch (error) {
    throw usageUnreachable();
  }
  if (!response.ok) throw await usageProblem(response, editor);
  const data = await response.json();
  if (editor && !(data && Array.isArray(data.events))) throw userError("your Restack Usage function is from before template admins and needs updating (its README has the steps)");
  const events = Array.isArray(data && data.events) ? data.events : [];
  events.truncated = !!(data && data.truncated);
  return events;
}

function usageQueue() {
  try {
    const queue = JSON.parse(readSetting(USAGE_QUEUE) || '[]');
    return Array.isArray(queue) ? queue : [];
  } catch (error) {
    return [];
  }
}

/** Counts one thing a rep did, and sends what's waiting. */
function countUsage(action, details = {}) {
  if (CONSOLE || !teamUsage()) return;
  const event = { id: randomB64url(9), at: new Date().toISOString(), rep: team.me || '', action, version: VERSION, ...details };
  writeSetting(USAGE_QUEUE, JSON.stringify([...usageQueue(), event].slice(-300)));
  flushUsage().catch(() => {});
}

let usageSending = false;

/** Sends what's waiting, 50 at a time; counts made while a batch is on its way go in the next one. */
async function flushUsage() {
  const usage = teamUsage();
  if (!usage || usageSending) return;
  usageSending = true;
  try {
    for (let round = 0; round < 10; round++) {
      const batch = usageQueue().slice(0, 50);
      if (!batch.length) break;
      await sendUsage(usage, { events: batch });
      const sent = new Set(batch.map((event) => event.id));
      writeSetting(USAGE_QUEUE, JSON.stringify(usageQueue().filter((event) => !sent.has(event.id))));
      log(`Usage counts: sent ${plural(batch.length, 'count')}`);
    }
  } catch (error) {
    log(`Usage counts: not sent yet (${error.userMessage || error.message})`);
  } finally {
    usageSending = false;
  }
}

const COUNTED_EMAILS = 'countedEmails'; // today's loads whose email was counted, as { day, keys } (codes, not load numbers)

/** A short code for text (cyrb53), so the record of counted loads holds no load numbers. */
function shortCode(text) {
  let h1 = 0xdeadbeef;
  let h2 = 0x41c6ce57;
  for (let i = 0; i < text.length; i++) {
    const c = text.charCodeAt(i);
    h1 = Math.imul(h1 ^ c, 2654435761);
    h2 = Math.imul(h2 ^ c, 1597334677);
  }
  h1 = Math.imul(h1 ^ (h1 >>> 16), 2246822507) ^ Math.imul(h2 ^ (h2 >>> 13), 3266489909);
  h2 = Math.imul(h2 ^ (h2 >>> 16), 2246822507) ^ Math.imul(h1 ^ (h1 >>> 13), 3266489909);
  return (4294967296 * (2097151 & h2) + (h1 >>> 0)).toString(36);
}

/**
 * Whether this is today's first email for this load and template, for usage counts (a rep who creates it
 * again, say after picking the wrong accessorial, isn't counted twice). Notes it when it is. Kept in this
 * panel's storage, for the rep's day.
 */
function firstEmailToday(load, template) {
  const day = isoDay(new Date());
  const key = shortCode(`${String(load || '').trim().toUpperCase()}|${template ? template.id : 'blank'}`);
  let record = null;
  try {
    record = JSON.parse(readSetting(COUNTED_EMAILS) || 'null');
  } catch (error) {
    record = null;
  }
  const keys = record && record.day === day && Array.isArray(record.keys) ? record.keys : [];
  if (keys.includes(key)) return false;
  writeSetting(COUNTED_EMAILS, JSON.stringify({ day, keys: [...keys, key].slice(-500) }));
  return true;
}

/** The figures a count carries about the files: how many PDFs, pages and checked files, and how they were made. */
function usageFigures(files) {
  return {
    pdfs: files.length,
    pages: files.reduce((sum, file) => sum + (file.pages || 0), 0),
    files: checkedFiles().length,
    split: files.filter((file) => !file.stop && !file.acc).length > 1, // over 10 MB, in parts
    multiStop: !!state.multiStop,
  };
}

// --------------------------------------------------------------------------- the admin console
// taskpane.html?console (console.html sends you here) in a browser window: the team's templates and
// settings at full size, and the Usage tab. It's the only place they're changed. Settings → Admin console
// in Outlook passes the team key (with the usage admin key and who's opening it) after # in the address,
// so they never go to a server. They're kept in this browser (thread-attachments.console.*), so a bookmark
// to the console works next time. The console works from what's published in team.json, plus its own
// changes until they're published; with nothing published yet, it starts a new team.

const CONSOLE_TABS = ['templates', 'team', 'usage'];

/** The console's tabs for this admin: Templates, Team settings and Usage, or for a template admin just Templates and Usage (0.28). */
function consoleTabs() {
  return templatesOnly() ? ['templates', 'usage'] : ['templates', 'team', 'usage'];
}
let consoleTab = 'templates';
let consoleSearch = '';

/** Where to go to publish, in messages: the panel's Settings, or the console's header. */
function publishWhere() {
  return 'Publish to team (top right)';
}

let consoleNoteTimer = 0;
let consoleNoteFade = null;

/** The note under the console's header. With hideAfter (in ms), it goes away on its own after that long,
 *  unless another note has taken its place by then. */
function consoleNote(text, tone, hideAfter = 0) {
  const note = $('con-note');
  if (!note) return;
  clearTimeout(consoleNoteTimer);
  if (consoleNoteFade) consoleNoteFade.cancel();
  consoleNoteFade = null;
  note.style.overflow = '';
  note.textContent = text || '';
  note.hidden = !text;
  note.className = `con-note${tone ? ` ${tone}` : ''}`;
  if (text && hideAfter) consoleNoteTimer = setTimeout(() => fadeConsoleNote(note), hideAfter);
}

/** Fades the note out while the page closes up its space, then hides it (at once with reduced motion). */
function fadeConsoleNote(note) {
  if (reducedMotion() || typeof note.animate !== 'function') {
    consoleNote('');
    return;
  }
  const from = getComputedStyle(note);
  note.style.overflow = 'hidden';
  const fade = note.animate([
    { opacity: 1, height: `${note.offsetHeight}px`, paddingTop: from.paddingTop, paddingBottom: from.paddingBottom, marginBottom: from.marginBottom },
    { opacity: 0, height: '0px', paddingTop: '0px', paddingBottom: '0px', marginBottom: '0px' },
  ], { duration: 320, easing: 'ease-in', fill: 'forwards' });
  consoleNoteFade = fade;
  fade.onfinish = () => {
    if (consoleNoteFade === fade) consoleNote(''); // hides it and takes the fade off in one go, so it doesn't flash back
  };
}

/** Keeps the keys from the link (#k=…&u=…) in this browser, and takes them out of the address bar. */
function readConsoleHash() {
  const hash = new URLSearchParams(window.location.hash.replace(/^#/, ''));
  const key = hash.get('k');
  const admin = hash.get('u');
  const me = String(hash.get('m') || '').trim().toLowerCase();
  const own = String(hash.get('t') || '').trim(); // a template admin's key, kept in their Outlook (0.28.1)
  if (key && /^[A-Za-z0-9_-]{22}$/.test(key)) writeSetting('teamKey', key);
  if (looksLikeTemplateKey(own)) writeSetting(TEMPLATE_KEY_SETTING, own);
  if (admin && admin.length >= 16) writeSetting('usageAdmin', JSON.stringify(admin)); // what readRoaming reads outside Outlook
  if (/^[^\s@]+@[^\s@]+$/.test(me)) writeSetting('consoleMe', me); // who opened it from Outlook
  if (window.location.hash) {
    try {
      history.replaceState(null, '', `${window.location.pathname}${window.location.search}`);
    } catch (error) {
      // the key stays in the address bar; harmless
    }
  }
}

async function startConsole() {
  document.documentElement.classList.add('is-console');
  document.title = 'Admin Console - Restack'; // the browser tab's name, as mode.js sets it (with the icon)
  $('app').hidden = true;
  $('console').hidden = false;
  readConsoleHash();
  loadAppearance(); // Match follows the computer here
  // The panel's own screens move into the console's tabs
  $('con-templates').append($('templates'));
  $('templates').hidden = false;
  for (const card of document.querySelectorAll('.con-card[data-section]')) {
    const section = $(card.dataset.section);
    card.querySelector('.con-card-body').append(section);
    section.hidden = false;
  }
  $('con-foot').append($('diagnostics')); // the test report, at the bottom
  wireReadUi(); // the template and team screens' buttons
  wireConsole();
  consoleNote('Opening your team’s templates…');
  await loadTeam();
  await findConsoleAdmin();
  consoleNote('');
  if (!consoleOpens() || team.level === 'none') {
    showConsoleLocked();
    return;
  }
  applyConsoleLevel();
  writeSetting('minutesSaved', null); // (Time saved's minutes from before 0.28.3, when each browser kept its own: they're the team's now)
  writeSetting('minutesSavedPdf', null);
  log(`Admin console: ${plural(teamTemplates().length, 'team template')}${team.draft ? ', with changes not published yet' : ''}${templatesOnly() ? ' (a template admin)' : ''}`);
  $('con-tabs').hidden = false;
  renderConsole();
  showConsoleTab(consoleTabs().includes(readSetting('tab')) ? readSetting('tab') : 'templates', false);
  const needKey = templatesOnly() && !(await ownKeyFits()); // (a template admin without their key: how to get it, below)
  watchOtherTabs();
  // Another admin published after your changes began: theirs are in now, yours still to publish (0.26)
  if (team.replaced) {
    log(`Admin console: ${whoPublished(team.replaced)} published a version not built on your last publish; your changes are back`);
    consoleNote(`${whoPublished(team.replaced)} published after you, from a copy that didn't have your last changes. Yours are back here, waiting to publish.`, 'error');
  } else if (team.merged && team.merged.by !== team.me) {
    const when = team.merged.updated ? ` ${new Date(team.merged.updated).toLocaleString(undefined, { month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit' })}` : '';
    const both = team.merged.conflicts
      ? ` You both changed ${team.merged.conflicts === 1 ? 'one thing' : `${team.merged.conflicts} things`}, so Publish to team asks which to keep.`
      : '';
    log(`Admin console: added ${whoPublished(team.merged)}'s newer changes to yours${team.merged.conflicts ? ` (${team.merged.conflicts} to pick)` : ''}`);
    consoleNote(`${whoPublished(team.merged)} published changes${when}, after you started yours. Theirs are in now, and yours are still waiting to publish.${both}`, 'ok');
  }
  if (needKey) consoleNote(keyNote(), 'error');
}

/**
 * Who's using the console, and at which level (0.28): whoever opened it from Outlook (its link says who), if
 * they're on the team's lists; else whoever this browser's template admin key is for; else, as before levels,
 * the first admin, with a Full admin's console (nothing can be published from it without a way to publish).
 */
async function findConsoleAdmin() {
  const me = String(readSetting('consoleMe') || '');
  team.level = 'full';
  if (team.status === 'nofile') {
    team.me = me; // a new team: whoever opened the console from Outlook sets it up
    return;
  }
  if (team.status !== 'ok') return;
  const { admins, editors } = team.published;
  if (admins.includes(me)) {
    team.me = me;
    return;
  }
  const mine = editors.some((e) => e.email === me) ? null : await editorForKey(team.published, templateKey());
  if (mine || editors.some((e) => e.email === me)) {
    team.level = 'templates';
    team.me = mine ? mine.email : me;
    return;
  }
  team.me = admins[0] || '';
  if (me && admins.length) { // opened from Outlook by someone on neither list (taken off, say): it doesn't open for them
    team.level = 'none';
    team.me = me;
  }
}

/** The tabs for the console's admin: a template admin gets Templates and Usage, and Remove my keys at the bottom. */
function applyConsoleLevel() {
  const tabs = consoleTabs();
  for (const name of CONSOLE_TABS) $(`con-tab-${name}`).hidden = !tabs.includes(name);
  document.documentElement.classList.toggle('is-templates-only', templatesOnly());
  if (!templatesOnly()) return;
  // A template admin doesn't use the admin key or a GitHub token: any kept here (from when they were a Full admin, say) go
  writeSetting('usageAdmin', null);
  writeSetting('githubToken', null);
  try {
    sessionStorage.removeItem(`${STORE_PREFIX}githubToken`);
  } catch (error) {
    // nothing kept there
  }
  $('con-forget-mine').hidden = false; // (for a shared computer)
}

/** No key, the wrong key, nothing published yet, or the site couldn't be reached. */
function showConsoleLocked() {
  const box = $('con-locked');
  box.textContent = '';
  const card = el('div', 'con-locked-card');
  const [title, ...lines] = team.level === 'none' ? ["You're not one of your team's admins",
    `${team.me} isn't on your team's list of admins, so the console doesn't open for you. A Full admin adds admins on the Admins page (Team settings), then publishes. If one just added you, it can take a minute or two to reach the site: try again then.`] : {
    nokey: ['Open the console from Outlook',
      'In Restack, choose Settings (the gear at the bottom) → Admin console. That link carries your team key, and this browser keeps it so the console opens straight away next time.'],
    wrongkey: ["This key doesn't open your team's templates",
      'It may be from another team or an old install file. Remove it, then open the console again from Outlook: Settings → Admin console.'],
    nofile: ['Nothing is published yet',
      'To set up your team, open the console from Outlook: in Restack, choose Settings → Admin console. That link says who you are, so you become the team admin.'],
    error: ["Couldn't load your team's templates",
      `Check your internet connection and try again. (${team.error})`],
  }[team.status] || ['Something went wrong', team.error || ''];
  card.append(el('h1', '', title), ...lines.map((line) => el('p', '', line)));
  const help = el('a', 'con-locked-help', 'How the admin console works');
  help.href = 'wiki.html#admin-console';
  help.target = '_blank';
  help.rel = 'noopener';
  const helpLine = el('p', 'con-locked-more');
  helpLine.append(help);
  card.append(helpLine);
  const row = el('div', 'btn-row');
  if (team.status === 'error' || team.level === 'none') {
    const again = el('button', 'btn primary', 'Try again');
    again.type = 'button';
    again.addEventListener('click', () => window.location.reload());
    row.append(again);
  }
  if (team.status === 'wrongkey' || team.level === 'none') {
    const forget = el('button', 'btn', team.level === 'none' ? 'Remove what this browser keeps' : 'Remove the key from this browser');
    forget.type = 'button';
    forget.addEventListener('click', () => {
      forgetConsoleKeys();
      window.location.reload();
    });
    row.append(forget);
  }
  if (row.childElementCount) card.append(row);
  box.append(card);
  box.hidden = false;
}

/** Everything the console keeps in this browser: the keys, the GitHub token, unpublished changes and its choices. */
function forgetConsoleKeys() {
  try {
    for (const key of Object.keys(localStorage)) if (key.startsWith(STORE_PREFIX)) localStorage.removeItem(key);
    sessionStorage.removeItem(`${STORE_PREFIX}githubToken`);
  } catch (error) {
    // nothing kept, or storage is off
  }
}

let forgetArmed = 0;

function showConsoleTab(tab, focus = true) {
  if (!consoleTabs().includes(tab)) return;
  consoleTab = tab;
  writeSetting('tab', tab);
  for (const name of CONSOLE_TABS) {
    const button = $(`con-tab-${name}`);
    const on = name === tab;
    button.setAttribute('aria-selected', String(on));
    button.tabIndex = on ? 0 : -1;
    $(`con-${name}`).hidden = !on;
  }
  if (focus) $(`con-tab-${tab}`).focus();
  if (tab === 'usage') loadUsageReport().catch(fail);
  else closeUsageInfo(false);
}

// ---- Team settings: four pages (Tokens/Keys, Files, Toggles, Admins), one showing at a time, picked by
// name from the list on the left (a Go to drop-down on a narrow window)

let settingsPage = ''; // the page showing

/** Builds the list of pages (and the drop-down for narrow windows), once, and shows the page you were on last. */
function buildSettingsNav() {
  const list = $('set-nav-list');
  const jump = $('set-jump');
  if (!list || list.childElementCount) return;
  for (const page of document.querySelectorAll('#con-team .set-page')) {
    const title = page.querySelector('.set-page-title').textContent;
    const open = el('button', 'set-nav-item', title);
    open.type = 'button';
    open.dataset.page = page.id;
    open.addEventListener('click', () => showSettingsPage(page.id, true));
    list.append(open);
    jump.append(new Option(title, page.id));
  }
  jump.addEventListener('change', () => showSettingsPage(jump.value, true));
  // The switches' cards say On or Off, whenever they change
  syncSwitchChips();
  new MutationObserver(() => syncSwitchChips()).observe($('con-team'), { subtree: true, attributes: true, attributeFilter: ['aria-checked'] });
  const last = readSetting('teamPage');
  showSettingsPage(last && $(last) && $(last).classList.contains('set-page') ? last : 'set-page-keys');
}

/** The switches' cards (Reps' own templates, Sent with restack) say On or Off. */
function syncSwitchChips() {
  for (const [chip, toggle] of [['reps-state', 'con-rep-templates'], ['sent-with-state', 'con-sent-with']]) {
    const node = $(chip);
    const text = $(toggle) && $(toggle).getAttribute('aria-checked') === 'true' ? 'On' : 'Off';
    if (node && node.textContent !== text) node.textContent = text;
  }
}

/**
 * Shows one page of Team settings (only that one) and marks it in the list. Picked in the list (`go`),
 * it starts at its top, straight away, with the focus on its title.
 */
function showSettingsPage(id, go = false) {
  const page = $(id);
  if (!page || !page.classList.contains('set-page')) return;
  settingsPage = id;
  writeSetting('teamPage', id);
  for (const node of document.querySelectorAll('#con-team .set-page')) node.hidden = node !== page;
  for (const item of document.querySelectorAll('#set-nav-list .set-nav-item')) {
    if (item.dataset.page === id) item.setAttribute('aria-current', 'page');
    else item.removeAttribute('aria-current');
  }
  if ($('set-jump').value !== id) $('set-jump').value = id;
  if (!go) return;
  if (page.getBoundingClientRect().top < 0) page.scrollIntoView({ block: 'start', behavior: 'instant' });
  page.querySelector('.set-page-title').focus({ preventScroll: true });
}

/** Shows the page a setting is on (for the Usage tab's set-up button). */
function goToSetting(id) {
  const page = $(id) && $(id).closest('.set-page');
  if (page) showSettingsPage(page.id, true);
}

function renderConsole() {
  buildSettingsNav();
  renderConsolePublish();
  renderTemplateSheet();
  renderAdminsBox();
  renderRcBox();
  renderAzureBox();
  renderReceiptWords();
  renderUsageBox();
  renderGithubBox();
  renderEmailLimit();
  renderUsageMinutes();
  const settings = teamSettings();
  markSwitch('con-rep-templates', !!(settings && settings.repTemplates));
}

/** The header: whether there are changes to publish, and the button. */
function renderConsolePublish() {
  if (!CONSOLE || !consoleOpens()) return;
  const pending = !!team.draft && !team.justPublished;
  const box = $('con-publish-box');
  box.hidden = false;
  box.classList.toggle('pending', pending);
  const when = team.published && team.published.updated
    ? new Date(team.published.updated).toLocaleString(undefined, { month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit' })
    : '';
  $('con-publish-text').textContent = pending
    ? "Changes your team can't see yet"
    : team.justPublished ? (team.publishedVia === 'download' ? 'team.json downloaded' : 'Published to Restack') : team.published ? `Published${when ? ` ${when}` : ''}` : 'Nothing published yet';
  $('con-publish').disabled = !pending;
  const settings = teamSettings();
  markSwitch('con-rep-templates', !!(settings && settings.repTemplates));
  markSwitch('con-sent-with', !!(settings && settings.sentWith));
}

/**
 * Customer list (0.28.10): the names of the published team templates, unencrypted, as restack_customers.json.
 * Load Command Center reads it to know which customers need the POD sent with Restack. Names only: no
 * addresses, messages or keys. It stays on this computer (a download), like the PDFs.
 */
function onCustomerList() {
  const templates = (team.published ? team.published.templates : []).map((t) => ({ name: t.name, accOnly: !!t.accOnly }));
  if (!templates.length) {
    consoleNote('Nothing is published yet, so there are no customers to list.', 'error');
    return;
  }
  downloadText(JSON.stringify({ made: new Date().toISOString(), templates }, null, 2), 'restack_customers.json', 'application/json');
  log(`Customer list: downloaded ${plural(templates.length, 'template')}`);
  consoleNote(`restack_customers.json downloaded (${plural(templates.length, 'template')}). Move it to the Load Command Center sync folder.`, 'ok');
}

function wireConsole() {
  const tabs = $('con-tabs');
  for (const name of CONSOLE_TABS) $(`con-tab-${name}`).addEventListener('click', () => showConsoleTab(name));
  tabs.addEventListener('keydown', (event) => {
    const tabs = consoleTabs();
    const at = tabs.indexOf(consoleTab);
    const next = { ArrowRight: at + 1, ArrowLeft: at - 1, Home: 0, End: tabs.length - 1 }[event.key];
    if (next === undefined) return;
    event.preventDefault();
    showConsoleTab(tabs[(next + tabs.length) % tabs.length]);
  });
  $('con-publish').addEventListener('click', () => onPublish().catch(fail));
  $('con-customers').addEventListener('click', onCustomerList);
  $('con-new').addEventListener('click', () => editTemplate('team', null));
  $('tpl-search').addEventListener('input', (event) => {
    consoleSearch = event.target.value;
    renderTemplateSheet();
  });
  $('con-share').addEventListener('click', () => onShareInstall().catch(fail));
  $('con-rep-templates').addEventListener('click', (event) => onRepTemplatesToggle(event.currentTarget.getAttribute('aria-checked') !== 'true').catch(fail));
  $('con-sent-with')?.addEventListener('click', (event) => onSentWithToggle(event.currentTarget.getAttribute('aria-checked') !== 'true').catch(fail));
  $('rc-choose').addEventListener('click', () => $('rc-file').click());
  $('rc-file').addEventListener('change', (event) => onRcFiles(event.target).catch(fail));
  $('size-save').addEventListener('click', () => onEmailLimitSave($('size-mb').value).catch(fail));
  $('size-default').addEventListener('click', () => onEmailLimitSave(EMAIL_MB).catch(fail));
  $('size-mb').addEventListener('keydown', (event) => {
    if (event.key !== 'Enter') return;
    event.preventDefault();
    onEmailLimitSave($('size-mb').value).catch(fail);
  });
  $('con-forget-mine').addEventListener('click', onForgetMine);
  $('us-team-copy').addEventListener('click', () => copyTeamKey().catch(fail));
  $('gh-save').addEventListener('click', onGithubSave);
  $('gh-test').addEventListener('click', () => onGithubTest().catch(fail));
  $('gh-forget').addEventListener('click', onGithubForget);
  $('con-forget').addEventListener('click', () => {
    if (team.draft && !team.justPublished && Date.now() - forgetArmed > 8000) {
      forgetArmed = Date.now();
      setStatusIn('forget-status', "Your changes that aren't published yet are kept here too, and they'd go as well. Publish first, or click again to remove everything.", 'error');
      return;
    }
    forgetArmed = 0;
    forgetConsoleKeys();
    team.draft = null;
    renderGithubBox();
    log('Admin console: removed what it kept in this browser');
    setStatusIn('forget-status', 'Removed. To open the console again, use Settings → Admin console in Outlook.', 'ok');
  });
  for (const button of document.querySelectorAll('#con-usage .us-range')) button.addEventListener('click', () => pickUsageRange(button.dataset.range));
  for (const id of ['us-from', 'us-to']) $(id).addEventListener('change', () => pickUsageDates());
  $('us-refresh').addEventListener('click', () => loadUsageReport(true).catch(fail));
  $('us-csv').addEventListener('click', downloadUsageCsv);
  for (const [id, part] of [['us-minutes', 'email'], ['us-minutes-pdf', 'pdf']]) {
    $(id).addEventListener('change', (event) => onMinutesChange(part, event.target).catch(fail));
  }
  wireUsageInfo();
  window.addEventListener('beforeunload', (event) => {
    if (editing && templateFormChanged()) {
      event.preventDefault();
      event.returnValue = '';
    }
  });
}

/** A rate confirmation PDF from the computer becomes the sample. */
/** Adds the PDFs picked to the check, after the ones it has (one already in it, or past the limit, isn't added). */
async function onRcFiles(input) {
  const chosen = [...(input.files || [])];
  input.value = '';
  if (!chosen.length) return;
  const button = $('rc-choose');
  button.disabled = true;
  const files = rcFiles(teamRateCon());
  const added = [];
  const problems = [];
  try {
    for (const pick of chosen) {
      if (files.length >= RC.sampleFiles) {
        problems.push(`${pick.name} (the check holds up to ${RC.sampleFiles})`);
        continue;
      }
      renderRcBox(`Reading ${pick.name}…`);
      try {
        const sample = await rateConSample({ name: pick.name, kind: 'PDF', bytes: new Uint8Array(await pick.arrayBuffer()) });
        if (!sample.pages.some((page) => page.words || page.grid)) throw userError('nothing could be read from it');
        const same = JSON.stringify(sample.pages);
        const twin = files.find((f) => JSON.stringify(f.pages) === same);
        if (twin) throw userError(`it's already in the check${twin.name === pick.name ? '' : ` as ${twin.name}`}`);
        files.push({ id: newId(), name: sample.name, saved: sample.saved, pages: sample.pages });
        added.push(sample);
      } catch (error) {
        problems.push(`${pick.name} (${error.userMessage || error.message})`);
      }
    }
    if (added.length) {
      try {
        await saveTeamDraft({ rateCon: rcSetting(files) });
      } catch (error) {
        renderRcBox(`Couldn't add ${added.length > 1 ? 'them' : added[0].name}: ${error.message}`);
        return;
      }
      log(`Rate con check: added ${added.map((f) => `${f.name} (${plural(f.pages.length, 'page')})`).join(', ')}; ${plural(files.length, 'file')} in all (not published yet)`);
      renderConsolePublish();
      recheckRateCons();
    }
    renderRcBox(problems.length ? `Couldn't add ${problems.join('; ')}.` : '');
    if (added.length) consoleNote(`Added ${added.map((f) => f.name).join(', ')} to the rate con check. ${publishWhere()} to share ${added.length > 1 ? 'them' : 'it'} with your reps.`, 'ok');
  } finally {
    button.disabled = rcFiles(teamRateCon()).length >= RC.sampleFiles;
  }
}

// ---- the template editor's unsaved changes (so closing the tab asks first)

let formSnapshot = '';

function templateFormState() {
  return JSON.stringify([...document.querySelectorAll('#tpl-form input, #tpl-form textarea')].map((node) => (node.type === 'checkbox' ? node.checked : node.value)).concat(JSON.stringify(qDraft)));
}

function templateFormChanged() {
  return !!formSnapshot && templateFormState() !== formSnapshot;
}

// ---- publishing straight to GitHub (optional): a fine-grained token for the one repository

const GITHUB_API = 'https://api.github.com';

/** owner/repository from the site's address (https://owner.github.io/repository/), as a starting point. */
function defaultGithubRepo() {
  const match = /^https:\/\/([a-z0-9-]+)\.github\.io\/([^/]+)\//i.exec(SITE_ROOT);
  return match ? `${match[1]}/${match[2]}` : '';
}

function githubToken() {
  try {
    const now = sessionStorage.getItem(`${STORE_PREFIX}githubToken`);
    if (now) return now;
  } catch (error) {
    // not available; try the remembered one
  }
  return readSetting('githubToken') || '';
}

function githubRepo() {
  return readSetting('githubRepo') || defaultGithubRepo();
}

function githubReady() {
  return CONSOLE && !!githubToken() && /^[\w.-]+\/[\w.-]+$/.test(githubRepo());
}

function renderGithubBox(message, tone) {
  if (!CONSOLE || templatesOnly()) return; // (a template admin publishes only through Restack Usage, with their own key)
  $('gh-repo').value = githubRepo();
  $('gh-token').value = githubToken();
  $('gh-remember').checked = !!readSetting('githubToken');
  $('gh-forget').hidden = !githubToken();
  const route = publishRoute();
  $('github-state').textContent = { github: 'Straight to GitHub', function: 'Through Restack Usage', download: 'Download and upload' }[route];
  setStatusIn('gh-status', message || {
    github: `Publish to team commits team.json to ${githubRepo()} for you.`,
    function: 'Publish to team goes to GitHub through your Restack Usage function, with the admin key under Usage counts. No GitHub account or token needed.',
    download: 'Without a token, Publish to team downloads team.json for you to upload.',
  }[route], tone);
}

function onGithubSave() {
  const repo = $('gh-repo').value.trim().replace(/^https:\/\/github\.com\//i, '').replace(/\.git$/i, '').replace(/\/+$/, '');
  const token = $('gh-token').value.trim();
  if (repo && !/^[\w.-]+\/[\w.-]+$/.test(repo)) {
    setStatusIn('gh-status', 'The repository should look like owner/repository, for example huntrbwdn1/restack_hb.', 'error');
    return;
  }
  if (token && !/^(github_pat_|ghp_)[A-Za-z0-9_]{20,}$/.test(token)) {
    setStatusIn('gh-status', "That doesn't look like a GitHub token. Fine-grained tokens start with github_pat_.", 'error');
    return;
  }
  writeSetting('githubRepo', repo && repo !== defaultGithubRepo() ? repo : null);
  const remember = $('gh-remember').checked;
  writeSetting('githubToken', token && remember ? token : null);
  try {
    if (token && !remember) sessionStorage.setItem(`${STORE_PREFIX}githubToken`, token);
    else sessionStorage.removeItem(`${STORE_PREFIX}githubToken`);
  } catch (error) {
    // sessionStorage unavailable: only a remembered token works
  }
  log(`Admin console: GitHub publishing ${token ? 'set up' : 'off'}${token ? (remember ? ' (remembered)' : ' (this tab only)') : ''}`);
  renderGithubBox(token ? 'Saved. Click Test to check the token can reach the repository.' : 'Saved. Publish to team downloads team.json.', 'ok');
  renderConsolePublish();
}

function onGithubForget() {
  writeSetting('githubToken', null);
  try {
    sessionStorage.removeItem(`${STORE_PREFIX}githubToken`);
  } catch (error) {
    // nothing kept there
  }
  log('Admin console: GitHub token removed');
  renderGithubBox('Removed. Publish to team downloads team.json again.', 'ok');
}

async function github(path, options = {}) {
  const token = options.anonymous ? '' : githubToken(); // anonymous: reading a public repository without a token (0.26)
  let response;
  try {
    response = await fetch(`${GITHUB_API}${path}`, {
      method: options.method || 'GET',
      headers: {
        Accept: 'application/vnd.github+json',
        ...(token ? { Authorization: `Bearer ${token}` } : {}),
        'X-GitHub-Api-Version': '2022-11-28',
        ...(options.body ? { 'Content-Type': 'application/json' } : {}),
      },
      body: options.body,
      cache: 'no-store',
    });
  } catch (error) {
    throw userError("couldn't reach GitHub (check your internet connection)");
  }
  if (response.status === 404 && options.missingOk) return null;
  if (response.status === 401) throw userError("GitHub didn't accept the token (it may have expired)");
  if (response.status === 403) throw userError("the token isn't allowed to change that repository (it needs Contents: Read and write)");
  if (response.status === 404) throw userError(`GitHub can't find ${githubRepo()} with this token (check the name, and that the token includes that repository)`);
  if (response.status === 409 || response.status === 422) {
    let message = '';
    try {
      message = String((await response.json()).message || '');
    } catch (error) {
      // no reason given
    }
    // team.json changed since it was read (its sha moved on), or appeared: Publish reads it again and tries again
    if (response.status === 409 ? !message || /does not match/i.test(message) : /sha/i.test(message)) {
      throw Object.assign(userError('team.json changed on GitHub at the same moment; publish again'), { conflict: true });
    }
    throw userError(`GitHub refused it${message ? ` (${message})` : ''}`);
  }
  if (!response.ok) throw userError(`GitHub answered ${response.status}`);
  return response.json();
}

async function onGithubTest() {
  if (!githubToken() && functionPublishReady()) {
    await testFunctionPublish();
    return;
  }
  if (!githubToken()) {
    renderGithubBox('Paste a token and click Save first, or put the admin key under Usage counts to publish through your Restack Usage function.', 'error');
    return;
  }
  $('gh-test').disabled = true;
  setStatusIn('gh-status', 'Testing…');
  try {
    const repo = githubRepo();
    const info = await github(`/repos/${repo}`);
    const branch = info.default_branch || 'main';
    const file = await github(`/repos/${repo}/contents/${TEAM_FILE}?ref=${encodeURIComponent(branch)}`, { missingOk: true });
    log(`Admin console: GitHub test worked (${repo}, ${branch}${file ? ', team.json found' : ', no team.json yet'})`);
    setStatusIn('gh-status', `Works: the token reaches ${repo}${file ? `, and team.json is on its ${branch} branch` : ` (${branch} branch; no team.json there yet)`}. Publish to team will commit team.json there.`, 'ok');
  } catch (error) {
    setStatusIn('gh-status', `Didn't work: ${error.userMessage || error.message}.`, 'error');
  } finally {
    $('gh-test').disabled = false;
  }
}

/** Test, publishing through Restack Usage: whether its Publish function is there, set up, and can reach the repository. */
async function testFunctionPublish() {
  $('gh-test').disabled = true;
  setStatusIn('gh-status', 'Testing… (the first call can take a few seconds while Azure starts the function)');
  try {
    const data = await publishFunction('POST', { check: true });
    log(`Admin console: Restack Usage publishing test worked (${data.repo}, ${data.branch}; team key ${data.teamKey || 'not checked'})`);
    setStatusIn('gh-status', `Works: your Restack Usage function publishes to ${data.repo}${data.found ? `, where team.json is on its ${data.branch} branch` : ` (${data.branch} branch; no team.json there yet)`}.${templateAdminsLine(data.teamKey).replace('(Copy, above)', '(Usage counts has it to copy)').replace('copy it again (above)', 'copy it again from Usage counts')}`, 'ok');
  } catch (error) {
    const reason = error.userMessage || error.message;
    log(`Admin console: Restack Usage publishing test failed (${reason})`);
    setStatusIn('gh-status', error.notSetUp
      ? `Your Restack Usage function can't publish yet: ${reason}. Its README has the steps. Until then, Publish to team downloads team.json.`
      : `Didn't work: ${reason}.`, 'error');
  } finally {
    $('gh-test').disabled = false;
  }
}

/**
 * Commits team.json to the repository's default branch, replacing the copy that was there when
 * Publish read it (`latest`: its branch and sha). If someone committed one since, GitHub says so,
 * and Publish reads theirs and tries again.
 */
async function publishToGithub(text, latest = {}) {
  const repo = githubRepo();
  let branch = latest.branch;
  if (!branch) {
    const info = await github(`/repos/${repo}`);
    branch = info.default_branch || 'main';
  }
  let sha = latest.sha;
  if (!latest.fromGithub) { // (the site's copy was read, so GitHub's sha isn't known yet)
    const now = await github(`/repos/${repo}/contents/${TEAM_FILE}?ref=${encodeURIComponent(branch)}`, { missingOk: true });
    sha = now && now.sha;
  }
  await github(`/repos/${repo}/contents/${TEAM_FILE}`, {
    method: 'PUT',
    body: JSON.stringify({
      message: 'Publish team templates (Restack admin console)',
      content: bytesToBase64(new TextEncoder().encode(text)),
      branch,
      ...(sha ? { sha } : {}),
    }),
  });
  return { repo, branch };
}

/** team.json from the repository through GitHub's API: { team, sha, branch } (team null: none yet), or null if it couldn't be read there. */
async function readGithubTeam(repo, anonymous) {
  const info = await github(`/repos/${repo}`, { anonymous });
  const branch = info.default_branch || 'main';
  const file = await github(`/repos/${repo}/contents/${TEAM_FILE}?ref=${encodeURIComponent(branch)}`, { anonymous, missingOk: true });
  if (!file) return { team: null, sha: '', branch, fromGithub: true };
  let content = file.encoding === 'base64' && file.content ? file.content : '';
  if (!content && file.encoding === 'none' && file.sha) { // over 1 MB, the contents answer leaves it out
    const blob = await github(`/repos/${repo}/git/blobs/${file.sha}`, { anonymous, missingOk: true });
    content = blob && blob.encoding === 'base64' ? blob.content : '';
  }
  if (!content) return null;
  const text = new TextDecoder().decode(base64ToBytes(String(content).replace(/\s+/g, '')));
  return { team: cleanTeam(await decryptTeam(text, team.key)), sha: file.sha || '', branch, fromGithub: true };
}

/** team.json from the site (it can be a minute or two behind the repository after a publish), or null if there's none. */
async function readSiteTeam() {
  const response = await fetch(new URL(`${TEAM_FILE}?t=${Date.now()}`, SITE_ROOT).href, { cache: 'no-store' });
  if (response.status === 404) return null;
  if (!response.ok) throw userError(`the site answered ${response.status}`);
  return cleanTeam(await decryptTeam(await response.text(), team.key));
}

/**
 * The team as published right now, for Publish to add your changes to: the repository's copy through
 * GitHub (with your token, or without one for a public repository), else the site's. { team, sha, branch }.
 */
async function readLatestTeam() {
  const repo = githubRepo();
  if (/^[\w.-]+\/[\w.-]+$/.test(repo)) {
    try {
      const got = await readGithubTeam(repo, !githubReady());
      if (got) return got;
    } catch (error) {
      if (githubReady()) throw error; // with your token, GitHub's answer counts (an expired token, say)
      log(`Publish: couldn't read GitHub's copy (${error.userMessage || error.message}), so the site's`);
    }
  }
  return { team: await readSiteTeam(), sha: '', branch: '' };
}

// ---- the Usage tab: everyone's counts, read from the Restack Usage function with the admin key

const usageReport = { from: '', to: '', events: null, loadedAt: 0, key: '' };

/**
 * Time saved's minutes ({ email, pdf }): the team's, as Full admins set them on the Usage tab and publish them
 * (0.28.3; before, each browser kept its own), else 3 per email created and 1 per PDF saved. A template admin's
 * console uses the ones published.
 */
function teamMinutes() {
  const settings = templatesOnly() ? team.published : teamSettings();
  return (settings && cleanTimeSaved(settings.timeSaved)) || MINUTES_START;
}

function usageMinutes() {
  return teamMinutes().email;
}

function usagePdfMinutes() {
  return teamMinutes().pdf;
}

let minutesShown = '';

/** The Usage tab's minutes: a Full admin's to change; a template admin's console doesn't show them (0.28.3). */
function renderUsageMinutes() {
  if (!CONSOLE || !$('us-minutes')) return;
  $('us-minutes-line').hidden = templatesOnly();
  const minutes = teamMinutes();
  for (const [id, value] of [['us-minutes', minutes.email], ['us-minutes-pdf', minutes.pdf]]) {
    if (document.activeElement !== $(id)) $(id).value = String(value);
  }
  const shown = `${minutes.email}/${minutes.pdf}`;
  if (minutesShown && shown !== minutesShown && usageReport.events) renderUsageReport(); // (changed by a publish, or in another tab)
  minutesShown = shown;
}

/** A Full admin changed one of the minutes: it's the team's, so it waits for Publish to team like any team setting. */
async function onMinutesChange(part, input) {
  if (templatesOnly()) return;
  const now = teamMinutes();
  const next = cleanTimeSaved({ ...now, [part]: Math.min(60, Math.max(0, Number(input.value) || 0)) });
  input.value = String((next || MINUTES_START)[part]);
  if (itemPrint(next) === itemPrint(cleanTimeSaved(now))) return;
  try {
    await saveTeamDraft({ timeSaved: next });
  } catch (error) {
    consoleNote(`Couldn't save the minutes: ${error.message}`, 'error');
    return;
  }
  const minutes = next || MINUTES_START;
  log(`Time saved: ${minutes.email} min per email, ${minutes.pdf} per saved PDF (not published yet)`);
  renderPublishBox();
  renderUsageMinutes();
  if (usageReport.events) renderUsageReport();
  consoleNote(`Saved. ${publishWhere()} so every admin's Time saved uses these minutes.`, 'ok', 8000);
}

// ---- the Usage tab's info button: what's counted, and what's kept (0.28.3). Hovering shows it; a click keeps it open.

const usageInfo = { pinned: false, hoverTimer: 0, leaveTimer: 0 };

function openUsageInfo(pin) {
  clearTimeout(usageInfo.leaveTimer);
  clearTimeout(usageInfo.hoverTimer);
  if (pin) usageInfo.pinned = true;
  $('us-about').hidden = false;
  $('us-info').setAttribute('aria-expanded', 'true');
}

function closeUsageInfo(returnFocus) {
  clearTimeout(usageInfo.hoverTimer);
  clearTimeout(usageInfo.leaveTimer);
  usageInfo.pinned = false;
  if (!$('us-about') || $('us-about').hidden) return;
  $('us-about').hidden = true;
  $('us-info').setAttribute('aria-expanded', 'false');
  if (returnFocus) $('us-info').focus();
}

function laterCloseUsageInfo() {
  if (usageInfo.pinned) return;
  clearTimeout(usageInfo.leaveTimer);
  usageInfo.leaveTimer = setTimeout(() => closeUsageInfo(false), 350);
}

function wireUsageInfo() {
  const button = $('us-info');
  const box = $('us-about');
  if (!button || !box) return;
  button.addEventListener('mouseenter', () => {
    clearTimeout(usageInfo.leaveTimer);
    clearTimeout(usageInfo.hoverTimer);
    usageInfo.hoverTimer = setTimeout(() => openUsageInfo(false), 200);
  });
  button.addEventListener('mouseleave', () => {
    clearTimeout(usageInfo.hoverTimer);
    laterCloseUsageInfo();
  });
  button.addEventListener('click', () => {
    if (!box.hidden && usageInfo.pinned) closeUsageInfo(false);
    else openUsageInfo(true);
  });
  box.addEventListener('mouseenter', () => clearTimeout(usageInfo.leaveTimer));
  box.addEventListener('mouseleave', laterCloseUsageInfo);
  document.addEventListener('pointerdown', (event) => {
    if (!box.hidden && !event.target.closest('#us-about, #us-info')) closeUsageInfo(false);
  });
  document.addEventListener('keydown', (event) => {
    if (event.key === 'Escape' && !box.hidden) closeUsageInfo(document.activeElement === button || box.contains(document.activeElement));
  });
}

function isoDay(date) {
  return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}-${String(date.getDate()).padStart(2, '0')}`;
}

function dayFromIso(text) {
  const [y, m, d] = String(text).split('-').map(Number);
  return new Date(y, m - 1, d);
}

/** [from, to] (YYYY-MM-DD, this computer's days) for a range button. */
function usageRange(range) {
  const today = new Date();
  const start = new Date(today);
  if (range === '7') start.setDate(today.getDate() - 6);
  else if (range === '30') start.setDate(today.getDate() - 29);
  else if (range === 'month') start.setDate(1);
  else if (range === 'year') start.setMonth(0, 1);
  else if (range === 'last-month') {
    const first = new Date(today.getFullYear(), today.getMonth() - 1, 1);
    const last = new Date(today.getFullYear(), today.getMonth(), 0);
    return [isoDay(first), isoDay(last)];
  }
  return [isoDay(start), isoDay(today)];
}

function pickUsageRange(range) {
  const [from, to] = usageRange(range);
  $('us-from').value = from;
  $('us-to').value = to;
  writeSetting('usageRange', range);
  for (const button of document.querySelectorAll('#con-usage .us-range')) button.setAttribute('aria-pressed', String(button.dataset.range === range));
  loadUsageReport().catch(fail);
}

function pickUsageDates() {
  const from = $('us-from').value;
  const to = $('us-to').value;
  if (!from || !to) return;
  for (const button of document.querySelectorAll('#con-usage .us-range')) button.setAttribute('aria-pressed', 'false');
  writeSetting('usageRange', null);
  loadUsageReport().catch(fail);
}

/** The Usage tab without numbers: why, and a button to the setting that's missing (Usage counts). */
function usageEmpty(text, button, onClick) {
  $('us-report').hidden = true;
  $('us-csv').disabled = true;
  const box = $('us-empty');
  box.textContent = '';
  box.append(el('p', '', text));
  if (button) {
    const go = el('button', 'btn', button);
    go.type = 'button';
    go.addEventListener('click', onClick || (() => {
      showConsoleTab('team', false);
      goToSetting('con-card-usage');
      $('us-url').focus();
    }));
    box.append(go);
  }
  box.hidden = false;
}

async function loadUsageReport(force = false) {
  if (!$('us-from').value || !$('us-to').value) {
    const range = readSetting('usageRange') || '30';
    const [from, to] = usageRange(range);
    $('us-from').value = from;
    $('us-to').value = to;
    for (const button of document.querySelectorAll('#con-usage .us-range')) button.setAttribute('aria-pressed', String(button.dataset.range === range));
  }
  const usage = teamUsage();
  const editor = templatesOnly(); // a template admin reads them with their own key (0.28)
  const secret = editor ? templateKey() : usageAdminKey();
  if (!usage) {
    $('us-line').textContent = '';
    if (editor) usageEmpty("Usage counts aren't on yet. A Full admin sets them up, and each rep's panel starts counting.");
    else usageEmpty("Usage counts aren't on yet. Set up your Restack Usage function under Team settings → Tokens/Keys → Usage counts, then publish, and each rep's panel starts counting.", 'Set up usage counts');
    return;
  }
  if (!secret) {
    $('us-line').textContent = '';
    if (editor) usageEmpty(keyNote());
    else usageEmpty('Add your admin key under Team settings → Tokens/Keys → Usage counts to see the numbers here. It stays in this browser.', 'Add the admin key');
    return;
  }
  let from = $('us-from').value;
  let to = $('us-to').value;
  if (from > to) [from, to] = [to, from];
  const key = `${usage.url}|${from}|${to}`;
  if (!force && usageReport.key === key && usageReport.events && Date.now() - usageReport.loadedAt < 60000) {
    renderUsageReport();
    return;
  }
  $('us-empty').hidden = true;
  $('us-line').textContent = 'Loading…';
  $('us-refresh').disabled = true;
  try {
    // The function keeps UTC dates; ask for a day either side, then keep this computer's days
    const before = dayFromIso(from);
    before.setDate(before.getDate() - 1);
    const after = dayFromIso(to);
    after.setDate(after.getDate() + 1);
    const events = await readUsage(usage.url, secret, before.toISOString().slice(0, 10), after.toISOString().slice(0, 10), editor);
    Object.assign(usageReport, {
      from, to, key, loadedAt: Date.now(), truncated: !!events.truncated,
      events: events.filter((event) => {
        const at = new Date(event.at);
        if (Number.isNaN(at.getTime())) return false;
        const day = isoDay(at);
        return day >= from && day <= to;
      }),
    });
    log(`Usage: ${plural(usageReport.events.length, 'count')} from ${from} to ${to}`);
    renderUsageReport();
  } catch (error) {
    $('us-line').textContent = '';
    usageEmpty(`Couldn't load the numbers: ${error.userMessage || error.message}.${editor && /list of template admins/.test(error.userMessage || '') ? ' Get your new key from a Full admin, then open the console from Outlook (Settings → Admin console), which asks for it.' : ''}`);
  } finally {
    $('us-refresh').disabled = false;
  }
}

/** Adds up the counts: totals, per rep, per template and per day. */
function usageSummary(events) {
  const totals = { emails: 0, emailEvents: 0, saves: 0, pdfs: 0, files: 0, pages: 0, accessorials: 0, separate: 0, rateCons: 0, rateConPages: 0 };
  const reps = new Map();
  const templates = new Map();
  const days = new Map();
  const row = (map, key, start) => {
    if (!map.has(key)) map.set(key, { ...start });
    return map.get(key);
  };
  for (const event of events) {
    const at = new Date(event.at);
    const day = isoDay(at);
    const rep = row(reps, event.rep || 'Unknown', { name: event.rep || 'Unknown', emails: 0, saves: 0, files: 0, pages: 0, rateCons: 0, last: 0 });
    rep.last = Math.max(rep.last, at.getTime());
    const perDay = row(days, day, { emails: 0, saves: 0 });
    if (event.action === 'email') {
      const emails = Number(event.emails) || 1;
      totals.emails += emails;
      totals.emailEvents += 1;
      totals.files += Number(event.files) || 0;
      totals.pages += Number(event.pages) || 0;
      totals.pdfs += Number(event.pdfs) || 0;
      if (event.accessorials) totals.accessorials += 1;
      if (event.separate) totals.separate += 1;
      rep.emails += emails;
      rep.files += Number(event.files) || 0;
      rep.pages += Number(event.pages) || 0;
      perDay.emails += emails;
      const name = event.template || 'Blank email';
      const t = row(templates, event.templateId || name, { name, emails: 0, accessorials: 0, separate: 0, files: 0, pages: 0 });
      t.name = name; // the latest name, if it was renamed
      t.emails += emails;
      t.files += Number(event.files) || 0;
      t.pages += Number(event.pages) || 0;
      if (event.accessorials) t.accessorials += 1;
      if (event.separate) t.separate += 1;
    } else if (event.action === 'save') {
      totals.saves += 1;
      totals.files += Number(event.files) || 0;
      totals.pages += Number(event.pages) || 0;
      totals.pdfs += Number(event.pdfs) || 0;
      rep.saves += 1;
      rep.files += Number(event.files) || 0;
      rep.pages += Number(event.pages) || 0;
      perDay.saves += 1;
    } else if (event.action === 'rateCon') {
      totals.rateCons += 1;
      totals.rateConPages += Number(event.pages) || 0;
      rep.rateCons += 1;
    }
  }
  return { totals, reps: [...reps.values()], templates: [...templates.values()], days };
}

function fmt(n) {
  return Number(n || 0).toLocaleString();
}

function hoursText(minutes) {
  if (minutes < 60) return `${Math.round(minutes)} min`;
  const hours = minutes / 60;
  return `${hours < 10 ? hours.toFixed(1).replace(/\.0$/, '') : fmt(Math.round(hours))} hr`;
}

function renderUsageReport() {
  const events = usageReport.events || [];
  const from = dayFromIso(usageReport.from);
  const to = dayFromIso(usageReport.to);
  const span = `${from.toLocaleDateString(undefined, { month: 'short', day: 'numeric', year: from.getFullYear() === to.getFullYear() ? undefined : 'numeric' })} – ${to.toLocaleDateString(undefined, { month: 'short', day: 'numeric', year: 'numeric' })}`;
  const loaded = new Date(usageReport.loadedAt).toLocaleTimeString(undefined, { hour: 'numeric', minute: '2-digit' });
  $('us-line').textContent = `${span} · ${plural(events.length, 'count')}${usageReport.truncated ? ' (the first 100,000 only: pick fewer days to see them all)' : ''} · updated ${loaded}`;
  $('us-csv').disabled = !events.length;
  if (!events.length) {
    usageEmpty('Nothing was counted in these dates. Counts show up once your reps have the published settings and save a PDF or create an email.');
    return;
  }
  $('us-empty').hidden = true;
  $('us-report').hidden = false;
  const { totals, reps, templates, days } = usageSummary(events);
  const minutes = totals.emailEvents * usageMinutes() + totals.saves * usagePdfMinutes();
  const figures = [
    ['Emails created', fmt(totals.emails), `${fmt(totals.accessorials)} with accessorials`],
    ['PDFs saved', fmt(totals.saves), 'with Save PDF'],
    ['Files combined', fmt(totals.files), `into ${fmt(totals.pdfs)} PDFs`],
    ['Pages', fmt(totals.pages), 'in those PDFs'],
    ['Rate cons caught', fmt(totals.rateCons), `${plural(totals.rateConPages, 'page')} left out`],
    ['Reps', fmt(reps.length), 'using Restack'],
    ['Time saved', hoursText(minutes), `${usageMinutes()} min per email, ${usagePdfMinutes()} per saved PDF`],
  ];
  const list = $('us-figures');
  list.textContent = '';
  for (const [label, value, note] of figures) {
    const item = el('div', 'us-fig');
    item.append(el('dt', '', label), el('dd', 'us-val', value), el('dd', 'us-sub', note));
    list.append(item);
  }
  renderUsageChart(days);
  const dateText = (ms) => (ms ? new Date(ms).toLocaleDateString(undefined, { month: 'short', day: 'numeric' }) : '');
  fillUsageTable($('us-reps'), ['Rep', 'Emails', 'PDFs saved', 'Files combined', 'Pages', 'Rate cons caught', 'Last used'],
    reps.sort((a, b) => (b.emails + b.saves) - (a.emails + a.saves) || a.name.localeCompare(b.name))
      .map((r) => [r.name, fmt(r.emails), fmt(r.saves), fmt(r.files), fmt(r.pages), fmt(r.rateCons), dateText(r.last)]));
  fillUsageTable($('us-templates'), ['Template', 'Emails', 'With accessorials', 'Separate accessorial email', 'Files combined', 'Pages'],
    templates.sort((a, b) => b.emails - a.emails || a.name.localeCompare(b.name))
      .map((t) => [t.name, fmt(t.emails), fmt(t.accessorials), fmt(t.separate), fmt(t.files), fmt(t.pages)]));
}

function fillUsageTable(table, heads, rows) {
  table.textContent = '';
  const head = document.createElement('thead');
  const tr = document.createElement('tr');
  heads.forEach((text, i) => {
    const th = el('th', i ? 'num' : '', text);
    th.scope = 'col';
    tr.append(th);
  });
  head.append(tr);
  const body = document.createElement('tbody');
  for (const values of rows) {
    const row = document.createElement('tr');
    values.forEach((value, i) => {
      const cell = el(i ? 'td' : 'th', i ? 'num' : '', value);
      if (!i) cell.scope = 'row';
      row.append(cell);
    });
    body.append(row);
  }
  table.append(head, body);
}

/** Emails and saved PDFs per day, as bars (an SVG that stretches to the width). */
function renderUsageChart(days) {
  const box = $('us-chart');
  box.textContent = '';
  const from = dayFromIso(usageReport.from);
  const to = dayFromIso(usageReport.to);
  const list = [];
  for (const at = new Date(from); at <= to && list.length < 400; at.setDate(at.getDate() + 1)) {
    const key = isoDay(at);
    list.push({ key, date: new Date(at), ...(days.get(key) || { emails: 0, saves: 0 }) });
  }
  const top = Math.max(1, ...list.map((d) => d.emails + d.saves));
  const step = top <= 5 ? 1 : top <= 10 ? 2 : top <= 25 ? 5 : top <= 50 ? 10 : Math.ceil(top / 5 / 10) * 10;
  const max = Math.ceil(top / step) * step;
  const W = 960;
  const H = 220;
  const left = 34;
  const bottom = 26;
  const plotW = W - left - 6;
  const plotH = H - bottom - 10;
  const slot = plotW / list.length;
  const barW = Math.max(2, Math.min(28, slot * 0.68));
  const y = (v) => 10 + plotH - (v / max) * plotH;
  let svg = `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Emails and saved PDFs per day" preserveAspectRatio="none">`;
  for (let v = 0; v <= max; v += step) {
    svg += `<line class="grid" x1="${left}" x2="${W - 6}" y1="${y(v).toFixed(1)}" y2="${y(v).toFixed(1)}"/><text class="tick" x="${left - 6}" y="${(y(v) + 4).toFixed(1)}" text-anchor="end">${v}</text>`;
  }
  const every = Math.ceil(list.length / 12);
  list.forEach((d, i) => {
    const x = left + slot * i + (slot - barW) / 2;
    const title = `${d.date.toLocaleDateString(undefined, { weekday: 'short', month: 'short', day: 'numeric' })}: ${plural(d.emails, 'email')}, ${plural(d.saves, 'saved PDF')}`;
    svg += `<g><title>${title}</title>`;
    if (d.saves) svg += `<rect class="bar-save" x="${x.toFixed(1)}" y="${y(d.saves).toFixed(1)}" width="${barW.toFixed(1)}" height="${(y(0) - y(d.saves)).toFixed(1)}" rx="1.5"/>`;
    if (d.emails) svg += `<rect class="bar-email" x="${x.toFixed(1)}" y="${y(d.saves + d.emails).toFixed(1)}" width="${barW.toFixed(1)}" height="${(y(d.saves) - y(d.saves + d.emails)).toFixed(1)}" rx="1.5"/>`;
    svg += '</g>';
    if (i % every === 0) svg += `<text class="tick" x="${(left + slot * i + slot / 2).toFixed(1)}" y="${H - 8}" text-anchor="middle">${d.date.toLocaleDateString(undefined, { month: 'numeric', day: 'numeric' })}</text>`;
  });
  svg += '</svg>';
  box.innerHTML = svg;
}

function csvCell(value) {
  let text = String(value == null ? '' : value);
  if (/^[=+\-@\t\r]/.test(text) && typeof value === 'string') text = `'${text}`; // no formulas when it's opened in Excel
  return /[",\n\r]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text;
}

function downloadUsageCsv() {
  const events = usageReport.events || [];
  if (!events.length) return;
  const heads = ['date', 'time', 'rep', 'action', 'template', 'emails', 'accessorials', 'separate', 'pdfs', 'files', 'pages', 'split', 'multiStop', 'azure', 'version', 'beta'];
  const lines = [heads.join(',')];
  for (const event of [...events].sort((a, b) => String(a.at).localeCompare(String(b.at)))) {
    const at = new Date(event.at);
    lines.push([isoDay(at), at.toTimeString().slice(0, 5), event.rep, event.action, event.template, event.emails, event.accessorials, event.separate, event.pdfs, event.files, event.pages, event.split, event.multiStop, event.azure, event.version, event.beta].map(csvCell).join(','));
  }
  downloadText(`${lines.join('\r\n')}\r\n`, `restack-usage-${usageReport.from}-to-${usageReport.to}.csv`, 'text/csv');
  log(`Usage: CSV downloaded (${plural(events.length, 'count')})`);
}

// --------------------------------------------------------------------------- hand-off storage (IndexedDB)

function openDb() {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open('thread-attachments', 1);
    request.onupgradeneeded = () => request.result.createObjectStore('kv');
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}

async function idbRequest(mode, act) {
  const db = await openDb();
  try {
    return await new Promise((resolve, reject) => {
      const tx = db.transaction('kv', mode);
      const request = act(tx.objectStore('kv'));
      tx.oncomplete = () => resolve(request.result);
      tx.onerror = () => reject(tx.error);
      tx.onabort = () => reject(tx.error);
    });
  } finally {
    db.close();
  }
}

const idbSet = (key, value) => idbRequest('readwrite', (store) => store.put(value, key));
const idbGet = (key) => idbRequest('readonly', (store) => store.get(key));
const idbDelete = (key) => idbRequest('readwrite', (store) => store.delete(key));

// --------------------------------------------------------------------------- writing an email: attach the PDF

/** The emails Create email opened and their files, from the hand-over store (one, or two). */
function pendingEmails(pending) {
  if (!pending) return [];
  const raw = Array.isArray(pending.emails) && pending.emails.length
    ? pending.emails
    : [{ subject: pending.subject, files: Array.isArray(pending.files) ? pending.files : [{ name: pending.name, bytes: pending.bytes, pages: pending.pages }] }];
  return raw
    .map((e) => ({
      subject: String((e && e.subject) || ''),
      files: (e && Array.isArray(e.files) ? e.files : [])
        .filter((f) => f && f.bytes && f.name)
        .map((f) => ({ ...f, bytes: f.bytes instanceof Uint8Array ? f.bytes : new Uint8Array(f.bytes) })),
    }))
    .filter((e) => e.files.length);
}

/** Once an email has its files: takes them out of the store (the store goes when both are done). */
async function forgetPending(subject) {
  try {
    const pending = await idbGet(PENDING_KEY);
    const left = pendingEmails(pending).filter((e) => e.subject !== subject);
    if (!left.length) await idbDelete(PENDING_KEY);
    else await idbSet(PENDING_KEY, { ...pending, emails: left, files: left[0].files, subject: left[0].subject });
  } catch (error) {
    // harmless: it expires on its own
  }
}

async function initCompose() {
  showView('compose-view');
  // No Settings in a new email's panel: it would save Restack's settings from the copy this panel
  // loaded, which can be older than changes made in the main window since (like a template).
  const settings = document.querySelector('.foot-settings');
  if (settings) settings.hidden = true;
  setSummary('Attach a combined PDF to this email');
  let pending = null;
  try {
    pending = await idbGet(PENDING_KEY);
  } catch (error) {
    log(`Compose: couldn't check for a waiting PDF (${error.name}: ${error.message})`);
  }
  const text = $('compose-text');
  const button = $('btn-attach');
  const waiting = pendingEmails(pending);
  if (!waiting.length || Date.now() - pending.created > PENDING_MAX_AGE_MS) {
    text.textContent = 'No combined PDF is waiting. Open Restack on a thread, check the files you want, then choose Email.';
    button.hidden = true;
    log('Compose: no PDF waiting');
    return;
  }

  // Which email this is: the one with the same subject
  let subject = '';
  try {
    const field = Office.context.mailbox.item.subject;
    if (field && typeof field.getAsync === 'function') subject = String((await call((cb) => field.getAsync(cb))) || '');
  } catch (error) {
    subject = '';
  }
  const match = waiting.find((e) => e.subject && subject.trim() === e.subject.trim());
  const card = button.parentElement;
  const picks = [];

  const attach = async (entry) => {
    const names = entry.files.map((f) => f.name).join(', ');
    for (const b of [button, ...picks]) b.disabled = true;
    let done = 0;
    try {
      for (const file of entry.files) {
        text.textContent = `Attaching ${file.name}…`;
        await call((cb) => Office.context.mailbox.item.addFileAttachmentFromBase64Async(bytesToBase64(file.bytes), file.name, { isInline: false }, cb));
        done += 1;
      }
      await forgetPending(entry.subject);
      log(`Compose: attached ${names} ✔`);
      text.textContent = `Attached ${names}.`;
      button.hidden = true;
      for (const b of picks) b.remove();
    } catch (error) {
      log(`Compose: attaching failed after ${done} of ${entry.files.length} (${error.message})`);
      text.textContent = `Couldn't attach ${entry.files[done] ? entry.files[done].name : 'the PDF'}: ${error.message}`;
      for (const b of [button, ...picks]) b.disabled = false;
      if (!picks.length) button.hidden = false;
    }
  };

  if (match || waiting.length === 1) {
    const entry = match || waiting[0];
    const names = entry.files.map((f) => f.name).join(', ');
    button.addEventListener('click', () => attach(entry));
    if (pending.viaLink) {
      // Outlook attached these from the Azure link already; offer the button only as a backup.
      text.textContent = `This email should already have ${names} attached. If ${entry.files.length > 1 ? "they're" : "it's"} missing, click ${word('attachPdf')}.`;
      button.hidden = false;
      log('Compose: already attached through Azure; button offered as a backup');
      return;
    }
    if (match) {
      // The email the Email button just opened: attach without another click.
      log('Compose: this is the email Restack opened, attaching right away');
      await attach(entry);
      return;
    }
    text.textContent = `Ready to attach: ${names} (${humanSize(entry.files.reduce((sum, f) => sum + f.bytes.length, 0))}).`;
    button.hidden = false;
    log('Compose: PDF waiting');
    return;
  }

  // Two emails were opened, and this one's subject has changed since: pick whose files go on it
  text.textContent = pending.viaLink
    ? 'These emails should already have their files attached. If this one is missing them, pick which:'
    : 'Which files go on this email?';
  button.hidden = true;
  for (const entry of waiting) {
    const pick = el('button', 'btn', `${entry.subject}: ${entry.files.map((f) => f.name).join(', ')}`);
    pick.type = 'button';
    pick.addEventListener('click', () => attach(entry));
    picks.push(pick);
    card.append(pick);
  }
  log(`Compose: ${waiting.length} emails waiting; this one's subject matches neither`);
}

// --------------------------------------------------------------------------- start-up

let readUiWired = false;

function wireReadUi() {
  readUiWired = true;
  $('check-all').addEventListener('change', (event) => {
    const on = event.target.checked;
    for (const file of selectableFiles()) {
      const was = state.checked.has(file.id);
      if (on) state.checked.add(file.id);
      else state.checked.delete(file.id);
      if (on && !was && state.multiStop) assignStop(file); // in list order: the next free stop each
    }
    state.built.clear();
    normalizeOrder();
    renderList(); // places, stop pickers and Accessorial tags come and go with the ticks
    if (!$('preview').hidden) syncPreviewPages();
    addTaggedAccessorials();
  });
  $('multi-stop').addEventListener('change', (event) => onMultiStopToggle(event.target.checked));
  $('show-logos').addEventListener('change', (event) => {
    state.showLogos = event.target.checked;
    state.built.clear();
    renderList();
  });
  $('btn-save').addEventListener('click', () => onSave().catch(fail));
  $('btn-email').addEventListener('click', () => ($('email-menu').hidden ? openEmailMenu() : closeEmailMenu(true)));
  $('email-menu').addEventListener('keydown', onMenuKeys);
  document.addEventListener('pointerdown', (event) => {
    if (!$('email-menu').hidden && !event.target.closest('.menu-wrap')) closeEmailMenu(false);
  });
  $('load-form').addEventListener('submit', onLoadSubmit);
  $('load-cancel').addEventListener('click', onLoadCancel);
  for (const kind of ACC_KINDS) $(`${kind}-at`).addEventListener('change', syncAccessorialBoxes);
  for (const id of ['lum-total', 'oth-total']) $(id).addEventListener('change', onMoneyChange);
  nameAccessorialBoxes();
  wirePopups(); // Add an accessorial, the ×s, the time lists and the calendar
  $('load-form').addEventListener('input', () => { // (the hint follows the accessorials: Other's type names its file)
    $('acc-error').textContent = '';
    updateLoadHint();
    syncLoadGo(); // (Create email waits for the BOL)
  });
  $('no-bol').addEventListener('change', onNoBolChange);
  $('tpl-back').addEventListener('click', () => (editing ? cancelEdit() : closeTemplates()));
  $('tpl-form').addEventListener('submit', (event) => onTemplateSubmit(event).catch(fail));
  $('tpl-form').addEventListener('paste', onCustomerPaste); // several customers from Excel (Add Customer)
  $('cust-add').addEventListener('click', addCustomer);
  for (const id of ['tpl-name', 'tpl-to']) $(id).addEventListener('input', (event) => event.target.removeAttribute('aria-invalid'));
  $('tpl-cancel').addEventListener('click', cancelEdit);
  $('tpl-lumper-sep').addEventListener('change', syncAccFilesHint);
  $('tpl-acc-only').addEventListener('change', syncAccOnlyHint);
  $('tpl-acc-sep').addEventListener('change', syncAccRow);
  $('q-add').addEventListener('click', addQuestion);
  $('q-intro').addEventListener('input', (event) => { qDraft.intro = event.target.value; });
  $('q-list').addEventListener('keydown', (event) => { // Enter in a question box doesn't save the template (or add a line)
    if (event.key === 'Enter' && event.target.matches('input, textarea')) event.preventDefault();
  });
  $('tip-keep').addEventListener('click', () => setKeepAdding(true));
  $('keep-off').addEventListener('click', () => setKeepAdding(false));
  $('keep-restart').addEventListener('click', () => keepStartOver().catch(fail));
  $('keep-add-anyway').addEventListener('click', () => keepAddAnyway().catch(fail));
  $('keep-ask-restart').addEventListener('click', () => keepStartOver().catch(fail));
  $('quiz-back').addEventListener('click', quizBack);
  $('quiz-cancel').addEventListener('click', cancelQuiz);
  $('quiz').addEventListener('keydown', onQuizKeys);
  wireHowto();
  $('tpl-delete').addEventListener('click', () => onTemplateDelete().catch(fail));
  $('tpl-duplicate').addEventListener('click', onTemplateDuplicate);
  $('mine-new').addEventListener('click', () => editTemplate('mine', null));
  $('rw-save').addEventListener('click', () => onReceiptWordsSave($('rw-words').value.split(/[,;\n]+/)).catch(fail));
  $('rw-default').addEventListener('click', () => onReceiptWordsSave(DEFAULT_RECEIPT_WORDS).catch(fail));
  $('admin-form')?.addEventListener('submit', (event) => onAdminAdd(event).catch(fail));
  $('admin-key-copy')?.addEventListener('click', () => copyFrom('admin-key-value', 'admin-key-status').catch(fail));
  $('us-gen').addEventListener('click', () => {
    $('us-key').value = randomB64url(24);
    setStatusIn('us-status', 'New counting key made. Copy it into the Function App as RESTACK_USAGE_KEY.');
  });
  $('us-admin-gen').addEventListener('click', () => {
    $('us-admin').value = randomB64url(24);
    setStatusIn('us-status', 'New admin key made. Copy it into the Function App as RESTACK_USAGE_ADMIN_KEY.');
  });
  $('us-copy').addEventListener('click', () => copyFrom('us-key', 'us-status').catch(fail));
  $('us-admin-copy').addEventListener('click', () => copyFrom('us-admin', 'us-status').catch(fail));
  $('us-save').addEventListener('click', () => onUsageSave().catch(fail));
  $('us-test').addEventListener('click', () => onUsageTest().catch(fail));
  $('rc-leave-out').addEventListener('click', onRcLeaveOut);
  $('rc-keep').addEventListener('click', onRcKeep);
  $('az-gen').addEventListener('click', onAzureGenerate);
  $('az-copy').addEventListener('click', () => onAzureCopy().catch(fail));
  $('az-save').addEventListener('click', () => onAzureSave().catch(fail));
  $('az-test').addEventListener('click', () => onAzureTest().catch(fail));
  $('name-form').addEventListener('submit', onNameSubmit);
  $('file-name').addEventListener('input', updateNameHint);
  $('name-cancel').addEventListener('click', onNameCancel);
  $('pv-close').addEventListener('click', closePreview);
  $('pv-order-reset').addEventListener('click', resetPageOrder);
  $('pv-prev').addEventListener('click', () => stepPreview(-1));
  $('pv-next').addEventListener('click', () => stepPreview(1));
  $('pv-include').addEventListener('change', (event) => {
    const file = state.files[state.previewIndex];
    if (file) onRowToggle(file, event.target.checked);
  });
  document.addEventListener('keydown', (event) => {
    if (event.key !== 'Escape' || CONSOLE) return;
    if (popup) closePopup(true); // a time list, the calendar or Add an accessorial's list, before the step itself
    else if (!$('quiz').hidden) cancelQuiz();
    else if (!$('howto').hidden) closeHowto(true);
    else if (!$('preview').hidden) closePreview();
    else if (!$('templates').hidden) {
      if (editing) cancelEdit();
      else closeTemplates();
    } else if (!$('email-menu').hidden) closeEmailMenu(true);
    else if (!$('name-form').hidden) onNameCancel();
    else if (!$('load-form').hidden) onLoadCancel();
  });
}

function registerHandlers() {
  const mailbox = Office.context.mailbox;
  const debounced = debounce(() => loadThread().catch(fail), 350);
  const reload = () => {
    noteSelection().catch(() => {}); // Keep adding: this click counts even if another comes before the list catches up
    debounced();
  };
  const note = (what) => (result) => {
    if (result && result.status === Office.AsyncResultStatus.Failed) log(`Couldn't watch ${what}: ${result.error && result.error.message}`);
  };
  if (Office.EventType.SelectedItemsChanged && supports('1.13')) {
    mailbox.addHandlerAsync(Office.EventType.SelectedItemsChanged, reload, note('selection changes'));
  }
  if (Office.EventType.ItemChanged) {
    mailbox.addHandlerAsync(Office.EventType.ItemChanged, reload, note('item changes'));
  }
}

// --------------------------------------------------------------------------- Settings
//
// The gear across from Test report opens Settings: My templates, Admin console (team admins; the team's
// templates and settings are made there), Appearance, Text size and View (each a row that drops down its
// choices), and two switches. Each person's choices are saved in Outlook's roaming settings, so they follow them to
// other computers. mode.js puts last time's light or dark and text size on the page before anything
// shows, so the panel doesn't flash white in dark mode or jump in size.

const APPEARANCE_KEY = 'appearance';
const APPEARANCE_WORD = { light: 'light', dark: 'dark', match: 'matchOutlook' }; // their WORDS
let appearance = 'match';
let appearanceReady = false; // the saved choice is in (picks before that would be overwritten)

const TEXT_ZOOM = { small: 1, medium: 1.12, large: 1.25 }; // Small is the panel's usual size
const TEXT_WORD = { small: 'textSmall', medium: 'textMedium', large: 'textLarge' };

/** Each person's choices (roaming settings), with what they start as. */
const prefs = {
  textSize: 'small',
  tagReceipts: false, // Tag accessorials by file name: files named like receipts start out tagged Lumper (the team admin sets the words)
  keepAdding: false,  // each email clicked adds its files to the list, for people who don't use conversations
  pins: [],           // pinned templates (ids), in the order they want them
};

function loadPrefs() {
  const size = readRoaming('textSize');
  prefs.textSize = TEXT_ZOOM[size] ? size : 'small';
  prefs.tagReceipts = readRoaming('tagReceipts') === true;
  prefs.keepAdding = readRoaming('keepAdding') === true;
  const pins = readRoaming('pins');
  prefs.pins = Array.isArray(pins) ? pins.map(String).filter((id) => /^[A-Za-z0-9_-]{1,40}$/.test(id)).slice(0, 50) : [];
  applyTextSize(prefs.textSize);
}

function savePref(name, value) {
  prefs[name] = value;
  writeRoaming(name, value).catch((error) => log(`Settings: couldn't save ${name} (${error.message})`));
}

/** How bright a #rrggbb color is, from 0 (black) to 1 (white), or null if it isn't one. */
function luminance(color) {
  let hex = String(color || '').trim().replace(/^#/, '');
  if (hex.length === 3) hex = hex.replace(/./g, '$&$&');
  if (!/^[0-9a-f]{6}$/i.test(hex)) return null;
  const [r, g, b] = [0, 2, 4].map((i) => {
    const v = parseInt(hex.slice(i, i + 2), 16) / 255;
    return v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4;
  });
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
}

/** Whether Outlook is dark (by its background color), or the computer is when Outlook doesn't say. */
function outlookIsDark(theme) {
  let colors = theme || null;
  if (!colors) {
    try {
      colors = typeof Office !== 'undefined' && Office.context ? Office.context.officeTheme : null;
    } catch (error) {
      colors = null;
    }
  }
  const light = colors ? luminance(colors.bodyBackgroundColor) : null;
  if (light !== null) return light < 0.35;
  return !!(window.matchMedia && matchMedia('(prefers-color-scheme: dark)').matches);
}

/** Puts the panel in light or dark for the choice, and remembers which for next time (mode.js). */
function applyMode(theme) {
  const mode = appearance === 'dark' || (appearance === 'match' && outlookIsDark(theme)) ? 'dark' : 'light';
  document.documentElement.dataset.mode = mode;
  writeSetting('mode', mode);
  markAppearance();
  return mode;
}

/** The same, fading the colors over instead of switching at once. */
function fadeMode(theme) {
  const root = document.documentElement;
  const before = root.dataset.mode;
  root.classList.add('mode-fade');
  const mode = applyMode(theme);
  clearTimeout(fadeMode.timer);
  fadeMode.timer = setTimeout(() => root.classList.remove('mode-fade'), 450);
  return before !== mode;
}

/** Saves the choice for this mailbox (roaming settings). */
function saveAppearance() {
  writeRoaming(APPEARANCE_KEY, appearance).catch((error) => log(`Appearance: couldn't save (${error.message})`));
}

/** A pick in Settings: the panel fades over to it, the list folds up, and Settings stays open. */
function pickAppearance(choice) {
  if (!appearanceReady || choice === appearance || !APPEARANCE_WORD[choice]) return;
  appearance = choice;
  markAppearance();
  fadeMode();
  saveAppearance();
  log(`Appearance: ${word(APPEARANCE_WORD[choice])} (${document.documentElement.dataset.mode})`);
}

// ---- Text size: the whole panel bigger (list, buttons, forms, preview), saved per person

/** How much the panel is zoomed for the text size (1 at Small). */
function pageZoom() {
  return Number(document.documentElement.style.zoom) || 1;
}

/** The panel's size in its own (zoomed) pixels, for CSS in place of vw and vh, which don't follow the zoom. */
function measurePage() {
  const zoom = pageZoom();
  const root = document.documentElement.style;
  root.setProperty('--page-w', `${Math.round(window.innerWidth / zoom)}px`);
  root.setProperty('--page-h', `${Math.round(window.innerHeight / zoom)}px`);
}

function applyTextSize(size) {
  const zoom = TEXT_ZOOM[size] || 1;
  document.documentElement.style.zoom = zoom === 1 ? '' : String(zoom);
  writeSetting('size', size === 'small' ? null : size); // for mode.js, next time
  measurePage();
  markChoice('size', size);
}

function pickTextSize(size) {
  if (!TEXT_ZOOM[size] || size === prefs.textSize) return;
  savePref('textSize', size);
  applyTextSize(size);
  log(`Text size: ${word(TEXT_WORD[size])}`);
}

// ---- the drop-down rows and the Team group

const SETTINGS_LISTS = ['appearance-list', 'size-list'];

/** The row in Settings that opens a list. */
function listRow(list) {
  return document.querySelector(`#settings-pop [aria-controls="${list.id}"]`);
}

/** The list that's dropped down in Settings, or null. */
function openSettingsList() {
  return SETTINGS_LISTS.map((id) => $(id)).find((list) => list && !list.hidden) || null;
}

/** Drops down (or folds up) one of Settings' lists; any other folds up. Optionally focuses its current choice, as a drop-down does. */
function showSettingsList(list, open, focusChoice) {
  for (const id of SETTINGS_LISTS) {
    const other = $(id);
    if (!other) continue;
    const on = other === list && open;
    other.hidden = !on;
    const row = listRow(other);
    if (row) row.setAttribute('aria-expanded', String(on));
  }
  if (!open || !focusChoice) return;
  const target = list.querySelector('[aria-selected="true"]') || [...list.querySelectorAll('button')].find((b) => !b.disabled && !b.hidden);
  if (target) target.focus();
}

/** Marks a drop-down's choice: checked in its list, and shown (its icon and name) on its row. */
function markChoice(key, value) {
  const list = $(`${key}-list`);
  if (!list) return;
  let current = null;
  for (const option of list.querySelectorAll('[role="option"]')) {
    const on = option.dataset.value === value;
    option.setAttribute('aria-selected', String(on));
    option.tabIndex = on ? 0 : -1;
    if (on) current = option;
  }
  if (!current) return;
  const icon = $(`set-${key}-icon`);
  const glyph = current.querySelector('.opt-icon');
  if (icon && glyph) icon.replaceChildren(...[...glyph.childNodes].map((node) => node.cloneNode(true)));
  const now = $(`set-${key}-now`);
  if (now) now.textContent = current.querySelector('.opt-name').textContent;
}

function markAppearance() {
  markChoice('appearance', appearance);
}

function markSwitch(id, on) {
  const button = $(id);
  if (button) button.setAttribute('aria-checked', String(!!on));
}

/** Opens Settings above its button. The admin's Team group and the list's settings show only where they apply. */
function openSettings() {
  const pop = $('settings-pop');
  const templates = $('set-templates');
  templates.hidden = !(readUiWired && canMakeOwn()); // your own templates
  const admin = readUiWired && (isAdmin() || isTemplateAdmin()); // the team's are made in the admin console (either level)
  $('set-team-group').hidden = !admin;
  if ($('team-key-form')) $('team-key-form').hidden = true; // (a template admin's key box: only when Admin console asks)
  teamNote('');
  $('set-sep-look').hidden = templates.hidden && !admin;
  for (const id of ['set-size', 'set-sep-prefs', 'set-tag-receipts', 'set-keep-adding']) $(id).hidden = !readUiWired;
  markAppearance();
  markChoice('size', prefs.textSize);
  markSwitch('set-tag-receipts', prefs.tagReceipts);
  markSwitch('set-keep-adding', prefs.keepAdding);
  showSettingsList(null, false); // compact each time: the choices drop down from their rows
  pop.hidden = false;
  $('btn-settings').setAttribute('aria-expanded', 'true');
  const first = [templates, $('team-console'), $('set-appearance')].find((b) => b && !b.hidden && b.offsetParent !== null);
  (first || $('set-appearance')).focus();
}

function closeSettings(returnFocus) {
  const pop = $('settings-pop');
  if (!pop || pop.hidden) return;
  pop.hidden = true;
  showSettingsList(null, false);
  $('btn-settings').setAttribute('aria-expanded', 'false');
  if (returnFocus) $('btn-settings').focus();
}

/** A short note under the Team group (after Publish, Share install file and so on). */
function teamNote(text, tone) {
  if (CONSOLE) {
    consoleNote(text, tone);
    return;
  }
  const note = $('team-menu-note');
  if (!note) return;
  note.textContent = text || '';
  note.hidden = !text;
  note.className = `set-note${tone ? ` ${tone}` : ''}`;
}

/** The console's header: whether there are changes to publish. (Outlook's Settings has just the Admin console link.) */
function renderTeamMenu() {
  if (CONSOLE) renderConsolePublish();
}

/** Arrow keys, Home and End move between a list's buttons. */
function onSettingsListKeys(event) {
  const list = event.currentTarget;
  const items = [...list.querySelectorAll('button')].filter((b) => !b.disabled && !b.hidden);
  if (!items.length) return;
  const at = Math.max(0, items.indexOf(document.activeElement));
  const next = {
    ArrowDown: items[(at + 1) % items.length],
    ArrowUp: items[(at + items.length - 1) % items.length],
    Home: items[0],
    End: items[items.length - 1],
  }[event.key];
  if (!next) return;
  event.preventDefault();
  next.focus();
}

function wireSettings() {
  const box = document.querySelector('.foot-settings');
  const pop = $('settings-pop');
  const lists = SETTINGS_LISTS.map((id) => $(id));
  if (!box || !pop || !$('btn-settings') || !$('set-templates') || lists.some((list) => !list || !listRow(list))) {
    log('Settings: not on this page (an older copy of taskpane.html)');
    return;
  }
  $('btn-settings').addEventListener('click', () => (pop.hidden ? openSettings() : closeSettings(true)));
  $('set-templates').addEventListener('click', () => {
    closeSettings(false);
    templatesOpener = $('btn-settings');
    openTemplates();
  });
  // Each row drops its list down (click, Enter, Space or the arrow keys); a pick folds it back up
  for (const list of lists) {
    const row = listRow(list);
    row.addEventListener('click', () => showSettingsList(list, list.hidden, true));
    row.addEventListener('keydown', (event) => {
      if (event.key !== 'ArrowDown' && event.key !== 'ArrowUp') return;
      event.preventDefault();
      showSettingsList(list, true, true);
    });
    list.addEventListener('keydown', onSettingsListKeys);
  }
  const picks = { 'appearance-list': pickAppearance, 'size-list': pickTextSize };
  for (const [id, pick] of Object.entries(picks)) {
    const list = $(id);
    list.addEventListener('click', (event) => {
      const option = event.target.closest('[role="option"]');
      if (!option) return;
      listRow(list).focus(); // first, so focus isn't lost when the list folds up
      showSettingsList(list, false);
      pick(option.dataset.value);
    });
  }
  // The switches
  $('set-tag-receipts').addEventListener('click', () => setTagReceipts(!prefs.tagReceipts));
  $('set-keep-adding').addEventListener('click', () => setKeepAdding(!prefs.keepAdding));
  // The admin console (team admins): the team's templates and settings are made there
  $('team-console').addEventListener('click', () => openConsole().catch(fail));
  $('team-key-form')?.addEventListener('submit', (event) => onTeamKeySave(event).catch(fail));
  $('set-help').addEventListener('click', openHelp);
  box.addEventListener('keydown', (event) => {
    if (event.key !== 'Escape' || pop.hidden) return;
    event.stopPropagation(); // just Settings, not the screen behind it
    const open = openSettingsList();
    if (open) { // the dropped-down list first, then Settings
      listRow(open).focus();
      showSettingsList(open, false);
    } else {
      closeSettings(true);
    }
  });
  box.addEventListener('focusout', (event) => {
    if (!pop.hidden && event.relatedTarget && !box.contains(event.relatedTarget)) closeSettings(false);
  });
  document.addEventListener('pointerdown', (event) => {
    if (!pop.hidden && !event.target.closest('.foot-settings')) closeSettings(false);
  });
  window.addEventListener('blur', () => closeSettings(false)); // a click in Outlook, outside the panel
  window.addEventListener('resize', measurePage);
  markAppearance();
  markChoice('size', prefs.textSize);
  if (window.matchMedia) {
    const media = matchMedia('(prefers-color-scheme: dark)');
    const follow = () => { if (appearance === 'match') fadeMode(); };
    if (media.addEventListener) media.addEventListener('change', follow);
    else if (media.addListener) media.addListener(follow);
  }
}

/** Once Outlook is ready: the saved choice, and Outlook's theme (followed while the panel is open). */
function loadAppearance() {
  const saved = readRoaming(APPEARANCE_KEY);
  appearance = ['light', 'dark', 'match'].includes(saved) ? saved : 'match';
  appearanceReady = true;
  const mode = applyMode();
  log(`Appearance: ${word(APPEARANCE_WORD[appearance])} (${mode})`);
  try {
    const mailbox = Office.context.mailbox;
    if (Office.EventType.OfficeThemeChanged && mailbox && typeof mailbox.addHandlerAsync === 'function') {
      mailbox.addHandlerAsync(Office.EventType.OfficeThemeChanged, (event) => {
        if (appearance === 'match' && fadeMode(event && event.officeTheme)) log(`Appearance: Outlook changed to ${document.documentElement.dataset.mode}`);
      }, (result) => {
        if (result && result.status === Office.AsyncResultStatus.Failed) log("Appearance: can't follow Outlook's theme while open (it will next time)");
      });
    }
  } catch (error) {
    // older Outlook: the panel follows Outlook's theme the next time it opens
  }
}

/**
 * Loads the panel again straight from the site (the extra ?fresh= in the address gets past any copy
 * Outlook kept). At most twice in a row, counted in the address (?tries=), so a site that's halfway
 * through publishing can't keep the panel reloading: after that it carries on with what it has.
 */
function reloadFromSite(target, why) {
  let url;
  try {
    url = new URL(window.location.href);
  } catch (error) {
    return false;
  }
  const tries = Number(url.searchParams.get('tries')) || 0;
  if (tries >= 2) {
    log(`Start: ${why}, even after loading again from the site`);
    return false;
  }
  url.searchParams.set('fresh', target);
  url.searchParams.set('tries', String(tries + 1));
  try {
    window.location.replace(url.href);
  } catch (error) {
    return false;
  }
  setTimeout(startNow, 5000); // only if the reload didn't happen
  return true;
}

/**
 * After an update, Outlook can show a copy of taskpane.html it kept from before, next to the new
 * taskpane.js. The page says which version it is; when that isn't this script's, load it again from the site.
 */
function reloadIfOldPage() {
  const meta = document.querySelector('meta[name="restack-version"]');
  const page = meta ? meta.getAttribute('content') : '';
  if (page === VERSION) return false;
  return reloadFromSite(VERSION, `the page is ${page || 'an older one'}, the script ${VERSION}`);
}

/**
 * New versions show up as soon as they're uploaded (#30). Outlook can open the panel from a copy of the page
 * and script it kept (GitHub Pages lets it keep them for up to 10 minutes), so before starting, the panel asks
 * the site which version is up, and loads that one when it isn't this one. It waits for an answer at most
 * SITE_CHECK_MS; offline or slow, the panel starts as it is.
 */
const SITE_CHECK_MS = 1500;

async function siteVersion() {
  const stop = typeof AbortController === 'function' ? new AbortController() : null;
  const timer = setTimeout(() => { if (stop) stop.abort(); }, SITE_CHECK_MS);
  try {
    // (no-cache: Outlook asks the site whether its copy is still current, a quick "yes" when it is)
    const response = await fetch(new URL('taskpane.html', window.location.href).href, { cache: 'no-cache', signal: stop ? stop.signal : undefined });
    if (!response.ok) return '';
    const match = (await response.text()).match(/<meta\s+name="restack-version"\s+content="([^"]+)"/);
    return match ? match[1] : '';
  } catch (error) {
    return ''; // offline, too slow, or blocked: start with what's here
  } finally {
    clearTimeout(timer);
  }
}

async function start() {
  if (reloadIfOldPage()) return;
  const site = await siteVersion();
  if (site && site !== VERSION && reloadFromSite(site, `the site has ${site}, this is ${VERSION}`)) return;
  startNow();
}

function startNow() {
  if (startNow.done) return;
  startNow.done = true;
  applyWords();
  measurePage();
  try {
    wireSettings();
  } catch (error) {
    log(`Settings: couldn't set up (${error.message})`);
  }
  $('btn-copy-report').addEventListener('click', () => copyReport());
  window.addEventListener('error', (event) => log(`Script error: ${event.message}`));
  window.addEventListener('unhandledrejection', (event) => log(`Unhandled: ${event.reason && (event.reason.message || event.reason)}`));
  if (CONSOLE) {
    collectEnvironment();
    startConsole().catch(fail);
    return;
  }
  if (typeof Office === 'undefined') {
    appearanceReady = true; // nothing saved to wait for
    showMessage("Outlook's add-in library didn't load. Check the internet connection, then close and reopen this panel.");
    setSummary('');
    return;
  }
  Office.onReady(async (info) => {
    try {
      collectEnvironment();
      loadAppearance();
      loadPrefs();
      if (!info || info.host !== Office.HostType.Outlook) {
        setSummary('');
        showMessage('Open this from Outlook: select an email, then click Restack on the ribbon.');
        return;
      }
      const item = Office.context.mailbox.item;
      if (item && typeof item.addFileAttachmentFromBase64Async === 'function') {
        initCompose().catch(fail);
        return;
      }
      setSummary('Checking your team settings…');
      await loadTeam();
      if (team.status === 'nokey' || team.status === 'wrongkey' || team.status === 'error') {
        showLocked();
        return;
      }
      state.myTemplates = cleanTemplates(readRoaming(MY_TEMPLATES_KEY));
      wireReadUi();
      registerHandlers();
      renderKeepBar();
      loadThread().catch(fail);
      flushUsage().catch(() => {}); // counts left from last time
    } catch (error) {
      fail(error);
    }
  });
}

start().catch(fail);
